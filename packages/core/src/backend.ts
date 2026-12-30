/**
 * @rspreadsheet/core — Flexible Backend Contract (`SheetBackend`) & 3 Production/Test Adapters:
 * 1. `WasmBackendAdapter` — bridge to `WorkbookEngine` WASM, which holds the only copy of the workbook,
 *    with zero-copy `Uint8Array(wasm.memory.buffer, ptr, len)` RSF1 frame access and automatic
 *    OLE2 magic-byte (`D0 CF 11 E0 A1 B1 1A E1`) lazy-loading for legacy `.xls` files.
 * 2. `RemoteHostBackendAdapter` — Desktop `wry` / C# WebView2 `SharedBuffer` zero-copy IPC adapter.
 * 3. `StandaloneLightBackend` — Lightweight pure-TS fallback & unit-test engine encoding genuine
 *    4-viewport `RSF1` binary buffers with `CellInkMap` WCAG Dark Mode and `NumberCulture`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  DARK_CANVAS_TOKENS,
  LIGHT_CANVAS_TOKENS,
  argbToHex,
  cssColorToArgb,
  packArgb,
  relativeLuminance,
  toRustThemeArgs,
  unpackArgb,
  type CanvasThemeTokens,
} from '@rspreadsheet/theme';
import type { DrawingRect } from './drawing-geometry.js';
import type {
  CellCoord,
  CellRange,
  CustomFunctionValue,
  PluginRegistry,
  SyncPeerPresence,
} from '@rspreadsheet/plugin-sdk';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  cellInRange,
  colIndexToLetters,
  escapeTsvField,
  formatNumberForLocale,
  hasSignificantLeadingZero,
  lettersToColIndex,
  normalizeRange,
  parseCellAddress,
  parseRangeAddress,
  parseTsvRows,
  rangesIntersect,
  round15Significant,
  shiftFormula,
  tryParseLocaleNumber,
  type ClipboardBorderEdge,
  type ClipboardCellData,
  type ClipboardCellStyle,
  type ClipboardGridBlock,
  type ClipboardMergeSpan,
  type ParsedClipboardGrid,
  type SupportedLocaleId,
} from './clipboard.js';
import { parseOutline, type AxisOutline } from './outline.js';
import {
  encodeFields,
  type CellHyperlink,
  type ConditionalFormat,
  type ConditionalFormatRule,
  type DataValidation,
  type DataValidationRule,
  type DefinedName,
  type HyperlinkTarget,
  type RuleIcons,
  type ValidationAlert,
  type ValidationListItem,
} from './rules.js';
import type { FilterPeriod } from './features/period-names.js';
import { splitExcelFormatSections } from './number-format-step.js';
import { skipFormulaQuotedOrBracketed } from './formula-refs.js';
import {
  DEFAULT_PRINT_MARGINS_MM,
  DEFAULT_PRINT_PAGE_SETUP,
  EMPTY_PRINT_PLAN_SUMMARY,
  computePrintPlanFromSnapshot,
  generatePrintDocumentHtml,
  mergePrintPageSetup,
  paginateSheetForPrint,
  parseTupleRange,
  resolveEffectiveSetupForOverride,
  type PrintPageSetup,
  type PrintPlanSummary,
  type PrintRenderOverride,
} from './print.js';
import {
  Rsf1BorderLineStyle,
  Rsf1CheckboxOverlayFlags,
  Rsf1Encoder,
  Rsf1FilterOverlayFlags,
  Rsf1FindOverlayFlags,
  Rsf1HAlign,
  Rsf1OverlayKind,
  Rsf1PaneId,
  Rsf1PeerOverlayFlags,
  Rsf1SelectionOverlayFlags,
  Rsf1VAlign,
  Rsf1ViewportFlags,
  type Rsf1BorderInput,
  type Rsf1BorderLineStyleValue,
  type Rsf1CellInput,
  type Rsf1HAlignValue,
  type Rsf1OverlayInput,
  type Rsf1VAlignValue,
} from './rsf1.js';
import type { XlsDecodedSheet } from '@rspreadsheet/wasm-xls';
import { EMPTY_UNSUPPORTED_CONTENT_REPORT, EmptyPlaceholderBackend } from './empty-placeholder-backend.js';

export { EMPTY_UNSUPPORTED_CONTENT_REPORT };
import {
  fallbackChangeCase,
  fallbackColumnStats,
  fallbackConvertTextToNumbers,
  fallbackFlashFill,
  fallbackInspectCleanupSuggestions,
  fallbackRandomizeRange,
  fallbackRemoveBlankRows,
  fallbackTrimWhitespace,
} from './smart-data-ops.js';
import { textUnits } from './text-wrap.js';


/** 8-byte OLE2 Compound File Binary magic header (`D0 CF 11 E0 A1 B1 1A E1`) for `.xls` BIFF8/BIFF5. */
export const OLE2_XLS_MAGIC = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

/** 4-byte PKZIP local file header (`50 4B 03 04`) for `.xlsx` OpenXML. */
export const ZIP_XLSX_MAGIC = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);

export type DetectedSpreadsheetFormat = 'xls' | 'xlsx' | 'csv';

export function isOle2MagicBytes(bytes: Uint8Array): boolean {
  if (bytes.byteLength < OLE2_XLS_MAGIC.byteLength) {
    return false;
  }
  for (let i = 0; i < OLE2_XLS_MAGIC.byteLength; i++) {
    if (bytes[i] !== OLE2_XLS_MAGIC[i]) {
      return false;
    }
  }
  return true;
}

export function isZipMagicBytes(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4) {
    return false;
  }
  return (
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    ((bytes[2] === 0x03 && bytes[3] === 0x04) ||
      (bytes[2] === 0x05 && bytes[3] === 0x06) ||
      (bytes[2] === 0x07 && bytes[3] === 0x08))
  );
}

export function detectSpreadsheetFormat(bytes: Uint8Array): DetectedSpreadsheetFormat {
  if (isOle2MagicBytes(bytes)) {
    return 'xls';
  }
  if (isZipMagicBytes(bytes)) {
    return 'xlsx';
  }
  return 'csv';
}

export type BackendErrorCode =
  | 'XLS_LOADER_UNAVAILABLE'
  | 'XLS_CONVERT_FAILED'
  | 'UNSUPPORTED_BINARY_FORMAT'
  | 'WASM_LOAD_FAILED'
  | 'WASM_NOT_READY'
  | 'HOST_IPC_ERROR'
  | 'SHEET_LIMIT'
  | 'BACKEND_DISPOSED';

export class SheetBackendError extends Error {
  readonly code: BackendErrorCode;

  constructor(code: BackendErrorCode, message: string) {
    super(message);
    this.name = 'SheetBackendError';
    this.code = code;
  }
}


const KEEP_INK_CONTRAST = 3.0;
const LIFT_BELOW_CONTRAST = 3.0;
const LIFTED_TEXT_CONTRAST = 4.5;
const LIFTED_BORDER_CONTRAST = 3.0;
const NEUTRAL_SATURATION = 0.12;

function opaqueArgb(argb: number): number {
  return ((0xff000000 | (argb & 0x00ffffff)) >>> 0);
}

function compositeOver(topArgb: number, underArgb: number): number {
  const top = unpackArgb(topArgb);
  if (top.a >= 255) return opaqueArgb(topArgb);
  if (top.a <= 0) return opaqueArgb(underArgb);
  const under = unpackArgb(underArgb);
  const a = top.a / 255;
  const inv = 1 - a;
  return packArgb(
    255,
    Math.round(top.r * a + under.r * inv),
    Math.round(top.g * a + under.g * inv),
    Math.round(top.b * a + under.b * inv),
  );
}

function contrastOpaque(aArgb: number, bArgb: number): number {
  const l1 = relativeLuminance(opaqueArgb(aArgb));
  const l2 = relativeLuminance(opaqueArgb(bArgb));
  return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
}

function argbToHsl(argb: number): { readonly h: number; readonly s: number; readonly l: number } {
  const { r: r8, g: g8, b: b8 } = unpackArgb(argb);
  const r = r8 / 255;
  const g = g8 / 255;
  const b = b8 / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  const d = max - min;
  if (d <= 0) {
    return { h: 0, s: 0, l };
  }
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === r) {
    h = (g - b) / d + (g < b ? 6 : 0);
  } else if (max === g) {
    h = (b - r) / d + 2;
  } else {
    h = (r - g) / d + 4;
  }
  return { h: h / 6, s, l };
}

function hueToRgb(p: number, q: number, tIn: number): number {
  let t = tIn;
  if (t < 0) t += 1;
  if (t > 1) t -= 1;
  if (t < 1 / 6) return p + (q - p) * 6 * t;
  if (t < 0.5) return q;
  if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
  return p;
}

function hslToArgb(a: number, h: number, s: number, l: number): number {
  if (s <= 0) {
    const gray = Math.round(Math.min(1, Math.max(0, l)) * 255);
    return packArgb(a, gray, gray, gray);
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const r = Math.round(Math.min(1, Math.max(0, hueToRgb(p, q, h + 1 / 3))) * 255);
  const g = Math.round(Math.min(1, Math.max(0, hueToRgb(p, q, h))) * 255);
  const b = Math.round(Math.min(1, Math.max(0, hueToRgb(p, q, h - 1 / 3))) * 255);
  return packArgb(a, r, g, b);
}

function liftColorHsl(colorArgb: number, backArgb: number, targetContrast: number): number {
  const { a } = unpackArgb(colorArgb);
  const { h, s, l } = argbToHsl(colorArgb);
  let lo = l;
  let hi = 1.0;
  const maxLifted = hslToArgb(a, h, s, hi);
  if (contrastOpaque(maxLifted, backArgb) < targetContrast) {
    return maxLifted;
  }
  for (let i = 0; i < 24; i++) {
    const mid = (lo + hi) / 2;
    if (contrastOpaque(hslToArgb(a, h, s, mid), backArgb) >= targetContrast) {
      hi = mid;
    } else {
      lo = mid;
    }
  }
  let result = hslToArgb(a, h, s, hi);
  while (contrastOpaque(result, backArgb) < targetContrast && hi < 1.0) {
    hi = Math.min(1.0, hi + 0.002);
    result = hslToArgb(a, h, s, hi);
  }
  return result;
}

/**
 * Exact 1:1 port of ReoGrid `CellInkMap.cs` (docs/DESIGN.md §3.4).
 * Resolves view-only foreground and border colors so Dark Mode achieves WCAG AA
 * without touching stored cell styles, exported files, clipboard, or print output.
 */
export class CellInkMap {
  readonly cellBack: number;
  readonly cellText: number;
  readonly darkInk: number;
  readonly lightInk: number;
  readonly gridLine: number;
  readonly isDarkBackground: boolean;

  private readonly autoInkCache = new Map<number, number>();
  private readonly liftedTextCache = new Map<number, number>();
  private readonly liftedBorderCache = new Map<number, number>();

  constructor(
    cellBack: number,
    cellText: number,
    darkInk: number,
    lightInk: number,
    gridLine = 0,
  ) {
    this.cellBack = opaqueArgb(cellBack);
    this.cellText = cellText >>> 0;
    this.darkInk = darkInk >>> 0;
    this.lightInk = lightInk >>> 0;
    this.gridLine = gridLine >>> 0;
    this.isDarkBackground =
      relativeLuminance(this.cellBack) < relativeLuminance(opaqueArgb(this.cellText));
  }

  static fromThemeTokens(tokens: CanvasThemeTokens): CellInkMap {
    const args = toRustThemeArgs(tokens);
    return new CellInkMap(
      args.cellBack,
      args.cellText,
      args.darkInk,
      args.lightInk,
      args.gridLine,
    );
  }

  resolveTextArgb(fillArgb: number, hasExplicitInk: boolean, inkArgb: number): number {
    const fillAlpha = (fillArgb >>> 24) & 0xff;
    const hasFill = fillAlpha > 0;
    if (hasExplicitInk) {
      return hasFill ? inkArgb >>> 0 : this.readableInk(inkArgb >>> 0);
    }
    return hasFill && this.isDarkBackground ? this.autoInk(fillArgb >>> 0) : this.cellText;
  }

  autoInk(fillArgb: number): number {
    const key = fillArgb >>> 0;
    const hit = this.autoInkCache.get(key);
    if (hit !== undefined) return hit;

    const back = compositeOver(key, this.cellBack);
    let ink = this.cellText;
    if (contrastOpaque(this.cellText, back) < KEEP_INK_CONTRAST) {
      ink =
        contrastOpaque(this.darkInk, back) >= contrastOpaque(this.lightInk, back)
          ? this.darkInk
          : this.lightInk;
    }
    this.autoInkCache.set(key, ink);
    return ink;
  }

  readableInk(inkArgb: number): number {
    const key = inkArgb >>> 0;
    const alpha = (key >>> 24) & 0xff;
    if (!this.isDarkBackground || alpha === 0) {
      return key;
    }
    const hit = this.liftedTextCache.get(key);
    if (hit !== undefined) return hit;

    let shown = key;
    if (contrastOpaque(key, this.cellBack) < LIFT_BELOW_CONTRAST) {
      const { s } = argbToHsl(key);
      shown =
        s < NEUTRAL_SATURATION
          ? this.cellText
          : liftColorHsl(key, this.cellBack, LIFTED_TEXT_CONTRAST);
    }
    this.liftedTextCache.set(key, shown);
    return shown;
  }

  resolveBorderArgb(borderArgb: number): number {
    const key = borderArgb >>> 0;
    const alpha = (key >>> 24) & 0xff;
    const gridAlpha = (this.gridLine >>> 24) & 0xff;
    if (!this.isDarkBackground || alpha === 0 || (gridAlpha > 0 && key === this.gridLine)) {
      return key;
    }
    const hit = this.liftedBorderCache.get(key);
    if (hit !== undefined) return hit;

    const shown =
      contrastOpaque(key, this.cellBack) < LIFT_BELOW_CONTRAST
        ? liftColorHsl(key, this.cellBack, LIFTED_BORDER_CONTRAST)
        : key;
    this.liftedBorderCache.set(key, shown);
    return shown;
  }
}


export type GridDisplayMode = 'sheet' | 'table';

export interface SheetTabInfo {
  readonly id: number;
  readonly index: number;
  readonly name: string;
  readonly tabColor?: string;
  /** Hidden in the file; not shown as a tab. */
  readonly hidden?: boolean;
}

export interface SheetLayoutMetrics {
  readonly sheetIndex: number;
  readonly rowCount: number;
  readonly colCount: number;
  readonly defaultRowHeightPx: number;
  readonly defaultColWidthPx: number;
  readonly rowHeaderWidthPx: number;
  readonly colHeaderHeightPx: number;
  readonly frozenRows: number;
  readonly frozenCols: number;
  readonly frozenWidthPx: number;
  readonly frozenHeightPx: number;
  readonly totalContentWidthPx: number;
  readonly totalContentHeightPx: number;
}

export interface CellStylePatch {
  readonly fontFamily?: string | null;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly fgColor?: string | null;
  readonly bgColor?: string | null;
  readonly hAlign?: 'general' | 'left' | 'center' | 'right';
  readonly vAlign?: 'top' | 'middle' | 'bottom';
  readonly wrap?: boolean;
  readonly indent?: number;
  readonly numberFormat?: 'general' | 'number' | 'percent' | 'currency' | 'date' | 'text';
  /** An Excel format code such as `#,##0.00`, used instead of `numberFormat`. */
  readonly numberFormatCode?: string;
  readonly checkbox?: boolean;
  readonly borders?: {
    readonly top?: ClipboardBorderEdge | null;
    readonly right?: ClipboardBorderEdge | null;
    readonly bottom?: ClipboardBorderEdge | null;
    readonly left?: ClipboardBorderEdge | null;
  };
}

export interface CellSnapshot {
  readonly row: number;
  readonly col: number;
  readonly rawInput: string;
  readonly editText: string;
  readonly displayText: string;
  readonly formula?: string;
  readonly valueKind: 'empty' | 'number' | 'text' | 'boolean' | 'error';
  readonly rawValue: string | number | boolean | null;
  readonly comment?: string;
  readonly commentAuthor?: string;
  readonly style: ClipboardCellStyle & { readonly checkbox?: boolean; readonly indent?: number };
  readonly unparseableFormula?: boolean;
  readonly unshiftedFormula?: boolean;
  readonly staleExternalFormula?: boolean;
  readonly staleCachedFormula?: boolean;
}

export interface PasteOptions {
  readonly what:
    | 'all'
    | 'formulas'
    | 'values'
    | 'formats'
    | 'comments'
    | 'widths'
    | 'values-number-formats'
    | 'all-but-borders';
  /** Combines the pasted value with the one already in the cell. */
  readonly operation: 'none' | 'add' | 'subtract' | 'multiply' | 'divide';
  readonly skipBlanks: boolean;
  readonly transpose: boolean;
  /** `true` when pasting clipboard cells originating from the same loaded workbook instance. */
  readonly sameWorkbook?: boolean;
}

export const PASTE_ALL: PasteOptions = Object.freeze({
  what: 'all',
  operation: 'none',
  skipBlanks: false,
  transpose: false,
});

/**
 * How filling continues from the source. `auto` continues dates, weekdays and two or more numbers and
 * copies the rest; `inverted` does the opposite, as Ctrl does while dragging; `values` is `auto`
 * without formatting.
 */
export type FillMode = 'copy' | 'auto' | 'inverted' | 'series' | 'formats' | 'values';

export interface FillSteps {
  readonly alongRows: boolean;
  readonly kind: 'linear' | 'growth' | 'day' | 'weekday' | 'month' | 'year';
  /** As typed by the user. `stop` may be blank. */
  readonly step: string;
  readonly stop: string;
}

export type Axis = 'row' | 'col';
/** First and last row or column. */
export type AxisSpan = readonly [first: number, last: number];

const OUTLINE_ACTIONS = ['group', 'ungroup', 'clear', 'show', 'hide', 'open', 'shut', 'levels'] as const;
export type OutlineAction = (typeof OUTLINE_ACTIONS)[number];

export interface SelectionAggregates {
  readonly count: number;
  readonly numericCount: number;
  readonly sum: number | null;
  readonly average: number | null;
  readonly min: number | null;
  readonly max: number | null;
}

export interface FilterValueEntry {
  readonly displayText: string;
  readonly count: number;
  readonly selected: boolean;
}

export type FilterOperator =
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'greaterThanOrEqual'
  | 'lessThan'
  | 'lessThanOrEqual'
  | 'top'
  | 'bottom'
  | 'topPercent'
  | 'bottomPercent'
  | 'aboveAverage'
  | 'belowAverage'
  | FilterPeriod;

/**
 * `value` is written as typed into a cell. In text, `*` and `?` are wildcards and `~` makes the next
 * one literal; `equal` and `notEqual` with an empty value test for blank cells.
 */
export interface FilterRule {
  readonly op: FilterOperator;
  readonly value: string;
}

/** Cells next to which a conditional format shows icon number `icon` of `set`, or no icon for `null`. */
export interface IconFilter {
  readonly set: RuleIcons;
  /** From 0 for the icon of the lowest values. */
  readonly icon: number | null;
}

export interface ColumnIconOptions {
  readonly icons: readonly IconFilter[];
  readonly active: IconFilter | null;
}

/** One rule, or two comparisons joined by "and" (`any: false`) or "or" (`any: true`). */
export interface FilterCondition {
  readonly any: boolean;
  readonly rules: readonly FilterRule[];
}

export interface ActiveColorFilter {
  /** `true` = cell fill color, `false` = font color. */
  readonly cellColor: boolean;
  /** `#RRGGBB` color string, or `null` for No Fill / Automatic Font Color. */
  readonly color: string | null;
}

export interface ColumnColorOptions {
  readonly fills: readonly string[];
  readonly fonts: readonly string[];
  readonly hasNoFill: boolean;
  readonly hasAutoFont: boolean;
  readonly active: ActiveColorFilter | null;
}

export type ColumnKind = 'text' | 'number' | 'date';

/** A table of the workbook that has a row of titles. */
export interface TableInfo {
  readonly name: string;
  readonly sheet: number;
  /** With the titles and without the total row. */
  readonly range: CellRange;
  readonly columns: readonly string[];
}

/** One value of the result of a formula. */
export type FormulaResult = string | number | boolean | null | { readonly error: string };

export interface DataColumn {
  /** What the first row of the range shows. */
  readonly title: string;
  readonly kind: ColumnKind;
  /** Cell and font colors in use. */
  readonly fills: readonly string[];
  readonly fonts: readonly string[];
}

export interface DataDescription {
  readonly hasHeader: boolean;
  readonly columns: readonly DataColumn[];
}

export interface SortLevel {
  readonly col: number;
  /** A level by color puts the cells with `color` first, or last when descending. */
  readonly by: 'value' | 'fill' | 'font';
  readonly descending: boolean;
  readonly color?: string;
}

/** Column format of Text to Columns; the dates name the order of day, month and year. */
export type SplitFormat = 'general' | 'text' | 'dmy' | 'mdy' | 'ymd' | 'skip';

export interface TextSplit {
  /** Every character separates columns. */
  readonly delimiters?: string;
  readonly mergeDelimiters?: boolean;
  readonly quote?: string;
  /** Character positions where a column starts. Fixed width when not `null`. */
  readonly breaks?: readonly number[] | null;
  readonly formats?: readonly SplitFormat[];
}

export interface SplitPreview {
  readonly rows: readonly (readonly string[])[];
  readonly columns: number;
  /** Number of filled cells the result would replace. */
  readonly replaced: number;
}

export interface SubtotalOptions {
  readonly groupCol: number;
  /** First argument of `SUBTOTAL`. */
  readonly function: number;
  /** Without columns, existing subtotals are only removed. */
  readonly cols: readonly number[];
  readonly replace: boolean;
  /** `{}` stands for the value of the group. */
  readonly groupLabel: string;
  readonly grandLabel: string;
}

export interface SheetViewFlags {
  readonly showGridlines: boolean;
  readonly showFormulas: boolean;
}

export interface FlashFillResult {
  readonly filled: number;
  readonly pattern: string;
  readonly appliedRange: CellRange | null;
  /** Rows left as they were because they lack what the pattern needs. */
  readonly skipped?: number;
  /** Filled rows for which the examples also allow another value. */
  readonly uncertain?: number;
  /** First uncertain row. */
  readonly checkRow?: number | null;
}

export interface TrimWhitespaceResult {
  readonly trimmedCells: number;
}

export type ChangeCaseMode = 'upper' | 'lower' | 'title' | 'sentence';

export interface ChangeCaseResult {
  readonly changedCells: number;
}

export interface ConvertTextToNumbersResult {
  readonly convertedCells: number;
}

export interface RemoveBlankRowsResult {
  readonly removedRows: number;
}

export interface RandomizeRangeResult {
  readonly shuffledRows: number;
}

export interface CleanupSuggestions {
  readonly duplicateRows: number;
  readonly whitespaceCells: number;
  readonly textNumberCells: number;
  readonly blankRows: number;
  readonly inconsistentCaseCols: number;
  readonly inconsistentCaseColIndices?: readonly number[];
  readonly scannedRows: number;
  readonly scannedCols: number;
}

export interface ColumnStatsTopValue {
  readonly value: string;
  readonly count: number;
  readonly pct: number;
}

export interface ColumnStatsResult {
  readonly totalRows: number;
  readonly nonEmpty: number;
  readonly empty: number;
  readonly uniqueCount: number;
  readonly numericCount: number;
  readonly textCount: number;
  readonly boolCount: number;
  readonly errorCount: number;
  readonly sum: number | null;
  readonly average: number | null;
  readonly median: number | null;
  readonly min: number | null;
  readonly max: number | null;
  readonly topValues: readonly ColumnStatsTopValue[];
}

export interface LocalFilterView {
  readonly id: string;
  readonly name: string;
  readonly active: boolean;
  readonly criteriaCount: number;
  readonly hiddenCount: number;
}

export interface SelectionRenderState {
  readonly activeCell: CellCoord | null;
  readonly primaryRange: CellRange | null;
  readonly extraRanges: readonly CellRange[];
  readonly copyRange: CellRange | null;
  readonly isCut: boolean;
}

export interface FindMatchState {
  readonly matches: readonly CellCoord[];
  readonly currentIndex: number;
}

export interface PrintCellSnapshot {
  readonly row: number;
  readonly col: number;
  readonly displayText: string;
  readonly valueKind: 'empty' | 'number' | 'text' | 'boolean' | 'error';
  readonly rawValue: string | number | boolean | null;
  readonly checkbox?: boolean;
  /** Raw stored style (NEVER Dark Mode CellInkMap lifted colors!). */
  readonly style: ClipboardCellStyle & { readonly indent?: number };
}

export interface SheetDrawingCrop {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

export interface SheetDrawingShape {
  readonly prstGeom: string;
  readonly text: string;
  readonly fillCss?: string | null;
  readonly strokeCss?: string | null;
  readonly strokeWidthPx?: number;
  readonly fontCss?: string | null;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly hAlign?: 'left' | 'center' | 'right';
  readonly vAlign?: 'top' | 'middle' | 'bottom';
}

export interface SheetDrawingItem {
  readonly id: number;
  readonly zOrder: number;
  readonly kind: 'picture' | 'shape' | 'connector' | 'placeholder';
  readonly xPx: number;
  readonly yPx: number;
  readonly wPx: number;
  readonly hPx: number;
  readonly hidden: boolean;
  /** Members of a group: what they share is where the whole group is. */
  readonly frame?: DrawingRect & { readonly group: number };
  readonly fromRow: number;
  readonly fromCol: number;
  readonly toRow?: number;
  readonly toCol?: number;
  readonly mediaId?: number;
  readonly mime?: string;
  readonly crop?: SheetDrawingCrop | null;
  readonly rotDeg?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly shape?: SheetDrawingShape | null;
  readonly label?: string | null;
  /** The drawing is a chart: `getChart` tells what it shows. */
  readonly chart?: boolean;
}

export interface MediaAsset {
  readonly bytes: Uint8Array;
  readonly mime: string;
}

export interface PrintSheetSnapshot {
  readonly workbookTitle: string;
  readonly sheetName: string;
  readonly usedEndRow: number;
  readonly usedEndCol: number;
  readonly rowHeightsPx: readonly number[];
  readonly colWidthsPx: readonly number[];
  readonly hiddenRows: ReadonlySet<number>;
  readonly hiddenCols: ReadonlySet<number>;
  readonly merges: readonly CellRange[];
  readonly drawings?: readonly SheetDrawingItem[];
  getMediaAsset?(mediaId: number): MediaAsset | null;
  getCell(row: number, col: number): PrintCellSnapshot;
}

export interface BackendSheetChangeNotification {
  readonly kind: 'switch' | 'add' | 'rename' | 'delete' | 'load';
  readonly activeSheetIndex: number;
  readonly sheets: readonly SheetTabInfo[];
}

/**
 * Unified backend contract matching `WorkbookEngine` WASM
 * 1-to-1 on all core FFI methods, plus grid layout & UI metadata queries.
 */
export interface BackendOverlayState {
  readonly selection: SelectionRenderState | null;
  readonly peers: readonly SyncPeerPresence[];
  readonly find: FindMatchState;
  readonly overlayVersion: number;
}

/**
 * Returns `true` only when `registry` has at least one registered `CellDecoratorPlugin`.
 * Used to gate expensive per-cell `CellCoordTag` overlays and `getCellSnapshot()` calls so
 * toolbar, custom-function, theme, and sync plugins incur zero per-cell frame overhead.
 */
export function hasCellDecorators(registry: PluginRegistry | null | undefined): boolean {
  if (!registry) return false;
  const maybe = registry as PluginRegistry & { hasCellDecorators?: () => boolean };
  if (typeof maybe.hasCellDecorators === 'function') {
    return maybe.hasCellDecorators();
  }
  return registry.list().some((plugin) => plugin.kind === 'cell-decorator');
}

export interface LoadProgressInfo {
  readonly progress: number;
  readonly processedBytes: number;
  readonly totalBytes: number;
  readonly phase: string;
}

export interface LoadBytesOptions {
  readonly onProgress?: (info: LoadProgressInfo) => void;
}

/** Compact JSON-serializable record of one mutating `WorkbookEngine` call for `< 1 ms` crash-recovery journaling. */
export interface RecoveryJournalOp {
  readonly m: string;
  readonly a: readonly unknown[];
  /** Language typed input is read in from this call on, where it differs from the call before. */
  readonly l?: string;
}

/** Result of draining new mutations since the last recovery checkpoint or save. */
export interface RecoveryJournalDrainResult {
  /** `false` when the journal overflowed or received an unjournaled remote CRDT delta, requiring a full snapshot fallback. */
  readonly complete: boolean;
  readonly ops: readonly RecoveryJournalOp[];
}

export interface PasteNotice {
  readonly code: 'EXTERNAL_FORMULA_PASTED_AS_VALUES' | (string & {});
  readonly count: number;
}

/**
 * Summary of `.xlsx` worksheet features detected on open or structural edit that require user
 * attention before overwriting (`<controls>`, `<oleObjects>`, unshifted unparseable formulas).
 */
export interface UnsupportedContentReport {
  readonly hasUnsupported: boolean;
  readonly protectedSheets: readonly string[];
  readonly externalFormulaCount: number;
  readonly externalFormulaSheets: readonly string[];
  readonly controlCount: number;
  readonly controlSheets: readonly string[];
  readonly oleObjectCount: number;
  readonly oleObjectSheets: readonly string[];
  readonly unshiftedFormulaCount: number;
  readonly unshiftedFormulaSheets: readonly string[];
}

export function normalizeUnsupportedContentReport(raw: unknown): UnsupportedContentReport {
  if (!raw || typeof raw !== 'object') {
    return EMPTY_UNSUPPORTED_CONTENT_REPORT;
  }
  const obj = raw as Record<string, unknown>;
  const toSheetList = (v: unknown): readonly string[] =>
    Array.isArray(v) ? v.filter((s): s is string => typeof s === 'string' && s.length > 0) : [];
  const toCount = (v: unknown): number =>
    typeof v === 'number' && Number.isFinite(v) && v > 0 ? Math.trunc(v) : 0;

  const protectedSheets = toSheetList(obj.protectedSheets);
  const externalFormulaCount = toCount(obj.externalFormulaCount);
  const externalFormulaSheets = toSheetList(obj.externalFormulaSheets);
  const controlCount = toCount(obj.controlCount);
  const controlSheets = toSheetList(obj.controlSheets);
  const oleObjectCount = toCount(obj.oleObjectCount);
  const oleObjectSheets = toSheetList(obj.oleObjectSheets);
  const unshiftedFormulaCount = toCount(obj.unshiftedFormulaCount);
  const unshiftedFormulaSheets = toSheetList(obj.unshiftedFormulaSheets);
  const hasUnsupported =
    Boolean(obj.hasUnsupported) ||
    protectedSheets.length > 0 ||
    externalFormulaCount > 0 ||
    controlCount > 0 ||
    oleObjectCount > 0 ||
    unshiftedFormulaCount > 0;
  if (!hasUnsupported) {
    return EMPTY_UNSUPPORTED_CONTENT_REPORT;
  }
  return {
    hasUnsupported,
    protectedSheets,
    externalFormulaCount,
    externalFormulaSheets,
    controlCount,
    controlSheets,
    oleObjectCount,
    oleObjectSheets,
    unshiftedFormulaCount,
    unshiftedFormulaSheets,
  };
}

function yieldToUiFrame(): Promise<void> {
  if (
    typeof requestAnimationFrame === 'function' &&
    (typeof document === 'undefined' || !document.hidden)
  ) {
    return new Promise((resolve) => {
      let settled = false;
      let rafId = 0;
      const done = (): void => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        if (typeof cancelAnimationFrame === 'function' && rafId) {
          cancelAnimationFrame(rafId);
        }
        resolve();
      };
      // Race rAF against a 24 ms fallback so occluded/minimized windows still make full progress.
      const timer = setTimeout(done, 24);
      rafId = requestAnimationFrame(done);
    });
  }
  return new Promise((resolve) => {
    setTimeout(resolve, 0);
  });
}

export interface SheetBackend {
  readonly kind: 'wasm' | 'remote-host' | 'standalone-light';

  /** Resolves once the workbook can be edited, for backends that load asynchronously. */
  whenReady?(): Promise<void>;

  // --- 1:1 WorkbookEngine §4.3(8) methods ---
  loadBytes(bytes: Uint8Array, recalculate?: boolean, options?: LoadBytesOptions): Promise<void>;
  /** Streams chunks directly from an OS `SharedBuffer` into WASM and calls `releaseBuffer` before finalizing (`0` full-file JS Heap copy). */
  loadSharedBufferChunks?(
    sharedBuffer: ArrayBuffer,
    byteLength: number,
    releaseBuffer: () => void,
    recalculate?: boolean,
    options?: LoadBytesOptions,
  ): Promise<void>;
  saveXlsx(): Promise<Uint8Array>;
  /** Exports a flat hydrated `RSWB\x01` bundle (0 DEFLATE compression on UI thread) for native 64-bit host `.xlsx` serialization. */
  exportRswb?(): Promise<Uint8Array>;
  /** Drains incremental mutation ops recorded since the last recovery checkpoint or `resetRecoveryJournal()`. */
  drainRecoveryJournal?(): RecoveryJournalDrainResult;
  /** Clears buffered recovery journal ops and overflow state after a full snapshot or disk save. */
  resetRecoveryJournal?(base?: 'file'): void;
  /** Replays previously persisted recovery journal ops onto the currently loaded base workbook. */
  replayRecoveryJournal?(ops: readonly RecoveryJournalOp[]): void;
  saveCsv(sheetIdx: number, delimiter?: number, utf8Bom?: boolean): Promise<Uint8Array>;

  setCellInput(
    sheet: number,
    row: number,
    col: number,
    input: string,
    nowMs?: number,
  ): void;
  applyBatchTsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs?: number,
  ): void;
  insertRows(sheet: number, atRow: number, count: number, nowMs?: number): void;
  deleteRows(sheet: number, atRow: number, count: number, nowMs?: number): void;
  /** Deletes the rows of several separate ranges, given from top to bottom, as one edit. */
  deleteRowRanges?(sheet: number, ranges: readonly CellRange[]): void;
  insertCols(sheet: number, atCol: number, count: number, nowMs?: number): void;
  deleteCols(sheet: number, atCol: number, count: number, nowMs?: number): void;

  setThemeTokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void;
  /** Encodes and returns a zero-copy `Uint8Array` view containing an `RSF1` binary frame. */
  renderViewportFrame(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): Uint8Array;

  /** Reads a number typed in the language of the grid. */
  parseNumber?(text: string): number | null;
  /**
   * Changes `input` so that the formula in `formula` gives `goal`. Returns the new input, or `null`
   * when there is none; then nothing changes.
   */
  goalSeek?(sheet: number, formula: CellCoord, goal: number, input: CellCoord): number | null;

  undo(nowMs?: number): boolean;
  redo(nowMs?: number): boolean;
  /** Position in the undo history: an edit that can be undone moves it up, an undo down. */
  undoDepth?(): number;
  /** `value` in the number format of a cell, or `''` when the cell has none. */
  formatLike?(sheet: number, cell: CellCoord, value: number): string;

  collabStateVector(): Uint8Array;
  collabExportDelta(remoteSv: Uint8Array): Uint8Array;
  /** The same changes in several deltas of up to `maxBytes`, in the order to send them. */
  collabExportDeltas?(remoteSv: Uint8Array, maxBytes: number): readonly Uint8Array[];
  collabImportDelta(delta: Uint8Array, nowMs?: number): number;
  /**
   * Opens the workbook of a collaboration room in place of the current one, under the id the server
   * gave this user. `workbook` is the room's answer to an empty state vector; `null` keeps the
   * current workbook.
   */
  collabJoin(
    peerId: number,
    workbook: Uint8Array | null,
    nowMs?: number,
    roomTimezoneOffsetMinutes?: number,
  ): void;
  /** Updates the active collaboration room timezone offset after a reconnect welcome. */
  setRoomTimezoneOffsetMinutes?(offsetMinutes: number, nowMs?: number): void;
  collabLeave(): void;

  /** Calls `listener` after every change to the workbook, whoever made it. */
  subscribeEdits?(listener: (edit: SheetEdit) => void): () => void;

  /** Runs several edits as one Undo step. */
  batch(edits: () => void): void;
  /** Continues `source` over the rest of `target`; formulas shift. Without `mode` it is repeated. */
  fillRange(sheet: number, source: CellRange, target: CellRange, nowMs?: number, mode?: FillMode): void;
  /** Fills by a fixed step. A single cell grows until `stop`. Returns the range filled. */
  fillSteps?(sheet: number, range: CellRange, steps: FillSteps): CellRange;
  /** Row a double-click on the fill handle of `range` fills to. */
  fillDownEnd?(sheet: number, range: CellRange): number;

  /** Keeps a copy of the cells for `paste`. Cut cells are moved by it. */
  copyRange?(sheet: number, range: CellRange, isCut: boolean): void;
  /**
   * Pastes `cells`, or what `copyRange` kept when it is `null`, into the selection `target`. The block
   * repeats when the selection is a multiple of it. Returns the range filled, `null` when nothing was
   * kept.
   */
  paste?(
    sheet: number,
    target: CellRange,
    cells: ParsedClipboardGrid | null,
    options: PasteOptions,
  ): CellRange | null;
  paintFormat?(sourceSheet: number, source: CellRange, sheet: number, target: CellRange): void;

  // --- UI & Viewport Layout Contract ---
  setDisplayMode(mode: GridDisplayMode): void;
  getDisplayMode(): GridDisplayMode;
  setLocale(localeId: SupportedLocaleId): void;
  getLocale(): SupportedLocaleId;
  attachPluginRegistry(registry: PluginRegistry | null): void;

  getActiveSheetIndex(): number;
  setActiveSheetIndex(index: number): void;
  listSheets(): readonly SheetTabInfo[];
  addSheet(name?: string): number;
  renameSheet(sheet: number, newName: string): void;
  deleteSheet(sheet: number): boolean;
  removeSheet?(sheet: number): boolean;
  /** Copies a sheet and shows the copy. */
  duplicateSheet?(sheet: number): void;
  /** `to` counts hidden sheets too. */
  moveSheet?(sheet: number, to: number): void;
  setSheetHidden?(sheet: number, hidden: boolean): void;
  setSheetTabColor?(sheet: number, color: string | null): void;
  subscribeSheetChanges?(listener: (event: BackendSheetChangeNotification) => void): () => void;

  getSheetMetrics(sheet: number): SheetLayoutMetrics;
  /** Bottom right corner of the cells in use. */
  getLastUsedCell(sheet: number): CellCoord;
  /**
   * Bounding range `{ startRow: 0, startCol: 0, endRow, endCol }` of actual data, styles, merges,
   * and visible drawings on `sheet`, or `null` when the sheet is completely blank.
   */
  getUsedVisualBounds?(sheet: number): CellRange | null;
  /** `true` only on synthetic unmutated fixed-dimension mocks (`new StandaloneLightBackend({ initialRowCount })`). */
  hasExplicitFixedScrollFloor?(): boolean;
  getRowOffsetPx(sheet: number, row: number): number;
  getRowHeightPx(sheet: number, row: number): number;
  getColOffsetPx(sheet: number, col: number): number;
  getColWidthPx(sheet: number, col: number): number;
  isRowHidden(sheet: number, row: number): boolean;
  isColHidden(sheet: number, col: number): boolean;
  rowAtContentY(sheet: number, contentY: number): { readonly row: number; readonly offsetPx: number };
  colAtContentX(sheet: number, contentX: number): { readonly col: number; readonly offsetPx: number };
  /**
   * Optional 1-call batched visible header axis layout returning:
   * `[frozenCols, scrollCols, frozenRows, scrollRows, ...triples(index, offsetPx, sizePx)]`
   * in order: frozen cols, visible scroll cols, frozen rows, visible scroll rows.
   */
  getVisibleAxisLayout?(
    sheet: number,
    scrollX: number,
    scrollY: number,
    viewportW: number,
    viewportH: number,
  ): ArrayLike<number> | null;

  setRowHeight(sheet: number, row: number, heightPx: number): void;
  setColWidth(sheet: number, col: number, widthPx: number): void;
  /** Shows a size while the user is dragging. Not recorded until `setRowHeight` / `setColWidth`. */
  previewRowHeight(sheet: number, row: number, heightPx: number): void;
  previewColWidth(sheet: number, col: number, widthPx: number): void;
  autoFitColumn(sheet: number, col: number): number;
  setFreezePanes(sheet: number, frozenRows: number, frozenCols: number): void;
  /** Rows a filter leaves out stay hidden. */
  setHidden?(sheet: number, axis: Axis, spans: readonly AxisSpan[], hidden: boolean): void;
  setAxisSize?(sheet: number, axis: Axis, spans: readonly AxisSpan[], px: number): void;
  autoFit?(sheet: number, axis: Axis, spans: readonly AxisSpan[]): void;
  /** Expands virtual scrollable grid floor without marking the workbook dirty or emitting trailing blank rows on export. */
  ensureGridSize?(sheet: number, minRows: number, minCols: number): boolean;

  getCellSnapshot(sheet: number, row: number, col: number): CellSnapshot;
  clearRangeContents(sheet: number, range: CellRange, nowMs?: number): void;
  setRangeStyle(sheet: number, range: CellRange, patch: CellStylePatch, nowMs?: number): void;
  /** `author` signs a new note; a changed one keeps its author. */
  setCellComment(sheet: number, row: number, col: number, comment: string | null, author?: string): void;
  mergeRange(sheet: number, range: CellRange): boolean;
  unmergeRange(sheet: number, range: CellRange): boolean;
  getMergedRegionAt(sheet: number, row: number, col: number): CellRange | null;
  listMergedRegions(sheet: number): readonly CellRange[];

  getSelectionAggregates(sheet: number, ranges: readonly CellRange[]): SelectionAggregates;
  getClipboardBlock(sheet: number, range: CellRange): ClipboardGridBlock;
  applyParsedClipboard(
    sheet: number,
    startRow: number,
    startCol: number,
    parsed: ParsedClipboardGrid,
    nowMs?: number,
  ): CellRange;

  setAutoFilterRange(sheet: number, range: CellRange | null): void;
  getAutoFilterRange(sheet: number): CellRange | null;
  getColumnDistinctValues(sheet: number, col: number): readonly FilterValueEntry[];
  getColumnColors?(sheet: number, col: number): ColumnColorOptions;
  applyColumnFilter(sheet: number, col: number, allowedValues: ReadonlySet<string> | null): void;
  setFilterColor?(
    sheet: number,
    col: number,
    cellColor: boolean,
    color: string | null,
  ): void;
  /** Icons that conditional formats show in a filter column, and the one it is filtered by. */
  getColumnIcons?(sheet: number, col: number): ColumnIconOptions;
  setFilterIcon?(sheet: number, col: number, filter: IconFilter): void;
  isColumnFiltered(sheet: number, col: number): boolean;
  getColumnSortOrder(sheet: number, col: number): 'asc' | 'desc' | null;
  sortColumn(sheet: number, col: number, direction: 'asc' | 'desc'): void;

  // --- Data commands. Ranges to sort, total or remove rows from exclude the header row. ---
  getFilterColumnKind?(sheet: number, col: number): ColumnKind;
  getFilterCondition?(sheet: number, col: number): FilterCondition | null;
  setFilterCondition?(sheet: number, col: number, condition: FilterCondition): void;
  /** Shows every row and keeps the filter buttons. */
  clearFilters?(sheet: number): void;
  /** Tests the rows again after their cells have changed. */
  reapplyFilters?(sheet: number): void;
  /** The filled block around a cell. */
  getCurrentRegion?(sheet: number, row: number, col: number): CellRange;
  describeData?(sheet: number, range: CellRange): DataDescription;
  /** Rows of what `formula` would give on `sheet`, at most `maxRows` of them. Changes nothing. */
  evaluate?(sheet: number, formula: string, maxRows: number): readonly (readonly FormulaResult[])[];
  listTables?(): readonly TableInfo[];
  /** The cells filled by the formula that fills this one; it stands in the first of them. */
  getFormulaArea?(sheet: number, row: number, col: number): CellRange | null;
  /** `value` as a cell with this Excel number format shows it. */
  formatNumber?(value: number, code: string): string;
  sortRange?(sheet: number, range: CellRange, levels: readonly SortLevel[], matchCase?: boolean): void;
  /** Removes rows that repeat an earlier one in `cols` and returns how many. */
  removeDuplicates?(sheet: number, range: CellRange, cols: readonly number[]): number;
  previewTextSplit?(
    sheet: number,
    source: CellRange,
    split: TextSplit,
    target: CellCoord,
    rows: number,
  ): SplitPreview;
  splitText?(sheet: number, source: CellRange, split: TextSplit, target: CellCoord): void;
  addSubtotals?(sheet: number, range: CellRange, options: SubtotalOptions): void;
  /** Groups of rows and of columns. The same object as before while nothing about them changed. */
  getOutline?(sheet: number): readonly [rows: AxisOutline, cols: AxisOutline] | null;
  /**
   * Groups or ungroups lines, clears their levels, shows or hides the detail they belong to, opens or
   * shuts the group of `level` that starts there, or shows everything up to `level`. False when nothing
   * changed.
   */
  editOutline?(
    sheet: number,
    rows: readonly AxisSpan[],
    cols: readonly AxisSpan[],
    action: OutlineAction,
    level?: number,
  ): boolean;

  findMatches(
    sheet: number,
    query: string,
    matchCase?: boolean,
    matchEntireCell?: boolean,
  ): readonly CellCoord[];
  replaceMatches(
    sheet: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase?: boolean,
    matchEntireCell?: boolean,
  ): number;
  /** Optional `O(1)` counter bumped only on row/col size, visibility, merge, pageSetup, or used-bounds changes. */
  getLayoutGeometryEpoch?(sheet: number): number;
  /** Optional fast count of non-empty cells (plus whether top-left is non-empty) inside `range`. */
  countNonEmptyInRange?(
    sheet: number,
    range: CellRange,
  ): { readonly nonEmptyCount: number; readonly topLeftNonEmpty: boolean; readonly firstNonEmptyText: string | null };

  setSelectionState(state: SelectionRenderState): void;
  setPeerPresences(peers: readonly SyncPeerPresence[]): void;
  setFindHighlights(state: FindMatchState): void;
  /**
   * Monotonically increasing revision bumped on any cell, style, layout, filter, freeze,
   * theme, mode, locale, plugin, or sheet change (NOT selection, peer, or find overlays).
   * Returning `undefined` signals that the grid layer cache must be bypassed.
   */
  getContentVersion?(): number | undefined;
  /** Current dynamic overlay state (selection, peers, find highlights) for fast overlay-only repaints. */
  getOverlayState?(): BackendOverlayState;

  getPrintSheetSnapshot(sheet: number, workbookTitle?: string): PrintSheetSnapshot;
  getSheetPageSetup?(sheet: number): PrintPageSetup;
  setSheetPageSetup?(sheet: number, patch: Partial<PrintPageSetup>, nowMs?: number): void;
  computePrintPlan?(sheet: number, override?: PrintRenderOverride): PrintPlanSummary;
  renderPrintPagesHtml?(
    sheet: number,
    startPage: number,
    endPage: number,
    workbookTitle?: string,
    override?: PrintRenderOverride,
  ): string;

  // --- Drawings, embedded media, formula cache & save-warning metadata ---
  getSheetDrawings?(sheet: number): readonly SheetDrawingItem[];
  /** Moves and resizes a drawing, together with its group, or deletes it with `null`. */
  placeDrawing?(sheet: number, id: number, rect: DrawingRect | null, nowMs?: number): void;
  /** A chart as JSON of its XML, the theme colours and the values of its formulas; empty for none. */
  getChart?(sheet: number, id: number): string;
  /** What formulas of a chart on `sheet` point at, as JSON in the form `getChart` has. */
  chartValues?(sheet: number, formulas: readonly string[]): string;
  /** Numbers written in an Excel number format. */
  formatValues?(code: string, values: readonly number[]): readonly string[];
  /** Changes the XML of the chart `id`, or puts a new chart at `rect`. Returns the id of the drawing. */
  setChart?(sheet: number, id: number | null, xml: string, rect?: DrawingRect | null, nowMs?: number): number;
  getMediaAsset?(mediaId: number): MediaAsset | null;
  hasUncachedFormulas?(): boolean;
  /** Reports unsupported `.xlsx` content that would be dropped when saving back to `.xlsx`. */
  getUnsupportedContent?(): UnsupportedContentReport;
  /** Clears the unsupported-content warning after an overwrite save completes. */
  clearUnsupportedContent?(): void;
  /** Unique token identifying the currently loaded workbook instance (refreshed on `loadBytes`). */
  getWorkbookInstanceId?(): string;
  /** Returns active timezone offset in minutes east of UTC (`0` when connected to a collab room). */
  getTimezoneOffsetMinutes?(): number;
  /** Synchronizes engine timezone offset & optional live clock Unix ms (picks up DST transitions). */
  syncTimezoneOffset?(nowMs?: number): void;
  /** Re-evaluates workbook formulas with current timezone & clock. */
  recalculate?(): number;
  /** Number of external workbook links (`1..=N`) available in the current workbook. */
  getExternalLinkCount?(): number;
  /** Number of cells whose external workbook formula kept a stale cached value due to missing cache. */
  getStaleExternalFormulaCount?(): number;
  /** Consumes any notice emitted by the last paste operation (e.g. foreign external links pasted as values). */
  takeLastPasteNotice?(): PasteNotice | null;

  // --- Rules and links of a sheet. A range that ends at Excel's last row or column stays open-ended ---
  /** Rules with their formulas written for `at`, or for their first cell when `at` is outside them. */
  listDataValidations?(sheet: number, at: CellCoord): readonly DataValidation[];
  getDataValidationAt?(sheet: number, row: number, col: number): DataValidation | null;
  /**
   * Gives `ranges` a rule in place of the ones they had; `null` leaves them without. The formulas are
   * written for the cell `at`.
   */
  setDataValidation?(
    sheet: number,
    ranges: readonly CellRange[],
    rule: DataValidationRule | null,
    at: CellCoord,
  ): void;
  /** What to tell the user when `input` breaks the rule of the cell, otherwise `null`. */
  validateInput?(sheet: number, row: number, col: number, input: string): ValidationAlert | null;
  /** Entries of the dropdown of a cell, `null` when it has none. */
  getValidationList?(sheet: number, row: number, col: number): readonly ValidationListItem[] | null;

  /** The conditional format applied first comes first. */
  listConditionalFormats?(sheet: number, at: CellCoord): readonly ConditionalFormat[];
  /** Replaces the conditional format `id`, or adds one above the others for `null`. Returns its id. */
  setConditionalFormat?(
    sheet: number,
    id: string | null,
    ranges: readonly CellRange[],
    rule: ConditionalFormatRule,
    at: CellCoord,
  ): string;
  removeConditionalFormat?(sheet: number, id: string): void;
  orderConditionalFormats?(sheet: number, ids: readonly string[]): void;
  clearConditionalFormats?(sheet: number, ranges: readonly CellRange[]): void;

  listHyperlinks?(sheet: number): readonly CellHyperlink[];
  /** The link of a cell: its own one, or that of a `HYPERLINK` formula. */
  getHyperlink?(sheet: number, row: number, col: number): HyperlinkTarget | null;
  /** `null` removes the link of the cell. */
  setHyperlink?(sheet: number, row: number, col: number, link: HyperlinkTarget | null): void;

  listDefinedNames?(): readonly DefinedName[];
  /** `sheet` limits the name to one sheet. An empty formula removes the name. */
  setDefinedName?(sheet: number | null, name: string, formula: string, comment?: string): void;

  // --- Phase 2: View Flags, Flash Fill, Smart Data Cleanup, Column Stats & Local Filter Views ---
  getSheetViewFlags?(sheet: number): SheetViewFlags;
  /** Returns persisted workbook sheet view flags (ignoring temporary read-only local overrides). */
  getPersistedSheetViewFlags?(sheet: number): SheetViewFlags;
  setSheetShowGridlines?(sheet: number, show: boolean, localOnly?: boolean): boolean;
  setSheetShowFormulas?(sheet: number, show: boolean, localOnly?: boolean): boolean;
  flashFill?(sheet: number, range: CellRange): FlashFillResult;
  trimWhitespace?(sheet: number, range: CellRange): TrimWhitespaceResult;
  changeCase?(sheet: number, range: CellRange, mode: ChangeCaseMode): ChangeCaseResult;
  convertTextToNumbers?(sheet: number, range: CellRange): ConvertTextToNumbersResult;
  removeBlankRows?(sheet: number, range: CellRange): RemoveBlankRowsResult;
  randomizeRange?(sheet: number, range: CellRange, seed?: number): RandomizeRangeResult;
  inspectCleanupSuggestions?(sheet: number, range: CellRange): CleanupSuggestions;
  columnStats?(sheet: number, col: number, startRow: number, endRow: number): ColumnStatsResult;
  fillDown?(sheet: number, range: CellRange): number;
  fillRight?(sheet: number, range: CellRange): number;
  listFilterViews?(sheet: number): readonly LocalFilterView[];
  saveLocalFilterView?(
    sheet: number,
    name: string,
    range: CellRange,
    criteriaJson: string,
  ): LocalFilterView;
  applyLocalFilterView?(sheet: number, viewId: string): boolean;
  exitLocalFilterView?(sheet: number): boolean;
  deleteLocalFilterView?(sheet: number, viewId: string): boolean;
  /** Releases underlying native/WASM workbook memory when a document tab is permanently closed. */
  dispose?(): void;
  readonly isDisposed?: boolean;
}


/** What changed in the workbook, as reported by `subscribeEdits` and the `rs-cell-change` event. */
export interface SheetEdit {
  readonly kind:
    | 'cell-input'
    | 'batch-tsv'
    | 'paste'
    | 'fill'
    | 'clear'
    | 'style'
    | 'comment'
    | 'replace'
    | 'structure'
    | 'size'
    | 'sort'
    | 'filter'
    | 'rule'
    | 'hyperlink'
    | 'name'
    | 'sheet'
    | 'drawing'
    | 'undo'
    | 'redo'
    | 'remote-delta'
    | 'load';
  readonly sheetIndex: number;
  readonly row?: number;
  readonly col?: number;
  readonly range?: CellRange;
  readonly input?: string;
  /** `false` for secondary sub-edits folded into the same atomic `batch()` Undo step. */
  readonly undoStep?: boolean;
}

type EditMethods = {
  [K in keyof SheetBackend]?: SheetBackend[K] extends ((...args: infer A) => infer R) | undefined
    ? (args: A, result: R, backend: SheetBackend) => SheetEdit | null
    : never;
};

const editOf = (kind: SheetEdit['kind']) => (args: readonly unknown[]): SheetEdit => ({
  kind,
  sheetIndex: args[0] as number,
});
const editOfRange =
  (kind: SheetEdit['kind']) =>
  (args: readonly unknown[]): SheetEdit => ({
    kind,
    sheetIndex: args[0] as number,
    range: args[1] as CellRange,
  });
const editIfDone = (kind: SheetEdit['kind']) => (args: readonly unknown[], done: boolean) =>
  done ? editOf(kind)(args) : null;
const editOfWorkbook =
  (kind: SheetEdit['kind']) =>
  (_args: readonly unknown[], done: unknown, backend: SheetBackend): SheetEdit | null =>
    done ? { kind, sheetIndex: backend.getActiveSheetIndex() } : null;

/** Every method that changes the workbook, and how the change is reported. */
const EDIT_METHODS: EditMethods = {
  setCellInput: ([sheetIndex, row, col, input]) => ({
    kind: 'cell-input',
    sheetIndex,
    row,
    col,
    input,
  }),
  applyBatchTsv: ([sheetIndex, row, col, input]) => ({
    kind: 'batch-tsv',
    sheetIndex,
    row,
    col,
    input,
  }),
  applyParsedClipboard: ([sheetIndex, row, col], range) => ({
    kind: 'paste',
    sheetIndex,
    row,
    col,
    range,
  }),
  paste: ([sheetIndex], range) =>
    range && { kind: 'paste', sheetIndex, row: range.startRow, col: range.startCol, range },
  paintFormat: ([, , sheetIndex, range]) => ({ kind: 'style', sheetIndex, range }),
  setCellComment: ([sheetIndex, row, col]) => ({ kind: 'comment', sheetIndex, row, col }),
  fillRange: ([sheetIndex, , range]) => ({ kind: 'fill', sheetIndex, range }),
  fillSteps: ([sheetIndex], range) => ({ kind: 'fill', sheetIndex, range }),
  clearRangeContents: editOfRange('clear'),
  setRangeStyle: editOfRange('style'),
  replaceMatches: ([sheetIndex, , , , target], count) =>
    count > 0 ? { kind: 'replace', sheetIndex, ...target } : null,
  insertRows: editOf('structure'),
  deleteRows: editOf('structure'),
  deleteRowRanges: editOf('structure'),
  insertCols: editOf('structure'),
  deleteCols: editOf('structure'),
  mergeRange: editIfDone('structure'),
  unmergeRange: editIfDone('structure'),
  setFreezePanes: editOf('structure'),
  setRowHeight: editOf('size'),
  setColWidth: editOf('size'),
  autoFitColumn: editOf('size'),
  goalSeek: ([sheetIndex, , , input], found) =>
    found === null ? null : { kind: 'cell-input', sheetIndex, ...input },
  setHidden: editOf('size'),
  setAxisSize: editOf('size'),
  editOutline: editIfDone('size'),
  autoFit: editOf('size'),
  sortColumn: editOf('sort'),
  setAutoFilterRange: editOf('filter'),
  applyColumnFilter: editOf('filter'),
  setFilterColor: editOf('filter'),
  setFilterIcon: editOf('filter'),
  setFilterCondition: editOf('filter'),
  clearFilters: editOf('filter'),
  reapplyFilters: editOf('filter'),
  sortRange: editOfRange('sort'),
  removeDuplicates: ([sheetIndex, range], removed) =>
    removed > 0 ? { kind: 'structure', sheetIndex, range } : null,
  splitText: editOfRange('paste'),
  addSubtotals: editOfRange('structure'),
  setDataValidation: editOf('rule'),
  setConditionalFormat: editOf('rule'),
  removeConditionalFormat: editOf('rule'),
  orderConditionalFormats: editOf('rule'),
  clearConditionalFormats: editOf('rule'),
  setHyperlink: ([sheetIndex, row, col]) => ({ kind: 'hyperlink', sheetIndex, row, col }),
  setDefinedName: ([sheet], _result, b) => ({
    kind: 'name',
    sheetIndex: sheet ?? b.getActiveSheetIndex(),
  }),
  addSheet: (_args, sheetIndex) => ({ kind: 'sheet', sheetIndex }),
  renameSheet: editOf('sheet'),
  duplicateSheet: editOf('sheet'),
  moveSheet: editOf('sheet'),
  setSheetHidden: editOf('sheet'),
  setSheetTabColor: editOf('sheet'),
  setSheetPageSetup: editOf('sheet'),
  placeDrawing: editOf('drawing'),
  setChart: editOf('drawing'),
  deleteSheet: (_args, done, b) => editOfWorkbook('sheet')(_args, done, b),
  flashFill: ([sheetIndex, range], res) =>
    res.filled > 0 ? { kind: 'fill', sheetIndex, range: res.appliedRange ?? range } : null,
  trimWhitespace: ([sheetIndex, range], res) =>
    res.trimmedCells > 0 ? { kind: 'replace', sheetIndex, range } : null,
  changeCase: ([sheetIndex, range], res) =>
    res.changedCells > 0 ? { kind: 'replace', sheetIndex, range } : null,
  convertTextToNumbers: ([sheetIndex, range], res) =>
    res.convertedCells > 0 ? { kind: 'replace', sheetIndex, range } : null,
  removeBlankRows: ([sheetIndex, range], res) =>
    res.removedRows > 0 ? { kind: 'structure', sheetIndex, range } : null,
  randomizeRange: ([sheetIndex, range], res) =>
    res.shuffledRows > 0 ? { kind: 'sort', sheetIndex, range } : null,
  fillDown: ([sheetIndex, range], filled) =>
    filled > 0 ? { kind: 'fill', sheetIndex, range } : null,
  fillRight: ([sheetIndex, range], filled) =>
    filled > 0 ? { kind: 'fill', sheetIndex, range } : null,
  undo: editOfWorkbook('undo'),
  redo: editOfWorkbook('redo'),
  collabImportDelta: editOfWorkbook('remote-delta'),
  loadBytes: (_args, _result, b) => editOfWorkbook('load')(_args, true, b),
  loadSharedBufferChunks: (_args, _result, b) => editOfWorkbook('load')(_args, true, b),
};

const GEOMETRY_EDIT_KINDS = new Set<SheetEdit['kind']>([
  'structure',
  'size',
  'filter',
  'sheet',
  'paste',
  'style',
  'undo',
  'redo',
  'remote-delta',
  'load',
]);

/**
 * Reports the edits made through `backend`. Edits an operation makes internally are not reported on
 * their own; those inside `batch` are, once it has finished.
 */
function reportEdits(
  backend: SheetBackend,
  onMutate?: () => void,
  onGeometryMutate?: () => void,
): (listener: (edit: SheetEdit) => void) => () => void {
  const listeners = new Set<(edit: SheetEdit) => void>();
  let fallbackGeomEpoch = 0;
  if (typeof backend.getLayoutGeometryEpoch !== 'function') {
    Reflect.set(backend, 'getLayoutGeometryEpoch', () => fallbackGeomEpoch);
  }
  const emit = (edit: SheetEdit | null): void => {
    if (!edit) return;
    if (GEOMETRY_EDIT_KINDS.has(edit.kind)) {
      fallbackGeomEpoch += 1;
      onGeometryMutate?.();
    }
    for (const listener of [...listeners]) listener(edit);
  };
  let insideEdit = false;
  let batched: (SheetEdit | null)[] | null = null;
  let loadCallSeq = 0;
  for (const [name, describe] of Object.entries(EDIT_METHODS)) {
    // Commands only some backends have are optional methods.
    const rawMethod: unknown = Reflect.get(backend, name);
    if (typeof rawMethod !== 'function') continue;
    const run = (rawMethod as (...callArgs: unknown[]) => unknown).bind(backend);
    const isLoadMethod = name === 'loadBytes' || name === 'loadSharedBufferChunks';
    const toEdit = describe as (args: unknown[], result: unknown, b: SheetBackend) => SheetEdit | null;
    Reflect.set(backend, name, (...args: unknown[]) => {
      if (insideEdit) return run(...args);
      const callSeq = isLoadMethod ? ++loadCallSeq : 0;
      let result: unknown;
      insideEdit = true;
      try {
        result = run(...args);
      } finally {
        insideEdit = false;
      }
      if (result instanceof Promise) {
        return result.then((value) => {
          if (isLoadMethod && callSeq !== loadCallSeq) {
            return value as unknown;
          }
          onMutate?.();
          emit(toEdit(args, value, backend));
          return value as unknown;
        });
      }
      onMutate?.();
      if (batched) batched.push(toEdit(args, result, backend));
      else emit(toEdit(args, result, backend));
      return result;
    });
  }

  const runBatch = backend.batch.bind(backend);
  backend.batch = (edits) => {
    if (insideEdit || batched) return runBatch(edits);
    const done: (SheetEdit | null)[] = (batched = []);
    try {
      runBatch(edits);
    } finally {
      batched = null;
      onMutate?.();
      let firstInBatch = true;
      for (const item of done) {
        if (!item) continue;
        emit(firstInBatch ? item : { ...item, undoStep: false });
        firstInBatch = false;
      }
    }
  };

  return (listener) => {
    listeners.add(listener);
    return () => listeners.delete(listener);
  };
}

/** Arguments that name cells or ranges are flat arrays: `[row, col, ...]` or `[top, left, bottom, right, ...]`. */
type FlatCells = Uint32Array | number[];

/**
 * `WorkbookEngine` WASM instance. It holds the only copy of the workbook: everything the UI shows
 * or changes goes through these calls.
 */
export interface WasmWorkbookEngineInstance {
  save_xlsx(): Uint8Array;
  export_rswb?(): Uint8Array;
  unsupported_content_json?(): string;
  clear_unsupported_content?(): void;
  save_csv(sheetIdx: number, delimiter: number, utf8Bom: boolean): Uint8Array;
  set_locale(localeId: string): void;
  recalculate(): number;
  register_function(
    name: string,
    callback: (
      args: readonly CustomFunctionValue[],
      sheetIdx: number,
      row: number,
      col: number,
    ) => CustomFunctionValue,
  ): void;

  set_theme_tokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void;
  set_table_mode(tableMode: boolean): void;
  set_cell_coord_tags(enabled: boolean): void;
  set_selection(
    active: FlatCells,
    primary: FlatCells,
    extras: FlatCells,
    copy: FlatCells,
    isCut: boolean,
  ): void;
  set_peers(meta: FlatCells, names: string[]): void;
  set_find_matches(cells: FlatCells, current: number): void;
  render_viewport(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): number;
  render_buffer_ptr(): number;

  ensure_grid(sheet: number, rows: number, cols: number): void;
  sheet_metrics(sheet: number): Float64Array;
  row_offset_px(sheet: number, row: number): number;
  col_offset_px(sheet: number, col: number): number;
  row_height_px(sheet: number, row: number): number;
  col_width_px(sheet: number, col: number): number;
  is_row_hidden(sheet: number, row: number): boolean;
  is_col_hidden(sheet: number, col: number): boolean;
  row_at(sheet: number, y: number): number;
  col_at(sheet: number, x: number): number;
  visible_axis_layout?(
    sheet: number,
    scrollX: number,
    scrollY: number,
    viewportW: number,
    viewportH: number,
  ): Float64Array | readonly number[];
  preview_row_height(sheet: number, row: number, px: number): void;
  preview_col_width(sheet: number, col: number, px: number): void;
  set_row_height(sheet: number, row: number, px: number, nowMs: number): void;
  set_col_width(sheet: number, col: number, px: number, nowMs: number): void;
  auto_fit_col(sheet: number, col: number, nowMs: number): number;
  set_hidden(sheet: number, cols: boolean, spans: FlatCells, hidden: boolean, nowMs: number): void;
  set_axis_size(sheet: number, cols: boolean, spans: FlatCells, px: number, nowMs: number): void;
  auto_fit(sheet: number, cols: boolean, spans: FlatCells, nowMs: number): void;
  set_freeze(sheet: number, rows: number, cols: number, nowMs: number): void;

  sheet_ids(): Uint16Array;
  active_sheet(): number;
  set_active_sheet(sheet: number): void;
  sheet_names(): string[];
  sheet_tab_colors(): Uint32Array;
  sheet_hidden_flags(): Uint8Array;
  add_sheet(name?: string): number;
  rename_sheet(sheet: number, newName: string): void;
  delete_sheet(sheet: number): boolean;
  duplicate_sheet(sheet: number, nowMs: number): number;
  move_sheet(sheet: number, to: number, nowMs: number): void;
  set_sheet_hidden(sheet: number, hidden: boolean, nowMs: number): void;
  set_sheet_tab_color(sheet: number, argb: number | null | undefined, nowMs: number): void;

  used_bounds(sheet: number): Uint32Array;
  cell_snapshot(sheet: number, row: number, col: number): string;
  range_snapshot(sheet: number, range: FlatCells): string;
  aggregates(sheet: number, ranges: FlatCells): Float64Array;
  format_like(sheet: number, row: number, col: number, value: number): string;

  begin_edit_group(): void;
  end_edit_group(): void;
  set_cell_input(sheet: number, row: number, col: number, input: string, nowMs: number): void;
  apply_batch_tsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs: number,
  ): void;
  insert_rows(sheet: number, atRow: number, count: number, nowMs: number): void;
  delete_rows(sheet: number, atRow: number, count: number, nowMs: number): void;
  delete_row_spans(sheet: number, spans: Uint32Array, nowMs: number): void;
  undo_depth(): number;
  insert_cols(sheet: number, atCol: number, count: number, nowMs: number): void;
  /** Throws when inserting would push cells with contents off the sheet. */
  check_insert(sheet: number, cols: boolean, at: number, count: number): void;
  delete_cols(sheet: number, atCol: number, count: number, nowMs: number): void;
  clear_range(sheet: number, range: FlatCells, nowMs: number): void;
  apply_styles(sheet: number, patches: string, nowMs: number): void;
  fill_range(
    sheet: number,
    source: FlatCells,
    target: FlatCells,
    mode: string,
    nowMs: number,
  ): void;
  fill_steps(
    sheet: number,
    range: FlatCells,
    alongRows: boolean,
    kind: string,
    step: string,
    stop: string,
    nowMs: number,
  ): Uint32Array;
  fill_down_end(sheet: number, range: FlatCells): number;
  copy_range(sheet: number, range: FlatCells, isCut: boolean): void;
  paste(
    sheet: number,
    target: FlatCells,
    what: string,
    operation: string,
    skipBlanks: boolean,
    transpose: boolean,
    nowMs: number,
  ): Uint32Array;
  paste_cells(
    sheet: number,
    target: FlatCells,
    origin: FlatCells,
    tsv: string,
    styles: string,
    merges: FlatCells,
    what: string,
    operation: string,
    skipBlanks: boolean,
    transpose: boolean,
    nowMs: number,
  ): Uint32Array;
  paint_format(
    sourceSheet: number,
    source: FlatCells,
    sheet: number,
    target: FlatCells,
    nowMs: number,
  ): void;
  set_comment(
    sheet: number,
    row: number,
    col: number,
    text: string | null | undefined,
    author: string | undefined,
    nowMs: number,
  ): void;
  merge(sheet: number, range: FlatCells, nowMs: number): boolean;
  unmerge(sheet: number, range: FlatCells, nowMs: number): boolean;
  merges(sheet: number): Uint32Array;

  set_auto_filter(sheet: number, range: FlatCells, nowMs: number): void;
  auto_filter_range(sheet: number): Uint32Array;
  column_values(sheet: number, col: number): string;
  column_colors?(sheet: number, col: number): string;
  filter_column(
    sheet: number,
    col: number,
    allowed: string[] | null | undefined,
    nowMs: number,
  ): void;
  set_filter_color?(
    sheet: number,
    col: number,
    cellColor: boolean,
    color: string | null | undefined,
    nowMs: number,
  ): void;
  column_icons?(sheet: number, col: number): string;
  set_filter_icon?(sheet: number, col: number, set: string, icon: number | undefined, nowMs: number): void;
  is_column_filtered(sheet: number, col: number): boolean;
  column_sort_order(sheet: number, col: number): number;
  filter_column_kind(sheet: number, col: number): string;
  filter_condition(sheet: number, col: number): string;
  set_filter_condition(sheet: number, col: number, rules: string[], any: boolean, nowMs: number): void;
  clear_filters(sheet: number, nowMs: number): void;
  reapply_filter(sheet: number, nowMs: number): void;
  current_region(sheet: number, row: number, col: number): Uint32Array;
  describe_data(sheet: number, range: FlatCells): string;
  evaluate(sheet: number, formula: string, maxRows: number): string;
  tables(): string;
  formula_area(sheet: number, row: number, col: number): Uint32Array;
  format_number(value: number, code: string): string;
  sort_texts(sheet: number, range: FlatCells, cols: FlatCells): string[];
  sort_range(
    sheet: number,
    range: FlatCells,
    levels: FlatCells,
    ranks: FlatCells,
    nowMs: number,
  ): void;
  remove_duplicates(sheet: number, range: FlatCells, cols: FlatCells, nowMs: number): number;
  split_preview(
    sheet: number,
    source: FlatCells,
    delimiters: string,
    merge: boolean,
    quote: string | null | undefined,
    breaks: FlatCells | null | undefined,
    formats: readonly string[],
    target: FlatCells,
    limit: number,
  ): string;
  split_text(
    sheet: number,
    source: FlatCells,
    delimiters: string,
    merge: boolean,
    quote: string | null | undefined,
    breaks: FlatCells | null | undefined,
    formats: readonly string[],
    target: FlatCells,
    nowMs: number,
  ): void;
  add_subtotals(
    sheet: number,
    range: FlatCells,
    groupCol: number,
    fn: number,
    cols: FlatCells,
    replace: boolean,
    labels: string[],
    nowMs: number,
  ): void;
  outline?(sheet: number, cols: boolean): Uint32Array;
  edit_outline(
    sheet: number,
    rows: FlatCells,
    cols: FlatCells,
    action: number,
    level: number,
    nowMs: number,
  ): boolean;
  find(sheet: number, query: string, matchCase: boolean): Uint32Array;
  parse_number(text: string): number | undefined;
  goal_seek(sheet: number, formula: FlatCells, goal: number, input: FlatCells, nowMs: number): number | undefined;
  replace(
    sheet: number,
    cells: FlatCells,
    query: string,
    replacement: string,
    matchCase: boolean,
    nowMs: number,
  ): number;

  data_validations(sheet: number, row: number, col: number): string;
  set_data_validation(
    sheet: number,
    ranges: FlatCells,
    fields: string[],
    row: number,
    col: number,
    nowMs: number,
  ): void;
  validate_input(sheet: number, row: number, col: number, input: string): string | undefined;
  validation_list(sheet: number, row: number, col: number): string | undefined;
  conditional_formats(sheet: number, row: number, col: number): string;
  set_conditional_format(
    sheet: number,
    id: string,
    ranges: FlatCells,
    fields: string[],
    row: number,
    col: number,
    nowMs: number,
  ): string;
  remove_conditional_format(sheet: number, id: string, nowMs: number): void;
  order_conditional_formats(sheet: number, ids: string[], nowMs: number): void;
  clear_conditional_formats(sheet: number, ranges: FlatCells, nowMs: number): void;
  hyperlinks(sheet: number): string;
  hyperlink_at(sheet: number, row: number, col: number): string;
  set_hyperlink(sheet: number, row: number, col: number, fields: string[], nowMs: number): void;
  defined_names(): string;
  set_defined_name(
    sheet: number | null | undefined,
    name: string,
    formula: string,
    comment: string,
    nowMs: number,
  ): void;

  undo(nowMs: number): boolean;
  redo(nowMs: number): boolean;
  collab_state_vector(): Uint8Array;
  collab_export_delta(remoteSv: Uint8Array): Uint8Array;
  collab_export_deltas(remoteSv: Uint8Array, maxBytes: number): Uint8Array[];
  collab_import_delta(delta: Uint8Array, nowMs: number): number;
  set_collab_peer_id(peerId: number): void;

  // Phase 2 optional WASM contracts (feature-detected in WasmBackendAdapter)
  get_sheet_view_flags?(sheet: number): string;
  set_sheet_show_gridlines?(sheet: number, show: boolean): boolean;
  set_sheet_show_formulas?(sheet: number, show: boolean): boolean;
  flash_fill?(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
  trim_whitespace?(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
  change_case?(sheet: number, r1: number, c1: number, r2: number, c2: number, mode: string): string;
  convert_text_to_numbers?(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
  remove_blank_rows?(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
  randomize_range?(sheet: number, r1: number, c1: number, r2: number, c2: number, seed: number): string;
  inspect_cleanup_suggestions?(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
  column_stats?(sheet: number, col: number, r1: number, r2: number): string;
  fill_down?(sheet: number, r1: number, c1: number, r2: number, c2: number): number;
  fill_right?(sheet: number, r1: number, c1: number, r2: number, c2: number): number;
  list_filter_views?(sheet: number): string;
  save_local_filter_view?(
    sheet: number,
    name: string,
    r1: number,
    c1: number,
    r2: number,
    c2: number,
    criteriaJson: string,
  ): string;
  apply_local_filter_view?(sheet: number, viewId: string): boolean;
  exit_local_filter_view?(sheet: number): boolean;
  delete_local_filter_view?(sheet: number, viewId: string): boolean;

  // Phase 4 optional WASM contracts (drawings, lazy media, uncached formula status)
  get_sheet_drawings_json?(sheet: number): string;
  get_media_bytes?(mediaId: number): Uint8Array | undefined;
  get_media_mime?(mediaId: number): string | undefined;
  has_uncached_formulas?(): boolean;

  // Timezone, clock, external links, paste-as-values notice & stale external formula count
  set_timezone_offset_minutes?(offsetMinutes: number): void;
  get_timezone_offset_minutes?(): number;
  set_clock_unix_ms?(nowMs: number): void;
  external_link_count?(): number;
  stale_external_formula_count?(): number;
  paste_cells_same_workbook?(
    sheet: number,
    target: FlatCells,
    origin: FlatCells,
    tsv: string,
    styles: string,
    merges: FlatCells,
    what: string,
    operation: string,
    skipBlanks: boolean,
    transpose: boolean,
    nowMs: number,
  ): Uint32Array;
  paste_cells_with_values?(
    sheet: number,
    target: FlatCells,
    origin: FlatCells,
    tsv: string,
    valuesTsv: string,
    styles: string,
    merges: FlatCells,
    what: string,
    operation: string,
    skipBlanks: boolean,
    transpose: boolean,
    nowMs: number,
  ): Uint32Array;
  take_last_paste_notice_json?(): string;

  // Two-phase Print Pagination & Persisted OpenXML PageSetup
  get_sheet_page_setup_json?(sheet: number): string;
  set_sheet_page_setup_json?(sheet: number, json: string, nowMs: number): void;
  place_drawing?(sheet: number, id: number, rect: Float64Array, nowMs: number): void;
  chart_json?(sheet: number, id: number): string;
  chart_values?(sheet: number, formulas: string[]): string;
  format_values?(code: string, values: Float64Array): string[];
  set_chart?(sheet: number, id: number, rect: Float64Array, xml: string, nowMs: number): number;
  compute_print_plan_json?(sheet: number, overrideJson: string): string;
  render_print_pages_html?(
    sheet: number,
    startPage: number,
    endPage: number,
    title: string,
    overrideJson: string,
  ): string;
  layout_geometry_epoch?(sheet: number): number;
  count_non_empty_in_range?(sheet: number, range: FlatCells): number;

  free(): void;
}

export interface WasmWorkbookEngineStatic {
  new (localeId: string): WasmWorkbookEngineInstance;
  load_bytes(bytes: Uint8Array, recalculate: boolean): WasmWorkbookEngineInstance;
  join_room(
    localeId: string,
    peerId: number,
    delta: Uint8Array,
    nowMs: number,
    roomTimezoneOffsetMinutes?: number,
  ): WasmWorkbookEngineInstance;
}

export interface WasmWorkbookLoadSessionInstance {
  step(maxItems: number): boolean;
  processed_bytes(): number;
  total_bytes(): number;
  progress(): number;
  phase(): string;
  push_chunk?(chunk: Uint8Array): void;
  finish_chunks?(): void;
  finish(): WasmWorkbookEngineInstance;
  free(): void;
}

export interface WasmWorkbookLoadSessionStatic {
  start(bytes: Uint8Array, recalculate?: boolean): WasmWorkbookLoadSessionInstance;
  begin_chunked?(expectedBytes: number, recalculate?: boolean): WasmWorkbookLoadSessionInstance;
}

export interface WasmModuleBinding {
  readonly WorkbookEngine: WasmWorkbookEngineStatic;
  readonly WorkbookLoadSession?: WasmWorkbookLoadSessionStatic;
  readonly memory: WebAssembly.Memory;
  /** Optional runtime-generation check returning `true` after a WASM trap reset invalidated this binding. */
  readonly isStale?: () => boolean;
  /** Optional teardown releasing an isolated per-tab `WebAssembly.Instance` & linear `WebAssembly.Memory`. */
  readonly dispose?: () => void;
}

export type { XlsDecodedSheet };

export type XlsLazyLoadResult =
  | { readonly kind: 'xlsx-bytes'; readonly bytes: Uint8Array }
  | { readonly kind: 'sheets-tsv'; readonly sheets: readonly XlsDecodedSheet[] };

export type XlsLazyLoaderFn = (ole2Bytes: Uint8Array) => Promise<XlsLazyLoadResult>;

export interface WasmBackendAdapterOptions {
  readonly localeId?: SupportedLocaleId;
  /** Pre-initialized WASM binding or custom async loader (defaults to dynamic `import('@rspreadsheet/wasm')`). */
  readonly wasmModule?: WasmModuleBinding | (() => Promise<WasmModuleBinding>);
  /**
   * Lazy loader invoked ONLY when `loadBytes` detects OLE2 magic bytes `D0 CF 11 E0 A1 B1 1A E1`.
   * Keeps the core bundle completely free of legacy BIFF8 / `encoding_rs` (~203 KB gzip) tables.
   */
  readonly xlsLazyLoader?: XlsLazyLoaderFn;
  /**
   * Optional provider returning local timezone offset in minutes east of UTC
   * (defaults to `-new Date().getTimezoneOffset()`, e.g. `+420` for `Asia/Ho_Chi_Minh`,
   * `-300` EST / `-240` EDT for `America/New_York`). Overridden to `0` (UTC) while in a collab room.
   */
  readonly timezoneOffsetMinutes?: () => number;
  /** Optional physical clock Unix ms provider (defaults to `Date.now`). */
  readonly clockUnixMs?: () => number;
}

async function defaultLoadXlsChunk(
  ole2Bytes: Uint8Array,
  localeId: SupportedLocaleId = 'vi-VN',
): Promise<XlsLazyLoadResult> {
  let mod: typeof import('@rspreadsheet/wasm-xls');
  try {
    mod = await import('@rspreadsheet/wasm-xls');
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    const lc = localeId.toLowerCase();
    const isVi = lc.startsWith('vi');
    const isZh = lc.startsWith('zh');
    throw new SheetBackendError(
      'XLS_LOADER_UNAVAILABLE',
      isVi
        ? `Không tải được mô-đun đọc file .xls cổ điển (@rspreadsheet/wasm-xls). Hãy lưu file sang .xlsx để mở. (${detail})`
        : isZh
          ? `无法加载旧版 .xls 解析模块（@rspreadsheet/wasm-xls），请另存为 .xlsx 后打开。（${detail}）`
          : `Could not load the legacy .xls reader module (@rspreadsheet/wasm-xls). Save the file as .xlsx to open it. (${detail})`,
    );
  }
  return { kind: 'xlsx-bytes', bytes: await mod.convertXlsToXlsx(ole2Bytes) };
}

/** Blank grid offered below and to the right of the data (`1,000 × 26` `A..Z`, matching Google Sheets). */
const MIN_GRID_ROWS = 1_000;
const MIN_GRID_COLS = 26;
/** Blank rows and columns kept available past the last cell in use. */
const GRID_MARGIN_ROWS = 100;
const GRID_MARGIN_COLS = 10;

const BLANK_CLIPBOARD_CELL: ClipboardCellData = Object.freeze({
  kind: 'empty',
  rawValue: null,
  displayText: '',
});

function parseWasmPageSetupJson(rawJson: string, _localeId: string): PrintPageSetup {
  const p = JSON.parse(rawJson) as Record<string, unknown>;
  const rp = String(p['paperSize'] ?? 'A4');
  const rf = String(p['fitMode'] ?? 'actual');
  const m = (p['marginsMm'] ?? {}) as Record<string, unknown>;
  const n = (v: unknown, fb: number): number => (typeof v === 'number' && Number.isFinite(v) ? v : fb);
  const pair = (v: unknown): readonly [number, number] | null =>
    Array.isArray(v) && typeof v[0] === 'number' && typeof v[1] === 'number' ? [v[0], v[1]] : null;
  const eh = Boolean(p['hasExplicitHeader']);
  const ef = Boolean(p['hasExplicitFooter']);
  const dm = DEFAULT_PRINT_MARGINS_MM;
  const paperSize =
    rp === 'Letter' || rp === 'A3' || rp === 'A5' || rp === 'B5' || rp === 'Legal' || rp === 'Custom' ? rp : 'A4';
  const cw = n(p['customPaperWidthMm'] ?? p['customWidthMm'], 210);
  const ch = n(p['customPaperHeightMm'] ?? p['customHeightMm'], 297);
  return {
    paperSize,
    ...(paperSize === 'Custom'
      ? {
          customPaperWidthMm: cw,
          customPaperHeightMm: ch,
          customWidthMm: cw,
          customHeightMm: ch,
        }
      : {}),
    orientation: p['orientation'] === 'landscape' ? 'landscape' : 'portrait',
    fitMode: rf === 'fit-columns' || rf === 'fit-rows' || rf === 'fit-sheet' || rf === 'fit-custom' ? rf : 'actual',
    scalePercent: n(p['scalePercent'], 100),
    fitToWidth: n(p['fitToWidth'], 1),
    fitToHeight: n(p['fitToHeight'], 0),
    marginsMm: {
      top: n(m['top'], dm.top),
      right: n(m['right'], dm.right),
      bottom: n(m['bottom'], dm.bottom),
      left: n(m['left'], dm.left),
      header: n(m['header'], dm.header),
      footer: n(m['footer'], dm.footer),
    },
    centerHorizontally: Boolean(p['centerHorizontally']),
    centerVertically: Boolean(p['centerVertically']),
    pageOrder: p['pageOrder'] === 'over-then-down' ? 'over-then-down' : 'down-then-over',
    repeatHeaderRows: Math.max(0, Math.trunc(n(p['repeatHeaderRows'], 0))),
    repeatHeaderCols: Math.max(0, Math.trunc(n(p['repeatHeaderCols'], 0))),
    titleRows: pair(p['titleRows']),
    titleCols: pair(p['titleCols']),
    manualRowBreaks: numberList(p['manualRowBreaks']),
    manualColBreaks: numberList(p['manualColBreaks']),
    showGridlines: Boolean(p['showGridlines']),
    showHeadings: Boolean(p['showHeadings']),
    blackAndWhite: Boolean(p['blackAndWhite']),
    printArea: parseTupleRange(p['printArea']),
    hasExplicitHeader: eh,
    hasExplicitFooter: ef,
    headerTemplate: typeof p['headerTemplate'] === 'string' ? p['headerTemplate'] : '',
    footerTemplate: typeof p['footerTemplate'] === 'string' ? p['footerTemplate'] : '',
  };
}

function numberList(v: unknown): number[] {
  return Array.isArray(v) ? v.map(Number).filter(Number.isFinite) : [];
}

function flattenRange(range: CellRange | null): number[] {
  if (!range) return [];
  const r = normalizeRange(range);
  return [r.startRow, r.startCol, r.endRow, r.endCol];
}

function rangesFromFlat(flat: ArrayLike<number>): CellRange[] {
  const out: CellRange[] = [];
  for (let i = 0; i + 3 < flat.length; i += 4) {
    out.push({
      startRow: flat[i]!,
      startCol: flat[i + 1]!,
      endRow: flat[i + 2]!,
      endCol: flat[i + 3]!,
    });
  }
  return out;
}

/** Eight hex digits (`AARRGGBB`), or `''` for a missing or unreadable color. */
function colorToArgbHex(color: string | null | undefined): string {
  if (!color) return '';
  try {
    return cssColorToArgb(color).toString(16).padStart(8, '0');
  } catch {
    return '';
  }
}

type EncodableStyle = Omit<CellStylePatch, 'numberFormat'> & { readonly numberFormat?: string };

/** Encodes one formatting change as a line for `WorkbookEngine.apply_styles`. */
function encodeStylePatch(range: CellRange, patch: EncodableStyle): string {
  const fields: string[] = [flattenRange(range).join(' ')];
  const put = (key: string, value: string | number | boolean | undefined): void => {
    if (value === undefined) return;
    const text = typeof value === 'boolean' ? (value ? '1' : '0') : String(value);
    fields.push(`${key}=${text.replace(/[\t\r\n]/g, ' ')}`);
  };
  const putEdge = (key: string, edge: ClipboardBorderEdge | null | undefined): void => {
    if (edge === undefined) return;
    put(key, edge ? `${edge.style}:${colorToArgbHex(edge.color)}` : 'none:');
  };
  put('font', patch.fontFamily === null ? '' : patch.fontFamily);
  put('size', patch.fontSizePt);
  put('b', patch.bold);
  put('i', patch.italic);
  put('u', patch.underline);
  put('s', patch.strike);
  put('fg', patch.fgColor === undefined ? undefined : colorToArgbHex(patch.fgColor));
  put('bg', patch.bgColor === undefined ? undefined : colorToArgbHex(patch.bgColor));
  put('ha', patch.hAlign);
  put('va', patch.vAlign);
  put('wrap', patch.wrap);
  put('indent', patch.indent);
  put('fmt', patch.numberFormatCode ?? patch.numberFormat);
  put('check', patch.checkbox);
  putEdge('bt', patch.borders?.top);
  putEdge('br', patch.borders?.right);
  putEdge('bb', patch.borders?.bottom);
  putEdge('bl', patch.borders?.left);
  return fields.join('\t');
}

const SORT_BY = { value: 0, fill: 1, font: 2 } as const;

const splitArguments = (split: TextSplit) =>
  [
    split?.delimiters ?? '',
    Boolean(split?.mergeDelimiters),
    split?.quote || null,
    Array.isArray(split?.breaks) ? [...split.breaks] : null,
    Array.isArray(split?.formats) ? [...split.formats] : [],
  ] as const;

/**
 * Production backend on top of `@rspreadsheet/wasm`. The Rust engine holds the only copy of the
 * workbook; this class translates calls and keeps view state such as the active sheet.
 *
 * Until the module has loaded the grid is shown blank. Edits made in that time are kept and applied
 * once the engine is ready.
 */
let nextWorkbookInstanceSeq = 1;
function allocateWorkbookInstanceId(): string {
  const seq = nextWorkbookInstanceSeq++;
  const rand = Math.floor(Math.random() * 0x1_0000_0000).toString(36);
  return `rs-wb-${seq}-${rand}`;
}

function defaultLocalTimezoneOffsetMinutes(): number {
  const offset = -new Date().getTimezoneOffset();
  return offset === 0 ? 0 : offset;
}

const MAX_RECOVERY_JOURNAL_OPS = 8192;
const MAX_RECOVERY_JOURNAL_APPROX_BYTES = 4 * 1024 * 1024;

const JOURNALED_ENGINE_METHODS: ReadonlySet<string> = new Set([
  'add_sheet',
  'rename_sheet',
  'delete_sheet',
  'duplicate_sheet',
  'move_sheet',
  'set_sheet_hidden',
  'set_sheet_tab_color',
  'set_sheet_page_setup_json',
  'place_drawing',
  'set_chart',
  'set_row_height',
  'set_col_width',
  'auto_fit_col',
  'set_hidden',
  'set_axis_size',
  'edit_outline',
  'auto_fit',
  'set_freeze',
  'begin_edit_group',
  'end_edit_group',
  'set_cell_input',
  'apply_batch_tsv',
  'insert_rows',
  'delete_rows',
  'delete_row_spans',
  'insert_cols',
  'check_insert',
  'delete_cols',
  'clear_range',
  'apply_styles',
  'fill_range',
  'fill_steps',
  'copy_range',
  'paste',
  'paste_cells',
  'paste_cells_same_workbook',
  'paste_cells_with_values',
  'paint_format',
  'set_comment',
  'merge',
  'unmerge',
  'set_auto_filter',
  'filter_column',
  'set_filter_color',
  'set_filter_icon',
  'set_filter_condition',
  'clear_filters',
  'reapply_filter',
  'sort_range',
  'remove_duplicates',
  'split_text',
  'add_subtotals',
  'goal_seek',
  'replace',
  'set_data_validation',
  'set_conditional_format',
  'remove_conditional_format',
  'order_conditional_formats',
  'clear_conditional_formats',
  'set_hyperlink',
  'set_defined_name',
  'undo',
  'redo',
  'set_sheet_show_gridlines',
  'set_sheet_show_formulas',
  'flash_fill',
  'trim_whitespace',
  'change_case',
  'convert_text_to_numbers',
  'remove_blank_rows',
  'randomize_range',
  'fill_down',
  'fill_right',
]);

function serializeJournalArg(arg: unknown): { readonly value: unknown; readonly approxBytes: number } {
  if (arg === undefined) {
    return { value: { __rsUndef: 1 }, approxBytes: 16 };
  }
  if (arg === null || typeof arg === 'boolean' || typeof arg === 'number') {
    return { value: arg, approxBytes: 8 };
  }
  if (typeof arg === 'string') {
    return { value: arg, approxBytes: arg.length * 2 + 8 };
  }
  if (arg instanceof Uint32Array) {
    const arr = Array.from(arg);
    return { value: { __rsU32: arr }, approxBytes: arr.length * 6 + 20 };
  }
  if (Array.isArray(arg)) {
    let total = 8;
    const out: unknown[] = new Array(arg.length);
    for (let i = 0; i < arg.length; i++) {
      const item = serializeJournalArg(arg[i]);
      out[i] = item.value;
      total += item.approxBytes;
    }
    return { value: out, approxBytes: total };
  }
  return { value: arg, approxBytes: 32 };
}

function reviveJournalArg(arg: unknown): unknown {
  if (Array.isArray(arg)) {
    return arg.map(reviveJournalArg);
  }
  if (arg && typeof arg === 'object') {
    const rec = arg as Record<string, unknown>;
    if (rec.__rsUndef === 1) {
      return undefined;
    }
    if (Array.isArray(rec.__rsU32)) {
      return new Uint32Array(rec.__rsU32 as number[]);
    }
  }
  return arg;
}

export class WasmBackendAdapter implements SheetBackend {
  readonly kind = 'wasm' as const;

  private binding: WasmModuleBinding | null = null;
  private rawEngine: WasmWorkbookEngineInstance | null = null;
  private engine: WasmWorkbookEngineInstance | null = null;
  private pendingJournalOps: RecoveryJournalOp[] = [];
  private pendingJournalApproxBytes = 0;
  private recoveryJournalOverflowed = false;
  /** What a replay of the journal so far would know about; `null` right after its base was written. */
  private journalLocale: string | null = null;
  private journalActiveIndex = 0;
  private journalHasCopy = false;
  /** `false` over a saved file: reading it back numbers the conditional formats anew. */
  private journalKnowsRuleIds = true;
  private suppressJournalDepth = 0;
  private initPromise: Promise<void> | null = null;
  private autoInitStarted = false;
  private disposed = false;
  private moduleSource:
    | WasmModuleBinding
    | (() => Promise<WasmModuleBinding>)
    | undefined;
  private readonly xlsLoader: XlsLazyLoaderFn;
  private readonly timezoneOffsetProvider: () => number;
  private readonly clockProvider: () => number;
  private lastAppliedTzOffset: number | null = null;
  private workbookInstanceId: string = allocateWorkbookInstanceId();
  /** Draws the blank grid until the engine is ready. Never receives edits. */
  private readonly blank: EmptyPlaceholderBackend;
  private readonly queuedEdits: (() => void)[] = [];
  private loadGeneration = 0;

  private localeId: SupportedLocaleId;
  private displayMode: GridDisplayMode = 'sheet';
  private themeArgs: readonly [boolean, number, number, number] | null = null;
  private plugins: PluginRegistry | null = null;
  private readonly pluginUnsubs: (() => void)[] = [];
  private readonly registeredFunctions = new Set<string>();
  private selection: SelectionRenderState | null = null;
  private peers: readonly SyncPeerPresence[] = [];
  private findState: FindMatchState = { matches: [], currentIndex: -1 };

  private tabs: readonly SheetTabInfo[] = [];
  private activeIndex = 0;
  private readonly sheetListeners = new Set<(event: BackendSheetChangeNotification) => void>();
  /** Engine answers asked for many times per frame. Emptied by every change. */
  private readonly cache = new Map<string, unknown>();
  private readonly fallbackViewFlags = new Map<number, { showGridlines: boolean; showFormulas: boolean }>();
  private readonly localViewOverrides = new Map<
    number,
    { showGridlines?: boolean; showFormulas?: boolean }
  >();
  private readonly fallbackFilterViews = new Map<
    number,
    { activeId: string | null; views: { id: string; name: string; range: CellRange; criteriaJson: string; criteriaCount: number; hiddenCount: number }[] }
  >();
  private contentVersion = 0;
  private fallbackLayoutGeometryEpoch = 0;
  private outlineCache: { readonly key: unknown[]; readonly outline: readonly [AxisOutline, AxisOutline] } | null = null;
  private overlayVersion = 0;
  private inRoom = false;
  private roomTimezoneOffsetMinutes = 0;
  readonly subscribeEdits = reportEdits(this, undefined, () => {
    this.fallbackLayoutGeometryEpoch += 1;
  });

  constructor(options: WasmBackendAdapterOptions = {}) {
    this.localeId = options.localeId ?? 'vi-VN';
    this.moduleSource = options.wasmModule;
    this.xlsLoader = options.xlsLazyLoader ?? ((bytes) => defaultLoadXlsChunk(bytes, this.localeId));
    this.timezoneOffsetProvider = options.timezoneOffsetMinutes ?? defaultLocalTimezoneOffsetMinutes;
    this.clockProvider = options.clockUnixMs ?? (() => Date.now());
    this.blank = new EmptyPlaceholderBackend({ localeId: this.localeId });

    if (options.wasmModule && typeof options.wasmModule === 'object') {
      this.binding = options.wasmModule;
      this.adoptEngine(new options.wasmModule.WorkbookEngine(this.localeId));
    }
  }

  /* ------------------------------------------------------------------------
   * Engine lifecycle
   * ------------------------------------------------------------------------ */

  /** Drops invalidated engine/binding references if another tab triggered a WASM trap reset. */
  private liveEngine(): WasmWorkbookEngineInstance | null {
    if (this.binding?.isStale?.()) {
      this.binding = null;
      this.rawEngine = null;
      this.engine = null;
      this.initPromise = null;
      this.autoInitStarted = false;
      this.invalidateCache();
      return null;
    }
    return this.engine;
  }

  /** Loads the WASM module and creates the workbook. Safe to call repeatedly and concurrently. */
  init(): Promise<void> {
    if (this.disposed) {
      return Promise.reject(
        new SheetBackendError('BACKEND_DISPOSED', 'WasmBackendAdapter has been disposed.'),
      );
    }
    if (this.liveEngine()) return Promise.resolve();
    this.initPromise ??= this.createEngine().finally(() => {
      this.initPromise = null;
    });
    return this.initPromise;
  }

  whenReady(): Promise<void> {
    return this.init();
  }

  private async createEngine(): Promise<void> {
    if (this.binding?.isStale?.()) {
      this.binding = null;
      this.engine = null;
    }
    const hadBinding = this.binding !== null;
    const loaded = this.binding ?? (await this.loadModule());
    if (this.disposed) {
      if (!hadBinding) {
        this.safeWasmTeardown(() => loaded.dispose?.());
      }
      return;
    }
    this.binding = loaded;
    if (this.engine) return;
    this.adoptEngine(new this.binding.WorkbookEngine(this.localeId));
    for (const edit of this.queuedEdits.splice(0)) {
      try {
        edit();
      } catch (err) {
        console.error('[rspreadsheet] An edit made while loading was rejected:', err);
      }
    }
  }

  private async loadModule(): Promise<WasmModuleBinding> {
    if (typeof this.moduleSource === 'function') return this.moduleSource();
    if (this.moduleSource) return this.moduleSource;
    try {
      const { loadWasmModule } = await import('@rspreadsheet/wasm');
      return await loadWasmModule();
    } catch (err) {
      const detail = err instanceof Error ? err.message : String(err);
      const lc = this.localeId.toLowerCase();
      const isVi = lc.startsWith('vi');
      const isZh = lc.startsWith('zh');
      throw new SheetBackendError(
        'WASM_LOAD_FAILED',
        isVi
          ? `Không nạp được lõi WASM. Kiểm tra máy chủ có trả về tệp .wasm, hoặc truyền tùy chọn wasmModule. (${detail})`
          : isZh
            ? `无法加载 WASM 引擎。请检查服务器是否正确提供 .wasm 文件，或传入 wasmModule 选项。（${detail}）`
            : `Could not load the WASM engine. Check that the server serves the .wasm file, or pass the wasmModule option. (${detail})`,
      );
    }
  }

  /** Starts loading when the grid is first drawn or edited without an explicit `init()`. */
  private startInit(): void {
    if (this.autoInitStarted || this.disposed || this.engine) return;
    this.autoInitStarted = true;
    this.init().catch((err: unknown) => {
      if (this.disposed || (err instanceof SheetBackendError && err.code === 'BACKEND_DISPOSED')) {
        return;
      }
      console.error('[rspreadsheet] The WASM engine could not be loaded:', err);
    });
  }

  private invalidateCache(): void {
    this.cache.clear();
    this.contentVersion++;
  }

  private resolveEffectiveTimezoneOffsetMinutes(): number {
    if (this.inRoom) return this.roomTimezoneOffsetMinutes;
    const raw = Math.trunc(this.timezoneOffsetProvider());
    if (!Number.isFinite(raw)) return 0;
    const clamped = Math.max(-720, Math.min(840, raw));
    return clamped === 0 ? 0 : clamped;
  }

  private syncEngineTimezone(
    engine: WasmWorkbookEngineInstance,
    seedClockMs?: number,
    forceOffset = false,
  ): void {
    const offset = this.resolveEffectiveTimezoneOffsetMinutes();
    if (
      (forceOffset || this.lastAppliedTzOffset !== offset) &&
      typeof engine.set_timezone_offset_minutes === 'function'
    ) {
      engine.set_timezone_offset_minutes(offset);
      this.lastAppliedTzOffset = offset;
      this.invalidateCache();
    }
    if (seedClockMs !== undefined && typeof engine.set_clock_unix_ms === 'function') {
      engine.set_clock_unix_ms(seedClockMs);
    }
  }

  getWorkbookInstanceId(): string {
    return this.workbookInstanceId;
  }

  getTimezoneOffsetMinutes(): number {
    const engine = this.liveEngine();
    if (engine && typeof engine.get_timezone_offset_minutes === 'function') {
      return engine.get_timezone_offset_minutes();
    }
    return this.resolveEffectiveTimezoneOffsetMinutes();
  }

  syncTimezoneOffset(nowMs?: number): void {
    const engine = this.liveEngine();
    if (!engine) return;
    this.syncEngineTimezone(engine, nowMs);
  }

  recalculate(): number {
    const engine = this.liveEngine();
    if (!engine) return 0;
    this.syncEngineTimezone(engine, this.clockProvider());
    const count = engine.recalculate();
    this.invalidateCache();
    return count;
  }

  getExternalLinkCount(): number {
    const engine = this.liveEngine();
    if (!engine || typeof engine.external_link_count !== 'function') return 0;
    return engine.external_link_count();
  }

  getStaleExternalFormulaCount(): number {
    const engine = this.liveEngine();
    if (!engine || typeof engine.stale_external_formula_count !== 'function') return 0;
    return engine.stale_external_formula_count();
  }

  takeLastPasteNotice(): PasteNotice | null {
    const engine = this.liveEngine();
    if (!engine || typeof engine.take_last_paste_notice_json !== 'function') return null;
    try {
      const raw = engine.take_last_paste_notice_json();
      if (!raw) return null;
      const parsed = JSON.parse(raw) as { code?: unknown; count?: unknown };
      if (typeof parsed.code === 'string' && typeof parsed.count === 'number' && parsed.count > 0) {
        return { code: parsed.code, count: parsed.count };
      }
      return null;
    } catch {
      return null;
    }
  }

  private wrapEngineForJournal(raw: WasmWorkbookEngineInstance): WasmWorkbookEngineInstance {
    const methodCache = new Map<string | symbol, unknown>();
    return new Proxy(raw, {
      get: (target, prop) => {
        const cached = methodCache.get(prop);
        if (cached !== undefined) return cached;
        const val = Reflect.get(target, prop, target);
        if (typeof val !== 'function') return val;
        const fn = val as (...callArgs: unknown[]) => unknown;
        if (typeof prop === 'string' && JOURNALED_ENGINE_METHODS.has(prop)) {
          const wrapped = (...callArgs: unknown[]): unknown => {
            const res = fn.apply(target, callArgs);
            if ((prop !== 'undo' && prop !== 'redo') || res === true) {
              this.recordJournalOp(prop, callArgs);
            }
            return res;
          };
          methodCache.set(prop, wrapped);
          return wrapped;
        }
        if (prop === 'collab_import_delta') {
          const wrapped = (...callArgs: unknown[]): unknown => {
            const res = fn.apply(target, callArgs);
            this.markJournalOverflowed();
            return res;
          };
          methodCache.set(prop, wrapped);
          return wrapped;
        }
        const bound = fn.bind(target);
        methodCache.set(prop, bound);
        return bound;
      },
    });
  }

  private markJournalOverflowed(): void {
    if (this.suppressJournalDepth > 0) return;
    this.recoveryJournalOverflowed = true;
    this.pendingJournalOps.length = 0;
    this.pendingJournalApproxBytes = 0;
  }

  private recordJournalOp(method: string, args: readonly unknown[]): void {
    if (this.suppressJournalDepth > 0 || this.recoveryJournalOverflowed) return;
    if (method === 'copy_range') this.journalHasCopy = true;
    if (
      (method === 'paste' && !this.journalHasCopy) ||
      (!this.journalKnowsRuleIds &&
        /^(set|remove|order)_conditional_format/.test(method) &&
        args[1] !== '')
    ) {
      this.markJournalOverflowed();
      return;
    }
    if (method === '__activeSheet') {
      this.journalActiveIndex = args[0] as number;
      const last = this.pendingJournalOps[this.pendingJournalOps.length - 1];
      if (last && last.m === '__activeSheet') {
        this.pendingJournalOps[this.pendingJournalOps.length - 1] = { m: '__activeSheet', a: [...args] };
        return;
      }
    }
    let approx = method.length * 2 + 24;
    const encodedArgs: unknown[] = new Array(args.length);
    for (let i = 0; i < args.length; i++) {
      const enc = serializeJournalArg(args[i]);
      encodedArgs[i] = enc.value;
      approx += enc.approxBytes;
    }
    if (
      this.pendingJournalOps.length + 1 > MAX_RECOVERY_JOURNAL_OPS ||
      this.pendingJournalApproxBytes + approx > MAX_RECOVERY_JOURNAL_APPROX_BYTES
    ) {
      this.markJournalOverflowed();
      return;
    }
    const l = this.localeId;
    this.pendingJournalOps.push({ m: method, a: encodedArgs, ...(l !== this.journalLocale && { l }) });
    this.journalLocale = l;
    this.pendingJournalApproxBytes += approx;
  }

  drainRecoveryJournal(): RecoveryJournalDrainResult {
    if (this.recoveryJournalOverflowed) {
      return { complete: false, ops: [] };
    }
    if (this.pendingJournalOps.length === 0) {
      return { complete: true, ops: [] };
    }
    // Adding, copying or deleting a sheet shows another one without a call of its own.
    const drained = this.pendingJournalOps.splice(0);
    if (this.journalActiveIndex !== this.activeIndex) {
      this.journalActiveIndex = this.activeIndex;
      drained.push({ m: '__activeSheet', a: [this.activeIndex] });
    }
    this.pendingJournalApproxBytes = 0;
    return { complete: true, ops: drained };
  }

  /** The next drain starts from the workbook as it is now; `base` says it was written as a plain file. */
  resetRecoveryJournal(base?: 'file'): void {
    this.journalLocale = null;
    this.journalActiveIndex = this.activeIndex;
    this.journalHasCopy = false;
    this.journalKnowsRuleIds = base !== 'file';
    this.pendingJournalOps.length = 0;
    this.pendingJournalApproxBytes = 0;
    this.recoveryJournalOverflowed = false;
  }

  replayRecoveryJournal(ops: readonly RecoveryJournalOp[]): void {
    const raw = this.rawEngine;
    if (!raw || !Array.isArray(ops) || ops.length === 0) {
      this.resetRecoveryJournal();
      return;
    }
    this.suppressJournalDepth += 1;
    try {
      for (const op of ops) {
        if (!op || typeof op.m !== 'string' || !Array.isArray(op.a)) continue;
        if (op.m === '__activeSheet') {
          const idx = typeof op.a[0] === 'number' ? Math.trunc(op.a[0]) : 0;
          if (idx >= 0) this.activeIndex = idx;
          continue;
        }
        if (!JOURNALED_ENGINE_METHODS.has(op.m)) continue;
        const fn: unknown = Reflect.get(raw, op.m);
        if (typeof fn !== 'function') continue;
        try {
          if (op.l) raw.set_locale(op.l);
          const revived = op.a.map(reviveJournalArg);
          fn.apply(raw, revived);
        } catch (opErr) {
          this.resetIfWasmTrapped(opErr);
          if (this.rawEngine !== raw) {
            break;
          }
        }
      }
    } finally {
      try {
        if (this.rawEngine === raw) {
          raw.set_locale(this.localeId);
          this.readTabs(raw);
          for (const tab of this.tabs) this.fitGrid(raw, tab.index);
          if (!this.tabs[this.activeIndex] || this.tabs[this.activeIndex]?.hidden) {
            const shown = this.tabs.find((t) => !t.hidden);
            this.activeIndex = shown?.index ?? 0;
          }
          this.pushSelection(raw);
          this.pushPeers(raw);
          this.invalidateCache();
          this.emitSheetChange('load');
        }
      } finally {
        this.suppressJournalDepth = Math.max(0, this.suppressJournalDepth - 1);
        this.resetRecoveryJournal();
      }
    }
  }

  private adoptEngine(next: WasmWorkbookEngineInstance): void {
    this.rawEngine?.free();
    this.rawEngine = next;
    this.resetRecoveryJournal();
    this.suppressJournalDepth += 1;
    try {
      this.engine = this.wrapEngineForJournal(next);
      this.workbookInstanceId = allocateWorkbookInstanceId();
      this.lastAppliedTzOffset = null;
      this.registeredFunctions.clear();
      this.fallbackViewFlags.clear();
      this.localViewOverrides.clear();
      this.fallbackFilterViews.clear();
      this.invalidateCache();
      // Apply timezone BEFORE seeding clock so TimePeriod CF and volatile formulas use local TZ (or UTC in rooms).
      this.syncEngineTimezone(next, this.clockProvider(), true);
      if (this.themeArgs) next.set_theme_tokens(...this.themeArgs);
      next.set_table_mode(this.displayMode === 'table');
      this.syncPlugins(next);
      this.readTabs(next);
      for (const tab of this.tabs) this.fitGrid(next, tab.index);
      const lastOpen = this.tabs[next.active_sheet()];
      const shown = lastOpen && !lastOpen.hidden ? lastOpen : this.tabs.find((t) => !t.hidden);
      this.activeIndex = shown?.index ?? 0;
      this.journalActiveIndex = this.activeIndex;
      this.pushSelection(next);
      this.pushPeers(next);
    } finally {
      this.suppressJournalDepth = Math.max(0, this.suppressJournalDepth - 1);
    }
    this.emitSheetChange('load');
  }

  get wasmEngine(): WasmWorkbookEngineInstance | null {
    return this.engine;
  }

  get isDisposed(): boolean {
    return this.disposed;
  }

  /** Idempotently releases the underlying WASM `WorkbookEngine` memory when a tab/editor closes. */
  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.loadGeneration++;
    this.queuedEdits.length = 0;
    this.sheetListeners.clear();
    this.resetRecoveryJournal();
    for (const unsub of this.pluginUnsubs) unsub();
    this.pluginUnsubs.length = 0;
    this.invalidateCache();
    this.safeWasmTeardown(() => this.rawEngine?.free());
    this.rawEngine = null;
    this.engine = null;
    const bindingToRelease = this.binding;
    this.binding = null;
    this.moduleSource = undefined;
    this.safeWasmTeardown(() => bindingToRelease?.dispose?.());
  }

  private safeWasmTeardown(cleanup: () => void): boolean {
    try {
      cleanup();
      return true;
    } catch {
      return false;
    }
  }

  /** Runs an edit, or keeps it until the engine is ready and returns `whenQueued`. */
  private edit<T>(run: (engine: WasmWorkbookEngineInstance) => T, whenQueued: T): T {
    const engine = this.liveEngine();
    if (!engine) {
      if (!this.disposed) {
        this.queuedEdits.push(() => void this.edit(run, whenQueued));
        this.startInit();
      }
      return whenQueued;
    }
    try {
      this.syncEngineTimezone(engine);
      return run(engine);
    } catch (err) {
      this.resetIfWasmTrapped(err);
      throw err;
    } finally {
      this.invalidateCache();
    }
  }

  private resetIfWasmTrapped(err: unknown): boolean {
    const code = (err as { code?: unknown } | null)?.code;
    if (
      err instanceof WebAssembly.RuntimeError ||
      code === 'WASM_RUNTIME_TRAP' ||
      code === 'WASM_TRAPPED' ||
      code === 'WASM_NOT_INITIALIZED' ||
      code === 'WASM_ENGINE_FREED'
    ) {
      // Poisoned WASM instance: drop cached binding/engine so the next init/load re-instantiates cleanly.
      this.binding = null;
      this.rawEngine = null;
      this.engine = null;
      this.initPromise = null;
      this.autoInitStarted = false;
      this.resetRecoveryJournal();
      this.invalidateCache();
      return true;
    }
    return false;
  }

  private cached<T>(key: string, read: () => T): T {
    if (this.cache.has(key)) return this.cache.get(key) as T;
    const value = read();
    if (this.cache.size >= 2048) {
      const oldest = this.cache.keys().next().value;
      if (oldest !== undefined) this.cache.delete(oldest);
    }
    this.cache.set(key, value);
    return value;
  }

  /* ------------------------------------------------------------------------
   * Files
   * ------------------------------------------------------------------------ */

  private async driveLoadSession(
    session: WasmWorkbookLoadSessionInstance,
    generation: number,
    options?: LoadBytesOptions,
  ): Promise<WasmWorkbookEngineInstance | null> {
    const now =
      typeof performance !== 'undefined' && typeof performance.now === 'function'
        ? () => performance.now()
        : () => Date.now();
    let sliceItems = 4000;
    let lastPhase = session.phase();
    let done = false;
    while (!done) {
      if (generation !== this.loadGeneration) {
        this.safeWasmTeardown(() => session.free());
        return null;
      }
      const t0 = now();
      done = session.step(sliceItems);
      const dt = now() - t0;
      const curPhase = session.phase();
      if (curPhase !== lastPhase) {
        lastPhase = curPhase;
        sliceItems = curPhase === 'sharedStrings' ? 4000 : 1200;
      } else if (dt > 0) {
        // Adapt slice budget to ~18 ms so UI animations & interactions stay fluid at 60 FPS.
        const scaled = Math.round((sliceItems * 18) / Math.max(dt, 1));
        sliceItems = Math.max(150, Math.min(8000, scaled));
      }
      options?.onProgress?.({
        progress: session.progress(),
        processedBytes: session.processed_bytes(),
        totalBytes: session.total_bytes(),
        phase: curPhase,
      });
      if (!done) {
        await yieldToUiFrame();
      }
    }
    if (generation !== this.loadGeneration) {
      this.safeWasmTeardown(() => session.free());
      return null;
    }
    return session.finish();
  }

  private finalizeLoadedEngine(next: WasmWorkbookEngineInstance, recalculate: boolean): void {
    let adopted = false;
    try {
      this.inRoom = false;
      next.set_locale(this.localeId);
      // Set timezone and live clock BEFORE optional recalculate so TODAY()/NOW() use local TZ.
      const tzOffset = this.resolveEffectiveTimezoneOffsetMinutes();
      if (typeof next.set_timezone_offset_minutes === 'function') {
        next.set_timezone_offset_minutes(tzOffset);
      }
      if (typeof next.set_clock_unix_ms === 'function') {
        next.set_clock_unix_ms(this.clockProvider());
      }
      if (recalculate) next.recalculate();
      this.adoptEngine(next);
      adopted = true;
    } finally {
      if (!adopted) {
        this.safeWasmTeardown(() => next.free());
      }
    }
  }

  async loadSharedBufferChunks(
    sharedBuffer: ArrayBuffer,
    byteLength: number,
    releaseBuffer: () => void,
    recalculate = false,
    options?: LoadBytesOptions,
  ): Promise<void> {
    let released = false;
    const releaseOnce = (): void => {
      if (released) return;
      released = true;
      this.safeWasmTeardown(releaseBuffer);
    };

    const generation = ++this.loadGeneration;
    try {
      await this.init();
      if (generation !== this.loadGeneration) {
        releaseOnce();
        return;
      }
      const len = Math.max(0, Math.min(Math.trunc(byteLength), sharedBuffer.byteLength));
      const head = new Uint8Array(sharedBuffer, 0, Math.min(len, 16));
      if (detectSpreadsheetFormat(head) === 'xls') {
        const copy = new Uint8Array(len);
        copy.set(new Uint8Array(sharedBuffer, 0, len));
        releaseOnce();
        await this.loadBytes(copy, recalculate, options);
        return;
      }
      if (!this.binding || this.binding.isStale?.()) {
        this.binding = null;
        this.rawEngine = null;
        this.engine = null;
        await this.init();
        if (generation !== this.loadGeneration) {
          releaseOnce();
          return;
        }
      }
      const { WorkbookLoadSession } = this.binding!;
      if (
        WorkbookLoadSession &&
        typeof WorkbookLoadSession.begin_chunked === 'function'
      ) {
        const session = WorkbookLoadSession.begin_chunked(len, false);
        try {
          const CHUNK_BYTES = 4 * 1024 * 1024;
          const now =
            typeof performance !== 'undefined' && typeof performance.now === 'function'
              ? () => performance.now()
              : () => Date.now();
          let sliceStart = now();
          for (let off = 0; off < len; off += CHUNK_BYTES) {
            if (generation !== this.loadGeneration || this.disposed) {
              releaseOnce();
              this.safeWasmTeardown(() => session.free());
              return;
            }
            const chunkLen = Math.min(CHUNK_BYTES, len - off);
            session.push_chunk!(new Uint8Array(sharedBuffer, off, chunkLen));
            const processed = off + chunkLen;
            if (processed < len && now() - sliceStart >= 12) {
              options?.onProgress?.({
                progress: (processed / Math.max(1, len)) * 0.2,
                processedBytes: processed,
                totalBytes: len,
                phase: 'chunks',
              });
              await yieldToUiFrame();
              sliceStart = now();
            }
          }
          if (generation !== this.loadGeneration || this.disposed) {
            releaseOnce();
            this.safeWasmTeardown(() => session.free());
            return;
          }
          // Release OS SharedBuffer BEFORE decoding/finalizing so shared pages are freed immediately!
          releaseOnce();
          session.finish_chunks!();
          const next = await this.driveLoadSession(session, generation, options);
          if (!next) return;
          if (this.disposed) {
            this.safeWasmTeardown(() => next.free());
            return;
          }
          this.finalizeLoadedEngine(next, recalculate);
          return;
        } catch (sessionErr) {
          this.safeWasmTeardown(() => session.free());
          throw sessionErr;
        }
      }
      const copy = new Uint8Array(len);
      copy.set(new Uint8Array(sharedBuffer, 0, len));
      releaseOnce();
      await this.loadBytes(copy, recalculate, options);
    } catch (err) {
      releaseOnce();
      this.resetIfWasmTrapped(err);
      throw err;
    } finally {
      releaseOnce();
    }
  }

  async loadBytes(
    bytes: Uint8Array,
    recalculate = false,
    options?: LoadBytesOptions,
  ): Promise<void> {
    // A slow earlier load must not replace the workbook opened by a later one.
    const generation = ++this.loadGeneration;
    await this.init();
    if (this.disposed || generation !== this.loadGeneration) return;

    let source = bytes;
    if (detectSpreadsheetFormat(bytes) === 'xls') {
      const converted = await this.xlsLoader(bytes);
      if (this.disposed || generation !== this.loadGeneration) return;
      if (!this.binding || this.binding.isStale?.()) {
        this.binding = null;
        this.rawEngine = null;
        this.engine = null;
        await this.init();
        if (this.disposed || generation !== this.loadGeneration) return;
      }
      source =
        converted.kind === 'xlsx-bytes' ? converted.bytes : this.xlsxFromTsvSheets(converted.sheets);
    }
    if (!this.binding || this.binding.isStale?.()) {
      this.binding = null;
      this.rawEngine = null;
      this.engine = null;
      await this.init();
      if (this.disposed || generation !== this.loadGeneration) return;
    }
    const { WorkbookEngine, WorkbookLoadSession } = this.binding!;
    try {
      let next: WasmWorkbookEngineInstance;
      if (WorkbookLoadSession && typeof WorkbookLoadSession.start === 'function') {
        const session = WorkbookLoadSession.start(source, false);
        try {
          const finished = await this.driveLoadSession(session, generation, options);
          if (!finished) return;
          next = finished;
        } catch (sessionErr) {
          this.safeWasmTeardown(() => session.free());
          throw sessionErr;
        }
      } else {
        next = WorkbookEngine.load_bytes(source, false);
      }
      if (this.disposed) {
        this.safeWasmTeardown(() => next.free());
        return;
      }
      this.finalizeLoadedEngine(next, recalculate);
    } catch (err) {
      this.resetIfWasmTrapped(err);
      throw err;
    }
  }

  /** Goes through a file so that Undo cannot take back the import. */
  private xlsxFromTsvSheets(sheets: readonly XlsDecodedSheet[]): Uint8Array {
    const scratch = new this.binding!.WorkbookEngine(this.localeId);
    try {
      sheets.forEach((sheet, index) => {
        if (index === 0) scratch.rename_sheet(0, sheet.name);
        else scratch.add_sheet(sheet.name);
        scratch.apply_batch_tsv(index, 0, 0, sheet.tsv, Date.now());
      });
      return scratch.save_xlsx();
    } finally {
      scratch.free();
    }
  }

  async saveXlsx(): Promise<Uint8Array> {
    await this.init();
    if (this.disposed || !this.engine) {
      throw new SheetBackendError('BACKEND_DISPOSED', 'WasmBackendAdapter has been disposed.');
    }
    try {
      this.engine.set_active_sheet(this.activeIndex);
      return this.engine.save_xlsx();
    } catch (err) {
      this.resetIfWasmTrapped(err);
      throw err;
    }
  }

  async exportRswb(): Promise<Uint8Array> {
    await this.init();
    if (this.disposed || !this.engine) {
      throw new SheetBackendError('BACKEND_DISPOSED', 'WasmBackendAdapter has been disposed.');
    }
    try {
      this.engine.set_active_sheet(this.activeIndex);
      if (typeof this.engine.export_rswb === 'function') {
        return this.engine.export_rswb();
      }
      return this.engine.save_xlsx();
    } catch (err) {
      this.resetIfWasmTrapped(err);
      throw err;
    }
  }

  getUnsupportedContent(): UnsupportedContentReport {
    const engine = this.liveEngine();
    if (!engine || typeof engine.unsupported_content_json !== 'function') {
      return EMPTY_UNSUPPORTED_CONTENT_REPORT;
    }
    try {
      const raw = JSON.parse(engine.unsupported_content_json());
      return normalizeUnsupportedContentReport(raw);
    } catch {
      return EMPTY_UNSUPPORTED_CONTENT_REPORT;
    }
  }

  clearUnsupportedContent(): void {
    const engine = this.liveEngine();
    if (engine && typeof engine.clear_unsupported_content === 'function') {
      engine.clear_unsupported_content();
    }
  }

  async saveCsv(sheetIdx: number, delimiter = 0x2c, utf8Bom = true): Promise<Uint8Array> {
    await this.init();
    if (this.disposed || !this.engine) {
      throw new SheetBackendError('BACKEND_DISPOSED', 'WasmBackendAdapter has been disposed.');
    }
    return this.engine.save_csv(sheetIdx, delimiter, utf8Bom);
  }

  /* ------------------------------------------------------------------------
   * Editing
   * ------------------------------------------------------------------------ */

  setCellInput(sheet: number, row: number, col: number, input: string, nowMs = Date.now()): void {
    this.edit((e) => {
      e.set_cell_input(sheet, row, col, input, nowMs);
      this.growGrid(e, sheet, row, col);
    }, undefined);
  }

  applyBatchTsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs = Date.now(),
  ): void {
    this.edit((e) => {
      e.apply_batch_tsv(sheet, startRow, startCol, tsv, nowMs);
      this.fitGrid(e, sheet);
    }, undefined);
  }

  insertRows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.edit((e) => {
      e.check_insert(sheet, false, atRow, count);
      e.insert_rows(sheet, atRow, count, nowMs);
    }, undefined);
  }

  deleteRows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.edit((e) => e.delete_rows(sheet, atRow, count, nowMs), undefined);
  }

  deleteRowRanges(sheet: number, ranges: readonly CellRange[]): void {
    const spans = Uint32Array.from(ranges.flatMap((r) => [r.startRow, r.endRow]));
    this.edit((e) => e.delete_row_spans(sheet, spans, Date.now()), undefined);
  }

  undoDepth(): number {
    return this.engine?.undo_depth() ?? 0;
  }

  formatLike(sheet: number, { row, col }: CellCoord, value: number): string {
    return this.liveEngine()?.format_like(sheet, row, col, value) ?? '';
  }

  insertCols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.edit((e) => {
      e.check_insert(sheet, true, atCol, count);
      e.insert_cols(sheet, atCol, count, nowMs);
    }, undefined);
  }

  deleteCols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.edit((e) => e.delete_cols(sheet, atCol, count, nowMs), undefined);
  }

  batch(edits: () => void): void {
    if (!this.engine) {
      edits();
      return;
    }
    const engine = this.engine;
    engine.begin_edit_group();
    try {
      edits();
    } finally {
      engine.end_edit_group();
      this.invalidateCache();
    }
  }

  fillRange(
    sheet: number,
    source: CellRange,
    target: CellRange,
    nowMs = Date.now(),
    mode: FillMode = 'copy',
  ): void {
    this.edit((e) => {
      e.fill_range(sheet, flattenRange(source), flattenRange(target), mode, nowMs);
      const r = normalizeRange(target);
      this.growGrid(e, sheet, r.endRow, r.endCol);
    }, undefined);
  }

  fillSteps(sheet: number, range: CellRange, { alongRows, kind, step, stop }: FillSteps): CellRange {
    return this.edit(
      (e) =>
        this.filled(
          e,
          sheet,
          e.fill_steps(sheet, flattenRange(range), alongRows, kind, step, stop, Date.now()),
        ) ?? range,
      range,
    );
  }

  fillDownEnd(sheet: number, range: CellRange): number {
    return this.engine?.fill_down_end(sheet, flattenRange(range)) ?? range.endRow;
  }

  /** The range an edit reports to have filled, with blank cells kept available past it. */
  private filled(
    engine: WasmWorkbookEngineInstance,
    sheet: number,
    flat: Uint32Array,
  ): CellRange | null {
    const range = rangesFromFlat(flat)[0];
    if (range) this.growGrid(engine, sheet, range.endRow, range.endCol);
    return range ?? null;
  }

  copyRange(sheet: number, range: CellRange, isCut: boolean): void {
    this.engine?.copy_range(sheet, flattenRange(range), isCut);
  }

  paste(
    sheet: number,
    target: CellRange,
    cells: ParsedClipboardGrid | null,
    { what, operation, skipBlanks, transpose, sameWorkbook }: PasteOptions,
    nowMs = Date.now(),
  ): CellRange | null {
    const at = flattenRange(target);
    const how = [what, operation, skipBlanks, transpose, nowMs] as const;
    return this.edit((e) => {
      if (!cells) return this.filled(e, sheet, e.paste(sheet, at, ...how));
      const pastesFormulas = what === 'all' || what === 'formulas' || what === 'all-but-borders';
      const lines: string[] = [];
      const valueLines: string[] = [];
      const styles: string[] = [];
      cells.cells.forEach((row, r) => {
        const fields: string[] = [];
        const valFields: string[] = [];
        row.forEach((cell, c) => {
          if (cell.style) {
            const place = { startRow: r, startCol: c, endRow: r, endCol: c };
            styles.push(encodeStylePatch(place, cell.style));
          }
          const shown = cell.shownInput ?? cell.inputText;
          fields.push(escapeTsvField(pastesFormulas ? cell.inputText : shown));
          valFields.push(escapeTsvField(shown));
        });
        lines.push(fields.join('\t'));
        valueLines.push(valFields.join('\t'));
      });
      const merges = cells.merges.flatMap((m) => [
        m.rowOffset,
        m.colOffset,
        m.rowOffset + m.rowSpan - 1,
        m.colOffset + m.colSpan - 1,
      ]);
      const origin = cells.sourceOrigin ?? { row: at[0]!, col: at[1]! };
      if (sameWorkbook && typeof e.paste_cells_same_workbook === 'function') {
        return this.filled(
          e,
          sheet,
          e.paste_cells_same_workbook(
            sheet,
            at,
            [origin.row, origin.col],
            lines.join('\r\n'),
            styles.join('\n'),
            merges,
            ...how,
          ),
        );
      }
      if (typeof e.paste_cells_with_values === 'function') {
        return this.filled(
          e,
          sheet,
          e.paste_cells_with_values(
            sheet,
            at,
            [origin.row, origin.col],
            lines.join('\r\n'),
            valueLines.join('\r\n'),
            styles.join('\n'),
            merges,
            ...how,
          ),
        );
      }
      return this.filled(
        e,
        sheet,
        e.paste_cells(
          sheet,
          at,
          [origin.row, origin.col],
          lines.join('\r\n'),
          styles.join('\n'),
          merges,
          ...how,
        ),
      );
    }, target);
  }

  paintFormat(sourceSheet: number, source: CellRange, sheet: number, target: CellRange): void {
    this.edit(
      (e) => e.paint_format(sourceSheet, flattenRange(source), sheet, flattenRange(target), Date.now()),
      undefined,
    );
  }

  clearRangeContents(sheet: number, range: CellRange, nowMs = Date.now()): void {
    this.edit((e) => e.clear_range(sheet, flattenRange(range), nowMs), undefined);
  }

  setRangeStyle(
    sheet: number,
    range: CellRange,
    patch: CellStylePatch,
    nowMs = Date.now(),
  ): void {
    this.edit((e) => e.apply_styles(sheet, encodeStylePatch(range, patch), nowMs), undefined);
  }

  parseNumber(text: string): number | null {
    return this.requireEngine().parse_number(text) ?? null;
  }

  goalSeek(sheet: number, formula: CellCoord, goal: number, input: CellCoord): number | null {
    return this.edit(
      (e) => e.goal_seek(sheet, [formula.row, formula.col], goal, [input.row, input.col], Date.now()) ?? null,
      null,
    );
  }

  setCellComment(
    sheet: number,
    row: number,
    col: number,
    comment: string | null,
    author?: string,
  ): void {
    this.edit((e) => e.set_comment(sheet, row, col, comment, author, Date.now()), undefined);
  }

  /* ------------------------------------------------------------------------
   * Rules and links
   * ------------------------------------------------------------------------ */

  /** Reads JSON from the engine, `none` until it is there. Kept until the next edit. */
  private readJson<T>(
    key: string,
    read: (engine: WasmWorkbookEngineInstance) => string | undefined,
    none: T,
  ): T {
    const engine = this.liveEngine();
    if (!engine) return none;
    return this.cached(key, () => {
      const json = read(engine);
      return json === undefined ? none : (JSON.parse(json) as T);
    });
  }

  listDataValidations(sheet: number, at: CellCoord): readonly DataValidation[] {
    return this.readJson(
      `validations:${sheet}:${at.row}:${at.col}`,
      (e) => (typeof e.data_validations === 'function' ? e.data_validations(sheet, at.row, at.col) : undefined),
      [],
    );
  }

  getDataValidationAt(sheet: number, row: number, col: number): DataValidation | null {
    const rules = this.listDataValidations(sheet, { row: 0, col: 0 });
    return rules.find((rule) => rule.ranges.some((r) => cellInRange(row, col, r))) ?? null;
  }

  setDataValidation(
    sheet: number,
    ranges: readonly CellRange[],
    rule: DataValidationRule | null,
    at: CellCoord,
  ): void {
    const flat = ranges.flatMap(flattenRange);
    this.edit(
      (e) => e.set_data_validation(sheet, flat, encodeFields(rule), at.row, at.col, Date.now()),
      undefined,
    );
  }

  validateInput(sheet: number, row: number, col: number, input: string): ValidationAlert | null {
    const alert = this.engine?.validate_input(sheet, row, col, input);
    return alert === undefined ? null : (JSON.parse(alert) as ValidationAlert);
  }

  getValidationList(sheet: number, row: number, col: number): readonly ValidationListItem[] | null {
    return this.readJson(
      `validation-list:${sheet}:${row}:${col}`,
      (e) => e.validation_list(sheet, row, col),
      null,
    );
  }

  listConditionalFormats(sheet: number, at: CellCoord): readonly ConditionalFormat[] {
    return this.readJson(
      `formats:${sheet}:${at.row}:${at.col}`,
      (e) => e.conditional_formats(sheet, at.row, at.col),
      [],
    );
  }

  setConditionalFormat(
    sheet: number,
    id: string | null,
    ranges: readonly CellRange[],
    rule: ConditionalFormatRule,
    at: CellCoord,
  ): string {
    const flat = ranges.flatMap(flattenRange);
    return this.edit(
      (e) => e.set_conditional_format(sheet, id ?? '', flat, encodeFields(rule), at.row, at.col, Date.now()),
      '',
    );
  }

  removeConditionalFormat(sheet: number, id: string): void {
    this.edit((e) => e.remove_conditional_format(sheet, id, Date.now()), undefined);
  }

  orderConditionalFormats(sheet: number, ids: readonly string[]): void {
    this.edit((e) => e.order_conditional_formats(sheet, [...ids], Date.now()), undefined);
  }

  clearConditionalFormats(sheet: number, ranges: readonly CellRange[]): void {
    this.edit(
      (e) => e.clear_conditional_formats(sheet, ranges.flatMap(flattenRange), Date.now()),
      undefined,
    );
  }

  listHyperlinks(sheet: number): readonly CellHyperlink[] {
    return this.readJson(`hyperlinks:${sheet}`, (e) => e.hyperlinks(sheet), []);
  }

  getHyperlink(sheet: number, row: number, col: number): HyperlinkTarget | null {
    const json = this.engine?.hyperlink_at(sheet, row, col);
    return json ? (JSON.parse(json) as HyperlinkTarget) : null;
  }

  setHyperlink(sheet: number, row: number, col: number, link: HyperlinkTarget | null): void {
    this.edit((e) => e.set_hyperlink(sheet, row, col, encodeFields(link), Date.now()), undefined);
  }

  listDefinedNames(): readonly DefinedName[] {
    return this.readJson('names', (e) => e.defined_names(), []);
  }

  setDefinedName(sheet: number | null, name: string, formula: string, comment = ''): void {
    this.edit((e) => e.set_defined_name(sheet, name, formula, comment, Date.now()), undefined);
  }

  mergeRange(sheet: number, range: CellRange): boolean {
    return this.edit((e) => e.merge(sheet, flattenRange(range), Date.now()), false);
  }

  unmergeRange(sheet: number, range: CellRange): boolean {
    return this.edit((e) => e.unmerge(sheet, flattenRange(range), Date.now()), false);
  }

  applyParsedClipboard(
    sheet: number,
    startRow: number,
    startCol: number,
    parsed: ParsedClipboardGrid,
    nowMs = Date.now(),
  ): CellRange {
    const at = { startRow, startCol, endRow: startRow, endCol: startCol };
    return this.paste(sheet, at, parsed, PASTE_ALL, nowMs) ?? at;
  }

  undo(nowMs = Date.now()): boolean {
    return this.replay((e) => e.undo(nowMs));
  }

  redo(nowMs = Date.now()): boolean {
    return this.replay((e) => e.redo(nowMs));
  }

  private replay(run: (engine: WasmWorkbookEngineInstance) => boolean): boolean {
    if (!this.engine) return false;
    return this.edit((e) => {
      const before = JSON.stringify(this.tabs);
      const changed = run(e);
      if (changed) this.refreshTabs(e, before, false);
      return changed;
    }, false);
  }

  /* ------------------------------------------------------------------------
   * Collaboration
   * ------------------------------------------------------------------------ */

  private requireEngine(): WasmWorkbookEngineInstance {
    if (!this.engine) {
      const lc = this.localeId.toLowerCase();
      const isVi = lc.startsWith('vi');
      const isZh = lc.startsWith('zh');
      throw new SheetBackendError(
        'WASM_NOT_READY',
        isVi
          ? 'Lõi WASM chưa sẵn sàng. Chờ whenReady() hoàn tất, sau đó kết nối cộng tác.'
          : isZh
            ? 'WASM 引擎尚未就绪。请等待 whenReady() 完成后再连接协作。'
            : 'The WASM engine is not ready yet. Wait for whenReady() to complete before connecting collaboration.',
      );
    }
    return this.engine;
  }

  /** Empty until a room is joined, which asks the server for its whole workbook. */
  collabStateVector(): Uint8Array {
    return this.inRoom ? this.requireEngine().collab_state_vector() : new Uint8Array(0);
  }

  collabJoin(
    peerId: number,
    workbook: Uint8Array | null,
    nowMs = Date.now(),
    roomTimezoneOffsetMinutes = 0,
  ): void {
    const engine = this.requireEngine();
    const rawTz = Math.trunc(roomTimezoneOffsetMinutes);
    const clampedTz = Number.isFinite(rawTz) ? Math.max(-720, Math.min(840, rawTz)) : 0;
    this.roomTimezoneOffsetMinutes = clampedTz === 0 ? 0 : clampedTz;
    this.inRoom = true;
    if (workbook) {
      const { WorkbookEngine } = this.binding!;
      this.adoptEngine(
        WorkbookEngine.join_room(
          this.localeId,
          peerId,
          workbook,
          nowMs,
          this.roomTimezoneOffsetMinutes,
        ),
      );
    } else {
      engine.set_collab_peer_id(peerId);
      this.syncEngineTimezone(engine, nowMs, true);
    }
  }

  setRoomTimezoneOffsetMinutes(offsetMinutes: number, nowMs = Date.now()): void {
    const rawTz = Math.trunc(offsetMinutes);
    const clampedTz = Number.isFinite(rawTz) ? Math.max(-720, Math.min(840, rawTz)) : 0;
    const nextTz = clampedTz === 0 ? 0 : clampedTz;
    if (this.inRoom && this.roomTimezoneOffsetMinutes === nextTz) {
      return;
    }
    this.roomTimezoneOffsetMinutes = nextTz;
    if (this.engine && this.inRoom) {
      this.syncEngineTimezone(this.engine, nowMs, true);
      this.invalidateCache();
    }
  }

  collabLeave(): void {
    if (!this.inRoom) return;
    this.inRoom = false;
    this.roomTimezoneOffsetMinutes = 0;
    if (this.engine) {
      this.syncEngineTimezone(this.engine, this.clockProvider(), true);
    }
  }

  collabExportDelta(remoteSv: Uint8Array): Uint8Array {
    return this.requireEngine().collab_export_delta(remoteSv);
  }

  collabExportDeltas(remoteSv: Uint8Array, maxBytes: number): readonly Uint8Array[] {
    return this.requireEngine().collab_export_deltas(remoteSv, maxBytes);
  }

  collabImportDelta(delta: Uint8Array, nowMs = Date.now()): number {
    this.requireEngine();
    return this.edit((e) => {
      const applied = e.collab_import_delta(delta, nowMs);
      if (applied > 0) this.refreshTabs(e);
      return applied;
    }, 0);
  }

  /* ------------------------------------------------------------------------
   * View state
   * ------------------------------------------------------------------------ */

  setThemeTokens(darkMode: boolean, cellBack: number, cellText: number, gridLine: number): void {
    this.themeArgs = [darkMode, cellBack, cellText, gridLine];
    this.liveEngine()?.set_theme_tokens(darkMode, cellBack, cellText, gridLine);
    this.blank.setThemeTokens(darkMode, cellBack, cellText, gridLine);
    this.contentVersion++;
  }

  setDisplayMode(mode: GridDisplayMode): void {
    this.displayMode = mode;
    this.liveEngine()?.set_table_mode(mode === 'table');
    this.blank.setDisplayMode(mode);
    this.invalidateCache();
  }

  getDisplayMode(): GridDisplayMode {
    return this.displayMode;
  }

  setLocale(localeId: SupportedLocaleId): void {
    this.localeId = localeId;
    this.liveEngine()?.set_locale(localeId);
    this.blank.setLocale(localeId);
    this.invalidateCache();
  }

  getLocale(): SupportedLocaleId {
    return this.localeId;
  }

  attachPluginRegistry(registry: PluginRegistry | null): void {
    for (const unsub of this.pluginUnsubs) unsub();
    this.pluginUnsubs.length = 0;
    this.plugins = registry;
    this.contentVersion++;
    if (registry) {
      const onPluginChange = (): void => {
        this.contentVersion++;
        if (this.engine) this.syncPlugins(this.engine);
      };
      this.pluginUnsubs.push(
        registry.on('registered', onPluginChange),
        registry.on('unregistered', onPluginChange),
      );
    }
    if (this.engine) this.syncPlugins(this.engine);
  }

  /** Makes plugin functions callable from formulas and recalculates the cells using them. */
  private syncPlugins(engine: WasmWorkbookEngineInstance): void {
    for (const { name } of this.plugins?.listFunctionAutocomplete() ?? []) {
      if (this.registeredFunctions.has(name)) continue;
      this.registeredFunctions.add(name);
      engine.register_function(name, (args, sheetIdx, row, col) => {
        const result = this.plugins?.evaluateFunctionSync(name, args, {
          sheetId: this.tabs[sheetIdx]?.id ?? sheetIdx,
          row,
          col,
          localeId: this.localeId,
        });
        if (!result) return { error: '#NAME?' };
        return result.ok ? result.value : { error: result.error, message: result.message };
      });
    }
    engine.set_cell_coord_tags(hasCellDecorators(this.plugins));
    if (this.registeredFunctions.size > 0) engine.recalculate();
    this.invalidateCache();
  }

  setSelectionState(state: SelectionRenderState): void {
    this.selection = state;
    this.overlayVersion++;
    const engine = this.liveEngine();
    if (engine) this.pushSelection(engine);
    else this.blank.setSelectionState(state);
  }

  private pushSelection(engine: WasmWorkbookEngineInstance): void {
    const s = this.selection;
    if (!s) return;
    engine.set_selection(
      s.activeCell ? [s.activeCell.row, s.activeCell.col] : [],
      flattenRange(s.primaryRange),
      s.extraRanges.flatMap(flattenRange),
      flattenRange(s.copyRange),
      s.isCut,
    );
  }

  setPeerPresences(peers: readonly SyncPeerPresence[]): void {
    this.peers = peers;
    this.overlayVersion++;
    const engine = this.liveEngine();
    if (engine) this.pushPeers(engine);
  }

  private pushPeers(engine: WasmWorkbookEngineInstance): void {
    const meta: number[] = [];
    const names: string[] = [];
    for (const peer of this.peers) {
      const at = peer.cursor;
      const range =
        peer.selection ??
        (at && { startRow: at.row, startCol: at.col, endRow: at.row, endCol: at.col });
      if (!range) continue;
      meta.push(peer.peerId, peer.colorSlot, peer.activeSheetId, ...flattenRange(range));
      names.push(peer.displayName);
    }
    engine.set_peers(meta, names);
  }

  setFindHighlights(state: FindMatchState): void {
    this.findState = state;
    this.overlayVersion++;
    this.liveEngine()?.set_find_matches(
      state.matches.flatMap((m) => [m.row, m.col]),
      state.currentIndex,
    );
  }

  getContentVersion(): number {
    return this.contentVersion;
  }

  getOverlayState(): BackendOverlayState {
    return {
      selection: this.selection,
      peers: this.peers,
      find: this.findState,
      overlayVersion: this.overlayVersion,
    };
  }

  /** Returns the drawn frame as a view into WASM memory, valid until the next engine call. */
  renderViewportFrame(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): Uint8Array {
    const engine = this.liveEngine();
    if (!engine || !this.binding) {
      this.startInit();
      return this.blank.renderViewportFrame(0, scrollX, scrollY, vw, vh, dpr);
    }
    try {
      this.syncEngineTimezone(engine);
      const localOverride = this.localViewOverrides.get(sheet);
      let restoreGrid: boolean | null = null;
      let restoreFormulas: boolean | null = null;
      this.suppressJournalDepth += 1;
      try {
        if (localOverride) {
          const persisted = this.getPersistedSheetViewFlags(sheet);
          if (
            localOverride.showGridlines !== undefined &&
            localOverride.showGridlines !== persisted.showGridlines &&
            typeof engine.set_sheet_show_gridlines === 'function'
          ) {
            restoreGrid = persisted.showGridlines;
            engine.set_sheet_show_gridlines(sheet, localOverride.showGridlines);
          }
          if (
            localOverride.showFormulas !== undefined &&
            localOverride.showFormulas !== persisted.showFormulas &&
            typeof engine.set_sheet_show_formulas === 'function'
          ) {
            restoreFormulas = persisted.showFormulas;
            engine.set_sheet_show_formulas(sheet, localOverride.showFormulas);
          }
        }
        let byteLength = 0;
        try {
          byteLength = engine.render_viewport(sheet, scrollX, scrollY, vw, vh, dpr);
        } finally {
          if (restoreGrid !== null) {
            engine.set_sheet_show_gridlines?.(sheet, restoreGrid);
          }
          if (restoreFormulas !== null) {
            engine.set_sheet_show_formulas?.(sheet, restoreFormulas);
          }
        }
        // Read `memory.buffer` after rendering: growing WASM memory detaches the previous buffer.
        return new Uint8Array(
          this.binding.memory.buffer,
          engine.render_buffer_ptr() >>> 0,
          byteLength,
        );
      } finally {
        this.suppressJournalDepth = Math.max(0, this.suppressJournalDepth - 1);
      }
    } catch (err) {
      if (this.resetIfWasmTrapped(err)) {
        return this.blank.renderViewportFrame(0, scrollX, scrollY, vw, vh, dpr);
      }
      throw err;
    }
  }

  /* ------------------------------------------------------------------------
   * Worksheets
   * ------------------------------------------------------------------------ */

  getActiveSheetIndex(): number {
    return this.activeIndex;
  }

  setActiveSheetIndex(index: number): void {
    if (index === this.activeIndex || !this.tabs[index]) return;
    this.activeIndex = index;
    this.recordJournalOp('__activeSheet', [index]);
    this.contentVersion++;
    this.emitSheetChange('switch');
  }

  listSheets(): readonly SheetTabInfo[] {
    return this.liveEngine() ? this.tabs : this.blank.listSheets();
  }

  addSheet(name?: string): number {
    const taken = new Set(this.listSheets().map((t) => t.name.toLowerCase()));
    const lc = this.localeId.toLowerCase();
    const prefix = lc.startsWith('vi') ? 'Trang tính ' : lc.startsWith('zh') ? '工作表' : 'Sheet';
    let n = this.tabs.length + 1;
    while (taken.has(`${prefix}${n}`.toLowerCase())) n++;
    const wanted = name?.trim() || `${prefix}${n}`;
    let unique = wanted;
    for (let i = 2; taken.has(unique.toLowerCase()); i++) unique = `${wanted} (${i})`;
    return this.edit((e) => {
      const index = e.add_sheet(unique);
      this.readTabs(e);
      this.fitGrid(e, index);
      this.activeIndex = index;
      this.emitSheetChange('add');
      return index;
    }, this.activeIndex);
  }

  renameSheet(sheet: number, newName: string): void {
    const name = newName.trim();
    if (!name || name === this.tabs[sheet]?.name) return;
    this.edit((e) => {
      e.rename_sheet(sheet, name);
      this.readTabs(e);
      this.emitSheetChange('rename');
    }, undefined);
  }

  deleteSheet(sheet: number): boolean {
    return this.edit((e) => {
      if (!e.delete_sheet(sheet)) return false;
      const activeId = this.tabs[this.activeIndex]?.id;
      this.readTabs(e);
      this.keepActive(activeId);
      this.emitSheetChange('delete');
      return true;
    }, false);
  }

  removeSheet(sheet: number): boolean {
    return this.deleteSheet(sheet);
  }

  duplicateSheet(sheet: number): void {
    this.editSheets((e) => {
      const copy = e.duplicate_sheet(sheet, Date.now());
      this.readTabs(e);
      this.activeIndex = copy;
    });
  }

  moveSheet(sheet: number, to: number): void {
    this.editSheets((e) => e.move_sheet(sheet, to, Date.now()));
  }

  setSheetHidden(sheet: number, hidden: boolean): void {
    this.editSheets((e) => e.set_sheet_hidden(sheet, hidden, Date.now()));
  }

  setSheetTabColor(sheet: number, color: string | null): void {
    const argb = color === null ? undefined : cssColorToArgb(color);
    this.editSheets((e) => e.set_sheet_tab_color(sheet, argb, Date.now()));
  }

  private editSheets(run: (engine: WasmWorkbookEngineInstance) => void): void {
    this.edit((e) => {
      const before = JSON.stringify(this.tabs);
      run(e);
      this.refreshTabs(e, before);
    }, undefined);
  }

  subscribeSheetChanges(listener: (event: BackendSheetChangeNotification) => void): () => void {
    this.sheetListeners.add(listener);
    return () => {
      this.sheetListeners.delete(listener);
    };
  }

  private emitSheetChange(kind: BackendSheetChangeNotification['kind']): void {
    for (const listener of [...this.sheetListeners]) {
      listener({ kind, activeSheetIndex: this.activeIndex, sheets: this.tabs });
    }
  }

  private readTabs(engine: WasmWorkbookEngineInstance): void {
    const names = engine.sheet_names();
    const colors = engine.sheet_tab_colors();
    const hidden = engine.sheet_hidden_flags();
    this.tabs = Array.from(engine.sheet_ids(), (id, index) => ({
      id,
      index,
      name: names[index]!,
      ...(colors[index] ? { tabColor: argbToHex(colors[index]!, false) } : {}),
      ...(hidden[index] ? { hidden: true } : {}),
    }));
    this.invalidateCache();
  }

  /** Stays on the same worksheet, or the closest visible one once it is hidden or gone. */
  private keepActive(id: number | undefined): void {
    const same = this.tabs.findIndex((t) => t.id === id);
    const near = same >= 0 ? same : Math.min(this.activeIndex, this.tabs.length - 1);
    const after = this.tabs.findIndex((t, i) => i >= near && !t.hidden);
    this.activeIndex = Math.max(0, after >= 0 ? after : this.tabs.map((t) => !t.hidden).lastIndexOf(true));
  }

  /** Picks up worksheets added, renamed or removed by Undo or by another user. */
  private refreshTabs(
    engine: WasmWorkbookEngineInstance,
    before = JSON.stringify(this.tabs),
    fitAllTabs = true,
  ): void {
    const prevCount = this.tabs.length;
    const activeId = this.tabs[this.activeIndex]?.id;
    this.readTabs(engine);
    this.keepActive(activeId);
    if (fitAllTabs || this.tabs.length !== prevCount) {
      for (const tab of this.tabs) this.fitGrid(engine, tab.index);
    }
    if (JSON.stringify(this.tabs) !== before) this.emitSheetChange('load');
  }

  /* ------------------------------------------------------------------------
   * Layout
   * ------------------------------------------------------------------------ */

  private fitGrid(engine: WasmWorkbookEngineInstance, sheet: number): void {
    const used = engine.used_bounds(sheet);
    engine.ensure_grid(
      sheet,
      Math.max(MIN_GRID_ROWS, (used[2] ?? 0) + 1 + GRID_MARGIN_ROWS),
      Math.max(MIN_GRID_COLS, (used[3] ?? 0) + 1 + GRID_MARGIN_COLS),
    );
  }

  /** Keeps blank cells available past an edited cell. */
  private growGrid(
    engine: WasmWorkbookEngineInstance,
    sheet: number,
    row: number,
    col: number,
  ): void {
    const rows = row + 1 + GRID_MARGIN_ROWS;
    const cols = col + 1 + GRID_MARGIN_COLS;
    if (rows > MIN_GRID_ROWS || cols > MIN_GRID_COLS) engine.ensure_grid(sheet, rows, cols);
  }

  ensureGridSize(sheet: number, minRows: number, minCols: number): boolean {
    const engine = this.liveEngine();
    if (!engine) return false;
    const cur = this.getSheetMetrics(sheet);
    const targetRows = Math.min(EXCEL_MAX_ROWS, Math.max(cur.rowCount, Math.trunc(minRows)));
    const targetCols = Math.min(EXCEL_MAX_COLS, Math.max(cur.colCount, Math.trunc(minCols)));
    if (targetRows <= cur.rowCount && targetCols <= cur.colCount) {
      return false;
    }
    engine.ensure_grid(sheet, targetRows, targetCols);
    this.invalidateCache();
    return true;
  }

  getSheetMetrics(sheet: number): SheetLayoutMetrics {
    const engine = this.liveEngine();
    if (!engine) return this.blank.getSheetMetrics(0);
    return this.cached(`metrics:${sheet}`, () => {
      const m = engine.sheet_metrics(sheet);
      return {
        sheetIndex: sheet,
        rowCount: m[0] ?? 0,
        colCount: m[1] ?? 0,
        defaultRowHeightPx: m[2] ?? 0,
        defaultColWidthPx: m[3] ?? 0,
        rowHeaderWidthPx: m[4] ?? 0,
        colHeaderHeightPx: m[5] ?? 0,
        frozenRows: m[6] ?? 0,
        frozenCols: m[7] ?? 0,
        frozenWidthPx: m[8] ?? 0,
        frozenHeightPx: m[9] ?? 0,
        totalContentWidthPx: m[10] ?? 0,
        totalContentHeightPx: m[11] ?? 0,
      };
    });
  }

  getRowOffsetPx(sheet: number, row: number): number {
    return this.liveEngine()?.row_offset_px(sheet, row) ?? this.blank.getRowOffsetPx(0, row);
  }

  getRowHeightPx(sheet: number, row: number): number {
    return this.liveEngine()?.row_height_px(sheet, row) ?? this.blank.getRowHeightPx(0, row);
  }

  getColOffsetPx(sheet: number, col: number): number {
    return this.liveEngine()?.col_offset_px(sheet, col) ?? this.blank.getColOffsetPx(0, col);
  }

  getColWidthPx(sheet: number, col: number): number {
    return this.liveEngine()?.col_width_px(sheet, col) ?? this.blank.getColWidthPx(0, col);
  }

  isRowHidden(sheet: number, row: number): boolean {
    return this.liveEngine()?.is_row_hidden(sheet, row) ?? false;
  }

  isColHidden(sheet: number, col: number): boolean {
    return this.liveEngine()?.is_col_hidden(sheet, col) ?? false;
  }

  rowAtContentY(sheet: number, contentY: number): { readonly row: number; readonly offsetPx: number } {
    const engine = this.liveEngine();
    if (!engine) return this.blank.rowAtContentY(0, contentY);
    const row = engine.row_at(sheet, contentY);
    return { row, offsetPx: Math.max(0, contentY - engine.row_offset_px(sheet, row)) };
  }

  colAtContentX(sheet: number, contentX: number): { readonly col: number; readonly offsetPx: number } {
    const engine = this.liveEngine();
    if (!engine) return this.blank.colAtContentX(0, contentX);
    const col = engine.col_at(sheet, contentX);
    return { col, offsetPx: Math.max(0, contentX - engine.col_offset_px(sheet, col)) };
  }

  getVisibleAxisLayout(
    sheet: number,
    scrollX: number,
    scrollY: number,
    viewportW: number,
    viewportH: number,
  ): ArrayLike<number> | null {
    const engine = this.liveEngine();
    if (!engine || typeof engine.visible_axis_layout !== 'function') {
      return null;
    }
    try {
      return engine.visible_axis_layout(sheet, scrollX, scrollY, viewportW, viewportH);
    } catch (err) {
      if (this.resetIfWasmTrapped(err)) return null;
      throw err;
    }
  }

  setRowHeight(sheet: number, row: number, heightPx: number): void {
    this.edit((e) => e.set_row_height(sheet, row, heightPx, Date.now()), undefined);
  }

  setColWidth(sheet: number, col: number, widthPx: number): void {
    this.edit((e) => e.set_col_width(sheet, col, widthPx, Date.now()), undefined);
  }

  previewRowHeight(sheet: number, row: number, heightPx: number): void {
    this.engine?.preview_row_height(sheet, row, heightPx);
    this.invalidateCache();
  }

  previewColWidth(sheet: number, col: number, widthPx: number): void {
    this.engine?.preview_col_width(sheet, col, widthPx);
    this.invalidateCache();
  }

  setHidden(sheet: number, axis: Axis, spans: readonly AxisSpan[], hidden: boolean): void {
    this.edit((e) => e.set_hidden(sheet, axis === 'col', spans.flat(), hidden, Date.now()), undefined);
  }

  setAxisSize(sheet: number, axis: Axis, spans: readonly AxisSpan[], px: number): void {
    this.edit((e) => e.set_axis_size(sheet, axis === 'col', spans.flat(), px, Date.now()), undefined);
  }

  autoFit(sheet: number, axis: Axis, spans: readonly AxisSpan[]): void {
    this.edit((e) => e.auto_fit(sheet, axis === 'col', spans.flat(), Date.now()), undefined);
  }

  autoFitColumn(sheet: number, col: number): number {
    return this.edit(
      (e) => e.auto_fit_col(sheet, col, Date.now()),
      this.blank.getColWidthPx(0, col),
    );
  }

  setFreezePanes(sheet: number, frozenRows: number, frozenCols: number): void {
    this.edit((e) => e.set_freeze(sheet, frozenRows, frozenCols, Date.now()), undefined);
  }

  /* ------------------------------------------------------------------------
   * Reading cells
   * ------------------------------------------------------------------------ */

  getCellSnapshot(sheet: number, row: number, col: number): CellSnapshot {
    const engine = this.liveEngine();
    if (!engine) return this.blank.getCellSnapshot(0, row, col);
    return this.cached(
      `snap:${sheet}:${row}:${col}`,
      () => JSON.parse(engine.cell_snapshot(sheet, row, col)) as CellSnapshot,
    );
  }

  private snapshotRange(sheet: number, range: CellRange): CellSnapshot[] {
    const engine = this.liveEngine();
    if (!engine) return [];
    return JSON.parse(engine.range_snapshot(sheet, flattenRange(range))) as CellSnapshot[];
  }

  getMergedRegionAt(sheet: number, row: number, col: number): CellRange | null {
    return this.listMergedRegions(sheet).find((m) => cellInRange(row, col, m)) ?? null;
  }

  listMergedRegions(sheet: number): readonly CellRange[] {
    const engine = this.liveEngine();
    if (!engine || typeof engine.merges !== 'function') return [];
    return this.cached(`merges:${sheet}`, () => rangesFromFlat(engine.merges(sheet)));
  }

  getSelectionAggregates(sheet: number, ranges: readonly CellRange[]): SelectionAggregates {
    const [count = 0, numericCount = 0, sum = 0, min = 0, max = 0] =
      this.liveEngine()?.aggregates(sheet, ranges.flatMap(flattenRange)) ?? [];
    const numeric = numericCount > 0;
    return {
      count,
      numericCount,
      sum: numeric ? sum : null,
      average: numeric ? round15Significant(sum / numericCount) : null,
      min: numeric ? min : null,
      max: numeric ? max : null,
    };
  }

  getClipboardBlock(sheet: number, range: CellRange): ClipboardGridBlock {
    const r = this.clipToData(sheet, normalizeRange(range));
    const lineOf = this.copiedLines(sheet, r);
    const rowCount = lineOf.size;
    const colCount = r.endCol - r.startCol + 1;
    const cells: ClipboardCellData[][] = Array.from({ length: rowCount }, () =>
      new Array<ClipboardCellData>(colCount).fill(BLANK_CLIPBOARD_CELL),
    );
    for (const snap of this.snapshotRange(sheet, r)) {
      const line = lineOf.get(snap.row);
      if (line === undefined) continue;
      cells[line]![snap.col - r.startCol] = {
        kind: snap.valueKind,
        rawValue: snap.rawValue,
        displayText: snap.displayText,
        ...(snap.formula ? { formula: snap.formula } : {}),
        style: snap.style,
      };
    }
    const merges = this.listMergedRegions(sheet)
      .filter((m) => cellInRange(m.startRow, m.startCol, r) && cellInRange(m.endRow, m.endCol, r))
      .filter((m) => lineOf.has(m.startRow) && lineOf.has(m.endRow))
      .map((m) => ({
        rowOffset: lineOf.get(m.startRow)!,
        colOffset: m.startCol - r.startCol,
        rowSpan: lineOf.get(m.endRow)! - lineOf.get(m.startRow)! + 1,
        colSpan: m.endCol - m.startCol + 1,
      }));
    return { rowCount, colCount, cells, merges, origin: { row: r.startRow, col: r.startCol } };
  }

  /** Line of the copied block for every row in it. Rows left out by a filter are not copied. */
  private copiedLines(sheet: number, r: CellRange): Map<number, number> {
    const filter = this.getAutoFilterRange(sheet);
    let filtering = false;
    for (let col = filter?.startCol ?? 1; col <= (filter?.endCol ?? 0); col++) {
      filtering ||= this.isColumnFiltered(sheet, col);
    }
    const lines = new Map<number, number>();
    for (let row = r.startRow; row <= r.endRow; row++) {
      if (!filtering || !this.isRowHidden(sheet, row)) lines.set(row, lines.size);
    }
    return lines;
  }

  /** Whole rows and columns are copied up to the last cell in use instead of the grid's end. */
  private clipToData(sheet: number, r: CellRange): CellRange {
    const metrics = this.getSheetMetrics(sheet);
    const last = this.getLastUsedCell(sheet);
    return {
      ...r,
      endRow: r.endRow >= metrics.rowCount - 1 ? Math.max(r.startRow, last.row) : r.endRow,
      endCol: r.endCol >= metrics.colCount - 1 ? Math.max(r.startCol, last.col) : r.endCol,
    };
  }

  getLastUsedCell(sheet: number): CellCoord {
    const used = this.liveEngine()?.used_bounds(sheet) ?? [];
    return { row: used[2] ?? 0, col: used[3] ?? 0 };
  }

  getUsedVisualBounds(sheet: number): CellRange | null {
    const engine = this.liveEngine();
    if (!engine || typeof engine.used_bounds !== 'function') return null;
    return this.cached(`used-visual:${sheet}`, () => {
      const used = engine.used_bounds(sheet);
      const merges = typeof engine.merges === 'function' ? this.listMergedRegions(sheet) : [];
      const drawings = this.getSheetDrawings(sheet);
      let hasAny = used.length >= 4;
      let endRow = used[2] ?? 0;
      let endCol = used[3] ?? 0;
      for (const m of merges) {
        hasAny = true;
        if (m.endRow > endRow) endRow = m.endRow;
        if (m.endCol > endCol) endCol = m.endCol;
      }
      for (const d of drawings) {
        if (d.hidden) continue;
        hasAny = true;
        const dRow = d.toRow ?? d.fromRow;
        const dCol = d.toCol ?? d.fromCol;
        if (dRow > endRow && dRow < EXCEL_MAX_ROWS) endRow = dRow;
        if (dCol > endCol && dCol < EXCEL_MAX_COLS) endCol = dCol;
      }
      return hasAny ? { startRow: 0, startCol: 0, endRow, endCol } : null;
    });
  }

  /* ------------------------------------------------------------------------
   * Filter, sort, find
   * ------------------------------------------------------------------------ */

  setAutoFilterRange(sheet: number, range: CellRange | null): void {
    this.edit((e) => e.set_auto_filter(sheet, flattenRange(range), Date.now()), undefined);
  }

  getAutoFilterRange(sheet: number): CellRange | null {
    const engine = this.liveEngine();
    if (!engine) return null;
    return this.cached(
      `filter:${sheet}`,
      () => rangesFromFlat(engine.auto_filter_range(sheet))[0] ?? null,
    );
  }

  getColumnDistinctValues(sheet: number, col: number): readonly FilterValueEntry[] {
    if (!this.engine) return [];
    const { compare } = new Intl.Collator(this.localeId, { numeric: true });
    return (JSON.parse(this.engine.column_values(sheet, col)) as FilterValueEntry[]).sort((a, b) =>
      compare(a.displayText, b.displayText),
    );
  }

  getColumnColors(sheet: number, col: number): ColumnColorOptions {
    const json = this.engine?.column_colors?.(sheet, col);
    if (!json) {
      return { fills: [], fonts: [], hasNoFill: false, hasAutoFont: false, active: null };
    }
    return JSON.parse(json) as ColumnColorOptions;
  }

  applyColumnFilter(sheet: number, col: number, allowedValues: ReadonlySet<string> | null): void {
    this.edit(
      (e) => e.filter_column(sheet, col, allowedValues && [...allowedValues], Date.now()),
      undefined,
    );
  }

  setFilterColor(sheet: number, col: number, cellColor: boolean, color: string | null): void {
    this.edit(
      (e) => e.set_filter_color?.(sheet, col, cellColor, color ?? undefined, Date.now()),
      undefined,
    );
  }

  getColumnIcons(sheet: number, col: number): ColumnIconOptions {
    const icons: IconFilter[] = [];
    let active: IconFilter | null = null;
    // `set:icon` for each, with `!` before the one in force.
    for (const item of this.engine?.column_icons?.(sheet, col)?.split(',') ?? []) {
      const [set, icon] = item.replace('!', '').split(':') as [RuleIcons, string?];
      if (!set) continue;
      const filter = { set, icon: icon ? Number(icon) : null };
      if (item.startsWith('!')) active = filter;
      else icons.push(filter);
    }
    const chosen = active;
    if (chosen && !icons.some((i) => i.icon === chosen.icon && (i.icon === null || i.set === chosen.set))) {
      icons.push(chosen);
    }
    return { icons, active };
  }

  setFilterIcon(sheet: number, col: number, { set, icon }: IconFilter): void {
    this.edit((e) => e.set_filter_icon?.(sheet, col, set, icon ?? undefined, Date.now()), undefined);
  }

  isColumnFiltered(sheet: number, col: number): boolean {
    return this.engine?.is_column_filtered(sheet, col) ?? false;
  }

  getColumnSortOrder(sheet: number, col: number): 'asc' | 'desc' | null {
    const order = this.engine?.column_sort_order(sheet, col) ?? 0;
    return order === 0 ? null : order > 0 ? 'asc' : 'desc';
  }

  /** Sorts the filter range, or the cells in use, below its first row. */
  sortColumn(sheet: number, col: number, direction: 'asc' | 'desc'): void {
    const { row: endRow, col: endCol } = this.getLastUsedCell(sheet);
    const table = this.getAutoFilterRange(sheet) ?? { startRow: 0, startCol: 0, endRow, endCol };
    if (table.endRow === table.startRow) return;
    this.sortRange(sheet, { ...table, startRow: table.startRow + 1 }, [
      { col, by: 'value', descending: direction === 'desc' },
    ]);
  }

  getFilterColumnKind(sheet: number, col: number): ColumnKind {
    return (this.engine?.filter_column_kind(sheet, col) ?? 'text') as ColumnKind;
  }

  getFilterCondition(sheet: number, col: number): FilterCondition | null {
    const json = this.engine?.filter_condition(sheet, col);
    return json ? (JSON.parse(json) as FilterCondition) : null;
  }

  setFilterCondition(sheet: number, col: number, { any, rules }: FilterCondition): void {
    const lines = rules.map(({ op, value }) => `${op}\t${value}`);
    this.edit((e) => e.set_filter_condition(sheet, col, lines, any, Date.now()), undefined);
  }

  clearFilters(sheet: number): void {
    this.edit((e) => e.clear_filters(sheet, Date.now()), undefined);
  }

  reapplyFilters(sheet: number): void {
    this.edit((e) => e.reapply_filter(sheet, Date.now()), undefined);
  }

  getCurrentRegion(sheet: number, row: number, col: number): CellRange {
    const flat = this.engine?.current_region(sheet, row, col) ?? [row, col, row, col];
    return rangesFromFlat(flat)[0]!;
  }

  describeData(sheet: number, range: CellRange): DataDescription {
    if (!this.engine) return { hasHeader: false, columns: [] };
    return JSON.parse(this.engine.describe_data(sheet, flattenRange(range))) as DataDescription;
  }

  evaluate(sheet: number, formula: string, maxRows: number): readonly (readonly FormulaResult[])[] {
    return JSON.parse(this.engine?.evaluate(sheet, formula, maxRows) ?? '[]');
  }

  listTables(): readonly TableInfo[] {
    return JSON.parse(this.engine?.tables() ?? '[]');
  }

  getFormulaArea(sheet: number, row: number, col: number): CellRange | null {
    return rangesFromFlat(this.engine?.formula_area(sheet, row, col) ?? [])[0] ?? null;
  }

  formatNumber(value: number, code: string): string {
    return this.engine?.format_number(value, code) ?? '';
  }

  sortRange(sheet: number, range: CellRange, levels: readonly SortLevel[], matchCase = false): void {
    this.edit((e) => {
      const flat = flattenRange(range);
      const texts = e.sort_texts(sheet, flat, levels.filter((l) => l.by === 'value').map((l) => l.col));
      // Only the host knows the alphabet of the user's language.
      const { compare } = new Intl.Collator(this.localeId, { sensitivity: matchCase ? 'variant' : 'accent' });
      const order = texts.map((_, i) => i).sort((a, b) => compare(texts[a]!, texts[b]!));
      const ranks = new Uint32Array(texts.length);
      order.forEach((id, i) => {
        const previous = order[i - 1];
        if (previous === undefined) return;
        ranks[id] = ranks[previous]! + Number(compare(texts[previous]!, texts[id]!) !== 0);
      });
      const flatLevels = levels.flatMap(({ col, by, descending, color }) => [
        col,
        SORT_BY[by],
        Number(descending),
        color ? (cssColorToArgb(color) & 0xffffff) + 1 : 0,
      ]);
      e.sort_range(sheet, flat, flatLevels, ranks, Date.now());
    }, undefined);
  }

  removeDuplicates(sheet: number, range: CellRange, cols: readonly number[]): number {
    return this.edit((e) => e.remove_duplicates(sheet, flattenRange(range), [...cols], Date.now()), 0);
  }

  previewTextSplit(
    sheet: number,
    source: CellRange,
    split: TextSplit,
    target: CellCoord,
    rows: number,
  ): SplitPreview {
    if (!this.engine) return { rows: [], columns: 0, replaced: 0 };
    return JSON.parse(
      this.engine.split_preview(sheet, flattenRange(source), ...splitArguments(split), [target.row, target.col], rows),
    ) as SplitPreview;
  }

  splitText(sheet: number, source: CellRange, split: TextSplit, target: CellCoord): void {
    this.edit(
      (e) =>
        e.split_text(sheet, flattenRange(source), ...splitArguments(split), [target.row, target.col], Date.now()),
      undefined,
    );
  }

  getOutline(sheet: number): readonly [AxisOutline, AxisOutline] | null {
    const engine = this.liveEngine();
    if (!engine?.outline) return null;
    const key = [engine, sheet, this.fallbackLayoutGeometryEpoch];
    if (!this.outlineCache || key.some((part, i) => part !== this.outlineCache!.key[i])) {
      const outline = [parseOutline(engine.outline(sheet, false)), parseOutline(engine.outline(sheet, true))] as const;
      this.outlineCache = { key, outline };
    }
    return this.outlineCache.outline;
  }

  editOutline(
    sheet: number,
    rows: readonly AxisSpan[],
    cols: readonly AxisSpan[],
    action: OutlineAction,
    level = 0,
  ): boolean {
    const code = OUTLINE_ACTIONS.indexOf(action);
    return this.edit((e) => e.edit_outline(sheet, rows.flat(), cols.flat(), code, level, Date.now()), false);
  }

  addSubtotals(sheet: number, range: CellRange, options: SubtotalOptions): void {
    const { groupCol, cols, replace, groupLabel, grandLabel } = options;
    this.edit(
      (e) =>
        e.add_subtotals(
          sheet,
          flattenRange(range),
          groupCol,
          options.function,
          [...cols],
          replace,
          [groupLabel, grandLabel],
          Date.now(),
        ),
      undefined,
    );
  }

  findMatches(
    sheet: number,
    query: string,
    matchCase = false,
    matchEntireCell = false,
  ): readonly CellCoord[] {
    const flat = (query && this.engine?.find(sheet, query, matchCase)) || [];
    const out: CellCoord[] = [];
    for (let i = 0; i < flat.length; i += 2) {
      const row = flat[i]!;
      const col = flat[i + 1]!;
      if (matchEntireCell) {
        const text = this.getCellSnapshot(sheet, row, col).displayText;
        const matched = matchCase ? text === query : text.toLowerCase() === query.toLowerCase();
        if (!matched) continue;
      }
      out.push({ row, col });
    }
    return out;
  }

  replaceMatches(
    sheet: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase = false,
    matchEntireCell = false,
  ): number {
    if (!query) return 0;
    const matches =
      !all && target
        ? matchEntireCell
          ? this.findMatches(sheet, query, matchCase, true).filter(
              (m) => m.row === target.row && m.col === target.col,
            )
          : [target]
        : this.findMatches(sheet, query, matchCase, matchEntireCell);
    const selected = all ? matches : matches.slice(0, 1);
    if (selected.length === 0) return 0;
    if (matchEntireCell) {
      let count = 0;
      this.batch(() => {
        for (const m of selected) {
          const snap = this.getCellSnapshot(sheet, m.row, m.col);
          if (snap.formula) continue;
          const ok = matchCase
            ? snap.displayText === query
            : snap.displayText.toLowerCase() === query.toLowerCase();
          if (ok && snap.displayText !== replacement) {
            this.setCellInput(sheet, m.row, m.col, replacement);
            count++;
          }
        }
      });
      return count;
    }
    const cells = selected.flatMap((m) => [m.row, m.col]);
    return this.edit(
      (e) => e.replace(sheet, cells, query, replacement, matchCase, Date.now()),
      0,
    );
  }

  /* ------------------------------------------------------------------------
   * Phase 2: View Flags, Flash Fill, Smart Data Cleanup, Column Stats & Local Filter Views
   * ------------------------------------------------------------------------ */

  private bumpContentVersion(): void {
    this.invalidateCache();
  }

  getPersistedSheetViewFlags(sheet: number): SheetViewFlags {
    const engine = this.liveEngine();
    if (engine && typeof engine.get_sheet_view_flags === 'function') {
      return this.cached(`view-flags:${sheet}`, () => {
        const parsed = JSON.parse(engine.get_sheet_view_flags!(sheet)) as Partial<SheetViewFlags>;
        return {
          showGridlines: parsed.showGridlines ?? true,
          showFormulas: parsed.showFormulas ?? false,
        };
      });
    }
    const existing = this.fallbackViewFlags.get(sheet);
    return existing ? { ...existing } : { showGridlines: true, showFormulas: false };
  }

  getSheetViewFlags(sheet: number): SheetViewFlags {
    const persisted = this.getPersistedSheetViewFlags(sheet);
    const localOverride = this.localViewOverrides.get(sheet);
    if (!localOverride) return persisted;
    return {
      showGridlines: localOverride.showGridlines ?? persisted.showGridlines,
      showFormulas: localOverride.showFormulas ?? persisted.showFormulas,
    };
  }

  setSheetShowGridlines(sheet: number, show: boolean, localOnly = false): boolean {
    if (localOnly) {
      const cur = this.getSheetViewFlags(sheet);
      const next = Boolean(show);
      if (cur.showGridlines === next) return false;
      const entry = this.localViewOverrides.get(sheet) ?? {};
      entry.showGridlines = next;
      this.localViewOverrides.set(sheet, entry);
      return true;
    }
    const entry = this.localViewOverrides.get(sheet);
    if (entry) {
      delete entry.showGridlines;
      if (entry.showFormulas === undefined) this.localViewOverrides.delete(sheet);
    }
    const engine = this.liveEngine();
    if (engine && typeof engine.set_sheet_show_gridlines === 'function') {
      return this.edit((e) => Boolean(e.set_sheet_show_gridlines!(sheet, show)), false);
    }
    const cur = this.fallbackViewFlags.get(sheet) ?? { showGridlines: true, showFormulas: false };
    const changed = cur.showGridlines !== show;
    this.fallbackViewFlags.set(sheet, { ...cur, showGridlines: show });
    if (changed) this.bumpContentVersion();
    return changed;
  }

  setSheetShowFormulas(sheet: number, show: boolean, localOnly = false): boolean {
    if (localOnly) {
      const cur = this.getSheetViewFlags(sheet);
      const next = Boolean(show);
      if (cur.showFormulas === next) return false;
      const entry = this.localViewOverrides.get(sheet) ?? {};
      entry.showFormulas = next;
      this.localViewOverrides.set(sheet, entry);
      return true;
    }
    const entry = this.localViewOverrides.get(sheet);
    if (entry) {
      delete entry.showFormulas;
      if (entry.showGridlines === undefined) this.localViewOverrides.delete(sheet);
    }
    const engine = this.liveEngine();
    if (engine && typeof engine.set_sheet_show_formulas === 'function') {
      return this.edit((e) => Boolean(e.set_sheet_show_formulas!(sheet, show)), false);
    }
    const cur = this.fallbackViewFlags.get(sheet) ?? { showGridlines: true, showFormulas: false };
    const changed = cur.showFormulas !== show;
    this.fallbackViewFlags.set(sheet, { ...cur, showFormulas: show });
    if (changed) this.bumpContentVersion();
    return changed;
  }

  flashFill(sheet: number, range: CellRange): FlashFillResult {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.flash_fill === 'function') {
      return this.edit(
        (e) => {
          const parsed = JSON.parse(
            e.flash_fill!(sheet, r.startRow, r.startCol, r.endRow, r.endCol),
          ) as FlashFillResult;
          if (parsed.appliedRange) {
            this.growGrid(e, sheet, parsed.appliedRange.endRow, parsed.appliedRange.endCol);
          }
          return parsed;
        },
        { filled: 0, pattern: '', appliedRange: null },
      );
    }
    const res = fallbackFlashFill(this, sheet, r);
    if (res.filled > 0) this.bumpContentVersion();
    return res;
  }

  trimWhitespace(sheet: number, range: CellRange): TrimWhitespaceResult {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.trim_whitespace === 'function') {
      return this.edit(
        (e) =>
          JSON.parse(
            e.trim_whitespace!(sheet, r.startRow, r.startCol, r.endRow, r.endCol),
          ) as TrimWhitespaceResult,
        { trimmedCells: 0 },
      );
    }
    const res = fallbackTrimWhitespace(this, sheet, r);
    if (res.trimmedCells > 0) this.bumpContentVersion();
    return res;
  }

  changeCase(sheet: number, range: CellRange, mode: ChangeCaseMode): ChangeCaseResult {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.change_case === 'function') {
      return this.edit(
        (e) =>
          JSON.parse(
            e.change_case!(sheet, r.startRow, r.startCol, r.endRow, r.endCol, mode),
          ) as ChangeCaseResult,
        { changedCells: 0 },
      );
    }
    const res = fallbackChangeCase(this, sheet, r, mode);
    if (res.changedCells > 0) this.bumpContentVersion();
    return res;
  }

  convertTextToNumbers(sheet: number, range: CellRange): ConvertTextToNumbersResult {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.convert_text_to_numbers === 'function') {
      return this.edit(
        (e) =>
          JSON.parse(
            e.convert_text_to_numbers!(sheet, r.startRow, r.startCol, r.endRow, r.endCol),
          ) as ConvertTextToNumbersResult,
        { convertedCells: 0 },
      );
    }
    const res = fallbackConvertTextToNumbers(this, sheet, r);
    if (res.convertedCells > 0) this.bumpContentVersion();
    return res;
  }

  removeBlankRows(sheet: number, range: CellRange): RemoveBlankRowsResult {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.remove_blank_rows === 'function') {
      return this.edit(
        (e) =>
          JSON.parse(
            e.remove_blank_rows!(sheet, r.startRow, r.startCol, r.endRow, r.endCol),
          ) as RemoveBlankRowsResult,
        { removedRows: 0 },
      );
    }
    const res = fallbackRemoveBlankRows(this, sheet, r);
    if (res.removedRows > 0) this.bumpContentVersion();
    return res;
  }

  randomizeRange(sheet: number, range: CellRange, seed?: number): RandomizeRangeResult {
    const r = normalizeRange(range);
    const actualSeed = (seed ?? ((Date.now() ^ 0x5f3759df) >>> 0)) >>> 0;
    const engine = this.engine;
    if (engine && typeof engine.randomize_range === 'function') {
      return this.edit(
        (e) =>
          JSON.parse(
            e.randomize_range!(sheet, r.startRow, r.startCol, r.endRow, r.endCol, actualSeed),
          ) as RandomizeRangeResult,
        { shuffledRows: 0 },
      );
    }
    const res = fallbackRandomizeRange(this, sheet, r, actualSeed);
    if (res.shuffledRows > 0) this.bumpContentVersion();
    return res;
  }

  inspectCleanupSuggestions(sheet: number, range: CellRange): CleanupSuggestions {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.inspect_cleanup_suggestions === 'function') {
      return JSON.parse(
        engine.inspect_cleanup_suggestions(sheet, r.startRow, r.startCol, r.endRow, r.endCol),
      ) as CleanupSuggestions;
    }
    return fallbackInspectCleanupSuggestions(this, sheet, r);
  }

  columnStats(sheet: number, col: number, startRow: number, endRow: number): ColumnStatsResult {
    const r1 = Math.min(startRow, endRow);
    const r2 = Math.max(startRow, endRow);
    const engine = this.engine;
    if (engine && typeof engine.column_stats === 'function') {
      return JSON.parse(engine.column_stats(sheet, col, r1, r2)) as ColumnStatsResult;
    }
    return fallbackColumnStats(this, sheet, col, r1, r2);
  }

  fillDown(sheet: number, range: CellRange): number {
    const engine = this.engine;
    const raw = normalizeRange(range);
    const r =
      engine && typeof engine.sheet_metrics === 'function' && typeof engine.used_bounds === 'function'
        ? this.clipToData(sheet, raw)
        : raw;
    if (engine && typeof engine.fill_down === 'function') {
      return this.edit((e) => {
        const filled = e.fill_down!(sheet, r.startRow, r.startCol, r.endRow, r.endCol);
        this.growGrid(e, sheet, r.endRow, r.endCol);
        return filled;
      }, 0);
    }
    const target: CellRange =
      r.startRow === r.endRow ? { ...r, startRow: Math.max(0, r.startRow - 1) } : r;
    if (target.endRow <= target.startRow) return 0;
    this.fillRange(sheet, { ...target, endRow: target.startRow }, target);
    return (target.endRow - target.startRow) * (target.endCol - target.startCol + 1);
  }

  fillRight(sheet: number, range: CellRange): number {
    const engine = this.engine;
    const raw = normalizeRange(range);
    const r =
      engine && typeof engine.sheet_metrics === 'function' && typeof engine.used_bounds === 'function'
        ? this.clipToData(sheet, raw)
        : raw;
    if (engine && typeof engine.fill_right === 'function') {
      return this.edit((e) => {
        const filled = e.fill_right!(sheet, r.startRow, r.startCol, r.endRow, r.endCol);
        this.growGrid(e, sheet, r.endRow, r.endCol);
        return filled;
      }, 0);
    }
    const target: CellRange =
      r.startCol === r.endCol ? { ...r, startCol: Math.max(0, r.startCol - 1) } : r;
    if (target.endCol <= target.startCol) return 0;
    this.fillRange(sheet, { ...target, endCol: target.startCol }, target);
    return (target.endRow - target.startRow + 1) * (target.endCol - target.startCol);
  }

  listFilterViews(sheet: number): readonly LocalFilterView[] {
    const engine = this.engine;
    if (engine && typeof engine.list_filter_views === 'function') {
      return JSON.parse(engine.list_filter_views(sheet)) as LocalFilterView[];
    }
    const state = this.fallbackFilterViews.get(sheet);
    if (!state) return [];
    return state.views.map((v) => ({
      id: v.id,
      name: v.name,
      active: state.activeId === v.id,
      criteriaCount: v.criteriaCount,
      hiddenCount: v.hiddenCount,
    }));
  }

  saveLocalFilterView(
    sheet: number,
    name: string,
    range: CellRange,
    criteriaJson: string,
  ): LocalFilterView {
    const r = normalizeRange(range);
    const engine = this.engine;
    if (engine && typeof engine.save_local_filter_view === 'function') {
      const view = JSON.parse(
        engine.save_local_filter_view(sheet, name, r.startRow, r.startCol, r.endRow, r.endCol, criteriaJson),
      ) as LocalFilterView;
      this.bumpContentVersion();
      return view;
    }
    let state = this.fallbackFilterViews.get(sheet);
    if (!state) {
      state = { activeId: null, views: [] };
      this.fallbackFilterViews.set(sheet, state);
    }
    const criteria = parseFilterViewCriteria(criteriaJson);
    const id = `fv-${Date.now()}-${state.views.length + 1}`;
    const entry = {
      id,
      name: name.trim() || `Filter View ${state.views.length + 1}`,
      range: r,
      criteriaJson,
      criteriaCount: criteria.length,
      hiddenCount: 0,
    };
    state.views.push(entry);
    this.bumpContentVersion();
    return {
      id: entry.id,
      name: entry.name,
      active: false,
      criteriaCount: entry.criteriaCount,
      hiddenCount: entry.hiddenCount,
    };
  }

  applyLocalFilterView(sheet: number, viewId: string): boolean {
    const engine = this.engine;
    if (engine && typeof engine.apply_local_filter_view === 'function') {
      const ok = Boolean(engine.apply_local_filter_view(sheet, viewId));
      if (ok) this.bumpContentVersion();
      return ok;
    }
    const state = this.fallbackFilterViews.get(sheet);
    if (!state || !state.views.some((v) => v.id === viewId)) return false;
    state.activeId = viewId;
    this.bumpContentVersion();
    return true;
  }

  exitLocalFilterView(sheet: number): boolean {
    const engine = this.engine;
    if (engine && typeof engine.exit_local_filter_view === 'function') {
      const ok = Boolean(engine.exit_local_filter_view(sheet));
      if (ok) this.bumpContentVersion();
      return ok;
    }
    const state = this.fallbackFilterViews.get(sheet);
    if (!state || state.activeId === null) return false;
    state.activeId = null;
    this.bumpContentVersion();
    return true;
  }

  deleteLocalFilterView(sheet: number, viewId: string): boolean {
    const engine = this.engine;
    if (engine && typeof engine.delete_local_filter_view === 'function') {
      const ok = Boolean(engine.delete_local_filter_view(sheet, viewId));
      if (ok) this.bumpContentVersion();
      return ok;
    }
    const state = this.fallbackFilterViews.get(sheet);
    if (!state) return false;
    const before = state.views.length;
    state.views = state.views.filter((v) => v.id !== viewId);
    if (state.activeId === viewId) state.activeId = null;
    const removed = state.views.length < before;
    if (removed) this.bumpContentVersion();
    return removed;
  }

  /* ------------------------------------------------------------------------
   * Drawings, Media & Formula Cache Status
   * ------------------------------------------------------------------------ */

  getSheetDrawings(sheet: number): readonly SheetDrawingItem[] {
    const engine = this.liveEngine();
    if (!engine || typeof engine.get_sheet_drawings_json !== 'function') {
      return [];
    }
    return this.cached(`drawings:${sheet}`, () => {
      try {
        const raw = engine.get_sheet_drawings_json!(sheet);
        if (!raw || raw === '[]') return [];
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? (parsed as SheetDrawingItem[]) : [];
      } catch {
        return [];
      }
    });
  }

  placeDrawing(sheet: number, id: number, rect: DrawingRect | null, nowMs = Date.now()): void {
    const to = Float64Array.from(rect ? [rect.x, rect.y, rect.w, rect.h] : []);
    this.edit((e) => e.place_drawing?.(sheet, id, to, nowMs), undefined);
  }

  getChart(sheet: number, id: number): string {
    const engine = this.liveEngine();
    return this.cached(`chart:${sheet}:${id}`, () => engine?.chart_json?.(sheet, id) ?? '');
  }

  chartValues(sheet: number, formulas: readonly string[]): string {
    return this.liveEngine()?.chart_values?.(sheet, [...formulas]) ?? '[]';
  }

  formatValues(code: string, values: readonly number[]): readonly string[] {
    return this.liveEngine()?.format_values?.(code, Float64Array.from(values)) ?? values.map(String);
  }

  setChart(sheet: number, id: number | null, xml: string, rect: DrawingRect | null = null, nowMs = Date.now()): number {
    const at = Float64Array.from(rect ? [rect.x, rect.y, rect.w, rect.h] : []);
    return this.edit((e) => e.set_chart?.(sheet, id ?? 0, at, xml, nowMs) ?? -1, -1);
  }

  getMediaAsset(mediaId: number): MediaAsset | null {
    const engine = this.liveEngine();
    if (!engine || typeof engine.get_media_bytes !== 'function') {
      return null;
    }
    const bytes = engine.get_media_bytes(mediaId);
    if (!bytes) {
      return null;
    }
    const mime =
      (typeof engine.get_media_mime === 'function' ? engine.get_media_mime(mediaId) : undefined) ??
      'application/octet-stream';
    return { bytes, mime };
  }

  hasUncachedFormulas(): boolean {
    return Boolean(this.liveEngine()?.has_uncached_formulas?.());
  }

  /* ------------------------------------------------------------------------
   * Printing
   * ------------------------------------------------------------------------ */

  getLayoutGeometryEpoch(sheet: number): number {
    const engine = this.liveEngine();
    if (!engine) return 0;
    if (typeof engine.layout_geometry_epoch === 'function') {
      return engine.layout_geometry_epoch(sheet);
    }
    return this.fallbackLayoutGeometryEpoch;
  }

  countNonEmptyInRange(
    sheet: number,
    range: CellRange,
  ): { readonly nonEmptyCount: number; readonly topLeftNonEmpty: boolean; readonly firstNonEmptyText: string | null } {
    const norm = normalizeRange(range);
    const engine = this.liveEngine();
    if (!engine) {
      return { nonEmptyCount: 0, topLeftNonEmpty: false, firstNonEmptyText: null };
    }
    const topLeftSnap = this.getCellSnapshot(sheet, norm.startRow, norm.startCol);
    const topLeftNonEmpty = topLeftSnap.valueKind !== 'empty' || Boolean(topLeftSnap.formula);
    if (typeof engine.count_non_empty_in_range === 'function') {
      const nonEmptyCount = engine.count_non_empty_in_range(sheet, flattenRange(norm));
      let firstNonEmptyText: string | null = topLeftNonEmpty ? topLeftSnap.rawInput || topLeftSnap.displayText : null;
      if (!firstNonEmptyText && nonEmptyCount > 0) {
        const used = engine.used_bounds(sheet);
        const rEnd = Math.min(norm.endRow, used[2] ?? norm.endRow);
        const cEnd = Math.min(norm.endCol, used[3] ?? norm.endCol);
        outer: for (let r = norm.startRow; r <= rEnd; r++) {
          for (let c = norm.startCol; c <= cEnd; c++) {
            const s = this.getCellSnapshot(sheet, r, c);
            if (s.valueKind !== 'empty' || s.formula) {
              firstNonEmptyText = s.rawInput || s.displayText;
              break outer;
            }
          }
        }
      }
      return { nonEmptyCount, topLeftNonEmpty, firstNonEmptyText };
    }
    const used = engine.used_bounds(sheet);
    if ((used.length >= 5 && used[4] === 0)) {
      return { nonEmptyCount: 0, topLeftNonEmpty: false, firstNonEmptyText: null };
    }
    const rStart = Math.max(norm.startRow, used[0] ?? 0);
    const cStart = Math.max(norm.startCol, used[1] ?? 0);
    const rEnd = Math.min(norm.endRow, used[2] ?? norm.endRow);
    const cEnd = Math.min(norm.endCol, used[3] ?? norm.endCol);
    let nonEmptyCount = 0;
    let firstNonEmptyText: string | null = null;
    for (let r = rStart; r <= rEnd; r++) {
      for (let c = cStart; c <= cEnd; c++) {
        const s = this.getCellSnapshot(sheet, r, c);
        if (s.valueKind !== 'empty' || s.formula) {
          nonEmptyCount++;
          if (firstNonEmptyText === null) {
            firstNonEmptyText = s.rawInput || s.displayText;
          }
          if (nonEmptyCount >= 2 && firstNonEmptyText !== null) {
            return { nonEmptyCount, topLeftNonEmpty, firstNonEmptyText };
          }
        }
      }
    }
    return { nonEmptyCount, topLeftNonEmpty, firstNonEmptyText };
  }

  getSheetPageSetup(sheet: number): PrintPageSetup {
    const engine = this.liveEngine();
    if (!engine || typeof engine.get_sheet_page_setup_json !== 'function') {
      return this.blank.getSheetPageSetup(sheet);
    }
    return this.cached(`page-setup:${sheet}`, () => {
      try {
        return parseWasmPageSetupJson(engine.get_sheet_page_setup_json!(sheet), this.localeId);
      } catch {
        return { ...DEFAULT_PRINT_PAGE_SETUP };
      }
    });
  }

  setSheetPageSetup(sheet: number, patch: Partial<PrintPageSetup>, nowMs = Date.now()): void {
    this.blank.setSheetPageSetup(sheet, patch, nowMs);
    const payload: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(patch)) {
      if (v === undefined) continue;
      if (k === 'customWidthMm') {
        payload['customPaperWidthMm'] = v;
      } else if (k === 'customHeightMm') {
        payload['customPaperHeightMm'] = v;
      } else if (k === 'printArea') {
        payload['printArea'] = patch.printArea ? flattenRange(patch.printArea) : null;
      } else {
        payload[k] = v;
      }
    }
    if (Object.keys(payload).length === 0) return;
    const json = JSON.stringify(payload);
    this.edit((e) => {
      e.set_sheet_page_setup_json?.(sheet, json, nowMs);
    }, undefined);
  }

  // hygiene-ignore: HYG-DUP-FUNC -- cài đặt phương thức giao diện SheetBackend.computePrintPlan
  computePrintPlan(sheet: number, override?: PrintRenderOverride): PrintPlanSummary {
    const engine = this.liveEngine();
    if (!engine || typeof engine.compute_print_plan_json !== 'function') {
      return this.blank.computePrintPlan(sheet, override);
    }
    const overrideJson = this.serializePrintOverrideJson(override);
    try {
      const parsed = JSON.parse(engine.compute_print_plan_json(sheet, overrideJson)) as Record<string, unknown>;
      const totalPages = Math.max(1, Math.trunc(Number(parsed['totalPages'] ?? 1)));
      const rawTotalPages = Math.max(0, Math.trunc(Number(parsed['rawTotalPages'] ?? totalPages)));
      return {
        totalPages,
        rawTotalPages,
        scale: Number(parsed['scale'] ?? 1) || 1,
        paperWidthMm: Number(parsed['paperWidthMm'] ?? 210) || 210,
        paperHeightMm: Number(parsed['paperHeightMm'] ?? 297) || 297,
        printableWidthPx: Number(parsed['printableWidthPx'] ?? 659.3) || 659.3,
        printableHeightPx: Number(parsed['printableHeightPx'] ?? 978.5) || 978.5,
        printArea: parseTupleRange(parsed['printArea']),
        explicitPrintArea: parseTupleRange(parsed['explicitPrintArea']),
        rowBreaks: numberList(parsed['rowBreaks']),
        colBreaks: numberList(parsed['colBreaks']),
        manualRowBreaks: numberList(parsed['manualRowBreaks']),
        manualColBreaks: numberList(parsed['manualColBreaks']),
      };
    } catch {
      return EMPTY_PRINT_PLAN_SUMMARY;
    }
  }

  renderPrintPagesHtml(
    sheet: number,
    startPage: number,
    endPage: number,
    workbookTitle = 'RSpreadsheet',
    override?: PrintRenderOverride,
  ): string {
    const engine = this.liveEngine();
    if (!engine || typeof engine.render_print_pages_html !== 'function') {
      return (
        this.blank.renderPrintPagesHtml?.(sheet, startPage, endPage, workbookTitle, override) ?? ''
      );
    }
    this.syncEngineTimezone(engine, this.clockProvider());
    const overrideJson = this.serializePrintOverrideJson(override);
    return engine.render_print_pages_html(
      sheet,
      Math.max(1, Math.trunc(startPage)),
      Math.max(0, Math.trunc(endPage)),
      workbookTitle,
      overrideJson,
    );
  }

  private serializePrintOverrideJson(override?: PrintRenderOverride): string {
    if (!override) return '{}';
    const payload: Record<string, unknown> = { ...override };
    if ('printArea' in override) {
      payload['printArea'] = override.printArea ? flattenRange(override.printArea) : null;
    }
    if ('selectionRange' in override) {
      payload['selectionRange'] = override.selectionRange
        ? flattenRange(override.selectionRange)
        : null;
    }
    return JSON.stringify(payload);
  }

  getPrintSheetSnapshot(sheet: number, workbookTitle = 'RSpreadsheet'): PrintSheetSnapshot {
    const used = this.liveEngine()?.used_bounds(sheet) ?? [];
    const merges = this.listMergedRegions(sheet);
    const drawings = this.getSheetDrawings(sheet);
    let endRow = Math.max(used[2] ?? 0, ...merges.map((m) => m.endRow));
    let endCol = Math.max(used[3] ?? 0, ...merges.map((m) => m.endCol));
    for (const d of drawings) {
      if (d.hidden) continue;
      const dr = d.toRow ?? d.fromRow;
      const dc = d.toCol ?? d.fromCol;
      if (dr > endRow && dr < EXCEL_MAX_ROWS) endRow = dr;
      if (dc > endCol && dc < EXCEL_MAX_COLS) endCol = dc;
    }
    const rowHeightsPx = Array.from({ length: endRow + 1 }, (_, r) => this.getRowHeightPx(sheet, r));
    const colWidthsPx = Array.from({ length: endCol + 1 }, (_, c) => this.getColWidthPx(sheet, c));
    const hiddenRows = new Set<number>();
    for (let r = 0; r <= endRow; r++) if (this.isRowHidden(sheet, r)) hiddenRows.add(r);
    const hiddenCols = new Set<number>();
    for (let c = 0; c <= endCol; c++) if (this.isColHidden(sheet, c)) hiddenCols.add(c);
    const cache = new Map<number, CellSnapshot>();
    return {
      workbookTitle,
      sheetName: this.listSheets()[sheet]?.name ?? '',
      usedEndRow: endRow,
      usedEndCol: endCol,
      rowHeightsPx,
      colWidthsPx,
      hiddenRows,
      hiddenCols,
      merges,
      drawings,
      getMediaAsset: (id) => this.getMediaAsset(id),
      getCell: (row, col) => {
        const key = row * EXCEL_MAX_COLS + col;
        let s = cache.get(key);
        if (!s) {
          if (cache.size >= 4096) cache.clear();
          s = this.getCellSnapshot(sheet, row, col);
          cache.set(key, s);
        }
        return { row, col, displayText: s.displayText, valueKind: s.valueKind, rawValue: s.rawValue, ...(s.style.checkbox ? { checkbox: true } : {}), style: s.style };
      },
    };
  }
}


export interface HostIpcCommand {
  readonly cmd: string;
  readonly payload?: Readonly<Record<string, unknown>>;
}

export interface HostSharedBufferTransport {
  /** Sends a synchronous or fire-and-forget mutation/viewport request to the native Rust/C# host. */
  postCommand(command: HostIpcCommand): void;
  /** Optional request/response IPC for binary exports (save_xlsx / save_csv / load_bytes). */
  invokeBinary?(command: HostIpcCommand, bytes?: Uint8Array): Promise<Uint8Array>;
  /**
   * Returns the latest zero-copy `RSF1` frame slice inside WebView2 `SharedBuffer`
   * (`CreateSharedBuffer` + `PostSharedBufferToScript`).
   */
  getSharedFrameSlice?(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): { readonly buffer: ArrayBufferLike; readonly byteOffset: number; readonly byteLength: number } | null;
}

export class RemoteHostBackendAdapter implements SheetBackend {
  readonly kind = 'remote-host' as const;

  private readonly transport: HostSharedBufferTransport;
  private sharedBuffer: ArrayBufferLike | null = null;
  private sharedOffset = 0;
  private sharedByteLength = 0;
  private sharedBufferVersion = 0;
  private readonly fallback: StandaloneLightBackend;
  readonly subscribeEdits = reportEdits(this);

  constructor(transport: HostSharedBufferTransport, localeId: SupportedLocaleId = 'vi-VN') {
    this.transport = transport;
    this.fallback = new StandaloneLightBackend({ localeId });
  }

  /** Attaches or updates the WebView2 SharedBuffer received from `sharedbufferreceived`. */
  attachSharedBuffer(buffer: ArrayBufferLike, byteOffset = 0, byteLength?: number): void {
    const len = byteLength ?? buffer.byteLength - byteOffset;
    if (byteOffset < 0 || len < 0 || byteOffset + len > buffer.byteLength) {
      throw new RangeError(
        `SharedBuffer slice (${byteOffset}..${byteOffset + len}) exceeds buffer length (${buffer.byteLength}).`,
      );
    }
    this.sharedBuffer = buffer;
    this.sharedOffset = byteOffset;
    this.sharedByteLength = len;
    this.sharedBufferVersion++;
  }

  async loadBytes(bytes: Uint8Array, recalculate = false): Promise<void> {
    if (this.transport.invokeBinary) {
      await this.transport.invokeBinary({ cmd: 'load_bytes', payload: { recalculate } }, bytes);
      this.sharedBufferVersion++;
      return;
    }
    this.transport.postCommand({ cmd: 'load_bytes', payload: { byteLength: bytes.byteLength, recalculate } });
    await this.fallback.loadBytes(bytes, recalculate);
    this.sharedBufferVersion++;
  }

  async saveXlsx(): Promise<Uint8Array> {
    if (this.transport.invokeBinary) {
      return this.transport.invokeBinary({ cmd: 'save_xlsx' });
    }
    return this.fallback.saveXlsx();
  }

  async saveCsv(sheetIdx: number, delimiter = 0x2c, utf8Bom = true): Promise<Uint8Array> {
    if (this.transport.invokeBinary) {
      return this.transport.invokeBinary({
        cmd: 'save_csv',
        payload: { sheetIdx, delimiter, utf8Bom },
      });
    }
    return this.fallback.saveCsv(sheetIdx, delimiter, utf8Bom);
  }

  setCellInput(sheet: number, row: number, col: number, input: string, nowMs = Date.now()): void {
    this.transport.postCommand({
      cmd: 'set_cell_input',
      payload: { sheet, row, col, input, nowMs },
    });
    this.fallback.setCellInput(sheet, row, col, input, nowMs);
  }

  applyBatchTsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs = Date.now(),
  ): void {
    this.transport.postCommand({
      cmd: 'apply_batch_tsv',
      payload: { sheet, startRow, startCol, tsv, nowMs },
    });
    this.fallback.applyBatchTsv(sheet, startRow, startCol, tsv, nowMs);
  }

  insertRows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.transport.postCommand({ cmd: 'insert_rows', payload: { sheet, atRow, count, nowMs } });
    this.fallback.insertRows(sheet, atRow, count, nowMs);
  }

  deleteRows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.transport.postCommand({ cmd: 'delete_rows', payload: { sheet, atRow, count, nowMs } });
    this.fallback.deleteRows(sheet, atRow, count, nowMs);
  }

  insertCols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.transport.postCommand({ cmd: 'insert_cols', payload: { sheet, atCol, count, nowMs } });
    this.fallback.insertCols(sheet, atCol, count, nowMs);
  }

  deleteCols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.transport.postCommand({ cmd: 'delete_cols', payload: { sheet, atCol, count, nowMs } });
    this.fallback.deleteCols(sheet, atCol, count, nowMs);
  }

  setThemeTokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void {
    this.transport.postCommand({
      cmd: 'set_theme_tokens',
      payload: { darkMode, cellBack, cellText, gridLine },
    });
    this.fallback.setThemeTokens(darkMode, cellBack, cellText, gridLine);
  }

  renderViewportFrame(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): Uint8Array {
    if (this.transport.getSharedFrameSlice) {
      const slice = this.transport.getSharedFrameSlice(sheet, scrollX, scrollY, vw, vh, dpr);
      if (slice && slice.byteLength >= 32) {
        return new Uint8Array(slice.buffer, slice.byteOffset, slice.byteLength);
      }
    }
    this.transport.postCommand({
      cmd: 'render_viewport',
      payload: { sheet, scrollX, scrollY, vw, vh, dpr },
    });
    if (this.sharedBuffer && this.sharedByteLength >= 32) {
      return new Uint8Array(this.sharedBuffer, this.sharedOffset, this.sharedByteLength);
    }
    return this.fallback.renderViewportFrame(sheet, scrollX, scrollY, vw, vh, dpr);
  }

  undo(nowMs = Date.now()): boolean {
    this.transport.postCommand({ cmd: 'undo', payload: { nowMs } });
    return this.fallback.undo(nowMs);
  }

  redo(nowMs = Date.now()): boolean {
    this.transport.postCommand({ cmd: 'redo', payload: { nowMs } });
    return this.fallback.redo(nowMs);
  }

  collabStateVector(): Uint8Array {
    return this.fallback.collabStateVector();
  }
  collabExportDelta(remoteSv: Uint8Array): Uint8Array {
    return this.fallback.collabExportDelta(remoteSv);
  }
  collabImportDelta(delta: Uint8Array, nowMs = Date.now()): number {
    this.transport.postCommand({
      cmd: 'collab_import_delta',
      payload: { byteLength: delta.byteLength, nowMs },
    });
    return this.fallback.collabImportDelta(delta, nowMs);
  }
  collabJoin(
    peerId: number,
    workbook: Uint8Array | null,
    nowMs = Date.now(),
    roomTimezoneOffsetMinutes = 0,
  ): void {
    this.transport.postCommand({
      cmd: 'collab_join',
      payload: { peerId, nowMs, roomTimezoneOffsetMinutes },
    });
    this.fallback.collabJoin(peerId, workbook, nowMs, roomTimezoneOffsetMinutes);
  }
  setRoomTimezoneOffsetMinutes(offsetMinutes: number, nowMs = Date.now()): void {
    this.transport.postCommand({
      cmd: 'set_room_timezone',
      payload: { offsetMinutes, nowMs },
    });
    this.fallback.setRoomTimezoneOffsetMinutes?.(offsetMinutes, nowMs);
  }
  collabLeave(): void {
    this.transport.postCommand({ cmd: 'collab_leave', payload: {} });
    this.fallback.collabLeave();
  }

  setDisplayMode(mode: GridDisplayMode): void {
    this.fallback.setDisplayMode(mode);
  }
  getDisplayMode(): GridDisplayMode {
    return this.fallback.getDisplayMode();
  }
  setLocale(localeId: SupportedLocaleId): void {
    this.fallback.setLocale(localeId);
  }
  getLocale(): SupportedLocaleId {
    return this.fallback.getLocale();
  }
  attachPluginRegistry(registry: PluginRegistry | null): void {
    this.fallback.attachPluginRegistry(registry);
  }
  getActiveSheetIndex(): number {
    return this.fallback.getActiveSheetIndex();
  }
  setActiveSheetIndex(index: number): void {
    this.transport.postCommand({ cmd: 'set_active_sheet', payload: { index } });
    this.fallback.setActiveSheetIndex(index);
  }
  listSheets(): readonly SheetTabInfo[] {
    return this.fallback.listSheets();
  }
  addSheet(name?: string): number {
    const idx = this.fallback.addSheet(name);
    this.transport.postCommand({ cmd: 'add_sheet', payload: { name, index: idx } });
    return idx;
  }
  renameSheet(sheet: number, newName: string): void {
    this.transport.postCommand({ cmd: 'rename_sheet', payload: { sheet, newName } });
    this.fallback.renameSheet(sheet, newName);
  }
  deleteSheet(sheet: number): boolean {
    const ok = this.fallback.deleteSheet(sheet);
    if (ok) this.transport.postCommand({ cmd: 'delete_sheet', payload: { sheet } });
    return ok;
  }
  removeSheet(sheet: number): boolean {
    return this.deleteSheet(sheet);
  }
  subscribeSheetChanges(listener: (event: BackendSheetChangeNotification) => void): () => void {
    return this.fallback.subscribeSheetChanges(listener);
  }
  getSheetMetrics(sheet: number): SheetLayoutMetrics {
    return this.fallback.getSheetMetrics(sheet);
  }

  getLastUsedCell(sheet: number): CellCoord {
    return this.fallback.getLastUsedCell(sheet);
  }
  getUsedVisualBounds(sheet: number): CellRange | null {
    return this.fallback.getUsedVisualBounds(sheet);
  }
  getRowOffsetPx(sheet: number, row: number): number {
    return this.fallback.getRowOffsetPx(sheet, row);
  }
  getRowHeightPx(sheet: number, row: number): number {
    return this.fallback.getRowHeightPx(sheet, row);
  }
  getColOffsetPx(sheet: number, col: number): number {
    return this.fallback.getColOffsetPx(sheet, col);
  }
  getColWidthPx(sheet: number, col: number): number {
    return this.fallback.getColWidthPx(sheet, col);
  }
  isRowHidden(sheet: number, row: number): boolean {
    return this.fallback.isRowHidden(sheet, row);
  }
  isColHidden(sheet: number, col: number): boolean {
    return this.fallback.isColHidden(sheet, col);
  }
  rowAtContentY(sheet: number, contentY: number): { readonly row: number; readonly offsetPx: number } {
    return this.fallback.rowAtContentY(sheet, contentY);
  }
  colAtContentX(sheet: number, contentX: number): { readonly col: number; readonly offsetPx: number } {
    return this.fallback.colAtContentX(sheet, contentX);
  }
  setRowHeight(sheet: number, row: number, heightPx: number): void {
    this.transport.postCommand({ cmd: 'set_row_height', payload: { sheet, row, heightPx } });
    this.fallback.setRowHeight(sheet, row, heightPx);
  }
  setColWidth(sheet: number, col: number, widthPx: number): void {
    this.transport.postCommand({ cmd: 'set_col_width', payload: { sheet, col, widthPx } });
    this.fallback.setColWidth(sheet, col, widthPx);
  }
  previewRowHeight(sheet: number, row: number, heightPx: number): void {
    this.transport.postCommand({ cmd: 'preview_row_height', payload: { sheet, row, heightPx } });
    this.fallback.previewRowHeight(sheet, row, heightPx);
  }
  previewColWidth(sheet: number, col: number, widthPx: number): void {
    this.transport.postCommand({ cmd: 'preview_col_width', payload: { sheet, col, widthPx } });
    this.fallback.previewColWidth(sheet, col, widthPx);
  }
  batch(edits: () => void): void {
    this.transport.postCommand({ cmd: 'begin_edit_group' });
    try {
      this.fallback.batch(edits);
    } finally {
      this.transport.postCommand({ cmd: 'end_edit_group' });
    }
  }
  fillRange(sheet: number, source: CellRange, target: CellRange, nowMs?: number): void {
    this.transport.postCommand({ cmd: 'fill_range', payload: { sheet, source, target, nowMs } });
    this.fallback.fillRange(sheet, source, target, nowMs);
  }
  autoFitColumn(sheet: number, col: number): number {
    const w = this.fallback.autoFitColumn(sheet, col);
    this.transport.postCommand({ cmd: 'set_col_width', payload: { sheet, col, widthPx: w } });
    return w;
  }
  setFreezePanes(sheet: number, frozenRows: number, frozenCols: number): void {
    this.transport.postCommand({
      cmd: 'set_freeze_panes',
      payload: { sheet, frozenRows, frozenCols },
    });
    this.fallback.setFreezePanes(sheet, frozenRows, frozenCols);
  }
  getCellSnapshot(sheet: number, row: number, col: number): CellSnapshot {
    return this.fallback.getCellSnapshot(sheet, row, col);
  }
  clearRangeContents(sheet: number, range: CellRange, nowMs?: number): void {
    this.transport.postCommand({ cmd: 'clear_range', payload: { sheet, range, nowMs } });
    this.fallback.clearRangeContents(sheet, range, nowMs);
  }
  setRangeStyle(sheet: number, range: CellRange, patch: CellStylePatch, nowMs?: number): void {
    this.transport.postCommand({ cmd: 'set_range_style', payload: { sheet, range, patch, nowMs } });
    this.fallback.setRangeStyle(sheet, range, patch, nowMs);
  }
  setCellComment(sheet: number, row: number, col: number, comment: string | null): void {
    this.transport.postCommand({ cmd: 'set_cell_comment', payload: { sheet, row, col, comment } });
    this.fallback.setCellComment(sheet, row, col, comment);
  }
  mergeRange(sheet: number, range: CellRange): boolean {
    const ok = this.fallback.mergeRange(sheet, range);
    if (ok) this.transport.postCommand({ cmd: 'merge_range', payload: { sheet, range } });
    return ok;
  }
  unmergeRange(sheet: number, range: CellRange): boolean {
    const ok = this.fallback.unmergeRange(sheet, range);
    if (ok) this.transport.postCommand({ cmd: 'unmerge_range', payload: { sheet, range } });
    return ok;
  }
  getMergedRegionAt(sheet: number, row: number, col: number): CellRange | null {
    return this.fallback.getMergedRegionAt(sheet, row, col);
  }
  listMergedRegions(sheet: number): readonly CellRange[] {
    return this.fallback.listMergedRegions(sheet);
  }
  getSelectionAggregates(sheet: number, ranges: readonly CellRange[]): SelectionAggregates {
    return this.fallback.getSelectionAggregates(sheet, ranges);
  }
  getClipboardBlock(sheet: number, range: CellRange): ClipboardGridBlock {
    return this.fallback.getClipboardBlock(sheet, range);
  }
  applyParsedClipboard(
    sheet: number,
    startRow: number,
    startCol: number,
    parsed: ParsedClipboardGrid,
    nowMs?: number,
  ): CellRange {
    this.transport.postCommand({
      cmd: 'apply_clipboard',
      payload: { sheet, startRow, startCol, parsed, nowMs },
    });
    return this.fallback.applyParsedClipboard(sheet, startRow, startCol, parsed, nowMs);
  }
  setAutoFilterRange(sheet: number, range: CellRange | null): void {
    this.transport.postCommand({ cmd: 'set_auto_filter', payload: { sheet, range } });
    this.fallback.setAutoFilterRange(sheet, range);
  }
  getAutoFilterRange(sheet: number): CellRange | null {
    return this.fallback.getAutoFilterRange(sheet);
  }
  getColumnDistinctValues(sheet: number, col: number): readonly FilterValueEntry[] {
    return this.fallback.getColumnDistinctValues(sheet, col);
  }
  getColumnColors(sheet: number, col: number): ColumnColorOptions {
    return this.fallback.getColumnColors(sheet, col);
  }
  applyColumnFilter(sheet: number, col: number, allowedValues: ReadonlySet<string> | null): void {
    this.transport.postCommand({
      cmd: 'filter_column',
      payload: { sheet, col, allowedValues: allowedValues && [...allowedValues] },
    });
    this.fallback.applyColumnFilter(sheet, col, allowedValues);
  }
  setFilterColor(sheet: number, col: number, cellColor: boolean, color: string | null): void {
    this.transport.postCommand({
      cmd: 'set_filter_color',
      payload: { sheet, col, cellColor, color },
    });
    this.fallback.setFilterColor(sheet, col, cellColor, color);
  }
  isColumnFiltered(sheet: number, col: number): boolean {
    return this.fallback.isColumnFiltered(sheet, col);
  }
  getColumnSortOrder(sheet: number, col: number): 'asc' | 'desc' | null {
    return this.fallback.getColumnSortOrder(sheet, col);
  }
  sortColumn(sheet: number, col: number, direction: 'asc' | 'desc'): void {
    this.transport.postCommand({ cmd: 'sort_column', payload: { sheet, col, direction } });
    this.fallback.sortColumn(sheet, col, direction);
  }
  findMatches(
    sheet: number,
    query: string,
    matchCase?: boolean,
    matchEntireCell?: boolean,
  ): readonly CellCoord[] {
    return this.fallback.findMatches(sheet, query, matchCase, matchEntireCell);
  }
  replaceMatches(
    sheet: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase?: boolean,
    matchEntireCell?: boolean,
  ): number {
    this.transport.postCommand({
      cmd: 'replace',
      payload: { sheet, query, replacement, all, target, matchCase, matchEntireCell },
    });
    return this.fallback.replaceMatches(
      sheet,
      query,
      replacement,
      all,
      target,
      matchCase,
      matchEntireCell,
    );
  }
  setSelectionState(state: SelectionRenderState): void {
    this.fallback.setSelectionState(state);
  }
  setPeerPresences(peers: readonly SyncPeerPresence[]): void {
    this.fallback.setPeerPresences(peers);
  }
  setFindHighlights(state: FindMatchState): void {
    this.fallback.setFindHighlights(state);
  }
  getContentVersion(): number | undefined {
    if (this.transport.getSharedFrameSlice) {
      return undefined;
    }
    return this.fallback.getContentVersion() + this.sharedBufferVersion;
  }
  getOverlayState(): BackendOverlayState {
    return this.fallback.getOverlayState();
  }
  getPrintSheetSnapshot(sheet: number, workbookTitle?: string): PrintSheetSnapshot {
    return this.fallback.getPrintSheetSnapshot(sheet, workbookTitle);
  }
  getSheetPageSetup(sheet: number): PrintPageSetup {
    return this.fallback.getSheetPageSetup?.(sheet) ?? { ...DEFAULT_PRINT_PAGE_SETUP };
  }
  setSheetPageSetup(sheet: number, patch: Partial<PrintPageSetup>, nowMs?: number): void {
    this.transport.postCommand({ cmd: 'set_sheet_page_setup', payload: { sheet, patch, nowMs } });
    this.fallback.setSheetPageSetup?.(sheet, patch, nowMs);
  }
  // hygiene-ignore: HYG-DUP-FUNC -- cài đặt phương thức giao diện SheetBackend.computePrintPlan
  computePrintPlan(sheet: number, override?: PrintRenderOverride): PrintPlanSummary {
    return this.fallback.computePrintPlan!(sheet, override);
  }
  renderPrintPagesHtml(
    sheet: number,
    startPage: number,
    endPage: number,
    workbookTitle?: string,
    override?: PrintRenderOverride,
  ): string {
    return this.fallback.renderPrintPagesHtml!(sheet, startPage, endPage, workbookTitle, override);
  }
  getSheetDrawings(sheet: number): readonly SheetDrawingItem[] {
    return this.fallback.getSheetDrawings(sheet);
  }
  getMediaAsset(mediaId: number): MediaAsset | null {
    return this.fallback.getMediaAsset(mediaId);
  }
  hasUncachedFormulas(): boolean {
    return this.fallback.hasUncachedFormulas();
  }

  getSheetViewFlags(sheet: number): SheetViewFlags {
    return this.fallback.getSheetViewFlags(sheet);
  }
  setSheetShowGridlines(sheet: number, show: boolean, localOnly = false): boolean {
    if (!localOnly) {
      this.transport.postCommand({ cmd: 'set_sheet_show_gridlines', payload: { sheet, show } });
    }
    return this.fallback.setSheetShowGridlines(sheet, show, localOnly);
  }
  setSheetShowFormulas(sheet: number, show: boolean, localOnly = false): boolean {
    if (!localOnly) {
      this.transport.postCommand({ cmd: 'set_sheet_show_formulas', payload: { sheet, show } });
    }
    return this.fallback.setSheetShowFormulas(sheet, show, localOnly);
  }
  getPersistedSheetViewFlags(sheet: number): SheetViewFlags {
    return this.fallback.getPersistedSheetViewFlags(sheet);
  }
  flashFill(sheet: number, range: CellRange): FlashFillResult {
    this.transport.postCommand({ cmd: 'flash_fill', payload: { sheet, range } });
    return this.fallback.flashFill(sheet, range);
  }
  trimWhitespace(sheet: number, range: CellRange): TrimWhitespaceResult {
    this.transport.postCommand({ cmd: 'trim_whitespace', payload: { sheet, range } });
    return this.fallback.trimWhitespace(sheet, range);
  }
  changeCase(sheet: number, range: CellRange, mode: ChangeCaseMode): ChangeCaseResult {
    this.transport.postCommand({ cmd: 'change_case', payload: { sheet, range, mode } });
    return this.fallback.changeCase(sheet, range, mode);
  }
  convertTextToNumbers(sheet: number, range: CellRange): ConvertTextToNumbersResult {
    this.transport.postCommand({ cmd: 'convert_text_to_numbers', payload: { sheet, range } });
    return this.fallback.convertTextToNumbers(sheet, range);
  }
  removeBlankRows(sheet: number, range: CellRange): RemoveBlankRowsResult {
    this.transport.postCommand({ cmd: 'remove_blank_rows', payload: { sheet, range } });
    return this.fallback.removeBlankRows(sheet, range);
  }
  randomizeRange(sheet: number, range: CellRange, seed?: number): RandomizeRangeResult {
    this.transport.postCommand({ cmd: 'randomize_range', payload: { sheet, range, seed } });
    return this.fallback.randomizeRange(sheet, range, seed);
  }
  inspectCleanupSuggestions(sheet: number, range: CellRange): CleanupSuggestions {
    return this.fallback.inspectCleanupSuggestions(sheet, range);
  }
  columnStats(sheet: number, col: number, startRow: number, endRow: number): ColumnStatsResult {
    return this.fallback.columnStats(sheet, col, startRow, endRow);
  }
  fillDown(sheet: number, range: CellRange): number {
    this.transport.postCommand({ cmd: 'fill_down', payload: { sheet, range } });
    return this.fallback.fillDown(sheet, range);
  }
  fillRight(sheet: number, range: CellRange): number {
    this.transport.postCommand({ cmd: 'fill_right', payload: { sheet, range } });
    return this.fallback.fillRight(sheet, range);
  }
  listFilterViews(sheet: number): readonly LocalFilterView[] {
    return this.fallback.listFilterViews(sheet);
  }
  saveLocalFilterView(
    sheet: number,
    name: string,
    range: CellRange,
    criteriaJson: string,
  ): LocalFilterView {
    return this.fallback.saveLocalFilterView(sheet, name, range, criteriaJson);
  }
  applyLocalFilterView(sheet: number, viewId: string): boolean {
    return this.fallback.applyLocalFilterView(sheet, viewId);
  }
  exitLocalFilterView(sheet: number): boolean {
    return this.fallback.exitLocalFilterView(sheet);
  }
  deleteLocalFilterView(sheet: number, viewId: string): boolean {
    return this.fallback.deleteLocalFilterView(sheet, viewId);
  }
}


interface LightCellRecord {
  rawInput: string;
  formula?: string;
  valueKind: 'empty' | 'number' | 'text' | 'boolean' | 'error';
  rawValue: string | number | boolean | null;
  style: {
    fontFamily?: string;
    fontSizePt?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    fgColor?: string;
    bgColor?: string;
    hAlign?: 'general' | 'left' | 'center' | 'right';
    vAlign?: 'top' | 'middle' | 'bottom';
    wrap?: boolean;
    indent?: number;
    numberFormat?: 'general' | 'number' | 'percent' | 'currency' | 'date' | 'text';
    numberFormatCode?: string;
    checkbox?: boolean;
    borders?: {
      top?: ClipboardBorderEdge;
      right?: ClipboardBorderEdge;
      bottom?: ClipboardBorderEdge;
      left?: ClipboardBorderEdge;
    };
  };
  comment?: string;
  spillGhost?: boolean;
  spillBlockedRange?: CellRange;
}

interface LightFilterViewRecord {
  readonly id: string;
  readonly name: string;
  readonly range: CellRange;
  readonly criteriaJson: string;
  readonly criteria: readonly ParsedFilterViewCriterion[];
  hiddenRows: Set<number>;
}

interface LightSheetData {
  id: number;
  name: string;
  rowCount: number;
  colCount: number;
  rowHeights: Map<number, number>;
  colWidths: Map<number, number>;
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
  frozenRows: number;
  frozenCols: number;
  merges: CellRange[];
  cells: Map<string, LightCellRecord>;
  maxUsedRow: number;
  maxUsedCol: number;
  hasUsedContent: boolean;
  usedBoundsDirty: boolean;
  autoFilterRange: CellRange | null;
  columnFilters: Map<number, Set<string>>;
  columnColorFilters: Map<number, ActiveColorFilter>;
  columnSort: { col: number; direction: 'asc' | 'desc' } | null;
  showGridlines: boolean;
  showFormulas: boolean;
  filterViews: LightFilterViewRecord[];
  activeFilterViewId: string | null;
}

interface LightCollabOp {
  readonly seq: number;
  readonly sheet: number;
  readonly row: number;
  readonly col: number;
  readonly input: string;
  readonly nowMs: number;
}

export interface StandaloneLightBackendOptions {
  readonly localeId?: SupportedLocaleId;
  readonly mode?: GridDisplayMode;
  readonly initialRowCount?: number;
  readonly initialColCount?: number;
  readonly sheetNames?: readonly string[];
}

const DEFAULT_ROW_HEIGHT_PX = 30;
const DEFAULT_COL_WIDTH_PX = 120;
const MIN_ROW_HEIGHT_PX = 20;
const MIN_COL_WIDTH_PX = 36;

const utf8Encoder = new TextEncoder();
const utf8Decoder = new TextDecoder('utf-8');

export class StandaloneLightBackend implements SheetBackend {
  readonly kind = 'standalone-light' as const;

  private localeId: SupportedLocaleId;
  private displayMode: GridDisplayMode;
  private darkMode = false;
  private themeTokens: CanvasThemeTokens = LIGHT_CANVAS_TOKENS;
  private inkMap: CellInkMap = CellInkMap.fromThemeTokens(LIGHT_CANVAS_TOKENS);
  private pluginRegistry: PluginRegistry | null = null;

  private sheets: LightSheetData[] = [];
  private nextSheetId = 1;
  private activeSheetIdx = 0;
  private readonly sheetChangeListeners = new Set<
    (event: BackendSheetChangeNotification) => void
  >();

  private readonly undoStack: string[] = [];
  private readonly redoStack: string[] = [];
  private readonly maxUndoDepth = 80;

  private selectionState: SelectionRenderState = {
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    extraRanges: [],
    copyRange: null,
    isCut: false,
  };
  private peerPresences: readonly SyncPeerPresence[] = [];
  private findState: FindMatchState = { matches: [], currentIndex: -1 };

  private readonly rsf1Encoder = new Rsf1Encoder();
  private readonly collabOps: LightCollabOp[] = [];
  private collabSeq = 0;
  private contentVersion = 0;
  private overlayVersion = 0;
  readonly subscribeEdits = reportEdits(this, () => {
    this.contentVersion++;
  });
  private workbookInstanceId: string = allocateWorkbookInstanceId();
  private readonly explicitInitialDimensions: boolean;
  private hadCellMutations = false;

  getWorkbookInstanceId(): string {
    return this.workbookInstanceId;
  }

  hasExplicitFixedScrollFloor(): boolean {
    return this.explicitInitialDimensions && !this.hadCellMutations;
  }

  private readonly localViewOverrides = new Map<
    number,
    { showGridlines?: boolean; showFormulas?: boolean }
  >();

  constructor(options: StandaloneLightBackendOptions = {}) {
    this.localeId = options.localeId ?? 'vi-VN';
    this.displayMode = options.mode ?? 'sheet';
    this.explicitInitialDimensions =
      options.initialRowCount !== undefined || options.initialColCount !== undefined;
    const rowCount = Math.min(EXCEL_MAX_ROWS, Math.max(50, options.initialRowCount ?? 1_000));
    const colCount = Math.min(EXCEL_MAX_COLS, Math.max(10, options.initialColCount ?? 52));
    const lc = this.localeId.toLowerCase();
    const names =
      options.sheetNames && options.sheetNames.length > 0
        ? options.sheetNames
        : [lc.startsWith('vi') ? 'Trang tính 1' : lc.startsWith('zh') ? '工作表1' : 'Sheet1'];

    for (const name of names) {
      this.sheets.push(this.createEmptySheet(name, rowCount, colCount));
    }
  }

  private createEmptySheet(name: string, rowCount: number, colCount: number): LightSheetData {
    return {
      id: this.nextSheetId++,
      name,
      rowCount,
      colCount,
      rowHeights: new Map(),
      colWidths: new Map(),
      hiddenRows: new Set(),
      hiddenCols: new Set(),
      frozenRows: 0,
      frozenCols: 0,
      merges: [],
      cells: new Map(),
      maxUsedRow: 0,
      maxUsedCol: 0,
      hasUsedContent: false,
      usedBoundsDirty: false,
      autoFilterRange: null,
      columnFilters: new Map(),
      columnColorFilters: new Map(),
      columnSort: null,
      showGridlines: true,
      showFormulas: false,
      filterViews: [],
      activeFilterViewId: null,
    };
  }

  private getSheet(sheetIdx: number): LightSheetData {
    const s = this.sheets[sheetIdx] ?? this.sheets[this.activeSheetIdx] ?? this.sheets[0];
    if (!s) {
      const created = this.createEmptySheet('Sheet1', 1_000, 52);
      this.sheets.push(created);
      return created;
    }
    return s;
  }

  /* --------------------------------------------------------------------------
   * Undo / Snapshot Serialization
   * -------------------------------------------------------------------------- */

  private captureSnapshot(): string {
    const payload = {
      activeSheetIdx: this.activeSheetIdx,
      sheets: this.sheets.map((s) => ({
        id: s.id,
        name: s.name,
        rowCount: s.rowCount,
        colCount: s.colCount,
        rowHeights: Array.from(s.rowHeights.entries()),
        colWidths: Array.from(s.colWidths.entries()),
        frozenRows: s.frozenRows,
        frozenCols: s.frozenCols,
        merges: s.merges,
        cells: Array.from(s.cells.entries()),
        maxUsedRow: s.maxUsedRow,
        maxUsedCol: s.maxUsedCol,
      })),
    };
    return JSON.stringify(payload);
  }

  private undoSuspended = false;

  batch(edits: () => void): void {
    if (this.undoSuspended) {
      edits();
      return;
    }
    this.pushUndoSnapshot();
    this.undoSuspended = true;
    try {
      edits();
    } finally {
      this.undoSuspended = false;
    }
  }

  fillRange(sheet: number, source: CellRange, target: CellRange, nowMs = Date.now()): void {
    const src = normalizeRange(source);
    const dst = normalizeRange(target);
    const wrap = (at: number, start: number, end: number): number => {
      const span = end - start + 1;
      return start + ((((at - start) % span) + span) % span);
    };
    this.batch(() => {
      for (let r = dst.startRow; r <= dst.endRow; r++) {
        for (let c = dst.startCol; c <= dst.endCol; c++) {
          if (cellInRange(r, c, src)) continue;
          const fromRow = wrap(r, src.startRow, src.endRow);
          const fromCol = wrap(c, src.startCol, src.endCol);
          const snap = this.getCellSnapshot(sheet, fromRow, fromCol);
          const input = snap.formula
            ? shiftFormula(snap.formula, r - fromRow, c - fromCol)
            : snap.rawInput;
          this.setCellInput(sheet, r, c, input, nowMs);
          this.replaceCellStyle(sheet, r, c, snap.style as LightCellRecord['style']);
        }
      }
    });
  }

  private replaceCellStyle(
    sheetIdx: number,
    row: number,
    col: number,
    style: LightCellRecord['style'],
  ): void {
    const { cells } = this.getSheet(sheetIdx);
    const rec = cells.get(`${row}:${col}`);
    if (rec) rec.style = { ...style };
    else if (Object.keys(style).length > 0) {
      cells.set(`${row}:${col}`, {
        rawInput: '',
        valueKind: 'empty',
        rawValue: null,
        style: { ...style },
      });
    }
  }

  private pushUndoSnapshot(): void {
    if (this.undoSuspended) return;
    this.undoStack.push(this.captureSnapshot());
    if (this.undoStack.length > this.maxUndoDepth) {
      this.undoStack.shift();
    }
    this.redoStack.length = 0;
  }

  private restoreSnapshot(json: string): void {
    const parsed = JSON.parse(json) as {
      activeSheetIdx: number;
      sheets: {
        id: number;
        name: string;
        rowCount: number;
        colCount: number;
        rowHeights: [number, number][];
        colWidths: [number, number][];
        frozenRows: number;
        frozenCols: number;
        merges: CellRange[];
        cells: [string, LightCellRecord][];
        maxUsedRow: number;
        maxUsedCol: number;
      }[];
    };
    this.activeSheetIdx = Math.min(parsed.sheets.length - 1, Math.max(0, parsed.activeSheetIdx));
    this.sheets = parsed.sheets.map((s) => ({
      id: s.id,
      name: s.name,
      rowCount: s.rowCount,
      colCount: s.colCount,
      rowHeights: new Map(s.rowHeights),
      colWidths: new Map(s.colWidths),
      hiddenRows: new Set(),
      hiddenCols: new Set(),
      frozenRows: s.frozenRows,
      frozenCols: s.frozenCols,
      merges: s.merges,
      cells: new Map(s.cells),
      maxUsedRow: s.maxUsedRow,
      maxUsedCol: s.maxUsedCol,
      hasUsedContent: false,
      usedBoundsDirty: true,
      autoFilterRange: null,
      columnFilters: new Map(),
      columnColorFilters: new Map(),
      columnSort: null,
      showGridlines: true,
      showFormulas: false,
      filterViews: [],
      activeFilterViewId: null,
    }));
    this.recalculateAll();
  }

  undo(_nowMs = Date.now()): boolean {
    const prev = this.undoStack.pop();
    if (!prev) return false;
    this.redoStack.push(this.captureSnapshot());
    this.restoreSnapshot(prev);
    this.emitSheetChange('load');
    return true;
  }

  redo(_nowMs = Date.now()): boolean {
    const next = this.redoStack.pop();
    if (!next) return false;
    this.undoStack.push(this.captureSnapshot());
    this.restoreSnapshot(next);
    this.emitSheetChange('load');
    return true;
  }

  private emitSheetChange(kind: BackendSheetChangeNotification['kind']): void {
    if (this.sheetChangeListeners.size === 0) return;
    const payload: BackendSheetChangeNotification = {
      kind,
      activeSheetIndex: this.activeSheetIdx,
      sheets: this.listSheets(),
    };
    for (const listener of [...this.sheetChangeListeners]) {
      listener(payload);
    }
  }

  subscribeSheetChanges(listener: (event: BackendSheetChangeNotification) => void): () => void {
    this.sheetChangeListeners.add(listener);
    return () => {
      this.sheetChangeListeners.delete(listener);
    };
  }

  async loadBytes(bytes: Uint8Array, _recalculate = false): Promise<void> {
    const format = detectSpreadsheetFormat(bytes);
    if (format === 'xls' || format === 'xlsx') {
      const lc = this.localeId.toLowerCase();
      const isVi = lc.startsWith('vi');
      const isZh = lc.startsWith('zh');
      throw new SheetBackendError(
        'UNSUPPORTED_BINARY_FORMAT',
        format === 'xls'
          ? isVi
            ? 'StandaloneLightBackend không giải mã trực tiếp nhị phân .xls; hãy gắn WasmBackendAdapter hoặc RemoteHostBackendAdapter.'
            : isZh
              ? 'StandaloneLightBackend 无法直接解析 .xls 二进制文件，请使用 WasmBackendAdapter 或 RemoteHostBackendAdapter。'
              : 'StandaloneLightBackend cannot decode binary .xls files directly; attach WasmBackendAdapter or RemoteHostBackendAdapter.'
          : isVi
            ? 'StandaloneLightBackend chỉ dùng cho CSV/TSV/fallback; hãy gắn WasmBackendAdapter để đọc/ghi .xlsx đầy đủ.'
            : isZh
              ? 'StandaloneLightBackend 仅支持 CSV/TSV 或回退模式，请使用 WasmBackendAdapter 以完整读写 .xlsx 文件。'
              : 'StandaloneLightBackend supports CSV/TSV/fallback only; attach WasmBackendAdapter for full .xlsx read/write support.',
      );
    }

    // Strip UTF-8 BOM if present
    const body =
      bytes.byteLength >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
        ? bytes.subarray(3)
        : bytes;
    const text = utf8Decoder.decode(body);
    const delimiter = detectCsvDelimiter(text);
    const rows = parseDelimitedCsv(text, delimiter);

    const sheet = this.createEmptySheet(
      this.sheets[0]?.name ?? 'Sheet1',
      Math.max(1_000, rows.length + 100),
      Math.max(52, (rows[0]?.length ?? 0) + 10),
    );
    this.sheets = [sheet];
    this.activeSheetIdx = 0;

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r]!;
      for (let c = 0; c < row.length; c++) {
        const val = row[c]!;
        if (val.length > 0) {
          this.writeCellInternal(0, r, c, val, false);
        }
      }
    }
    this.recalculateAll();
    this.emitSheetChange('load');
  }

  async saveXlsx(): Promise<Uint8Array> {
    // Fallback delegates to UTF-8 CSV if WASM engine is not attached; production uses WasmBackendAdapter.
    return this.saveCsv(this.activeSheetIdx, 0x2c, true);
  }

  async saveCsv(sheetIdx: number, delimiter = 0x2c, utf8Bom = true): Promise<Uint8Array> {
    const sheet = this.getSheet(sheetIdx);
    const sep = String.fromCharCode(delimiter);
    const lines: string[] = [];

    for (let r = 0; r <= sheet.maxUsedRow; r++) {
      const cols: string[] = [];
      for (let c = 0; c <= sheet.maxUsedCol; c++) {
        const snap = this.getCellSnapshot(sheetIdx, r, c);
        let field = snap.displayText;
        if (
          field.includes(sep) ||
          field.includes('"') ||
          field.includes('\n') ||
          field.includes('\r')
        ) {
          field = `"${field.replace(/"/g, '""')}"`;
        }
        cols.push(field);
      }
      lines.push(cols.join(sep));
    }

    const csvBody = lines.join('\r\n');
    const encoded = utf8Encoder.encode(csvBody);
    if (!utf8Bom) {
      return encoded;
    }
    const withBom = new Uint8Array(3 + encoded.byteLength);
    withBom[0] = 0xef;
    withBom[1] = 0xbb;
    withBom[2] = 0xbf;
    withBom.set(encoded, 3);
    return withBom;
  }

  /* --------------------------------------------------------------------------
   * Mutations & Formula Evaluation
   * -------------------------------------------------------------------------- */

  setCellInput(
    sheet: number,
    row: number,
    col: number,
    input: string,
    nowMs = Date.now(),
  ): void {
    if (input.startsWith('=')) {
      assertValidLightFormulaSyntax(input);
    }
    this.pushUndoSnapshot();
    this.writeCellInternal(sheet, row, col, input, true);
    this.recordCollabOp(sheet, row, col, input, nowMs);
    this.recalculateAll();
  }

  applyBatchTsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs = Date.now(),
  ): void {
    this.pushUndoSnapshot();
    const rows = parseTsvRows(tsv);
    for (let r = 0; r < rows.length; r++) {
      const cols = rows[r]!;
      for (let c = 0; c < cols.length; c++) {
        const rr = startRow + r;
        const cc = startCol + c;
        if (rr < EXCEL_MAX_ROWS && cc < EXCEL_MAX_COLS) {
          const val = cols[c]!;
          this.writeCellInternal(sheet, rr, cc, val, true);
          this.recordCollabOp(sheet, rr, cc, val, nowMs);
        }
      }
    }
    this.recalculateAll();
  }

  private writeCellInternal(
    sheetIdx: number,
    row: number,
    col: number,
    input: string,
    preserveExistingStyle: boolean,
  ): void {
    if (row < 0 || col < 0 || row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS) return;
    this.hadCellMutations = true;
    const sheet = this.getSheet(sheetIdx);
    if (row >= sheet.rowCount) sheet.rowCount = Math.min(EXCEL_MAX_ROWS, row + 100);
    if (col >= sheet.colCount) sheet.colCount = Math.min(EXCEL_MAX_COLS, col + 16);

    const key = `${row}:${col}`;
    const existing = sheet.cells.get(key);
    if (existing?.spillGhost) {
      sheet.cells.delete(key);
    }
    const baseStyle = preserveExistingStyle && existing ? { ...existing.style } : {};

    if (input.length === 0) {
      if (!this.hasNonDefaultLightStyle(baseStyle) && !existing?.comment) {
        if (sheet.cells.delete(key)) sheet.usedBoundsDirty = true;
      } else {
        sheet.cells.set(key, {
          rawInput: '',
          valueKind: 'empty',
          rawValue: null,
          style: baseStyle,
          ...(existing?.comment ? { comment: existing.comment } : {}),
        });
      }
      return;
    }

    sheet.hasUsedContent = true;
    if (row > sheet.maxUsedRow) sheet.maxUsedRow = row;
    if (col > sheet.maxUsedCol) sheet.maxUsedCol = col;

    // Leading single-quote forces literal text (`'0518431563` or `'=SUM(A1)`).
    if (input.startsWith("'")) {
      const literal = input.slice(1);
      sheet.cells.set(key, {
        rawInput: input,
        valueKind: 'text',
        rawValue: literal,
        style: { ...baseStyle, numberFormat: 'text' },
        ...(existing?.comment ? { comment: existing.comment } : {}),
      });
      return;
    }

    if (input.startsWith('=')) {
      sheet.cells.set(key, {
        rawInput: input,
        formula: input,
        valueKind: 'empty',
        rawValue: null,
        style: baseStyle,
        ...(existing?.comment ? { comment: existing.comment } : {}),
      });
      return;
    }

    if (baseStyle.numberFormat === 'text' || hasSignificantLeadingZero(input)) {
      sheet.cells.set(key, {
        rawInput: input,
        valueKind: 'text',
        rawValue: input,
        style: baseStyle,
        ...(existing?.comment ? { comment: existing.comment } : {}),
      });
      return;
    }

    const upper = input.trim().toUpperCase();
    if (upper === 'TRUE' || upper === 'FALSE') {
      sheet.cells.set(key, {
        rawInput: upper,
        valueKind: 'boolean',
        rawValue: upper === 'TRUE',
        style: baseStyle,
        ...(existing?.comment ? { comment: existing.comment } : {}),
      });
      return;
    }

    if (/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)$/.test(upper)) {
      sheet.cells.set(key, {
        rawInput: upper,
        valueKind: 'error',
        rawValue: upper,
        style: baseStyle,
        ...(existing?.comment ? { comment: existing.comment } : {}),
      });
      return;
    }

    // Locale-aware number parsing (pinned vi-VN fallback only when locale is vi-*; en-US parses "1,234" = 1234)
    const isViLocale = this.localeId.toLowerCase().startsWith('vi');
    const parsedNum = tryParseLocaleNumber(input, this.localeId, isViLocale);
    if (parsedNum !== null) {
      if (parsedNum.isPercent && (!baseStyle.numberFormat || baseStyle.numberFormat === 'general')) {
        baseStyle.numberFormat = 'percent';
      }
      sheet.cells.set(key, {
        rawInput: input,
        valueKind: 'number',
        rawValue: parsedNum.value,
        style: baseStyle,
        ...(existing?.comment ? { comment: existing.comment } : {}),
      });
      return;
    }

    sheet.cells.set(key, {
      rawInput: input,
      valueKind: 'text',
      rawValue: input,
      style: baseStyle,
      ...(existing?.comment ? { comment: existing.comment } : {}),
    });
  }

  private recalculateAll(): void {
    // 1. Clear transient spill ghosts first
    for (const sheet of this.sheets) {
      for (const [key, rec] of sheet.cells.entries()) {
        if (rec.spillGhost) {
          sheet.cells.delete(key);
        } else {
          delete rec.spillBlockedRange;
        }
      }
    }

    const visiting = new Set<string>();

    const evalCell = (
      sIdx: number,
      row: number,
      col: number,
    ): CustomFunctionValue => {
      const sheet = this.sheets[sIdx];
      if (!sheet) return { error: '#REF!' };
      const key = `${row}:${col}`;
      const rec = sheet.cells.get(key);
      if (!rec || rec.spillGhost) return null;
      if (!rec.formula) {
        if (rec.valueKind === 'error') {
          return { error: (String(rec.rawValue) as '#VALUE!') };
        }
        return rec.rawValue;
      }
      const visitKey = `${sIdx}:${row}:${col}`;
      if (visiting.has(visitKey)) {
        return { error: '#CALC!' };
      }
      visiting.add(visitKey);
      try {
        const result = this.evaluateFormulaExpr(sIdx, row, col, rec.formula.slice(1).trim(), evalCell);
        this.applyFormulaResult(sIdx, row, col, rec, result);
        if (Array.isArray(result)) {
          return (result[0]?.[0] ?? null) as CustomFunctionValue;
        }
        return result;
      } finally {
        visiting.delete(visitKey);
      }
    };

    for (let sIdx = 0; sIdx < this.sheets.length; sIdx++) {
      const sheet = this.sheets[sIdx]!;
      for (const [key, rec] of [...sheet.cells.entries()]) {
        if (rec.formula) {
          const [rStr, cStr] = key.split(':');
          evalCell(sIdx, Number(rStr), Number(cStr));
        }
      }
      const activeFv = this.activeLocalFilterView(sheet);
      if (activeFv) {
        activeFv.hiddenRows = this.computeFilterViewHiddenRows(sIdx, activeFv.range, activeFv.criteria);
      }
    }
  }

  private applyFormulaResult(
    sIdx: number,
    row: number,
    col: number,
    rec: LightCellRecord,
    result: CustomFunctionValue,
  ): void {
    const sheet = this.sheets[sIdx]!;
    if (Array.isArray(result)) {
      const matrix = result as readonly (readonly (string | number | boolean | null | { error: string })[])[];
      const rows = matrix.length;
      const cols = Math.max(1, ...matrix.map((r) => r.length));

      // Check for obstructing non-empty cells in spill target
      for (let dr = 0; dr < rows; dr++) {
        for (let dc = 0; dc < cols; dc++) {
          if (dr === 0 && dc === 0) continue;
          const targetRec = sheet.cells.get(`${row + dr}:${col + dc}`);
          if (targetRec && !targetRec.spillGhost && targetRec.valueKind !== 'empty') {
            rec.valueKind = 'error';
            rec.rawValue = '#SPILL!';
            rec.spillBlockedRange = {
              startRow: row,
              startCol: col,
              endRow: row + rows - 1,
              endCol: col + cols - 1,
            };
            return;
          }
        }
      }

      // Apply anchor + spill ghosts
      this.assignScalarToRecord(rec, (matrix[0]?.[0] ?? null) as CustomFunctionValue);
      for (let dr = 0; dr < rows; dr++) {
        for (let dc = 0; dc < cols; dc++) {
          if (dr === 0 && dc === 0) continue;
          const rr = row + dr;
          const cc = col + dc;
          if (rr > sheet.maxUsedRow) sheet.maxUsedRow = rr;
          if (cc > sheet.maxUsedCol) sheet.maxUsedCol = cc;
          const ghost: LightCellRecord = {
            rawInput: '',
            valueKind: 'empty',
            rawValue: null,
            style: {},
            spillGhost: true,
          };
          this.assignScalarToRecord(ghost, (matrix[dr]?.[dc] ?? null) as CustomFunctionValue);
          sheet.cells.set(`${rr}:${cc}`, ghost);
        }
      }
      return;
    }

    this.assignScalarToRecord(rec, result);
  }

  private assignScalarToRecord(rec: LightCellRecord, scalar: CustomFunctionValue): void {
    if (scalar === null || scalar === undefined) {
      rec.valueKind = 'number';
      rec.rawValue = 0;
      return;
    }
    if (typeof scalar === 'object' && !Array.isArray(scalar) && 'error' in scalar) {
      rec.valueKind = 'error';
      rec.rawValue = scalar.error;
      return;
    }
    if (typeof scalar === 'number') {
      if (!Number.isFinite(scalar)) {
        rec.valueKind = 'error';
        rec.rawValue = '#NUM!';
      } else {
        rec.valueKind = 'number';
        rec.rawValue = round15Significant(scalar);
      }
      return;
    }
    if (typeof scalar === 'boolean') {
      rec.valueKind = 'boolean';
      rec.rawValue = scalar;
      return;
    }
    rec.valueKind = 'text';
    rec.rawValue = String(scalar);
  }

  private evaluateFormulaExpr(
    sIdx: number,
    row: number,
    col: number,
    expr: string,
    evalCell: (s: number, r: number, c: number) => CustomFunctionValue,
  ): CustomFunctionValue {
    const trimmed = expr.trim();
    if (trimmed.length === 0) return 0;

    // String literal
    if (trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) {
      const inner = trimmed.slice(1, -1);
      if (!inner.replace(/""/g, '').includes('"')) {
        return inner.replace(/""/g, '"');
      }
    }

    // Error constant (including #REF!)
    const upper = trimmed.toUpperCase();
    if (/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)$/.test(upper)) {
      return { error: upper as '#REF!' };
    }
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE') return false;

    // Function call `NAME(arg1, arg2, ...)`
    const fnMatch = /^([A-Za-z_][A-Za-z0-9_.]*)\(([\s\S]*)\)$/.exec(trimmed);
    if (fnMatch && hasBalancedOuterParens(trimmed)) {
      const fnName = fnMatch[1]!.toUpperCase();
      const rawArgs = splitTopLevelArgs(fnMatch[2]!, this.localeId, fnName);
      return this.evalFunctionCall(fnName, rawArgs, sIdx, row, col, evalCell);
    }

    // Parenthesized group
    if (trimmed.startsWith('(') && trimmed.endsWith(')') && hasBalancedOuterParens(trimmed)) {
      return this.evaluateFormulaExpr(sIdx, row, col, trimmed.slice(1, -1), evalCell);
    }

    // Top-level binary operators in precedence order: =/<>/<=/<, &, +/-, */
    const cmpSplit = findTopLevelBinaryOp(trimmed, ['<=', '>=', '<>', '=', '<', '>']);
    if (cmpSplit) {
      const lhs = this.evaluateFormulaExpr(sIdx, row, col, cmpSplit.left, evalCell);
      if (isErrorVal(lhs)) return lhs;
      const rhs = this.evaluateFormulaExpr(sIdx, row, col, cmpSplit.right, evalCell);
      if (isErrorVal(rhs)) return rhs;
      return compareScalars(lhs, rhs, cmpSplit.op);
    }

    const concatSplit = findTopLevelBinaryOp(trimmed, ['&']);
    if (concatSplit) {
      const lhs = this.evaluateFormulaExpr(sIdx, row, col, concatSplit.left, evalCell);
      if (isErrorVal(lhs)) return lhs;
      const rhs = this.evaluateFormulaExpr(sIdx, row, col, concatSplit.right, evalCell);
      if (isErrorVal(rhs)) return rhs;
      return `${scalarToString(lhs)}${scalarToString(rhs)}`;
    }

    const addSubSplit = findRightmostAdditiveOp(trimmed);
    if (addSubSplit) {
      const lhs = this.evaluateFormulaExpr(sIdx, row, col, addSubSplit.left, evalCell);
      if (isErrorVal(lhs)) return lhs;
      const rhs = this.evaluateFormulaExpr(sIdx, row, col, addSubSplit.right, evalCell);
      if (isErrorVal(rhs)) return rhs;
      const a = toFiniteNum(lhs, this.localeId);
      const b = toFiniteNum(rhs, this.localeId);
      if (a === null || b === null) return { error: '#VALUE!' };
      return round15Significant(addSubSplit.op === '+' ? a + b : a - b);
    }

    const mulDivSplit = findTopLevelBinaryOp(trimmed, ['*', '/']);
    if (mulDivSplit) {
      const lhs = this.evaluateFormulaExpr(sIdx, row, col, mulDivSplit.left, evalCell);
      if (isErrorVal(lhs)) return lhs;
      const rhs = this.evaluateFormulaExpr(sIdx, row, col, mulDivSplit.right, evalCell);
      if (isErrorVal(rhs)) return rhs;
      const a = toFiniteNum(lhs, this.localeId);
      const b = toFiniteNum(rhs, this.localeId);
      if (a === null || b === null) return { error: '#VALUE!' };
      if (mulDivSplit.op === '/') {
        if (b === 0) return { error: '#DIV/0!' };
        return round15Significant(a / b);
      }
      return round15Significant(a * b);
    }

    // Unary + / - (ReoGrid NOTICE.md 2026-12-02: chained unary `+` supported)
    if (trimmed.startsWith('+') || trimmed.startsWith('-')) {
      const inner = this.evaluateFormulaExpr(sIdx, row, col, trimmed.slice(1), evalCell);
      if (isErrorVal(inner)) return inner;
      if (trimmed.startsWith('+')) return inner;
      const n = toFiniteNum(inner, this.localeId);
      return n === null ? { error: '#VALUE!' } : -n;
    }

    // Sheet-qualified or local Cell / Range Reference (`'Kho hàng'!A1`, `Sheet2!A1:B3`, `A1`)
    const refResolved = this.resolveReferenceToken(sIdx, trimmed, evalCell);
    if (refResolved !== undefined) {
      return refResolved;
    }

    // Numeric literal respecting sheet locale
    const numParsed = tryParseLocaleNumber(
      trimmed,
      this.localeId,
      this.localeId.toLowerCase().startsWith('vi'),
    );
    if (numParsed !== null) {
      return numParsed.value;
    }

    return { error: '#NAME?' };
  }

  private parseLightRefBounds(
    currentSheetIdx: number,
    token: string,
  ):
    | { readonly kind: 'error'; readonly error: '#REF!' }
    | { readonly kind: 'range'; readonly sheetIdx: number; readonly range: CellRange; readonly isSingleCell: boolean }
    | null {
    let targetSheetIdx = currentSheetIdx;
    let refPart = token.trim();

    const bangIdx = findSheetBangIndex(refPart);
    if (bangIdx > 0) {
      let rawSheet = refPart.slice(0, bangIdx).trim();
      refPart = refPart.slice(bangIdx + 1).trim();
      if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
        rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
      }
      const foundIdx = this.sheets.findIndex(
        (s) => s.name.toLowerCase() === rawSheet.toLowerCase(),
      );
      if (foundIdx < 0) {
        return { kind: 'error', error: '#REF!' };
      }
      targetSheetIdx = foundIdx;
    }

    if (refPart.toUpperCase() === '#REF!') {
      return { kind: 'error', error: '#REF!' };
    }

    if (refPart.includes(':')) {
      const clean = refPart.replace(/\$/g, '');
      const range = parseRangeAddress(clean);
      if (range) {
        return { kind: 'range', sheetIdx: targetSheetIdx, range, isSingleCell: false };
      }
      const rowSpanMatch = /^([1-9]\d{0,6}):([1-9]\d{0,6})$/.exec(clean);
      if (rowSpanMatch) {
        const r1 = Number(rowSpanMatch[1]!) - 1;
        const r2 = Number(rowSpanMatch[2]!) - 1;
        if (r1 >= 0 && r2 >= 0 && r1 < EXCEL_MAX_ROWS && r2 < EXCEL_MAX_ROWS) {
          const targetSheet = this.getSheet(targetSheetIdx);
          this.ensureLightUsedBounds(targetSheet);
          const endCol = Math.max(0, targetSheet.maxUsedCol);
          return {
            kind: 'range',
            sheetIdx: targetSheetIdx,
            range: normalizeRange({ startRow: r1, startCol: 0, endRow: r2, endCol }),
            isSingleCell: false,
          };
        }
      }
      const colSpanMatch = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(clean);
      if (colSpanMatch) {
        const c1 = lettersToColIndex(colSpanMatch[1]!);
        const c2 = lettersToColIndex(colSpanMatch[2]!);
        if (c1 !== null && c2 !== null && c1 < EXCEL_MAX_COLS && c2 < EXCEL_MAX_COLS) {
          const targetSheet = this.getSheet(targetSheetIdx);
          this.ensureLightUsedBounds(targetSheet);
          const endRow = Math.max(0, targetSheet.maxUsedRow);
          return {
            kind: 'range',
            sheetIdx: targetSheetIdx,
            range: normalizeRange({ startRow: 0, startCol: c1, endRow, endCol: c2 }),
            isSingleCell: false,
          };
        }
      }
      return null;
    }

    const cell = parseCellAddress(refPart);
    if (cell) {
      return {
        kind: 'range',
        sheetIdx: targetSheetIdx,
        range: { startRow: cell.row, startCol: cell.col, endRow: cell.row, endCol: cell.col },
        isSingleCell: true,
      };
    }
    return null;
  }

  private resolveReferenceToken(
    currentSheetIdx: number,
    token: string,
    evalCell: (s: number, r: number, c: number) => CustomFunctionValue,
  ): CustomFunctionValue | undefined {
    const parsed = this.parseLightRefBounds(currentSheetIdx, token);
    if (!parsed) return undefined;
    if (parsed.kind === 'error') return { error: parsed.error };
    if (parsed.isSingleCell) {
      return evalCell(parsed.sheetIdx, parsed.range.startRow, parsed.range.startCol);
    }
    const matrix: import('@rspreadsheet/plugin-sdk').CellScalarValue[][] = [];
    for (let r = parsed.range.startRow; r <= parsed.range.endRow; r++) {
      const rowVals: import('@rspreadsheet/plugin-sdk').CellScalarValue[] = [];
      for (let c = parsed.range.startCol; c <= parsed.range.endCol; c++) {
        const v = evalCell(parsed.sheetIdx, r, c);
        rowVals.push(
          Array.isArray(v)
            ? (v[0]?.[0] ?? null)
            : (v as import('@rspreadsheet/plugin-sdk').CellScalarValue),
        );
      }
      matrix.push(rowVals);
    }
    return matrix;
  }

  private evalFunctionCall(
    fnName: string,
    rawArgs: readonly string[],
    sIdx: number,
    row: number,
    col: number,
    evalCell: (s: number, r: number, c: number) => CustomFunctionValue,
  ): CustomFunctionValue {
    if (fnName === 'IF') {
      const cond = rawArgs[0] ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[0], evalCell) : false;
      if (isErrorVal(cond)) return cond;
      const truthy = typeof cond === 'boolean' ? cond : Boolean(toFiniteNum(cond, this.localeId));
      if (truthy) {
        if (rawArgs.length < 2) return true;
        return rawArgs[1]!.trim() === '' ? 0 : this.evaluateFormulaExpr(sIdx, row, col, rawArgs[1]!, evalCell);
      }
      if (rawArgs.length < 3) return false;
      return rawArgs[2]!.trim() === '' ? 0 : this.evaluateFormulaExpr(sIdx, row, col, rawArgs[2]!, evalCell);
    }

    if (fnName === 'IFERROR') {
      const primary = rawArgs[0]
        ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[0], evalCell)
        : null;
      if (isErrorVal(primary)) {
        return rawArgs[1] ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[1], evalCell) : '';
      }
      return primary;
    }

    if (fnName === 'OFFSET') {
      const anchor = rawArgs[0] ? this.parseLightRefBounds(sIdx, rawArgs[0]) : null;
      if (!anchor) return { error: '#VALUE!' };
      if (anchor.kind === 'error') return { error: anchor.error };
      const dRowVal = rawArgs[1]?.trim() ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[1], evalCell) : 0;
      if (isErrorVal(dRowVal)) return dRowVal;
      const dColVal = rawArgs[2]?.trim() ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[2], evalCell) : 0;
      if (isErrorVal(dColVal)) return dColVal;
      const dRow = Math.trunc(toFiniteNum(dRowVal, this.localeId) ?? 0);
      const dCol = Math.trunc(toFiniteNum(dColVal, this.localeId) ?? 0);
      const targetRow = anchor.range.startRow + dRow;
      const targetCol = anchor.range.startCol + dCol;
      if (targetRow < 0 || targetCol < 0 || targetRow >= EXCEL_MAX_ROWS || targetCol >= EXCEL_MAX_COLS) {
        return { error: '#REF!' };
      }
      const hVal = rawArgs[3]?.trim() ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[3], evalCell) : null;
      const wVal = rawArgs[4]?.trim() ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[4], evalCell) : null;
      if (hVal !== null && isErrorVal(hVal)) return hVal;
      if (wVal !== null && isErrorVal(wVal)) return wVal;
      const h = hVal !== null ? Math.trunc(toFiniteNum(hVal, this.localeId) ?? 1) : anchor.range.endRow - anchor.range.startRow + 1;
      const w = wVal !== null ? Math.trunc(toFiniteNum(wVal, this.localeId) ?? 1) : anchor.range.endCol - anchor.range.startCol + 1;
      if (h < 1 || w < 1 || targetRow + h > EXCEL_MAX_ROWS || targetCol + w > EXCEL_MAX_COLS) {
        return { error: '#REF!' };
      }
      if (h === 1 && w === 1) {
        return evalCell(anchor.sheetIdx, targetRow, targetCol);
      }
      const mat: import('@rspreadsheet/plugin-sdk').CellScalarValue[][] = [];
      for (let rr = 0; rr < h; rr++) {
        const rArr: import('@rspreadsheet/plugin-sdk').CellScalarValue[] = [];
        for (let cc = 0; cc < w; cc++) {
          const v = evalCell(anchor.sheetIdx, targetRow + rr, targetCol + cc);
          rArr.push(Array.isArray(v) ? (v[0]?.[0] ?? null) : (v as import('@rspreadsheet/plugin-sdk').CellScalarValue));
        }
        mat.push(rArr);
      }
      return mat;
    }

    const evaluatedArgs = rawArgs.map((a) => this.evaluateFormulaExpr(sIdx, row, col, a, evalCell));

    // Check PluginRegistry custom functions first!
    if (this.pluginRegistry?.getFunction(fnName)) {
      const res = this.pluginRegistry.evaluateFunctionSync(fnName, evaluatedArgs, {
        sheetId: this.sheets[sIdx]?.id ?? 1,
        row,
        col,
        localeId: this.localeId,
      });
      return res.ok ? res.value : { error: res.error, message: res.message };
    }

    for (const arg of evaluatedArgs) {
      if (isErrorVal(arg)) return arg;
    }

    const flatScalars = flattenFormulaValues(evaluatedArgs);

    switch (fnName) {
      case 'SUM': {
        let sum = 0;
        for (const v of flatScalars) {
          if (isErrorVal(v)) return v;
          if (typeof v === 'number') sum += v;
        }
        return round15Significant(sum);
      }
      case 'AVERAGE': {
        let sum = 0;
        let count = 0;
        for (const v of flatScalars) {
          if (isErrorVal(v)) return v;
          if (typeof v === 'number') {
            sum += v;
            count++;
          }
        }
        return count === 0 ? { error: '#DIV/0!' } : round15Significant(sum / count);
      }
      case 'COUNT': {
        let count = 0;
        for (const v of flatScalars) {
          if (typeof v === 'number') count++;
        }
        return count;
      }
      case 'COUNTA': {
        let count = 0;
        for (const v of flatScalars) {
          if (v !== null && v !== '') count++;
        }
        return count;
      }
      case 'MIN': {
        let min = Number.POSITIVE_INFINITY;
        for (const v of flatScalars) {
          if (isErrorVal(v)) return v;
          if (typeof v === 'number' && v < min) min = v;
        }
        return Number.isFinite(min) ? min : 0;
      }
      case 'MAX': {
        let max = Number.NEGATIVE_INFINITY;
        for (const v of flatScalars) {
          if (isErrorVal(v)) return v;
          if (typeof v === 'number' && v > max) max = v;
        }
        return Number.isFinite(max) ? max : 0;
      }
      case 'ROUND': {
        const n = toFiniteNum(evaluatedArgs[0] ?? 0, this.localeId);
        const digits = Math.trunc(toFiniteNum(evaluatedArgs[1] ?? 0, this.localeId) ?? 0);
        if (n === null) return { error: '#VALUE!' };
        const factor = 10 ** digits;
        return round15Significant(Math.round((n + Number.EPSILON) * factor) / factor);
      }
      case 'ABS': {
        const n = toFiniteNum(evaluatedArgs[0] ?? 0, this.localeId);
        return n === null ? { error: '#VALUE!' } : Math.abs(n);
      }
      case 'LOG': {
        const n = toFiniteNum(evaluatedArgs[0] ?? 0, this.localeId);
        const base =
          rawArgs.length >= 2 && rawArgs[1]!.trim() !== ''
            ? toFiniteNum(evaluatedArgs[1] ?? 10, this.localeId)
            : 10;
        if (n === null || base === null) return { error: '#VALUE!' };
        if (n <= 0 || base <= 0 || base === 1) return { error: '#NUM!' };
        return round15Significant(Math.log(n) / Math.log(base));
      }
      case 'VLOOKUP': {
        if (evaluatedArgs.length < 3) return { error: '#VALUE!' };
        const lookup = evaluatedArgs[0] ?? null;
        const rawTable = evaluatedArgs[1];
        const table: readonly (readonly CustomFunctionValue[])[] = Array.isArray(rawTable)
          ? (rawTable as readonly (readonly CustomFunctionValue[])[])
          : [[rawTable ?? null]];
        const colIdxNum = Math.trunc(toFiniteNum(evaluatedArgs[2] ?? 0, this.localeId) ?? 0);
        if (colIdxNum < 1) return { error: '#VALUE!' };
        const maxCols = table.reduce((mx, r) => Math.max(mx, r.length), 0);
        if (colIdxNum > maxCols) return { error: '#REF!' };
        const approxArg =
          rawArgs.length >= 4 && rawArgs[3]!.trim() !== '' ? evaluatedArgs[3] : true;
        const approx =
          typeof approxArg === 'boolean'
            ? approxArg
            : Boolean(toFiniteNum(approxArg ?? 1, this.localeId));
        if (!approx) {
          for (const tblRow of table) {
            const first = tblRow[0] ?? null;
            if (first !== null && compareScalars(first, lookup, '=')) {
              return (tblRow[colIdxNum - 1] ?? 0) as CustomFunctionValue;
            }
          }
          return { error: '#N/A' } as unknown as CustomFunctionValue;
        }
        let bestRow: readonly CustomFunctionValue[] | null = null;
        for (const tblRow of table) {
          const first = tblRow[0] ?? null;
          if (first === null || typeof first !== typeof lookup) continue;
          if (compareScalars(first, lookup, '<=')) {
            bestRow = tblRow;
          } else {
            break;
          }
        }
        if (!bestRow) return { error: '#N/A' } as unknown as CustomFunctionValue;
        return (bestRow[colIdxNum - 1] ?? 0) as CustomFunctionValue;
      }
      case 'INDEX': {
        if (evaluatedArgs.length < 1) return { error: '#VALUE!' };
        const rawArr = evaluatedArgs[0];
        const mat: readonly (readonly CustomFunctionValue[])[] = Array.isArray(rawArr)
          ? (rawArr as readonly (readonly CustomFunctionValue[])[])
          : [[rawArr ?? null]];
        const rowsLen = mat.length;
        const colsLen = mat[0]?.length ?? 1;
        const hasRowArg = rawArgs.length >= 2 && rawArgs[1]!.trim() !== '';
        const hasColArg = rawArgs.length >= 3 && rawArgs[2]!.trim() !== '';
        const rNum = hasRowArg ? Math.trunc(toFiniteNum(evaluatedArgs[1] ?? 0, this.localeId) ?? -1) : 0;
        const cNum = hasColArg ? Math.trunc(toFiniteNum(evaluatedArgs[2] ?? 0, this.localeId) ?? -1) : 0;
        if (rNum < 0 || cNum < 0) return { error: '#VALUE!' };
        if (rowsLen === 1 && !hasColArg && rNum >= 1) {
          if (rNum > colsLen) return { error: '#REF!' };
          return (mat[0]?.[rNum - 1] ?? 0) as CustomFunctionValue;
        }
        if (rNum > rowsLen || cNum > colsLen) return { error: '#REF!' };
        if (rNum === 0 && cNum === 0) return mat as CustomFunctionValue;
        if (rNum === 0) {
          return mat.map((r) => [r[cNum - 1] ?? 0]) as CustomFunctionValue;
        }
        if (cNum === 0) {
          if (colsLen === 1) return (mat[rNum - 1]?.[0] ?? 0) as CustomFunctionValue;
          return [mat[rNum - 1] ?? []] as CustomFunctionValue;
        }
        return (mat[rNum - 1]?.[cNum - 1] ?? 0) as CustomFunctionValue;
      }
      case 'CONCAT':
      case 'CONCATENATE':
        return flatScalars.map((v) => scalarToString(v)).join('');
      case 'UPPER':
        return scalarToString(evaluatedArgs[0] ?? '').toUpperCase();
      case 'LOWER':
        return scalarToString(evaluatedArgs[0] ?? '').toUpperCase() === ''
          ? ''
          : scalarToString(evaluatedArgs[0] ?? '').toLowerCase();
      case 'LEN':
        return scalarToString(evaluatedArgs[0] ?? '').length;
      case 'SEQUENCE': {
        const rows = Math.max(1, Math.trunc(toFiniteNum(evaluatedArgs[0] ?? 1, this.localeId) ?? 1));
        const cols = Math.max(1, Math.trunc(toFiniteNum(evaluatedArgs[1] ?? 1, this.localeId) ?? 1));
        const start = toFiniteNum(evaluatedArgs[2] ?? 1, this.localeId) ?? 1;
        const step = toFiniteNum(evaluatedArgs[3] ?? 1, this.localeId) ?? 1;
        const out: number[][] = [];
        let cur = start;
        for (let r = 0; r < rows; r++) {
          const rowArr: number[] = [];
          for (let c = 0; c < cols; c++) {
            rowArr.push(round15Significant(cur));
            cur += step;
          }
          out.push(rowArr);
        }
        return out;
      }
      default:
        return { error: '#NAME?' };
    }
  }

  /* --------------------------------------------------------------------------
   * Row / Column Structural Operations
   * -------------------------------------------------------------------------- */

  insertRows(sheetIdx: number, atRow: number, count: number, _nowMs = Date.now()): void {
    if (count <= 0 || atRow < 0) return;
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const nextCells = new Map<string, LightCellRecord>();
    for (const [key, rec] of sheet.cells.entries()) {
      const [rStr, cStr] = key.split(':');
      const r = Number(rStr);
      const c = Number(cStr);
      const nr = r >= atRow ? r + count : r;
      nextCells.set(`${nr}:${c}`, rec);
    }
    sheet.cells = nextCells;
    sheet.rowCount = Math.min(EXCEL_MAX_ROWS, sheet.rowCount + count);
    sheet.maxUsedRow += count;
    sheet.merges = sheet.merges.map((m) => ({
      startRow: m.startRow >= atRow ? m.startRow + count : m.startRow,
      startCol: m.startCol,
      endRow: m.endRow >= atRow ? m.endRow + count : m.endRow,
      endCol: m.endCol,
    }));
    this.recalculateAll();
  }

  deleteRows(sheetIdx: number, atRow: number, count: number, _nowMs = Date.now()): void {
    if (count <= 0 || atRow < 0) return;
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const endDel = atRow + count - 1;
    const nextCells = new Map<string, LightCellRecord>();
    for (const [key, rec] of sheet.cells.entries()) {
      const [rStr, cStr] = key.split(':');
      const r = Number(rStr);
      const c = Number(cStr);
      if (r >= atRow && r <= endDel) continue;
      const nr = r > endDel ? r - count : r;
      nextCells.set(`${nr}:${c}`, rec);
    }
    sheet.cells = nextCells;
    sheet.merges = sheet.merges
      .filter((m) => !(m.startRow >= atRow && m.endRow <= endDel))
      .map((m) => ({
        startRow: m.startRow > endDel ? m.startRow - count : Math.min(m.startRow, atRow),
        startCol: m.startCol,
        endRow: m.endRow > endDel ? m.endRow - count : Math.min(m.endRow, atRow),
        endCol: m.endCol,
      }))
      .filter((m) => m.endRow > m.startRow || m.endCol > m.startCol);
    this.recalculateAll();
  }

  insertCols(sheetIdx: number, atCol: number, count: number, _nowMs = Date.now()): void {
    if (count <= 0 || atCol < 0) return;
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const nextCells = new Map<string, LightCellRecord>();
    for (const [key, rec] of sheet.cells.entries()) {
      const [rStr, cStr] = key.split(':');
      const r = Number(rStr);
      const c = Number(cStr);
      const nc = c >= atCol ? c + count : c;
      nextCells.set(`${r}:${nc}`, rec);
    }
    sheet.cells = nextCells;
    sheet.colCount = Math.min(EXCEL_MAX_COLS, sheet.colCount + count);
    sheet.maxUsedCol += count;
    sheet.merges = sheet.merges.map((m) => ({
      startRow: m.startRow,
      startCol: m.startCol >= atCol ? m.startCol + count : m.startCol,
      endRow: m.endRow,
      endCol: m.endCol >= atCol ? m.endCol + count : m.endCol,
    }));
    this.recalculateAll();
  }

  deleteCols(sheetIdx: number, atCol: number, count: number, _nowMs = Date.now()): void {
    if (count <= 0 || atCol < 0) return;
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const endDel = atCol + count - 1;
    const nextCells = new Map<string, LightCellRecord>();
    for (const [key, rec] of sheet.cells.entries()) {
      const [rStr, cStr] = key.split(':');
      const r = Number(rStr);
      const c = Number(cStr);
      if (c >= atCol && c <= endDel) continue;
      const nc = c > endDel ? c - count : c;
      nextCells.set(`${r}:${nc}`, rec);
    }
    sheet.cells = nextCells;
    sheet.merges = sheet.merges
      .filter((m) => !(m.startCol >= atCol && m.endCol <= endDel))
      .map((m) => ({
        startRow: m.startRow,
        startCol: m.startCol > endDel ? m.startCol - count : Math.min(m.startCol, atCol),
        endRow: m.endRow,
        endCol: m.endCol > endDel ? m.endCol - count : Math.min(m.endCol, atCol),
      }))
      .filter((m) => m.endRow > m.startRow || m.endCol > m.startCol);
    this.recalculateAll();
  }

  /* --------------------------------------------------------------------------
   * Theme & Zero-Copy 4-Pane RSF1 Frame Encoder
   * -------------------------------------------------------------------------- */

  setThemeTokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void {
    this.darkMode = darkMode;
    this.themeTokens = darkMode ? DARK_CANVAS_TOKENS : LIGHT_CANVAS_TOKENS;
    const darkInk = cssColorToArgb(this.themeTokens.inkOnLightFill);
    const lightInk = cssColorToArgb(this.themeTokens.inkOnDarkFill);
    this.inkMap = new CellInkMap(cellBack, cellText, darkInk, lightInk, gridLine);
    this.contentVersion++;
  }

  renderViewportFrame(
    sheetIdx: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    _dpr: number,
  ): Uint8Array {
    const sheet = this.getSheet(sheetIdx);
    const metrics = this.getSheetMetrics(sheetIdx);
    const sx = Math.max(0, scrollX);
    const sy = Math.max(0, scrollY);

    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenX = headerW + metrics.frozenWidthPx;
    const frozenY = headerH + metrics.frozenHeightPx;

    let viewportFlags = Rsf1ViewportFlags.None;
    if (sheet.frozenRows > 0 && sy > 0) {
      viewportFlags |= Rsf1ViewportFlags.ShowFrozenRowShadow;
    }
    if (sheet.frozenCols > 0 && sx > 0) {
      viewportFlags |= Rsf1ViewportFlags.ShowFrozenColShadow;
    }
    if (this.darkMode) {
      viewportFlags |= Rsf1ViewportFlags.DarkMode;
    }
    if (this.displayMode === 'table') {
      viewportFlags |= Rsf1ViewportFlags.TableMode;
    }
    const effectiveViewFlags = this.getSheetViewFlags(sheetIdx);
    if (!effectiveViewFlags.showGridlines) {
      viewportFlags |= Rsf1ViewportFlags.HideGridlines;
    }

    const hasFrozenCols = sheet.frozenCols > 0;
    const hasFrozenRows = sheet.frozenRows > 0;
    const paneCount =
      hasFrozenCols && hasFrozenRows ? 4 : hasFrozenCols || hasFrozenRows ? 2 : 1;

    const cells: Rsf1CellInput[] = [];
    const borders: Rsf1BorderInput[] = [];
    const overlays: Rsf1OverlayInput[] = [];

    // Compute visible scrollable row & column windows
    const scrollStartY = metrics.frozenHeightPx + sy;
    const scrollVisibleH = Math.max(0, vh - frozenY);
    const firstScrollRow = Math.max(
      sheet.frozenRows,
      this.rowAtContentY(sheetIdx, scrollStartY).row,
    );
    const lastScrollRow = Math.min(
      sheet.rowCount - 1,
      this.rowAtContentY(sheetIdx, scrollStartY + scrollVisibleH + DEFAULT_ROW_HEIGHT_PX).row,
    );

    const scrollStartX = metrics.frozenWidthPx + sx;
    const scrollVisibleW = Math.max(0, vw - frozenX);
    const firstScrollCol = Math.max(
      sheet.frozenCols,
      this.colAtContentX(sheetIdx, scrollStartX).col,
    );
    const lastScrollCol = Math.min(
      sheet.colCount - 1,
      this.colAtContentX(sheetIdx, scrollStartX + scrollVisibleW + DEFAULT_COL_WIDTH_PX).col,
    );

    const paneDefs: {
      readonly pane: number;
      readonly rStart: number;
      readonly rEnd: number;
      readonly cStart: number;
      readonly cEnd: number;
      readonly scrollOffX: number;
      readonly scrollOffY: number;
    }[] = [];

    if (hasFrozenRows && hasFrozenCols) {
      paneDefs.push({
        pane: Rsf1PaneId.TopLeft,
        rStart: 0,
        rEnd: sheet.frozenRows - 1,
        cStart: 0,
        cEnd: sheet.frozenCols - 1,
        scrollOffX: 0,
        scrollOffY: 0,
      });
    }
    if (hasFrozenRows) {
      paneDefs.push({
        pane: Rsf1PaneId.TopRight,
        rStart: 0,
        rEnd: sheet.frozenRows - 1,
        cStart: firstScrollCol,
        cEnd: lastScrollCol,
        scrollOffX: sx,
        scrollOffY: 0,
      });
    }
    if (hasFrozenCols) {
      paneDefs.push({
        pane: Rsf1PaneId.BottomLeft,
        rStart: firstScrollRow,
        rEnd: lastScrollRow,
        cStart: 0,
        cEnd: sheet.frozenCols - 1,
        scrollOffX: 0,
        scrollOffY: sy,
      });
    }
    paneDefs.push({
      pane: Rsf1PaneId.BottomRight,
      rStart: firstScrollRow,
      rEnd: lastScrollRow,
      cStart: firstScrollCol,
      cEnd: lastScrollCol,
      scrollOffX: sx,
      scrollOffY: sy,
    });

    const zebraBgArgb =
      this.displayMode === 'table' ? cssColorToArgb(this.themeTokens.footerBg) : 0;
    const defaultBgArgb = this.inkMap.cellBack;

    const paneOfCoord = (r: number, c: number): number => {
      const top = hasFrozenRows && r < sheet.frozenRows;
      const left = hasFrozenCols && c < sheet.frozenCols;
      if (top && left) return Rsf1PaneId.TopLeft;
      if (top) return Rsf1PaneId.TopRight;
      if (left) return Rsf1PaneId.BottomLeft;
      return Rsf1PaneId.BottomRight;
    };

    const rangeIntersectsPane = (
      range: CellRange,
      paneId: number,
    ): boolean => {
      const rowInFrozen = range.startRow < sheet.frozenRows;
      const rowInScroll = range.endRow >= sheet.frozenRows;
      const colInFrozen = range.startCol < sheet.frozenCols;
      const colInScroll = range.endCol >= sheet.frozenCols;
      switch (paneId) {
        case Rsf1PaneId.TopLeft:
          return hasFrozenRows && hasFrozenCols && rowInFrozen && colInFrozen;
        case Rsf1PaneId.TopRight:
          return hasFrozenRows && rowInFrozen && colInScroll;
        case Rsf1PaneId.BottomLeft:
          return hasFrozenCols && rowInScroll && colInFrozen;
        case Rsf1PaneId.BottomRight:
        default:
          return rowInScroll && colInScroll;
      }
    };

    for (const p of paneDefs) {
      const startCellIdx = cells.length;
      const drawnMerges = new Set<string>();

      for (let r = p.rStart; r <= p.rEnd; r++) {
        if (this.isRowHidden(sheetIdx, r)) continue;
        const rowH = this.getRowHeightPx(sheetIdx, r);
        if (rowH <= 0) continue;

        for (let c = p.cStart; c <= p.cEnd; c++) {
          if (sheet.hiddenCols.has(c)) continue;
          const colW = this.getColWidthPx(sheetIdx, c);
          if (colW <= 0) continue;

          const merge = this.getMergedRegionAt(sheetIdx, r, c);
          let targetRow = r;
          let targetCol = c;
          let xPx: number;
          let yPx: number;
          let wPx: number;
          let hPx: number;

          if (merge) {
            const mKey = `${merge.startRow}:${merge.startCol}`;
            if (drawnMerges.has(mKey)) {
              continue;
            }
            drawnMerges.add(mKey);
            targetRow = merge.startRow;
            targetCol = merge.startCol;
            xPx = headerW + this.getColOffsetPx(sheetIdx, merge.startCol) - p.scrollOffX;
            yPx = headerH + this.getRowOffsetPx(sheetIdx, merge.startRow) - p.scrollOffY;
            wPx = this.getRangeWidthPx(sheetIdx, merge.startCol, merge.endCol);
            hPx = this.getRangeHeightPx(sheetIdx, merge.startRow, merge.endRow);
          } else {
            xPx = headerW + this.getColOffsetPx(sheetIdx, c) - p.scrollOffX;
            yPx = headerH + this.getRowOffsetPx(sheetIdx, r) - p.scrollOffY;
            wPx = colW;
            hPx = rowH;
          }

          const rec = sheet.cells.get(`${targetRow}:${targetCol}`);
          const snap = this.getCellSnapshot(sheetIdx, targetRow, targetCol);

          const hasExplicitFill = Boolean(rec?.style.bgColor);
          const rawFillArgb = hasExplicitFill
            ? cssColorToArgb(rec!.style.bgColor!)
            : this.displayMode === 'table' && targetRow % 2 === 1
              ? zebraBgArgb
              : 0;
          const paintedBgArgb = rawFillArgb !== 0 ? rawFillArgb : defaultBgArgb;

          const showingFormula = effectiveViewFlags.showFormulas && Boolean(rec?.formula);
          const hasExplicitInk = Boolean(rec?.style.fgColor);
          const rawInkArgb = hasExplicitInk ? cssColorToArgb(rec!.style.fgColor!) : 0;
          const resolvedFgArgb =
            !showingFormula && snap.valueKind === 'error' && !hasExplicitInk
              ? cssColorToArgb(this.themeTokens.error)
              : this.inkMap.resolveTextArgb(rawFillArgb, hasExplicitInk, rawInkArgb);

          const hAlign = showingFormula
            ? Rsf1HAlign.Left
            : resolveEffectiveHAlign(snap.style.hAlign, snap.valueKind);
          const vAlign = resolveEffectiveVAlign(snap.style.vAlign);

          const hasFilterOnCell =
            sheet.autoFilterRange !== null &&
            targetRow === sheet.autoFilterRange.startRow &&
            targetCol >= sheet.autoFilterRange.startCol &&
            targetCol <= sheet.autoFilterRange.endCol;

          const isCheckbox = Boolean(rec?.style.checkbox) && !showingFormula;
          const cellIndex = cells.length;

          cells.push({
            xPx,
            yPx,
            wPx,
            hPx,
            bgArgb: paintedBgArgb,
            fgArgb: resolvedFgArgb,
            text: isCheckbox ? '' : showingFormula ? rec!.formula! : snap.displayText,
            style: {
              hAlign,
              vAlign,
              bold: Boolean(rec?.style.bold),
              italic: Boolean(rec?.style.italic),
              underline: Boolean(rec?.style.underline),
              strike: Boolean(rec?.style.strike),
              wrap: Boolean(rec?.style.wrap),
              spillGhost: Boolean(rec?.spillGhost),
              hasFilterBtn: hasFilterOnCell,
              hasCommentDot: Boolean(rec?.comment),
              indentLevel: rec?.style.indent ?? 0,
            },
          });

          // Tag coordinate ONLY when PluginRegistry has cell-decorator plugins!
          if (hasCellDecorators(this.pluginRegistry)) {
            overlays.push({
              kind: Rsf1OverlayKind.CellCoordTag,
              pane: p.pane,
              xPx,
              yPx,
              wPx,
              hPx,
              colorArgb: targetRow >>> 0,
              rawStrOffset: targetCol >>> 0,
              rawStrByteLen: 1,
              aux: cellIndex & 0xffff,
            });
          }

          if (isCheckbox) {
            const checked = snap.rawValue === true || snap.displayText.toUpperCase() === 'TRUE';
            overlays.push({
              kind: Rsf1OverlayKind.Checkbox,
              pane: p.pane,
              flags: checked ? Rsf1CheckboxOverlayFlags.Checked : 0,
              xPx,
              yPx,
              wPx,
              hPx,
              colorArgb: targetRow,
              aux: targetCol & 0xffff,
            });
          }

          if (hasFilterOnCell) {
            let filterFlags = 0;
            if (sheet.columnFilters.has(targetCol) || sheet.columnColorFilters.has(targetCol)) {
              filterFlags |= Rsf1FilterOverlayFlags.ActiveFilter;
            }
            if (sheet.columnSort?.col === targetCol) {
              filterFlags |=
                sheet.columnSort.direction === 'asc'
                  ? Rsf1FilterOverlayFlags.SortAsc
                  : Rsf1FilterOverlayFlags.SortDesc;
            }
            overlays.push({
              kind: Rsf1OverlayKind.FilterButton,
              pane: p.pane,
              flags: filterFlags,
              xPx: xPx + Math.max(0, wPx - 22),
              yPx: yPx + Math.max(0, (hPx - 18) / 2),
              wPx: 18,
              hPx: 18,
              aux: targetCol & 0xffff,
            });
          }

          if (rec?.spillBlockedRange) {
            const br = rec.spillBlockedRange;
            overlays.push({
              kind: Rsf1OverlayKind.SpillBlocked,
              pane: p.pane,
              xPx: headerW + this.getColOffsetPx(sheetIdx, br.startCol) - p.scrollOffX,
              yPx: headerH + this.getRowOffsetPx(sheetIdx, br.startRow) - p.scrollOffY,
              wPx: this.getRangeWidthPx(sheetIdx, br.startCol, br.endCol),
              hPx: this.getRangeHeightPx(sheetIdx, br.startRow, br.endRow),
              colorArgb: cssColorToArgb(this.themeTokens.error),
            });
          }

          // Custom cell borders (resolved through CellInkMap in Dark Mode)
          if (rec?.style.borders) {
            this.pushCellBorders(borders, p.pane, xPx, yPx, wPx, hPx, rec.style.borders);
          }
        }
      }

      const paneCellCount = cells.length - startCellIdx;
      overlays.push({
        kind: Rsf1OverlayKind.PaneSlice,
        pane: p.pane,
        xPx: 0,
        yPx: 0,
        wPx: 0,
        hPx: 0,
        colorArgb: startCellIdx >>> 0,
        rawStrOffset: paneCellCount >>> 0,
      });

      // Emit Find match overlays in this pane
      for (let mIdx = 0; mIdx < this.findState.matches.length; mIdx++) {
        const match = this.findState.matches[mIdx]!;
        if (
          match.row >= p.rStart &&
          match.row <= p.rEnd &&
          match.col >= p.cStart &&
          match.col <= p.cEnd
        ) {
          const rect = this.getRangeCanvasRect(
            sheetIdx,
            { startRow: match.row, startCol: match.col, endRow: match.row, endCol: match.col },
            headerW,
            headerH,
            p.scrollOffX,
            p.scrollOffY,
          );
          overlays.push({
            kind: Rsf1OverlayKind.FindMatch,
            pane: p.pane,
            flags: mIdx === this.findState.currentIndex ? Rsf1FindOverlayFlags.IsCurrentMatch : 0,
            ...rect,
          });
        }
      }

      // Emit Selections, ActiveCell, MarchingAnts, and PeerPresence per pane so freeze panes clip cleanly!
      const allSelections: { readonly range: CellRange; readonly isPrimary: boolean }[] = [];
      for (const ex of this.selectionState.extraRanges) {
        allSelections.push({ range: normalizeRange(ex), isPrimary: false });
      }
      if (this.selectionState.primaryRange) {
        allSelections.push({
          range: normalizeRange(this.selectionState.primaryRange),
          isPrimary: true,
        });
      }

      for (const sel of allSelections) {
        if (!rangeIntersectsPane(sel.range, p.pane)) continue;
        const rect = this.getRangeCanvasRect(
          sheetIdx,
          sel.range,
          headerW,
          headerH,
          p.scrollOffX,
          p.scrollOffY,
        );
        const isSingleActive =
          sel.isPrimary &&
          sel.range.startRow === sel.range.endRow &&
          sel.range.startCol === sel.range.endCol;
        const endPane = paneOfCoord(sel.range.endRow, sel.range.endCol);
        let selFlags =
          sel.isPrimary && endPane === p.pane
            ? Rsf1SelectionOverlayFlags.HasFillHandle
            : 0;
        if (isSingleActive) {
          selFlags |= Rsf1SelectionOverlayFlags.SuppressFill;
        }
        overlays.push({
          kind: Rsf1OverlayKind.Selection,
          pane: p.pane,
          flags: selFlags,
          ...rect,
        });
      }

      if (this.selectionState.activeCell) {
        const ac = this.selectionState.activeCell;
        const activeMerge = this.getMergedRegionAt(sheetIdx, ac.row, ac.col);
        const activeRange = activeMerge ?? {
          startRow: ac.row,
          startCol: ac.col,
          endRow: ac.row,
          endCol: ac.col,
        };
        if (rangeIntersectsPane(activeRange, p.pane)) {
          const rect = this.getRangeCanvasRect(
            sheetIdx,
            activeRange,
            headerW,
            headerH,
            p.scrollOffX,
            p.scrollOffY,
          );
          overlays.push({
            kind: Rsf1OverlayKind.ActiveCell,
            pane: p.pane,
            ...rect,
          });
        }
      }

      if (this.selectionState.copyRange) {
        const copyNorm = normalizeRange(this.selectionState.copyRange);
        if (rangeIntersectsPane(copyNorm, p.pane)) {
          const rect = this.getRangeCanvasRect(
            sheetIdx,
            copyNorm,
            headerW,
            headerH,
            p.scrollOffX,
            p.scrollOffY,
          );
          overlays.push({
            kind: Rsf1OverlayKind.MarchingAnts,
            pane: p.pane,
            flags: this.selectionState.isCut ? 1 : 0,
            ...rect,
          });
        }
      }

      // 12-color Peer Presence overlays (name tag emitted ONLY in the anchor pane containing top-left corner!)
      for (const peer of this.peerPresences) {
        if (peer.activeSheetId !== sheet.id) {
          continue;
        }
        const peerRange = peer.selection
          ? normalizeRange(peer.selection)
          : peer.cursor
            ? {
                startRow: peer.cursor.row,
                startCol: peer.cursor.col,
                endRow: peer.cursor.row,
                endCol: peer.cursor.col,
              }
            : null;
        if (!peerRange || !rangeIntersectsPane(peerRange, p.pane)) continue;
        const rect = this.getRangeCanvasRect(
          sheetIdx,
          peerRange,
          headerW,
          headerH,
          p.scrollOffX,
          p.scrollOffY,
        );
        const isMulti =
          peerRange.endRow > peerRange.startRow || peerRange.endCol > peerRange.startCol;
        const anchorPane = paneOfCoord(peerRange.startRow, peerRange.startCol);
        let pFlags = peer.colorSlot & 0x0f;
        if (anchorPane === p.pane) pFlags |= Rsf1PeerOverlayFlags.ShowNameTag;
        if (isMulti) pFlags |= Rsf1PeerOverlayFlags.HasMultiCellFill;

        overlays.push({
          kind: Rsf1OverlayKind.PeerPresence,
          pane: p.pane,
          flags: pFlags,
          ...rect,
          label: peer.displayName,
          aux: peer.peerId & 0xffff,
        });
      }
    }

    return this.rsf1Encoder.encode({
      viewportFlags,
      paneCount,
      frozenXPx: frozenX,
      frozenYPx: frozenY,
      cells,
      borders,
      overlays,
    });
  }

  private getRangeCanvasRect(
    sheetIdx: number,
    range: CellRange,
    headerW: number,
    headerH: number,
    scrollOffX: number,
    scrollOffY: number,
  ): { readonly xPx: number; readonly yPx: number; readonly wPx: number; readonly hPx: number } {
    const xPx = headerW + this.getColOffsetPx(sheetIdx, range.startCol) - scrollOffX;
    const yPx = headerH + this.getRowOffsetPx(sheetIdx, range.startRow) - scrollOffY;
    const wPx = this.getRangeWidthPx(sheetIdx, range.startCol, range.endCol);
    const hPx = this.getRangeHeightPx(sheetIdx, range.startRow, range.endRow);
    return { xPx, yPx, wPx, hPx };
  }

  private getRangeWidthPx(sheetIdx: number, startCol: number, endCol: number): number {
    const clampedEnd = Math.min(this.getSheet(sheetIdx).colCount - 1, endCol);
    return (
      this.getColOffsetPx(sheetIdx, clampedEnd) +
      this.getColWidthPx(sheetIdx, clampedEnd) -
      this.getColOffsetPx(sheetIdx, startCol)
    );
  }

  private getRangeHeightPx(sheetIdx: number, startRow: number, endRow: number): number {
    const clampedEnd = Math.min(this.getSheet(sheetIdx).rowCount - 1, endRow);
    return (
      this.getRowOffsetPx(sheetIdx, clampedEnd) +
      this.getRowHeightPx(sheetIdx, clampedEnd) -
      this.getRowOffsetPx(sheetIdx, startRow)
    );
  }

  private pushCellBorders(
    borders: Rsf1BorderInput[],
    pane: number,
    x: number,
    y: number,
    w: number,
    h: number,
    spec: NonNullable<LightCellRecord['style']['borders']>,
  ): void {
    const addEdge = (
      edge: ClipboardBorderEdge | undefined,
      x1: number,
      y1: number,
      x2: number,
      y2: number,
    ): void => {
      if (!edge || edge.style === 'none') return;
      const rawColor = edge.color
        ? cssColorToArgb(edge.color)
        : cssColorToArgb(LIGHT_CANVAS_TOKENS.cellText);
      const colorArgb = this.inkMap.resolveBorderArgb(rawColor);
      const { lineStyle, widthPx } = mapBorderEdgeStyle(edge.style);
      borders.push({ x1Px: x1, y1Px: y1, x2Px: x2, y2Px: y2, colorArgb, lineStyle, pane, widthPx });
    };

    addEdge(spec.top, x, y, x + w, y);
    addEdge(spec.right, x + w, y, x + w, y + h);
    addEdge(spec.bottom, x, y + h, x + w, y + h);
    addEdge(spec.left, x, y, x, y + h);
  }

  /* --------------------------------------------------------------------------
   * Collab Delta Hooks
   * -------------------------------------------------------------------------- */

  private recordCollabOp(
    sheet: number,
    row: number,
    col: number,
    input: string,
    nowMs: number,
  ): void {
    this.collabSeq += 1;
    this.collabOps.push({ seq: this.collabSeq, sheet, row, col, input, nowMs });
  }

  collabStateVector(): Uint8Array {
    const out = new Uint8Array(4);
    new DataView(out.buffer).setUint32(0, this.collabSeq >>> 0, true);
    return out;
  }

  collabExportDelta(remoteSv: Uint8Array): Uint8Array {
    const remoteSeq =
      remoteSv.byteLength >= 4
        ? new DataView(remoteSv.buffer, remoteSv.byteOffset, 4).getUint32(0, true)
        : 0;
    const missing = this.collabOps.filter((op) => op.seq > remoteSeq);
    if (missing.length === 0) return new Uint8Array(0);
    return utf8Encoder.encode(JSON.stringify(missing));
  }

  collabJoin(
    _peerId: number,
    workbook: Uint8Array | null,
    nowMs = Date.now(),
    _roomTimezoneOffsetMinutes = 0,
  ): void {
    if (workbook) this.collabImportDelta(workbook, nowMs);
    this.contentVersion++;
  }

  setRoomTimezoneOffsetMinutes(_offsetMinutes: number, _nowMs?: number): void {}

  collabLeave(): void {}

  collabImportDelta(delta: Uint8Array, _nowMs = Date.now()): number {
    if (delta.byteLength === 0) return 0;
    let ops: LightCollabOp[];
    try {
      ops = JSON.parse(utf8Decoder.decode(delta)) as LightCollabOp[];
    } catch {
      return 0;
    }
    if (!Array.isArray(ops)) return 0;
    let applied = 0;
    for (const op of ops) {
      if (
        op &&
        typeof op.sheet === 'number' &&
        typeof op.row === 'number' &&
        typeof op.col === 'number' &&
        typeof op.input === 'string'
      ) {
        this.writeCellInternal(op.sheet, op.row, op.col, op.input, true);
        if (typeof op.seq === 'number' && op.seq > this.collabSeq) {
          this.collabSeq = op.seq;
        }
        applied++;
      }
    }
    if (applied > 0) {
      this.recalculateAll();
    }
    return applied;
  }

  /* --------------------------------------------------------------------------
   * UI & Layout Queries
   * -------------------------------------------------------------------------- */

  setDisplayMode(mode: GridDisplayMode): void {
    this.displayMode = mode;
    this.contentVersion++;
  }
  getDisplayMode(): GridDisplayMode {
    return this.displayMode;
  }
  setLocale(localeId: SupportedLocaleId): void {
    this.localeId = localeId;
    this.contentVersion++;
  }
  getLocale(): SupportedLocaleId {
    return this.localeId;
  }
  attachPluginRegistry(registry: PluginRegistry | null): void {
    this.pluginRegistry = registry;
    this.contentVersion++;
    this.recalculateAll();
  }

  getActiveSheetIndex(): number {
    return this.activeSheetIdx;
  }
  setActiveSheetIndex(index: number): void {
    if (index >= 0 && index < this.sheets.length && index !== this.activeSheetIdx) {
      this.activeSheetIdx = index;
      this.contentVersion++;
      this.emitSheetChange('switch');
    }
  }
  listSheets(): readonly SheetTabInfo[] {
    return this.sheets.map((s, index) => ({
      id: s.id,
      index,
      name: s.name,
    }));
  }
  addSheet(name?: string): number {
    const lc = this.localeId.toLowerCase();
    const baseName =
      name?.trim() ||
      (lc.startsWith('vi')
        ? `Trang tính ${this.sheets.length + 1}`
        : lc.startsWith('zh')
          ? `工作表${this.sheets.length + 1}`
          : `Sheet${this.sheets.length + 1}`);
    let uniqueName = baseName;
    let suffix = 2;
    while (this.sheets.some((s) => s.name.toLowerCase() === uniqueName.toLowerCase())) {
      uniqueName = `${baseName} (${suffix++})`;
    }
    this.sheets.push(this.createEmptySheet(uniqueName, 1_000, 52));
    this.activeSheetIdx = this.sheets.length - 1;
    this.emitSheetChange('add');
    return this.activeSheetIdx;
  }
  renameSheet(sheetIdx: number, newName: string): void {
    const trimmed = newName.trim().slice(0, 31);
    if (!trimmed) return;
    const sheet = this.sheets[sheetIdx];
    if (!sheet || sheet.name === trimmed) return;
    if (
      this.sheets.some(
        (s, i) => i !== sheetIdx && s.name.toLowerCase() === trimmed.toLowerCase(),
      )
    ) {
      return;
    }
    sheet.name = trimmed;
    this.recalculateAll();
    this.emitSheetChange('rename');
  }
  deleteSheet(sheetIdx: number): boolean {
    if (this.sheets.length <= 1 || sheetIdx < 0 || sheetIdx >= this.sheets.length) {
      return false;
    }
    this.sheets.splice(sheetIdx, 1);
    if (this.activeSheetIdx >= this.sheets.length) {
      this.activeSheetIdx = this.sheets.length - 1;
    }
    this.recalculateAll();
    this.emitSheetChange('delete');
    return true;
  }
  removeSheet(sheetIdx: number): boolean {
    return this.deleteSheet(sheetIdx);
  }

  getSheetMetrics(sheetIdx: number): SheetLayoutMetrics {
    const sheet = this.getSheet(sheetIdx);
    const digits = String(sheet.rowCount).length;
    const baseRowHeader = this.displayMode === 'table' ? 40 : 44;
    // docs/DESIGN.md §4.2: auto-expand row header when row count exceeds 5 digits (>= 100,000)
    const rowHeaderWidthPx = digits > 5 ? baseRowHeader + (digits - 5) * 7 : baseRowHeader;
    const colHeaderHeightPx = this.displayMode === 'table' ? 32 : 28;

    const frozenWidthPx =
      sheet.frozenCols > 0 ? this.getColOffsetPx(sheetIdx, sheet.frozenCols) : 0;
    const frozenHeightPx =
      sheet.frozenRows > 0 ? this.getRowOffsetPx(sheetIdx, sheet.frozenRows) : 0;

    return {
      sheetIndex: sheetIdx,
      rowCount: sheet.rowCount,
      colCount: sheet.colCount,
      defaultRowHeightPx: DEFAULT_ROW_HEIGHT_PX,
      defaultColWidthPx: DEFAULT_COL_WIDTH_PX,
      rowHeaderWidthPx,
      colHeaderHeightPx,
      frozenRows: sheet.frozenRows,
      frozenCols: sheet.frozenCols,
      frozenWidthPx,
      frozenHeightPx,
      totalContentWidthPx: this.getColOffsetPx(sheetIdx, sheet.colCount),
      totalContentHeightPx: this.getRowOffsetPx(sheetIdx, sheet.rowCount),
    };
  }

  private activeLocalFilterView(sheet: LightSheetData): LightFilterViewRecord | null {
    if (!sheet.activeFilterViewId) return null;
    return sheet.filterViews.find((v) => v.id === sheet.activeFilterViewId) ?? null;
  }

  getRowHeightPx(sheetIdx: number, row: number): number {
    const sheet = this.getSheet(sheetIdx);
    if (this.isRowHidden(sheetIdx, row)) return 0;
    return sheet.rowHeights.get(row) ?? DEFAULT_ROW_HEIGHT_PX;
  }

  getColWidthPx(sheetIdx: number, col: number): number {
    const sheet = this.getSheet(sheetIdx);
    if (sheet.hiddenCols.has(col)) return 0;
    return sheet.colWidths.get(col) ?? DEFAULT_COL_WIDTH_PX;
  }

  isRowHidden(sheetIdx: number, row: number): boolean {
    const sheet = this.getSheet(sheetIdx);
    if (sheet.hiddenRows.has(row)) return true;
    const fv = this.activeLocalFilterView(sheet);
    return fv ? fv.hiddenRows.has(row) : false;
  }

  isColHidden(sheetIdx: number, col: number): boolean {
    return this.getSheet(sheetIdx).hiddenCols.has(col);
  }

  getRowOffsetPx(sheetIdx: number, row: number): number {
    const sheet = this.getSheet(sheetIdx);
    const clamped = Math.max(0, row);
    const fvHidden = this.activeLocalFilterView(sheet)?.hiddenRows;
    let offset = clamped * DEFAULT_ROW_HEIGHT_PX;
    for (const [r, h] of sheet.rowHeights.entries()) {
      if (r < clamped && !sheet.hiddenRows.has(r) && !fvHidden?.has(r)) {
        offset += h - DEFAULT_ROW_HEIGHT_PX;
      }
    }
    for (const hiddenRow of sheet.hiddenRows) {
      if (hiddenRow < clamped) {
        offset -= DEFAULT_ROW_HEIGHT_PX;
      }
    }
    if (fvHidden) {
      for (const hiddenRow of fvHidden) {
        if (hiddenRow < clamped && !sheet.hiddenRows.has(hiddenRow)) {
          offset -= DEFAULT_ROW_HEIGHT_PX;
        }
      }
    }
    return Math.max(0, offset);
  }

  getColOffsetPx(sheetIdx: number, col: number): number {
    const sheet = this.getSheet(sheetIdx);
    const clamped = Math.max(0, col);
    let offset = clamped * DEFAULT_COL_WIDTH_PX;
    for (const [c, w] of sheet.colWidths.entries()) {
      if (c < clamped && !sheet.hiddenCols.has(c)) {
        offset += w - DEFAULT_COL_WIDTH_PX;
      }
    }
    for (const hiddenCol of sheet.hiddenCols) {
      if (hiddenCol < clamped) {
        offset -= DEFAULT_COL_WIDTH_PX;
      }
    }
    return Math.max(0, offset);
  }

  rowAtContentY(
    sheetIdx: number,
    contentY: number,
  ): { readonly row: number; readonly offsetPx: number } {
    const sheet = this.getSheet(sheetIdx);
    if (contentY <= 0) return { row: 0, offsetPx: 0 };
    let lo = 0;
    let hi = sheet.rowCount - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      if (this.getRowOffsetPx(sheetIdx, mid) <= contentY) {
        lo = mid;
      } else {
        hi = mid - 1;
      }
    }
    while (lo < sheet.rowCount - 1 && this.isRowHidden(sheetIdx, lo)) {
      lo++;
    }
    return {
      row: lo,
      offsetPx: Math.max(0, contentY - this.getRowOffsetPx(sheetIdx, lo)),
    };
  }

  colAtContentX(
    sheetIdx: number,
    contentX: number,
  ): { readonly col: number; readonly offsetPx: number } {
    const sheet = this.getSheet(sheetIdx);
    if (contentX <= 0) return { col: 0, offsetPx: 0 };
    let lo = 0;
    let hi = sheet.colCount - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      if (this.getColOffsetPx(sheetIdx, mid) <= contentX) {
        lo = mid;
      } else {
        hi = mid - 1;
      }
    }
    while (lo < sheet.colCount - 1 && sheet.hiddenCols.has(lo)) {
      lo++;
    }
    return {
      col: lo,
      offsetPx: Math.max(0, contentX - this.getColOffsetPx(sheetIdx, lo)),
    };
  }

  setRowHeight(sheetIdx: number, row: number, heightPx: number): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.rowHeights.set(row, Math.max(MIN_ROW_HEIGHT_PX, Math.round(heightPx)));
  }

  setColWidth(sheetIdx: number, col: number, widthPx: number): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.colWidths.set(col, Math.max(MIN_COL_WIDTH_PX, Math.round(widthPx)));
  }

  ensureGridSize(sheetIdx: number, minRows: number, minCols: number): boolean {
    const sheet = this.getSheet(sheetIdx);
    const nextRows = Math.min(EXCEL_MAX_ROWS, Math.max(sheet.rowCount, Math.trunc(minRows)));
    const nextCols = Math.min(EXCEL_MAX_COLS, Math.max(sheet.colCount, Math.trunc(minCols)));
    if (nextRows === sheet.rowCount && nextCols === sheet.colCount) {
      return false;
    }
    sheet.rowCount = nextRows;
    sheet.colCount = nextCols;
    return true;
  }

  previewRowHeight(sheetIdx: number, row: number, heightPx: number): void {
    this.setRowHeight(sheetIdx, row, heightPx);
    this.contentVersion++;
  }

  previewColWidth(sheetIdx: number, col: number, widthPx: number): void {
    this.setColWidth(sheetIdx, col, widthPx);
    this.contentVersion++;
  }

  autoFitColumn(sheetIdx: number, col: number): number {
    this.pushUndoSnapshot();
    return this.autoFitColInternal(sheetIdx, col);
  }

  private autoFitColInternal(sheetIdx: number, col: number): number {
    const sheet = this.getSheet(sheetIdx);
    let maxChars = colIndexToLetters(col).length + 2;
    for (let r = 0; r <= sheet.maxUsedRow; r++) {
      const snap = this.getCellSnapshot(sheetIdx, r, col);
      for (const line of snap.displayText.split('\n')) {
        maxChars = Math.max(maxChars, textUnits(line));
      }
    }
    const filterPad =
      sheet.autoFilterRange &&
      col >= sheet.autoFilterRange.startCol &&
      col <= sheet.autoFilterRange.endCol
        ? 24
        : 0;
    const targetWidth = Math.min(420, Math.max(MIN_COL_WIDTH_PX, maxChars * 7.5 + 20 + filterPad));
    this.setColWidth(sheetIdx, col, targetWidth);
    return Math.round(targetWidth);
  }

  private measureWrappedRowHeightPx(sheetIdx: number, row: number): number {
    const sheet = this.getSheet(sheetIdx);
    let best = 0;
    for (let c = 0; c <= sheet.maxUsedCol; c++) {
      const rec = sheet.cells.get(`${row}:${c}`);
      if (!rec) continue;
      const text = this.formatCellDisplay(rec);
      if (!text) continue;
      const pt = rec.style.fontSizePt ?? 11;
      const charW = 7.2 * (pt / 11) * (rec.style.bold ? 1.08 : 1);
      const availW = Math.max(12, this.getColWidthPx(sheetIdx, c) - 12);
      const perLine = Math.max(1, Math.floor(availW / charW));
      const lines = rec.style.wrap
        ? text
            .split('\n')
            .reduce((acc, ln) => acc + Math.max(1, Math.ceil(textUnits(ln) / perLine)), 0)
        : 1;
      const first = Math.max(DEFAULT_ROW_HEIGHT_PX, Math.ceil(pt * 1.85 + 6));
      const more = Math.ceil(pt * (12 / 11) * 1.5);
      const px = Math.min(409, first + more * Math.max(0, lines - 1));
      if (px > best) best = px;
    }
    return best;
  }

  setAxisSize(sheetIdx: number, axis: Axis, spans: readonly AxisSpan[], sizePx: number): void {
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const maxIdx = axis === 'col' ? sheet.colCount - 1 : sheet.rowCount - 1;
    for (const [first, last] of spans) {
      const lo = Math.max(0, Math.min(first, last));
      const hi = Math.min(maxIdx, Math.max(first, last));
      for (let idx = lo; idx <= hi; idx++) {
        if (axis === 'col') this.setColWidth(sheetIdx, idx, sizePx);
        else this.setRowHeight(sheetIdx, idx, sizePx);
      }
    }
    this.contentVersion++;
  }

  autoFit(sheetIdx: number, axis: Axis, spans: readonly AxisSpan[]): void {
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const maxIdx = axis === 'col' ? sheet.colCount - 1 : sheet.rowCount - 1;
    for (const [first, last] of spans) {
      const lo = Math.max(0, Math.min(first, last));
      const hi = Math.min(maxIdx, Math.max(first, last));
      for (let idx = lo; idx <= hi; idx++) {
        if (axis === 'col') {
          this.autoFitColInternal(sheetIdx, idx);
        } else {
          const needed = this.measureWrappedRowHeightPx(sheetIdx, idx);
          this.setRowHeight(
            sheetIdx,
            idx,
            needed > DEFAULT_ROW_HEIGHT_PX ? needed : DEFAULT_ROW_HEIGHT_PX,
          );
        }
      }
    }
    this.contentVersion++;
  }

  fillDownEnd(sheetIdx: number, range: CellRange): number {
    const sheet = this.getSheet(sheetIdx);
    const r = normalizeRange(range);
    const neighborCols = [r.startCol - 1, r.endCol + 1].filter(
      (c) => c >= 0 && c < sheet.colCount,
    );
    let bestEnd = r.endRow;
    for (const c of neighborCols) {
      const startHasData =
        this.getCellSnapshot(sheetIdx, r.startRow, c).valueKind !== 'empty' ||
        this.getCellSnapshot(sheetIdx, r.endRow + 1, c).valueKind !== 'empty';
      if (!startHasData) continue;
      let cur = r.endRow;
      while (
        cur + 1 <= sheet.maxUsedRow &&
        this.getCellSnapshot(sheetIdx, cur + 1, c).valueKind !== 'empty'
      ) {
        cur += 1;
      }
      if (cur > bestEnd) bestEnd = cur;
    }
    return bestEnd;
  }

  setFreezePanes(sheetIdx: number, frozenRows: number, frozenCols: number): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.frozenRows = Math.max(0, Math.min(sheet.rowCount - 1, Math.trunc(frozenRows)));
    sheet.frozenCols = Math.max(0, Math.min(sheet.colCount - 1, Math.trunc(frozenCols)));
  }

  getCellSnapshot(sheetIdx: number, row: number, col: number): CellSnapshot {
    const sheet = this.getSheet(sheetIdx);
    const rec = sheet.cells.get(`${row}:${col}`);
    if (!rec) {
      return {
        row,
        col,
        rawInput: '',
        editText: '',
        displayText: '',
        valueKind: 'empty',
        rawValue: null,
        style: {},
      };
    }

    const displayText = this.formatCellDisplay(rec);
    // Format editText using active locale decimal separator without grouping (vi-VN: "12,5", en-US: "12.5")
    let editText = rec.rawInput;
    if (rec.formula) {
      editText = rec.formula;
    } else if (rec.valueKind === 'number' && typeof rec.rawValue === 'number') {
      editText =
        rec.style.numberFormat === 'percent'
          ? `${formatNumberForLocale(rec.rawValue * 100, this.localeId)}%`
          : formatNumberForLocale(rec.rawValue, this.localeId);
    } else if (rec.rawInput.startsWith("'")) {
      editText = rec.rawInput;
    } else if (rec.rawValue !== null) {
      editText = String(rec.rawValue);
    }

    return {
      row,
      col,
      rawInput: rec.rawInput,
      editText,
      displayText,
      ...(rec.formula ? { formula: rec.formula } : {}),
      valueKind: rec.valueKind,
      rawValue: rec.rawValue,
      ...(rec.comment ? { comment: rec.comment } : {}),
      style: { ...rec.style },
    };
  }

  private formatCellDisplay(rec: LightCellRecord): string {
    if (rec.valueKind === 'empty' || rec.rawValue === null) return '';
    if (rec.valueKind === 'boolean') return rec.rawValue ? 'TRUE' : 'FALSE';
    if (rec.valueKind === 'error' || rec.valueKind === 'text') return String(rec.rawValue);
    if (typeof rec.rawValue !== 'number') return String(rec.rawValue);

    const customCode = rec.style.numberFormatCode;
    if (customCode && customCode.trim().length > 0 && customCode.toLowerCase() !== 'general') {
      const sections = splitExcelFormatSections(customCode);
      const isNegativeWithBranch = rec.rawValue < 0 && sections.length >= 2;
      const activeSection = isNegativeWithBranch ? sections[1]! : (sections[0] ?? customCode);
      const dotMatch = /\.(0+)/.exec(activeSection);
      const fracDigits = dotMatch ? dotMatch[1]!.length : 0;
      const isPct = activeSection.includes('%');
      const useGroup = activeSection.includes(',');
      const symMatch = /[₫¥$€£]/.exec(activeSection);
      const sym = symMatch ? symMatch[0] : undefined;
      const numVal = isNegativeWithBranch ? Math.abs(rec.rawValue) : rec.rawValue;
      const formatted = formatNumberForLocale(numVal, this.localeId, {
        isPercent: isPct,
        useGrouping: useGroup,
        minFractionDigits: fracDigits,
        maxFractionDigits: fracDigits,
        ...(sym ? { currencySymbol: sym } : {}),
      });
      if (isNegativeWithBranch) {
        return activeSection.includes('(') && activeSection.includes(')')
          ? `(${formatted})`
          : activeSection.includes('-')
            ? `-${formatted}`
            : formatted;
      }
      return formatted;
    }

    const fmt = rec.style.numberFormat ?? 'general';
    switch (fmt) {
      case 'number':
        return formatNumberForLocale(rec.rawValue, this.localeId, {
          useGrouping: true,
          minFractionDigits: 2,
          maxFractionDigits: 2,
        });
      case 'percent':
        return formatNumberForLocale(rec.rawValue, this.localeId, {
          isPercent: true,
          minFractionDigits: 1,
          maxFractionDigits: 2,
        });
      case 'currency': {
        const lc = this.localeId.toLowerCase();
        return formatNumberForLocale(rec.rawValue, this.localeId, {
          useGrouping: true,
          minFractionDigits: 0,
          maxFractionDigits: 0,
          currencySymbol: lc.startsWith('vi') ? '₫' : lc.startsWith('zh') ? '¥' : '$',
        });
      }
      case 'date': {
        // Excel 1900 serial date preview
        const epochMs = Date.UTC(1899, 11, 30) + Math.round(rec.rawValue) * 86_400_000;
        const dt = new Date(epochMs);
        const dd = String(dt.getUTCDate()).padStart(2, '0');
        const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
        const yyyy = dt.getUTCFullYear();
        const lc = this.localeId.toLowerCase();
        if (lc.startsWith('vi')) return `${dd}/${mm}/${yyyy}`;
        if (lc.startsWith('zh')) return `${yyyy}/${Number(mm)}/${Number(dd)}`;
        return `${mm}/${dd}/${yyyy}`;
      }
      case 'text':
      case 'general':
      default:
        return formatNumberForLocale(rec.rawValue, this.localeId, {
          useGrouping: false,
        });
    }
  }

  clearRangeContents(sheetIdx: number, range: CellRange, _nowMs = Date.now()): void {
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const r = normalizeRange(range);
    const area = (r.endRow - r.startRow + 1) * (r.endCol - r.startCol + 1);
    if (area > sheet.cells.size * 2) {
      for (const key of Array.from(sheet.cells.keys())) {
        const sep = key.indexOf(':');
        const row = Number(key.slice(0, sep));
        const col = Number(key.slice(sep + 1));
        if (cellInRange(row, col, r)) {
          this.writeCellInternal(sheetIdx, row, col, '', true);
        }
      }
    } else {
      for (let row = r.startRow; row <= r.endRow; row++) {
        for (let col = r.startCol; col <= r.endCol; col++) {
          this.writeCellInternal(sheetIdx, row, col, '', true);
        }
      }
    }
    sheet.usedBoundsDirty = true;
    this.recalculateAll();
  }

  private hasNonDefaultLightStyle(st: LightCellRecord['style']): boolean {
    if (st.fontFamily) return true;
    if (st.fontSizePt !== undefined && st.fontSizePt !== 11) return true;
    if (st.bold || st.italic || st.underline || st.strike || st.wrap || st.checkbox) return true;
    if (st.fgColor || st.bgColor) return true;
    if (st.hAlign && st.hAlign !== 'general') return true;
    if (st.vAlign && st.vAlign !== 'middle') return true;
    if ((st.indent ?? 0) > 0) return true;
    if (st.numberFormat && st.numberFormat !== 'general') return true;
    if (st.numberFormatCode && st.numberFormatCode.toLowerCase() !== 'general') return true;
    if (st.borders && (st.borders.top || st.borders.right || st.borders.bottom || st.borders.left)) {
      return true;
    }
    return false;
  }

  private ensureLightUsedBounds(sheet: LightSheetData): void {
    if (!sheet.usedBoundsDirty) return;
    let hasAny = false;
    let maxR = 0;
    let maxC = 0;
    for (const [key, rec] of sheet.cells.entries()) {
      if (
        rec.valueKind === 'empty' &&
        !rec.comment &&
        !this.hasNonDefaultLightStyle(rec.style)
      ) {
        continue;
      }
      const sep = key.indexOf(':');
      const row = Number(key.slice(0, sep));
      const col = Number(key.slice(sep + 1));
      hasAny = true;
      if (row > maxR) maxR = row;
      if (col > maxC) maxC = col;
    }
    for (const m of sheet.merges) {
      hasAny = true;
      if (m.endRow > maxR) maxR = m.endRow;
      if (m.endCol > maxC) maxC = m.endCol;
    }
    sheet.hasUsedContent = hasAny;
    sheet.maxUsedRow = hasAny ? maxR : 0;
    sheet.maxUsedCol = hasAny ? maxC : 0;
    sheet.usedBoundsDirty = false;
  }

  private patchAddsNonDefaultLightStyle(patch: CellStylePatch): boolean {
    if (patch.fontFamily) return true;
    if (patch.fontSizePt !== undefined && patch.fontSizePt !== 11) return true;
    if (patch.bold || patch.italic || patch.underline || patch.strike || patch.wrap || patch.checkbox) {
      return true;
    }
    if (patch.fgColor || patch.bgColor) return true;
    if (patch.hAlign !== undefined && patch.hAlign !== 'general') return true;
    if (patch.vAlign !== undefined && patch.vAlign !== 'middle') return true;
    if ((patch.indent ?? 0) > 0) return true;
    if (patch.numberFormat !== undefined && patch.numberFormat !== 'general') return true;
    if (
      patch.numberFormatCode !== undefined &&
      patch.numberFormatCode.trim().length > 0 &&
      patch.numberFormatCode.trim().toLowerCase() !== 'general'
    ) {
      return true;
    }
    if (
      patch.borders &&
      (patch.borders.top || patch.borders.right || patch.borders.bottom || patch.borders.left)
    ) {
      return true;
    }
    return false;
  }

  setRangeStyle(
    sheetIdx: number,
    range: CellRange,
    patch: CellStylePatch,
    _nowMs = Date.now(),
  ): void {
    this.hadCellMutations = true;
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const r = normalizeRange(range);
    const area = (r.endRow - r.startRow + 1) * (r.endCol - r.startCol + 1);
    const addsNonDefault = this.patchAddsNonDefaultLightStyle(patch);

    const applyToCoord = (row: number, col: number): void => {
      const key = `${row}:${col}`;
      let rec = sheet.cells.get(key);
      if (!rec) {
        if (!addsNonDefault) return;
        rec = {
          rawInput: '',
          valueKind: 'empty',
          rawValue: null,
          style: {},
        };
        sheet.cells.set(key, rec);
      }
      if (addsNonDefault) {
        if (row > sheet.maxUsedRow) sheet.maxUsedRow = row;
        if (col > sheet.maxUsedCol) sheet.maxUsedCol = col;
      }

      const st = rec.style;
      if (patch.fontFamily !== undefined) {
        if (patch.fontFamily === null) delete st.fontFamily;
        else st.fontFamily = patch.fontFamily;
      }
      if (patch.fontSizePt !== undefined) {
        if (patch.fontSizePt === 11) delete st.fontSizePt;
        else st.fontSizePt = patch.fontSizePt;
      }
      if (patch.bold !== undefined) st.bold = patch.bold;
      if (patch.italic !== undefined) st.italic = patch.italic;
      if (patch.underline !== undefined) st.underline = patch.underline;
      if (patch.strike !== undefined) st.strike = patch.strike;
      if (patch.fgColor !== undefined) {
        if (patch.fgColor === null) delete st.fgColor;
        else st.fgColor = patch.fgColor;
      }
      if (patch.bgColor !== undefined) {
        if (patch.bgColor === null) delete st.bgColor;
        else st.bgColor = patch.bgColor;
      }
      if (patch.hAlign !== undefined) st.hAlign = patch.hAlign;
      if (patch.vAlign !== undefined) st.vAlign = patch.vAlign;
      if (patch.wrap !== undefined) st.wrap = patch.wrap;
      if (patch.indent !== undefined) st.indent = Math.max(0, Math.min(15, patch.indent));
      if (patch.numberFormatCode !== undefined) {
        const trimmed = patch.numberFormatCode.trim();
        if (!trimmed || trimmed.toLowerCase() === 'general') {
          st.numberFormat = 'general';
          delete st.numberFormatCode;
        } else {
          st.numberFormatCode = trimmed;
          st.numberFormat =
            trimmed === '@'
              ? 'text'
              : trimmed.includes('%')
                ? 'percent'
                : /[₫$€£¥]/.test(trimmed)
                  ? 'currency'
                  : 'number';
        }
      } else if (patch.numberFormat !== undefined) {
        st.numberFormat = patch.numberFormat;
        delete st.numberFormatCode;
      }
      if (patch.checkbox !== undefined) {
        st.checkbox = patch.checkbox;
        if (patch.checkbox && rec.valueKind === 'empty') {
          rec.valueKind = 'boolean';
          rec.rawValue = false;
          rec.rawInput = 'FALSE';
        }
      }
      if (patch.borders !== undefined) {
        const nextBorders: NonNullable<LightCellRecord['style']['borders']> = {
          ...(st.borders ?? {}),
        };
        if (patch.borders.top !== undefined) {
          if (patch.borders.top === null) delete nextBorders.top;
          else nextBorders.top = patch.borders.top;
        }
        if (patch.borders.right !== undefined) {
          if (patch.borders.right === null) delete nextBorders.right;
          else nextBorders.right = patch.borders.right;
        }
        if (patch.borders.bottom !== undefined) {
          if (patch.borders.bottom === null) delete nextBorders.bottom;
          else nextBorders.bottom = patch.borders.bottom;
        }
        if (patch.borders.left !== undefined) {
          if (patch.borders.left === null) delete nextBorders.left;
          else nextBorders.left = patch.borders.left;
        }
        if (
          !nextBorders.top &&
          !nextBorders.right &&
          !nextBorders.bottom &&
          !nextBorders.left
        ) {
          delete st.borders;
        } else {
          st.borders = nextBorders;
        }
      }
      if (rec.valueKind === 'empty' && !rec.comment && !this.hasNonDefaultLightStyle(st)) {
        sheet.cells.delete(key);
        sheet.usedBoundsDirty = true;
      } else {
        sheet.hasUsedContent = true;
      }
    };

    if (!addsNonDefault && area > sheet.cells.size * 2) {
      for (const key of Array.from(sheet.cells.keys())) {
        const sep = key.indexOf(':');
        const row = Number(key.slice(0, sep));
        const col = Number(key.slice(sep + 1));
        if (cellInRange(row, col, r)) {
          applyToCoord(row, col);
        }
      }
      sheet.usedBoundsDirty = true;
      return;
    }

    for (let row = r.startRow; row <= r.endRow; row++) {
      for (let col = r.startCol; col <= r.endCol; col++) {
        applyToCoord(row, col);
      }
      if (patch.wrap === true && row <= sheet.maxUsedRow) {
        const needed = this.measureWrappedRowHeightPx(sheetIdx, row);
        if (needed > this.getRowHeightPx(sheetIdx, row)) {
          this.setRowHeight(sheetIdx, row, needed);
        }
      }
    }
  }

  setCellComment(sheetIdx: number, row: number, col: number, comment: string | null): void {
    const sheet = this.getSheet(sheetIdx);
    const key = `${row}:${col}`;
    let rec = sheet.cells.get(key);
    if (!comment || comment.trim().length === 0) {
      if (rec) delete rec.comment;
      return;
    }
    if (!rec) {
      rec = { rawInput: '', valueKind: 'empty', rawValue: null, style: {} };
      sheet.cells.set(key, rec);
    }
    rec.comment = comment.trim();
  }

  countNonEmptyInRange(
    sheetIdx: number,
    range: CellRange,
  ): { readonly nonEmptyCount: number; readonly topLeftNonEmpty: boolean; readonly firstNonEmptyText: string | null } {
    const norm = normalizeRange(range);
    const sheet = this.getSheet(sheetIdx);
    const topLeftRec = sheet.cells.get(`${norm.startRow}:${norm.startCol}`);
    const topLeftNonEmpty = Boolean(
      topLeftRec && !topLeftRec.spillGhost && (topLeftRec.valueKind !== 'empty' || topLeftRec.formula),
    );
    let nonEmptyCount = 0;
    let firstNonEmptyText: string | null = null;
    for (let r = norm.startRow; r <= norm.endRow; r++) {
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const rec = sheet.cells.get(`${r}:${c}`);
        if (rec && !rec.spillGhost && (rec.valueKind !== 'empty' || rec.formula)) {
          nonEmptyCount++;
          if (firstNonEmptyText === null) {
            firstNonEmptyText = rec.rawInput;
          }
        }
      }
    }
    return { nonEmptyCount, topLeftNonEmpty, firstNonEmptyText };
  }

  mergeRange(sheetIdx: number, range: CellRange): boolean {
    const norm = normalizeRange(range);
    if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
      return false;
    }
    const sheet = this.getSheet(sheetIdx);
    if (sheet.merges.some((m) => rangesIntersect(m, norm))) {
      return false;
    }
    const info = this.countNonEmptyInRange(sheetIdx, norm);
    this.pushUndoSnapshot();
    if (!info.topLeftNonEmpty && info.firstNonEmptyText !== null) {
      this.writeCellInternal(sheetIdx, norm.startRow, norm.startCol, info.firstNonEmptyText, false);
    }
    for (let r = norm.startRow; r <= norm.endRow; r++) {
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        if (r === norm.startRow && c === norm.startCol) continue;
        if (sheet.cells.has(`${r}:${c}`)) {
          this.writeCellInternal(sheetIdx, r, c, '', true);
        }
      }
    }
    sheet.merges.push(norm);
    sheet.usedBoundsDirty = true;
    this.recalculateAll();
    return true;
  }

  unmergeRange(sheetIdx: number, range: CellRange): boolean {
    const norm = normalizeRange(range);
    const sheet = this.getSheet(sheetIdx);
    const before = sheet.merges.length;
    const kept = sheet.merges.filter((m) => !rangesIntersect(m, norm));
    if (kept.length === before) return false;
    this.pushUndoSnapshot();
    sheet.merges = kept;
    return true;
  }

  getMergedRegionAt(sheetIdx: number, row: number, col: number): CellRange | null {
    const sheet = this.getSheet(sheetIdx);
    for (const m of sheet.merges) {
      if (cellInRange(row, col, m)) return m;
    }
    return null;
  }

  listMergedRegions(sheetIdx: number): readonly CellRange[] {
    return this.getSheet(sheetIdx).merges.slice();
  }

  getSelectionAggregates(sheetIdx: number, ranges: readonly CellRange[]): SelectionAggregates {
    const sheet = this.getSheet(sheetIdx);
    const normRanges = ranges.map(normalizeRange);
    let count = 0;
    let numericCount = 0;
    let sum = 0;
    let min = Number.POSITIVE_INFINITY;
    let max = Number.NEGATIVE_INFINITY;

    // Sparse O(populated) iteration over `sheet.cells` avoids dense `maxUsedRow * maxUsedCol` scans.
    for (const [key, rec] of sheet.cells.entries()) {
      if (rec.valueKind === 'empty') continue;
      const sep = key.indexOf(':');
      const row = Number(key.slice(0, sep));
      if (this.isRowHidden(sheetIdx, row)) continue;
      const col = Number(key.slice(sep + 1));
      let inside = false;
      for (let i = 0; i < normRanges.length; i++) {
        const r = normRanges[i]!;
        if (row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol) {
          inside = true;
          break;
        }
      }
      if (!inside) continue;
      count++;
      if (rec.valueKind === 'number' && typeof rec.rawValue === 'number' && Number.isFinite(rec.rawValue)) {
        numericCount++;
        sum += rec.rawValue;
        if (rec.rawValue < min) min = rec.rawValue;
        if (rec.rawValue > max) max = rec.rawValue;
      }
    }

    return {
      count,
      numericCount,
      sum: numericCount > 0 ? round15Significant(sum) : null,
      average: numericCount > 0 ? round15Significant(sum / numericCount) : null,
      min: numericCount > 0 ? min : null,
      max: numericCount > 0 ? max : null,
    };
  }

  getClipboardBlock(sheetIdx: number, range: CellRange): ClipboardGridBlock {
    const norm = normalizeRange(range);
    const rowCount = norm.endRow - norm.startRow + 1;
    const colCount = norm.endCol - norm.startCol + 1;
    const cells: ClipboardCellData[][] = [];

    for (let r = 0; r < rowCount; r++) {
      const rowArr: ClipboardCellData[] = [];
      for (let c = 0; c < colCount; c++) {
        const snap = this.getCellSnapshot(sheetIdx, norm.startRow + r, norm.startCol + c);
        rowArr.push({
          kind: snap.valueKind,
          rawValue: snap.rawValue,
          displayText: snap.displayText,
          ...(snap.formula ? { formula: snap.formula } : {}),
          style: snap.style,
        });
      }
      cells.push(rowArr);
    }

    const merges: ClipboardMergeSpan[] = [];
    for (const m of this.getSheet(sheetIdx).merges) {
      if (
        m.startRow >= norm.startRow &&
        m.endRow <= norm.endRow &&
        m.startCol >= norm.startCol &&
        m.endCol <= norm.endCol
      ) {
        merges.push({
          rowOffset: m.startRow - norm.startRow,
          colOffset: m.startCol - norm.startCol,
          rowSpan: m.endRow - m.startRow + 1,
          colSpan: m.endCol - m.startCol + 1,
        });
      }
    }

    return {
      rowCount,
      colCount,
      cells,
      merges,
      origin: { row: norm.startRow, col: norm.startCol },
    };
  }

  applyParsedClipboard(
    sheetIdx: number,
    startRow: number,
    startCol: number,
    parsed: ParsedClipboardGrid,
    _nowMs = Date.now(),
  ): CellRange {
    if (parsed.rowCount <= 0 || parsed.colCount <= 0) {
      return { startRow, startCol, endRow: startRow, endCol: startCol };
    }
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const destRange: CellRange = {
      startRow,
      startCol,
      endRow: Math.min(EXCEL_MAX_ROWS - 1, startRow + parsed.rowCount - 1),
      endCol: Math.min(EXCEL_MAX_COLS - 1, startCol + parsed.colCount - 1),
    };

    // Remove conflicting merges inside paste target
    sheet.merges = sheet.merges.filter((m) => !rangesIntersect(m, destRange));

    for (let r = 0; r < parsed.rowCount; r++) {
      const rr = startRow + r;
      if (rr >= EXCEL_MAX_ROWS) break;
      const srcRow = parsed.cells[r] ?? [];
      for (let c = 0; c < parsed.colCount; c++) {
        const cc = startCol + c;
        if (cc >= EXCEL_MAX_COLS) break;
        const cell = srcRow[c];
        if (!cell) continue;
        const origin = parsed.sourceOrigin;
        const input =
          origin && cell.inputText.startsWith('=')
            ? shiftFormula(cell.inputText, startRow - origin.row, startCol - origin.col)
            : cell.inputText;
        this.writeCellInternal(sheetIdx, rr, cc, input, false);
        if (cell.style) {
          const key = `${rr}:${cc}`;
          let rec = sheet.cells.get(key);
          if (!rec) {
            rec = { rawInput: '', valueKind: 'empty', rawValue: null, style: {} };
            sheet.cells.set(key, rec);
          }
          rec.style = {
            ...rec.style,
            ...(cell.style.fontFamily !== undefined ? { fontFamily: cell.style.fontFamily } : {}),
            ...(cell.style.fontSizePt !== undefined ? { fontSizePt: cell.style.fontSizePt } : {}),
            ...(cell.style.bold !== undefined ? { bold: cell.style.bold } : {}),
            ...(cell.style.italic !== undefined ? { italic: cell.style.italic } : {}),
            ...(cell.style.underline !== undefined ? { underline: cell.style.underline } : {}),
            ...(cell.style.strike !== undefined ? { strike: cell.style.strike } : {}),
            ...(cell.style.bgColor !== undefined ? { bgColor: cell.style.bgColor } : {}),
            ...(cell.style.fgColor !== undefined ? { fgColor: cell.style.fgColor } : {}),
            ...(cell.style.hAlign !== undefined ? { hAlign: cell.style.hAlign } : {}),
            ...(cell.style.vAlign !== undefined ? { vAlign: cell.style.vAlign } : {}),
            ...(cell.style.wrap !== undefined ? { wrap: cell.style.wrap } : {}),
            ...numberFormatCategory(cell.style.numberFormat),
            ...(cell.style.borders !== undefined ? { borders: cell.style.borders } : {}),
          };
        }
      }
    }

    for (const m of parsed.merges) {
      const mRange: CellRange = {
        startRow: startRow + m.rowOffset,
        startCol: startCol + m.colOffset,
        endRow: startRow + m.rowOffset + m.rowSpan - 1,
        endCol: startCol + m.colOffset + m.colSpan - 1,
      };
      if (
        mRange.endRow < EXCEL_MAX_ROWS &&
        mRange.endCol < EXCEL_MAX_COLS &&
        !sheet.merges.some((existing) => rangesIntersect(existing, mRange))
      ) {
        sheet.merges.push(mRange);
      }
    }

    this.recalculateAll();
    return destRange;
  }

  /* --------------------------------------------------------------------------
   * AutoFilter, Sort, Find & Replace
   * -------------------------------------------------------------------------- */

  setAutoFilterRange(sheetIdx: number, range: CellRange | null): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.autoFilterRange = range ? normalizeRange(range) : null;
    if (!range) {
      sheet.columnFilters.clear();
      sheet.columnColorFilters.clear();
      sheet.hiddenRows.clear();
      sheet.columnSort = null;
    }
  }

  getAutoFilterRange(sheetIdx: number): CellRange | null {
    return this.getSheet(sheetIdx).autoFilterRange;
  }

  private normalizeFilterColorHex(color: string | undefined | null): string | null {
    if (!color) return null;
    try {
      const argb = cssColorToArgb(color);
      if (((argb >>> 24) & 0xff) === 0) return null;
      return argbToHex(argb, false).toUpperCase();
    } catch {
      return null;
    }
  }

  private rowPassesOtherFilters(sheetIdx: number, row: number, excludeCol: number): boolean {
    const sheet = this.getSheet(sheetIdx);
    for (const [filterCol, allowed] of sheet.columnFilters.entries()) {
      if (filterCol === excludeCol) continue;
      const val = this.getCellSnapshot(sheetIdx, row, filterCol).displayText;
      if (!allowed.has(val)) return false;
    }
    for (const [filterCol, colorFilter] of sheet.columnColorFilters.entries()) {
      if (filterCol === excludeCol) continue;
      if (!this.rowMatchesColorFilter(sheetIdx, row, filterCol, colorFilter)) return false;
    }
    return true;
  }

  private rowMatchesColorFilter(
    sheetIdx: number,
    row: number,
    col: number,
    filter: ActiveColorFilter,
  ): boolean {
    const style = this.getCellSnapshot(sheetIdx, row, col).style;
    const actual = this.normalizeFilterColorHex(filter.cellColor ? style.bgColor : style.fgColor);
    const wanted = this.normalizeFilterColorHex(filter.color);
    return actual === wanted;
  }

  getColumnDistinctValues(sheetIdx: number, col: number): readonly FilterValueEntry[] {
    const sheet = this.getSheet(sheetIdx);
    const startRow = sheet.autoFilterRange ? sheet.autoFilterRange.startRow + 1 : 1;
    const endRow = sheet.autoFilterRange ? sheet.autoFilterRange.endRow : sheet.maxUsedRow;
    const counts = new Map<string, number>();
    const activeSet = sheet.columnFilters.get(col);
    const activeColor = sheet.columnColorFilters.get(col);
    const colorMatchedValues = activeColor ? new Set<string>() : null;

    for (let r = startRow; r <= endRow; r++) {
      if (!this.rowPassesOtherFilters(sheetIdx, r, col)) continue;
      const snap = this.getCellSnapshot(sheetIdx, r, col);
      const label = snap.displayText;
      counts.set(label, (counts.get(label) ?? 0) + 1);
      if (activeColor && this.rowMatchesColorFilter(sheetIdx, r, col, activeColor)) {
        colorMatchedValues!.add(label);
      }
    }

    return Array.from(counts.entries())
      .sort(([a], [b]) => a.localeCompare(b, this.localeId))
      .map(([displayText, count]) => ({
        displayText,
        count,
        selected: activeSet
          ? activeSet.has(displayText)
          : colorMatchedValues
            ? colorMatchedValues.has(displayText)
            : true,
      }));
  }

  getColumnColors(sheetIdx: number, col: number): ColumnColorOptions {
    const sheet = this.getSheet(sheetIdx);
    const startRow = sheet.autoFilterRange ? sheet.autoFilterRange.startRow + 1 : 1;
    const endRow = sheet.autoFilterRange ? sheet.autoFilterRange.endRow : sheet.maxUsedRow;
    const fills: string[] = [];
    const fonts: string[] = [];
    const seenFills = new Set<string>();
    const seenFonts = new Set<string>();
    let hasNoFill = false;
    let hasAutoFont = false;

    for (let r = startRow; r <= endRow; r++) {
      if (!this.rowPassesOtherFilters(sheetIdx, r, col)) continue;
      const style = this.getCellSnapshot(sheetIdx, r, col).style;
      const bg = this.normalizeFilterColorHex(style.bgColor);
      if (bg) {
        if (!seenFills.has(bg)) {
          seenFills.add(bg);
          fills.push(bg);
        }
      } else {
        hasNoFill = true;
      }
      const fg = this.normalizeFilterColorHex(style.fgColor);
      if (fg) {
        if (!seenFonts.has(fg)) {
          seenFonts.add(fg);
          fonts.push(fg);
        }
      } else {
        hasAutoFont = true;
      }
    }

    const active = sheet.columnColorFilters.get(col) ?? null;
    return { fills, fonts, hasNoFill, hasAutoFont, active };
  }

  applyColumnFilter(
    sheetIdx: number,
    col: number,
    allowedValues: ReadonlySet<string> | null,
  ): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.columnColorFilters.delete(col);
    if (allowedValues === null) {
      sheet.columnFilters.delete(col);
    } else {
      sheet.columnFilters.set(col, new Set(allowedValues));
    }
    this.recomputeFilteredHiddenRows(sheetIdx);
  }

  setFilterColor(
    sheetIdx: number,
    col: number,
    cellColor: boolean,
    color: string | null,
  ): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.columnFilters.delete(col);
    sheet.columnColorFilters.set(col, {
      cellColor,
      color: this.normalizeFilterColorHex(color),
    });
    this.recomputeFilteredHiddenRows(sheetIdx);
  }

  isColumnFiltered(sheetIdx: number, col: number): boolean {
    const sheet = this.getSheet(sheetIdx);
    return sheet.columnFilters.has(col) || sheet.columnColorFilters.has(col);
  }

  getColumnSortOrder(sheetIdx: number, col: number): 'asc' | 'desc' | null {
    const cs = this.getSheet(sheetIdx).columnSort;
    return cs && cs.col === col ? cs.direction : null;
  }

  private recomputeFilteredHiddenRows(sheetIdx: number): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.hiddenRows.clear();
    if (sheet.columnFilters.size === 0 && sheet.columnColorFilters.size === 0) return;

    const startRow = sheet.autoFilterRange ? sheet.autoFilterRange.startRow + 1 : 1;
    const endRow = sheet.autoFilterRange ? sheet.autoFilterRange.endRow : sheet.maxUsedRow;

    for (let r = startRow; r <= endRow; r++) {
      let hidden = false;
      for (const [filterCol, allowed] of sheet.columnFilters.entries()) {
        const val = this.getCellSnapshot(sheetIdx, r, filterCol).displayText;
        if (!allowed.has(val)) {
          hidden = true;
          break;
        }
      }
      if (!hidden) {
        for (const [filterCol, colorFilter] of sheet.columnColorFilters.entries()) {
          if (!this.rowMatchesColorFilter(sheetIdx, r, filterCol, colorFilter)) {
            hidden = true;
            break;
          }
        }
      }
      if (hidden) {
        sheet.hiddenRows.add(r);
      }
    }
  }

  sortColumn(sheetIdx: number, col: number, direction: 'asc' | 'desc'): void {
    const sheet = this.getSheet(sheetIdx);
    const startRow = sheet.autoFilterRange ? sheet.autoFilterRange.startRow + 1 : 1;
    const endRow = sheet.autoFilterRange ? sheet.autoFilterRange.endRow : sheet.maxUsedRow;
    if (endRow <= startRow) return;

    this.pushUndoSnapshot();
    const rowIndices: number[] = [];
    for (let r = startRow; r <= endRow; r++) {
      rowIndices.push(r);
    }

    const rowSnapshots = rowIndices.map((r) => {
      const cols = new Map<number, LightCellRecord>();
      for (let c = 0; c <= sheet.maxUsedCol; c++) {
        const rec = sheet.cells.get(`${r}:${c}`);
        if (rec && !rec.spillGhost) cols.set(c, rec);
      }
      return { origRow: r, sortSnap: this.getCellSnapshot(sheetIdx, r, col), cols };
    });

    const dirSign = direction === 'asc' ? 1 : -1;
    rowSnapshots.sort((a, b) => {
      // Blanks always sink to bottom in Excel sort regardless of asc/desc
      const aEmpty = a.sortSnap.valueKind === 'empty';
      const bEmpty = b.sortSnap.valueKind === 'empty';
      if (aEmpty && bEmpty) return a.origRow - b.origRow;
      if (aEmpty) return 1;
      if (bEmpty) return -1;

      if (
        a.sortSnap.valueKind === 'number' &&
        b.sortSnap.valueKind === 'number' &&
        typeof a.sortSnap.rawValue === 'number' &&
        typeof b.sortSnap.rawValue === 'number'
      ) {
        return (a.sortSnap.rawValue - b.sortSnap.rawValue) * dirSign;
      }
      return (
        a.sortSnap.displayText.localeCompare(b.sortSnap.displayText, this.localeId) * dirSign
      );
    });

    for (let r = startRow; r <= endRow; r++) {
      for (let c = 0; c <= sheet.maxUsedCol; c++) {
        sheet.cells.delete(`${r}:${c}`);
      }
    }
    for (let idx = 0; idx < rowSnapshots.length; idx++) {
      const targetRow = startRow + idx;
      for (const [c, rec] of rowSnapshots[idx]!.cols.entries()) {
        sheet.cells.set(`${targetRow}:${c}`, rec);
      }
    }

    sheet.columnSort = { col, direction };
    this.recalculateAll();
    this.recomputeFilteredHiddenRows(sheetIdx);
  }

  findMatches(
    sheetIdx: number,
    query: string,
    matchCase = false,
    matchEntireCell = false,
  ): readonly CellCoord[] {
    if (!query) return [];
    const sheet = this.getSheet(sheetIdx);
    const needle = matchCase ? query : query.toLowerCase();
    const out: CellCoord[] = [];

    for (let r = 0; r <= sheet.maxUsedRow; r++) {
      if (sheet.hiddenRows.has(r)) continue;
      for (let c = 0; c <= sheet.maxUsedCol; c++) {
        const snap = this.getCellSnapshot(sheetIdx, r, c);
        if (snap.valueKind === 'empty') continue;
        const hay = matchCase ? snap.displayText : snap.displayText.toLowerCase();
        if (matchEntireCell ? hay === needle : hay.includes(needle)) {
          out.push({ row: r, col: c });
        }
      }
    }
    return out;
  }

  replaceMatches(
    sheetIdx: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase = false,
    matchEntireCell = false,
  ): number {
    if (!query) return 0;
    const matches = all
      ? this.findMatches(sheetIdx, query, matchCase, matchEntireCell)
      : target
        ? [target]
        : this.findMatches(sheetIdx, query, matchCase, matchEntireCell).slice(0, 1);

    if (matches.length === 0) return 0;
    this.pushUndoSnapshot();
    const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(escaped, matchCase ? 'g' : 'gi');

    let count = 0;
    for (const m of matches) {
      const snap = this.getCellSnapshot(sheetIdx, m.row, m.col);
      if (snap.formula) continue;
      let next = snap.displayText;
      if (matchEntireCell) {
        const ok = matchCase
          ? snap.displayText === query
          : snap.displayText.toLowerCase() === query.toLowerCase();
        if (ok) next = replacement;
      } else {
        next = snap.displayText.replace(re, replacement);
      }
      if (next !== snap.displayText) {
        this.writeCellInternal(sheetIdx, m.row, m.col, next, true);
        count++;
      }
    }
    if (count > 0) this.recalculateAll();
    return count;
  }

  setSelectionState(state: SelectionRenderState): void {
    this.selectionState = state;
    this.overlayVersion++;
  }
  setPeerPresences(peers: readonly SyncPeerPresence[]): void {
    this.peerPresences = peers;
    this.overlayVersion++;
  }
  setFindHighlights(state: FindMatchState): void {
    this.findState = state;
    this.overlayVersion++;
  }
  getContentVersion(): number {
    return this.contentVersion;
  }
  getOverlayState(): BackendOverlayState {
    return {
      selection: this.selectionState,
      peers: this.peerPresences,
      find: this.findState,
      overlayVersion: this.overlayVersion,
    };
  }

  /* --------------------------------------------------------------------------
   * Print Sheet Snapshot (Raw Workbook Colors — NEVER Dark Mode CellInkMap!)
   * -------------------------------------------------------------------------- */

  getLastUsedCell(sheetIdx: number): CellCoord {
    const sheet = this.getSheet(sheetIdx);
    this.ensureLightUsedBounds(sheet);
    return { row: Math.max(0, sheet.maxUsedRow), col: Math.max(0, sheet.maxUsedCol) };
  }

  getUsedVisualBounds(sheetIdx: number): CellRange | null {
    const sheet = this.getSheet(sheetIdx);
    this.ensureLightUsedBounds(sheet);
    if (!sheet.hasUsedContent) return null;
    return {
      startRow: 0,
      startCol: 0,
      endRow: Math.max(0, sheet.maxUsedRow),
      endCol: Math.max(0, sheet.maxUsedCol),
    };
  }

  private sheetPageSetups = new Map<number, PrintPageSetup>();

  getSheetPageSetup(sheetIdx: number): PrintPageSetup {
    const sheet = this.getSheet(sheetIdx);
    return this.sheetPageSetups.get(sheet.id) ?? { ...DEFAULT_PRINT_PAGE_SETUP };
  }

  setSheetPageSetup(sheetIdx: number, patch: Partial<PrintPageSetup>, _nowMs?: number): void {
    const sheet = this.getSheet(sheetIdx);
    const prev = this.getSheetPageSetup(sheetIdx);
    this.sheetPageSetups.set(sheet.id, mergePrintPageSetup(prev, patch));
    this.contentVersion += 1;
  }

  // hygiene-ignore: HYG-DUP-FUNC -- cài đặt phương thức giao diện SheetBackend.computePrintPlan
  computePrintPlan(sheetIdx: number, override?: PrintRenderOverride): PrintPlanSummary {
    if (override?.scope === 'workbook') {
      const visible = this.listSheets().filter((s) => !s.hidden);
      let total = 0;
      let refPlan: PrintPlanSummary | null = null;
      for (const tab of visible) {
        const snap = this.getPrintSheetSnapshot(tab.index);
        const p = computePrintPlanFromSnapshot(snap, this.getSheetPageSetup(tab.index), override);
        total += p.totalPages;
        if (tab.index === sheetIdx || !refPlan) refPlan = p;
      }
      return refPlan
        ? { ...refPlan, totalPages: Math.max(1, total), rawTotalPages: total }
        : computePrintPlanFromSnapshot(
            this.getPrintSheetSnapshot(sheetIdx),
            this.getSheetPageSetup(sheetIdx),
            override,
          );
    }
    const snap = this.getPrintSheetSnapshot(sheetIdx);
    return computePrintPlanFromSnapshot(snap, this.getSheetPageSetup(sheetIdx), override);
  }

  renderPrintPagesHtml(
    sheetIdx: number,
    startPage: number,
    endPage: number,
    workbookTitle = 'RSpreadsheet',
    override?: PrintRenderOverride,
  ): string {
    const effLocale = override?.locale ?? this.localeId;
    if (override?.scope === 'workbook') {
      const visible = this.listSheets().filter((s) => !s.hidden);
      const docs: string[] = [];
      let cursor = 0;
      const hiReq = endPage > 0 ? endPage : Number.MAX_SAFE_INTEGER;
      for (const tab of visible) {
        const snap = this.getPrintSheetSnapshot(tab.index, workbookTitle);
        const effSetup = resolveEffectiveSetupForOverride(this.getSheetPageSetup(tab.index), override);
        const pag = paginateSheetForPrint(snap, effSetup);
        const segStart = cursor + 1;
        const segEnd = cursor + pag.pages.length;
        if (segEnd >= startPage && segStart <= hiReq) {
          const localStart = Math.max(1, startPage - cursor);
          const localEnd = Math.min(pag.pages.length, hiReq - cursor);
          docs.push(
            generatePrintDocumentHtml(snap, effSetup, {
              locale: effLocale,
              ...(override?.printDateText !== undefined
                ? { printDateText: override.printDateText }
                : {}),
              startPage: localStart,
              endPage: localEnd,
            }),
          );
        }
        cursor = segEnd;
      }
      if (docs.length <= 1) {
        return docs[0] ?? generatePrintDocumentHtml(this.getPrintSheetSnapshot(sheetIdx, workbookTitle), resolveEffectiveSetupForOverride(this.getSheetPageSetup(sheetIdx), override), { locale: effLocale });
      }
      const first = docs[0]!;
      const extraBodies = docs
        .slice(1)
        .map((d) => {
          const m = /<body>([\s\S]*?)<\/body>/i.exec(d);
          return m ? m[1] : '';
        })
        .join('');
      return first.replace(
        /<\/body><\/html>$/i,
        `${extraBodies}</body></html>`,
      );
    }
    const snap = this.getPrintSheetSnapshot(sheetIdx, workbookTitle);
    const effSetup = resolveEffectiveSetupForOverride(this.getSheetPageSetup(sheetIdx), override);
    return generatePrintDocumentHtml(snap, effSetup, {
      locale: effLocale,
      ...(override?.printDateText !== undefined ? { printDateText: override.printDateText } : {}),
      startPage,
      endPage,
    });
  }

  getPrintSheetSnapshot(sheetIdx: number, workbookTitle = 'RSpreadsheet'): PrintSheetSnapshot {
    const sheet = this.getSheet(sheetIdx);
    let usedEndRow = Math.max(0, sheet.maxUsedRow);
    let usedEndCol = Math.max(0, sheet.maxUsedCol);

    for (const m of sheet.merges) {
      if (m.endRow > usedEndRow) usedEndRow = m.endRow;
      if (m.endCol > usedEndCol) usedEndCol = m.endCol;
    }

    const rowHeightsPx: number[] = new Array(usedEndRow + 1);
    for (let r = 0; r <= usedEndRow; r++) {
      rowHeightsPx[r] = this.getRowHeightPx(sheetIdx, r);
    }
    const colWidthsPx: number[] = new Array(usedEndCol + 1);
    for (let c = 0; c <= usedEndCol; c++) {
      colWidthsPx[c] = this.getColWidthPx(sheetIdx, c);
    }

    return {
      workbookTitle,
      sheetName: sheet.name,
      usedEndRow,
      usedEndCol,
      rowHeightsPx,
      colWidthsPx,
      hiddenRows: new Set(sheet.hiddenRows),
      hiddenCols: new Set(sheet.hiddenCols),
      merges: sheet.merges.slice(),
      drawings: [],
      getMediaAsset: () => null,
      getCell: (row: number, col: number): PrintCellSnapshot => {
        const snap = this.getCellSnapshot(sheetIdx, row, col);
        return {
          row,
          col,
          displayText: snap.displayText,
          valueKind: snap.valueKind,
          rawValue: snap.rawValue,
          ...(snap.style.checkbox ? { checkbox: true } : {}),
          // Uses raw stored snap.style (bgColor / fgColor), completely untouched by Dark Mode CellInkMap!
          style: snap.style,
        };
      },
    };
  }

  /* --------------------------------------------------------------------------
   * Drawings, Media & Formula Cache Status (No-op defaults for standalone light)
   * -------------------------------------------------------------------------- */

  getSheetDrawings(_sheetIdx: number): readonly SheetDrawingItem[] {
    return [];
  }

  getMediaAsset(_mediaId: number): MediaAsset | null {
    return null;
  }

  hasUncachedFormulas(): boolean {
    return false;
  }

  /* --------------------------------------------------------------------------
   * Phase 2: View Flags, Flash Fill, Smart Data Cleanup, Column Stats & Local Filter Views
   * -------------------------------------------------------------------------- */

  getPersistedSheetViewFlags(sheetIdx: number): SheetViewFlags {
    const sheet = this.getSheet(sheetIdx);
    return {
      showGridlines: sheet.showGridlines,
      showFormulas: sheet.showFormulas,
    };
  }

  getSheetViewFlags(sheetIdx: number): SheetViewFlags {
    const persisted = this.getPersistedSheetViewFlags(sheetIdx);
    const localOverride = this.localViewOverrides.get(sheetIdx);
    if (!localOverride) return persisted;
    return {
      showGridlines: localOverride.showGridlines ?? persisted.showGridlines,
      showFormulas: localOverride.showFormulas ?? persisted.showFormulas,
    };
  }

  setSheetShowGridlines(sheetIdx: number, show: boolean, localOnly = false): boolean {
    const next = Boolean(show);
    if (localOnly) {
      const cur = this.getSheetViewFlags(sheetIdx);
      if (cur.showGridlines === next) return false;
      const entry = this.localViewOverrides.get(sheetIdx) ?? {};
      entry.showGridlines = next;
      this.localViewOverrides.set(sheetIdx, entry);
      return true;
    }
    const entry = this.localViewOverrides.get(sheetIdx);
    if (entry) {
      delete entry.showGridlines;
      if (entry.showFormulas === undefined) this.localViewOverrides.delete(sheetIdx);
    }
    const sheet = this.getSheet(sheetIdx);
    if (sheet.showGridlines === next) return false;
    sheet.showGridlines = next;
    this.contentVersion++;
    return true;
  }

  setSheetShowFormulas(sheetIdx: number, show: boolean, localOnly = false): boolean {
    const next = Boolean(show);
    if (localOnly) {
      const cur = this.getSheetViewFlags(sheetIdx);
      if (cur.showFormulas === next) return false;
      const entry = this.localViewOverrides.get(sheetIdx) ?? {};
      entry.showFormulas = next;
      this.localViewOverrides.set(sheetIdx, entry);
      return true;
    }
    const entry = this.localViewOverrides.get(sheetIdx);
    if (entry) {
      delete entry.showFormulas;
      if (entry.showGridlines === undefined) this.localViewOverrides.delete(sheetIdx);
    }
    const sheet = this.getSheet(sheetIdx);
    if (sheet.showFormulas === next) return false;
    sheet.showFormulas = next;
    this.contentVersion++;
    return true;
  }

  flashFill(sheetIdx: number, range: CellRange): FlashFillResult {
    return fallbackFlashFill(this, sheetIdx, range);
  }

  trimWhitespace(sheetIdx: number, range: CellRange): TrimWhitespaceResult {
    return fallbackTrimWhitespace(this, sheetIdx, range);
  }

  changeCase(sheetIdx: number, range: CellRange, mode: ChangeCaseMode): ChangeCaseResult {
    return fallbackChangeCase(this, sheetIdx, range, mode);
  }

  convertTextToNumbers(sheetIdx: number, range: CellRange): ConvertTextToNumbersResult {
    return fallbackConvertTextToNumbers(this, sheetIdx, range);
  }

  removeBlankRows(sheetIdx: number, range: CellRange): RemoveBlankRowsResult {
    return fallbackRemoveBlankRows(this, sheetIdx, range);
  }

  randomizeRange(sheetIdx: number, range: CellRange, seed?: number): RandomizeRangeResult {
    return fallbackRandomizeRange(this, sheetIdx, range, seed);
  }

  inspectCleanupSuggestions(sheetIdx: number, range: CellRange): CleanupSuggestions {
    return fallbackInspectCleanupSuggestions(this, sheetIdx, range);
  }

  columnStats(sheetIdx: number, col: number, startRow: number, endRow: number): ColumnStatsResult {
    return fallbackColumnStats(this, sheetIdx, col, startRow, endRow);
  }

  private populatedBounds(sheet: LightSheetData): { readonly maxRow: number; readonly maxCol: number } {
    let maxRow = 0;
    let maxCol = 0;
    for (const [key, rec] of sheet.cells.entries()) {
      if (rec.valueKind === 'empty' && !rec.formula) continue;
      const sep = key.indexOf(':');
      const r = Number(key.slice(0, sep));
      const c = Number(key.slice(sep + 1));
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }
    return { maxRow, maxCol };
  }

  fillDown(sheetIdx: number, range: CellRange): number {
    const raw = normalizeRange(range);
    const sheet = this.getSheet(sheetIdx);
    const isWholeCol = raw.endRow >= sheet.rowCount - 1;
    const isWholeRow = raw.endCol >= sheet.colCount - 1;
    const bounds = isWholeCol || isWholeRow ? this.populatedBounds(sheet) : null;
    const norm: CellRange = bounds
      ? {
          startRow: raw.startRow,
          startCol: raw.startCol,
          endRow: isWholeCol ? Math.max(raw.startRow, bounds.maxRow) : raw.endRow,
          endCol: isWholeRow ? Math.max(raw.startCol, bounds.maxCol) : raw.endCol,
        }
      : raw;
    const target: CellRange =
      norm.startRow === norm.endRow ? { ...norm, startRow: Math.max(0, norm.startRow - 1) } : norm;
    if (target.endRow <= target.startRow) return 0;
    this.fillRange(sheetIdx, { ...target, endRow: target.startRow }, target);
    return (target.endRow - target.startRow) * (target.endCol - target.startCol + 1);
  }

  fillRight(sheetIdx: number, range: CellRange): number {
    const raw = normalizeRange(range);
    const sheet = this.getSheet(sheetIdx);
    const isWholeCol = raw.endRow >= sheet.rowCount - 1;
    const isWholeRow = raw.endCol >= sheet.colCount - 1;
    const bounds = isWholeCol || isWholeRow ? this.populatedBounds(sheet) : null;
    const norm: CellRange = bounds
      ? {
          startRow: raw.startRow,
          startCol: raw.startCol,
          endRow: isWholeCol ? Math.max(raw.startRow, bounds.maxRow) : raw.endRow,
          endCol: isWholeRow ? Math.max(raw.startCol, bounds.maxCol) : raw.endCol,
        }
      : raw;
    const target: CellRange =
      norm.startCol === norm.endCol ? { ...norm, startCol: Math.max(0, norm.startCol - 1) } : norm;
    if (target.endCol <= target.startCol) return 0;
    this.fillRange(sheetIdx, { ...target, endCol: target.startCol }, target);
    return (target.endRow - target.startRow + 1) * (target.endCol - target.startCol);
  }

  private computeFilterViewHiddenRows(
    sheetIdx: number,
    range: CellRange,
    criteria: readonly ParsedFilterViewCriterion[],
  ): Set<number> {
    const hidden = new Set<number>();
    if (criteria.length === 0) return hidden;
    const sheet = this.getSheet(sheetIdx);
    this.ensureLightUsedBounds(sheet);
    const norm = normalizeRange(range);
    const endRow =
      norm.endRow >= sheet.rowCount - 1
        ? Math.max(norm.startRow, sheet.maxUsedRow)
        : norm.endRow;
    for (let r = norm.startRow + 1; r <= endRow; r++) {
      for (const crit of criteria) {
        const snap = this.getCellSnapshot(sheetIdx, r, crit.col);
        if (!matchesFilterViewCriterion(snap, crit)) {
          hidden.add(r);
          break;
        }
      }
    }
    return hidden;
  }

  listFilterViews(sheetIdx: number): readonly LocalFilterView[] {
    const sheet = this.getSheet(sheetIdx);
    return sheet.filterViews.map((v) => ({
      id: v.id,
      name: v.name,
      active: sheet.activeFilterViewId === v.id,
      criteriaCount: v.criteria.length,
      hiddenCount: v.hiddenRows.size,
    }));
  }

  saveLocalFilterView(
    sheetIdx: number,
    name: string,
    range: CellRange,
    criteriaJson: string,
  ): LocalFilterView {
    const sheet = this.getSheet(sheetIdx);
    const norm = normalizeRange(range);
    const criteria = parseFilterViewCriteria(criteriaJson);
    const hiddenRows = this.computeFilterViewHiddenRows(sheetIdx, norm, criteria);
    const id = `fv-${sheet.id}-${sheet.filterViews.length + 1}-${Date.now().toString(36)}`;
    const record: LightFilterViewRecord = {
      id,
      name: name.trim() || `Filter ${sheet.filterViews.length + 1}`,
      range: norm,
      criteriaJson,
      criteria,
      hiddenRows,
    };
    sheet.filterViews.push(record);
    this.contentVersion++;
    return {
      id: record.id,
      name: record.name,
      active: false,
      criteriaCount: record.criteria.length,
      hiddenCount: record.hiddenRows.size,
    };
  }

  applyLocalFilterView(sheetIdx: number, viewId: string): boolean {
    const sheet = this.getSheet(sheetIdx);
    const found = sheet.filterViews.find((v) => v.id === viewId);
    if (!found) return false;
    found.hiddenRows = this.computeFilterViewHiddenRows(sheetIdx, found.range, found.criteria);
    sheet.activeFilterViewId = found.id;
    this.contentVersion++;
    return true;
  }

  exitLocalFilterView(sheetIdx: number): boolean {
    const sheet = this.getSheet(sheetIdx);
    if (!sheet.activeFilterViewId) return false;
    sheet.activeFilterViewId = null;
    this.contentVersion++;
    return true;
  }

  deleteLocalFilterView(sheetIdx: number, viewId: string): boolean {
    const sheet = this.getSheet(sheetIdx);
    const before = sheet.filterViews.length;
    sheet.filterViews = sheet.filterViews.filter((v) => v.id !== viewId);
    if (sheet.activeFilterViewId === viewId) {
      sheet.activeFilterViewId = null;
    }
    const removed = sheet.filterViews.length < before;
    if (removed) this.contentVersion++;
    return removed;
  }
}

interface ParsedFilterViewCriterion {
  readonly col: number;
  readonly values?: readonly string[];
  readonly includeBlanks?: boolean;
  readonly contains?: string;
  readonly op?: string;
  readonly value?: string;
}

function parseFilterViewCriteria(criteriaJson: string): readonly ParsedFilterViewCriterion[] {
  if (!criteriaJson || !criteriaJson.trim()) return [];
  try {
    const raw = JSON.parse(criteriaJson) as unknown;
    const list = Array.isArray(raw)
      ? raw
      : raw && typeof raw === 'object' && Array.isArray((raw as { criteria?: unknown }).criteria)
        ? (raw as { criteria: unknown[] }).criteria
        : raw && typeof raw === 'object'
          ? [raw]
          : [];
    const out: ParsedFilterViewCriterion[] = [];
    for (const item of list) {
      if (!item || typeof item !== 'object') continue;
      const rec = item as Record<string, unknown>;
      const col = typeof rec['col'] === 'number' ? rec['col'] : Number(rec['col']);
      if (!Number.isFinite(col) || col < 0) continue;
      const rawValues = Array.isArray(rec['values'])
        ? rec['values']
        : Array.isArray(rec['allowed'])
          ? rec['allowed']
          : null;
      out.push({
        col: Math.trunc(col),
        ...(rawValues ? { values: rawValues.map(String) } : {}),
        ...(rec['includeBlanks'] === true ? { includeBlanks: true } : {}),
        ...(typeof rec['contains'] === 'string' ? { contains: rec['contains'] } : {}),
        ...(typeof rec['op'] === 'string' ? { op: rec['op'] } : {}),
        ...(rec['value'] !== undefined ? { value: String(rec['value']) } : {}),
      });
    }
    return out;
  } catch {
    return [];
  }
}

function matchesFilterViewCriterion(
  snap: CellSnapshot,
  crit: ParsedFilterViewCriterion,
): boolean {
  const text = snap.displayText;
  if (crit.values) {
    if (text === '') {
      return Boolean(crit.includeBlanks) || crit.values.includes('');
    }
    return crit.values.includes(text);
  }
  if (crit.contains !== undefined) {
    return text.toLowerCase().includes(crit.contains.toLowerCase());
  }
  if (crit.op) {
    const target = crit.value ?? '';
    const numActual = typeof snap.rawValue === 'number' ? snap.rawValue : Number(text);
    const numTarget = Number(target);
    const bothNumeric =
      typeof snap.rawValue === 'number' &&
      Number.isFinite(numActual) &&
      Number.isFinite(numTarget) &&
      target.trim() !== '';
    switch (crit.op) {
      case 'equal':
        return bothNumeric ? numActual === numTarget : text.toLowerCase() === target.toLowerCase();
      case 'notEqual':
        return bothNumeric ? numActual !== numTarget : text.toLowerCase() !== target.toLowerCase();
      case 'contains':
        return text.toLowerCase().includes(target.toLowerCase());
      case 'notContains':
        return !text.toLowerCase().includes(target.toLowerCase());
      case 'beginsWith':
      case 'startsWith':
        return text.toLowerCase().startsWith(target.toLowerCase());
      case 'endsWith':
        return text.toLowerCase().endsWith(target.toLowerCase());
      case 'greaterThan':
        return bothNumeric && numActual > numTarget;
      case 'greaterThanOrEqual':
        return bothNumeric && numActual >= numTarget;
      case 'lessThan':
        return bothNumeric && numActual < numTarget;
      case 'lessThanOrEqual':
        return bothNumeric && numActual <= numTarget;
      case 'blank':
        return text.trim() === '';
      case 'notBlank':
        return text.trim() !== '';
      default:
        return true;
    }
  }
  return true;
}


function numberFormatCategory(format: string | undefined): Pick<CellStylePatch, 'numberFormat'> {
  switch (format) {
    case '@':
      return { numberFormat: 'text' };
    case 'general':
    case 'number':
    case 'percent':
    case 'currency':
    case 'date':
    case 'text':
      return { numberFormat: format };
    default:
      return {};
  }
}

function resolveEffectiveHAlign(
  explicit: ClipboardCellStyle['hAlign'],
  kind: CellSnapshot['valueKind'],
): Rsf1HAlignValue {
  if (explicit === 'left') return Rsf1HAlign.Left;
  if (explicit === 'center') return Rsf1HAlign.Center;
  if (explicit === 'right') return Rsf1HAlign.Right;
  // Excel General alignment: numbers right, booleans/errors center, text left
  if (kind === 'number') return Rsf1HAlign.Right;
  if (kind === 'boolean' || kind === 'error') return Rsf1HAlign.Center;
  return Rsf1HAlign.Left;
}

function resolveEffectiveVAlign(explicit: ClipboardCellStyle['vAlign']): Rsf1VAlignValue {
  if (explicit === 'top') return Rsf1VAlign.Top;
  if (explicit === 'bottom') return Rsf1VAlign.Bottom;
  return Rsf1VAlign.Middle;
}

function mapBorderEdgeStyle(style: ClipboardBorderEdge['style']): {
  readonly lineStyle: Rsf1BorderLineStyleValue;
  readonly widthPx: number;
} {
  switch (style) {
    case 'medium':
      return { lineStyle: Rsf1BorderLineStyle.Medium, widthPx: 2 };
    case 'thick':
      return { lineStyle: Rsf1BorderLineStyle.Thick, widthPx: 3 };
    case 'dashed':
      return { lineStyle: Rsf1BorderLineStyle.Dashed, widthPx: 1 };
    case 'dotted':
      return { lineStyle: Rsf1BorderLineStyle.Dotted, widthPx: 1 };
    case 'double':
      return { lineStyle: Rsf1BorderLineStyle.Double, widthPx: 3 };
    default:
      return { lineStyle: Rsf1BorderLineStyle.Thin, widthPx: 1 };
  }
}

function detectCsvDelimiter(text: string): string {
  const sample = text.slice(0, 8192);
  const candidates = [',', ';', '\t'];
  let best = ',';
  let bestScore = -1;

  for (const cand of candidates) {
    const rows = parseDelimitedCsv(sample, cand, 16);
    if (rows.length === 0) continue;
    const firstCols = rows[0]!.length;
    if (firstCols <= 1) continue;
    let consistent = 0;
    for (const r of rows) {
      if (r.length === firstCols) consistent++;
    }
    const score = consistent * firstCols;
    if (score > bestScore) {
      bestScore = score;
      best = cand;
    }
  }
  return best;
}

function parseDelimitedCsv(text: string, delimiter: string, maxRows = Infinity): string[][] {
  if (text.length === 0) return [];
  const rows: string[][] = [];
  let curRow: string[] = [];
  let curField = '';
  let inQuotes = false;
  let fieldStart = true;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < text.length && text[i + 1] === '"') {
          curField += '"';
          i++;
          continue;
        }
        inQuotes = false;
        continue;
      }
      curField += ch;
      continue;
    }
    if (fieldStart && ch === '"') {
      inQuotes = true;
      fieldStart = false;
      continue;
    }
    if (ch === delimiter) {
      curRow.push(curField);
      curField = '';
      fieldStart = true;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      curRow.push(curField);
      rows.push(curRow);
      if (rows.length >= maxRows) return rows;
      curRow = [];
      curField = '';
      fieldStart = true;
      if (ch === '\r' && i + 1 < text.length && text[i + 1] === '\n') i++;
      continue;
    }
    curField += ch;
    fieldStart = false;
  }

  if (curField.length > 0 || curRow.length > 0) {
    curRow.push(curField);
    rows.push(curRow);
  }
  return rows;
}

function hasBalancedOuterParens(expr: string): boolean {
  let depth = 0;
  let inQuotes = false;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i]!;
    if (ch === '"') inQuotes = !inQuotes;
    if (inQuotes) continue;
    if (ch === '(') depth++;
    else if (ch === ')') {
      depth--;
      if (depth === 0 && i < expr.length - 1) return false;
    }
  }
  return depth === 0;
}

const UNARY_LIGHT_FORMULA_FUNCTIONS: ReadonlySet<string> = new Set([
  'ABS',
  'INT',
  'SIGN',
  'SQRT',
  'EXP',
  'LN',
  'LOG10',
  'SIN',
  'COS',
  'TAN',
  'ASIN',
  'ACOS',
  'ATAN',
  'EVEN',
  'ODD',
  'FACT',
  'VALUE',
  'N',
  'T',
  'LEN',
  'TRIM',
  'UPPER',
  'LOWER',
  'PROPER',
  'ISNUMBER',
  'ISTEXT',
  'ISBLANK',
  'ISERROR',
  'ISNA',
  'ISLOGICAL',
  'NOT',
]);

function splitTopLevelArgs(
  argsStr: string,
  localeId: SupportedLocaleId = 'vi-VN',
  fnName = '',
): string[] {
  const trimmedAll = argsStr.trim();
  if (trimmedAll.length === 0) return [];

  // Detect whether `;` or spaced `, ` appears at top level
  let hasTopSemicolon = false;
  let hasTopSpacedComma = false;
  let depth = 0;
  let inDouble = false;
  let inSingle = false;
  for (let i = 0; i < argsStr.length; i++) {
    const ch = argsStr[i]!;
    if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (!inDouble && !inSingle) {
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      else if (depth === 0) {
        if (ch === ';') {
          hasTopSemicolon = true;
          break;
        }
        if (ch === ',' && i + 1 < argsStr.length && /\s/.test(argsStr[i + 1]!)) {
          hasTopSpacedComma = true;
        }
      }
    }
  }

  const isVi = localeId.toLowerCase().startsWith('vi');
  // In vi-VN, a single decimal argument to a 1-arg function like `=ABS(-3,14)` has no `;` and must not split on its decimal comma!
  if (
    !hasTopSemicolon &&
    isVi &&
    (!fnName || UNARY_LIGHT_FORMULA_FUNCTIONS.has(fnName)) &&
    tryReadStrictViDecimalArg(trimmedAll)
  ) {
    return [argsStr];
  }

  const out: string[] = [];
  depth = 0;
  inDouble = false;
  inSingle = false;
  let start = 0;

  for (let i = 0; i < argsStr.length; i++) {
    const ch = argsStr[i]!;
    if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (!inDouble && !inSingle) {
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      else if (depth === 0) {
        if (ch === ';') {
          if (isVi || hasTopSemicolon) {
            out.push(argsStr.slice(start, i));
            start = i + 1;
          }
        } else if (ch === ',' && !hasTopSemicolon) {
          const prevSeg = argsStr.slice(start, i);
          // Only preserve tight `<int>,<digit>` as a Vietnamese decimal when the user mixed in `, ` spaced separators (e.g. `=SUM(10,5, 2)` or `=AVERAGE(1,5, 2,5)`).
          const isMixedViDecimal =
            isVi &&
            hasTopSpacedComma &&
            i + 1 < argsStr.length &&
            /\d/.test(argsStr[i + 1]!) &&
            /^\s*[+-]?\d*$/.test(prevSeg) &&
            prevSeg.trim() !== ':';
          if (!isMixedViDecimal) {
            out.push(argsStr.slice(start, i));
            start = i + 1;
          }
        }
      }
    }
  }
  out.push(argsStr.slice(start));
  return out;
}

function tryReadStrictViDecimalArg(s: string): boolean {
  return /^[+-]?\d*,\d+(?:[eE][+-]?\d+)?$/.test(s);
}

function findTopLevelBinaryOp(
  expr: string,
  ops: readonly string[],
): { readonly left: string; readonly op: string; readonly right: string } | null {
  let depth = 0;
  let inDouble = false;
  let inSingle = false;
  let hit: { left: string; op: string; right: string } | null = null;

  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i]!;
    if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (!inDouble && !inSingle) {
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      else if (depth === 0) {
        for (const op of ops) {
          if (expr.startsWith(op, i) && i > 0 && i + op.length < expr.length) {
            hit = { left: expr.slice(0, i), op, right: expr.slice(i + op.length) };
            i += op.length - 1;
            break;
          }
        }
      }
    }
  }
  return hit;
}

function findRightmostAdditiveOp(
  expr: string,
): { readonly left: string; readonly op: '+' | '-'; readonly right: string } | null {
  let depth = 0;
  let inDouble = false;
  let inSingle = false;
  let hit: { left: string; op: '+' | '-'; right: string } | null = null;

  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i]!;
    if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (!inDouble && !inSingle) {
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      else if (depth === 0 && (ch === '+' || ch === '-') && i > 0) {
        // Skip unary + / - right after another operator or scientific exponent `1e-5`
        const prev = expr.slice(0, i).trimEnd();
        const prevCh = prev[prev.length - 1] ?? '';
        if (prev.length > 0 && !'+-*/=&<>('.includes(prevCh) && !/[0-9][eE]$/.test(prev)) {
          hit = { left: expr.slice(0, i), op: ch, right: expr.slice(i + 1) };
        }
      }
    }
  }
  return hit;
}

function findSheetBangIndex(token: string): number {
  let inSingle = false;
  for (let i = 0; i < token.length; i++) {
    const ch = token[i]!;
    if (ch === "'") inSingle = !inSingle;
    else if (ch === '!' && !inSingle) return i;
  }
  return -1;
}

function isErrorVal(v: CustomFunctionValue): v is { readonly error: '#VALUE!' } {
  return typeof v === 'object' && v !== null && !Array.isArray(v) && 'error' in v;
}

function toFiniteNum(
  v: CustomFunctionValue,
  localeId: SupportedLocaleId = 'vi-VN',
): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null) return 0;
  if (typeof v === 'string') {
    if (v.trim() === '') return 0;
    const p = tryParseLocaleNumber(v, localeId, localeId.toLowerCase().startsWith('vi'));
    return p ? p.value : null;
  }
  return null;
}

function scalarToString(v: CustomFunctionValue): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return String(v);
  if (typeof v === 'string') return v;
  if (isErrorVal(v)) return v.error;
  return '';
}

function compareScalars(a: CustomFunctionValue, b: CustomFunctionValue, op: string): boolean {
  let cmp = 0;
  if (typeof a === 'number' && typeof b === 'number') {
    cmp = a - b;
  } else {
    cmp = scalarToString(a).toLowerCase().localeCompare(scalarToString(b).toLowerCase());
  }
  switch (op) {
    case '=':
      return cmp === 0;
    case '<>':
      return cmp !== 0;
    case '<':
      return cmp < 0;
    case '<=':
      return cmp <= 0;
    case '>':
      return cmp > 0;
    case '>=':
      return cmp >= 0;
    default:
      return false;
  }
}

function flattenFormulaValues(args: readonly CustomFunctionValue[]): CustomFunctionValue[] {
  const out: CustomFunctionValue[] = [];
  for (const a of args) {
    if (Array.isArray(a)) {
      for (const row of a) {
        for (const cell of row) {
          out.push(cell);
        }
      }
    } else {
      out.push(a);
    }
  }
  return out;
}

function throwLightFormulaError(offset: number, reason: string): never {
  throw new Error(
    `[WASM_FORMULA_ERROR] Công thức không hợp lệ tại vị trí byte ${offset}: ${reason} / Invalid formula syntax at byte ${offset}: ${reason}.`,
  );
}

type LightFormulaTokenKind = 'start' | 'lparen' | 'rparen' | 'binop' | 'unary' | 'sep' | 'atom';

interface LightFormulaScanState {
  i: number;
  parenDepth: number;
  braceDepth: number;
  readonly callStack: boolean[];
  prevKind: LightFormulaTokenKind;
}

function stepLightFormulaGroupOrSign(input: string, st: LightFormulaScanState, ch: string): boolean {
  if (ch === '#') {
    const errLit = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)/i.exec(input.slice(st.i));
    if (errLit) {
      st.i += errLit[0].length;
      st.prevKind = 'atom';
      return true;
    }
    if (st.prevKind !== 'atom' && st.prevKind !== 'rparen') throwLightFormulaError(st.i, 'unexpected "#"');
    st.i += 1;
    return true;
  }
  if (ch === '(') {
    st.callStack.push(st.prevKind === 'atom');
    st.parenDepth += 1;
    st.prevKind = 'lparen';
    st.i += 1;
    return true;
  }
  if (ch === ')') {
    if (st.parenDepth <= 0) throwLightFormulaError(st.i, 'unexpected ")"');
    const wasCall = st.callStack.pop() ?? false;
    if (st.prevKind === 'binop' || st.prevKind === 'unary' || (st.prevKind === 'lparen' && !wasCall)) {
      throwLightFormulaError(st.i, 'expected expression before ")"');
    }
    st.parenDepth -= 1;
    st.prevKind = 'rparen';
    st.i += 1;
    return true;
  }
  if (ch === '{') {
    st.braceDepth += 1;
    st.prevKind = 'lparen';
    st.i += 1;
    return true;
  }
  if (ch === '}') {
    if (st.braceDepth <= 0 || st.prevKind === 'binop' || st.prevKind === 'unary' || st.prevKind === 'lparen') {
      throwLightFormulaError(st.i, 'unexpected "}"');
    }
    st.braceDepth -= 1;
    st.prevKind = 'atom';
    st.i += 1;
    return true;
  }
  if (ch === '+' || ch === '-' || ch === '@') {
    st.prevKind =
      st.prevKind === 'atom' || st.prevKind === 'rparen' ? (ch === '@' ? 'unary' : 'binop') : 'unary';
    st.i += 1;
    return true;
  }
  return false;
}

/**
 * Structural formula syntax validator for `StandaloneLightBackend` matching `WasmBackendAdapter`
 * (`[WASM_FORMULA_ERROR]`) on malformed quotes, brackets, parentheses, and operator sequences.
 */
function assertValidLightFormulaSyntax(input: string): void {
  const len = input.length;
  const st: LightFormulaScanState = {
    i: 1,
    parenDepth: 0,
    braceDepth: 0,
    callStack: [],
    prevKind: 'start',
  };

  while (st.i < len) {
    const ch = input[st.i]!;
    if (/\s/.test(ch)) {
      st.i += 1;
      continue;
    }
    if (ch === '"' || ch === "'" || ch === '[') {
      const nextIdx = skipFormulaQuotedOrBracketed(input, st.i);
      if (nextIdx < 0) throwLightFormulaError(st.i, 'unterminated literal or reference');
      st.prevKind = 'atom';
      st.i = nextIdx;
      continue;
    }
    if (stepLightFormulaGroupOrSign(input, st, ch)) continue;
    if (ch === '%') {
      if (st.prevKind !== 'atom' && st.prevKind !== 'rparen') throwLightFormulaError(st.i, 'unexpected "%"');
      st.i += 1;
      continue;
    }
    if (ch === ',' || ch === ';' || (st.braceDepth > 0 && ch === '\\')) {
      const isLeadingViDec =
        ch === ',' &&
        st.i + 1 < len &&
        /\d/.test(input[st.i + 1]!) &&
        (st.prevKind === 'start' ||
          st.prevKind === 'lparen' ||
          st.prevKind === 'binop' ||
          st.prevKind === 'unary');
      if (isLeadingViDec) {
        st.i += 1;
        while (st.i < len && /\d/.test(input[st.i]!)) st.i += 1;
        st.prevKind = 'atom';
        continue;
      }
      const invalidTop = st.parenDepth === 0 && st.braceDepth === 0 && st.prevKind === 'start';
      if (invalidTop || st.prevKind === 'binop' || st.prevKind === 'unary') {
        throwLightFormulaError(st.i, `unexpected "${ch}"`);
      }
      st.prevKind = 'sep';
      st.i += 1;
      continue;
    }
    const twoCharCmp =
      (ch === '<' && (input[st.i + 1] === '=' || input[st.i + 1] === '>')) ||
      (ch === '>' && input[st.i + 1] === '=');
    if (twoCharCmp || '*/^&:=<>'.includes(ch)) {
      if (st.prevKind !== 'atom' && st.prevKind !== 'rparen') throwLightFormulaError(st.i, `unexpected "${ch}"`);
      st.prevKind = 'binop';
      st.i += twoCharCmp ? 2 : 1;
      continue;
    }
    while (st.i < len && !/[\s"'[\]()+\-*/^&:=<>,;{}%@#]/.test(input[st.i]!)) st.i += 1;
    st.prevKind = 'atom';
  }

  if (st.parenDepth !== 0) throwLightFormulaError(len, "expected closing ')'");
  if (st.braceDepth !== 0) throwLightFormulaError(len, "expected closing '}'");
  if (st.prevKind !== 'atom' && st.prevKind !== 'rparen') throwLightFormulaError(len, 'unexpected end of formula');
}

export { argbToHex };
