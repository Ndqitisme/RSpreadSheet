/**
 * @rspreadsheet/core — Flexible Backend Contract (`SheetBackend`) & 3 Production/Test Adapters:
 * 1. `WasmBackendAdapter` — 1:1 bridge to `WorkbookEngine` WASM (docs/ENGINE_DECISION.md §4.3(8))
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
  normalizeRange,
  parseCellAddress,
  parseRangeAddress,
  parseTsvRows,
  rangesIntersect,
  round15Significant,
  tryParseLocaleNumber,
  type ClipboardBorderEdge,
  type ClipboardCellData,
  type ClipboardCellStyle,
  type ClipboardGridBlock,
  type ClipboardMergeSpan,
  type ParsedClipboardGrid,
  type SupportedLocaleId,
} from './clipboard.js';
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

/* ============================================================================
 * 1. Magic Bytes Format Detection (OLE2 .xls / PK .xlsx / Text .csv)
 * ============================================================================ */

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
  | 'HOST_IPC_ERROR'
  | 'SHEET_LIMIT';

export class SheetBackendError extends Error {
  readonly code: BackendErrorCode;

  constructor(code: BackendErrorCode, message: string) {
    super(message);
    this.name = 'SheetBackendError';
    this.code = code;
  }
}

/* ============================================================================
 * 2. CellInkMap — View-Only WCAG 2.1 Dark Mode Color Mapper (Port of CellInkMap.cs)
 * ============================================================================ */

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

/* ============================================================================
 * 3. Shared Grid & Backend Types
 * ============================================================================ */

export type GridDisplayMode = 'sheet' | 'table';

export interface SheetTabInfo {
  readonly id: number;
  readonly index: number;
  readonly name: string;
  readonly tabColor?: string;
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
  readonly style: ClipboardCellStyle & { readonly checkbox?: boolean; readonly indent?: number };
}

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
  getCell(row: number, col: number): PrintCellSnapshot;
}

export interface BackendSheetChangeNotification {
  readonly kind: 'switch' | 'add' | 'rename' | 'delete' | 'load';
  readonly activeSheetIndex: number;
  readonly sheets: readonly SheetTabInfo[];
}

/**
 * Unified backend contract matching `WorkbookEngine` WASM (`docs/ENGINE_DECISION.md` §4.3(8))
 * 1-to-1 on all core FFI methods, plus grid layout & UI metadata queries.
 */
export interface SheetBackend {
  readonly kind: 'wasm' | 'remote-host' | 'standalone-light';
  readonly instanceId?: symbol;

  // --- 1:1 WorkbookEngine §4.3(8) methods ---
  loadBytes(bytes: Uint8Array, recalculate?: boolean): Promise<void>;
  saveXlsx(): Promise<Uint8Array>;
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

  undo(nowMs?: number): boolean;
  redo(nowMs?: number): boolean;

  collabStateVector(): Uint8Array;
  collabExportDelta(remoteSv: Uint8Array): Uint8Array;
  collabImportDelta(delta: Uint8Array, nowMs?: number): number;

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
  subscribeSheetChanges?(listener: (event: BackendSheetChangeNotification) => void): () => void;

  getSheetMetrics(sheet: number): SheetLayoutMetrics;
  getRowOffsetPx(sheet: number, row: number): number;
  getRowHeightPx(sheet: number, row: number): number;
  getColOffsetPx(sheet: number, col: number): number;
  getColWidthPx(sheet: number, col: number): number;
  isRowHidden(sheet: number, row: number): boolean;
  isColHidden(sheet: number, col: number): boolean;
  rowAtContentY(sheet: number, contentY: number): { readonly row: number; readonly offsetPx: number };
  colAtContentX(sheet: number, contentX: number): { readonly col: number; readonly offsetPx: number };

  setRowHeight(sheet: number, row: number, heightPx: number): void;
  setColWidth(sheet: number, col: number, widthPx: number): void;
  autoFitColumn(sheet: number, col: number): number;
  setFreezePanes(sheet: number, frozenRows: number, frozenCols: number): void;

  getCellSnapshot(sheet: number, row: number, col: number): CellSnapshot;
  clearRangeContents(sheet: number, range: CellRange, nowMs?: number): void;
  setRangeStyle(sheet: number, range: CellRange, patch: CellStylePatch, nowMs?: number): void;
  setCellComment(sheet: number, row: number, col: number, comment: string | null): void;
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
  applyColumnFilter(sheet: number, col: number, allowedValues: ReadonlySet<string> | null): void;
  isColumnFiltered(sheet: number, col: number): boolean;
  getColumnSortOrder(sheet: number, col: number): 'asc' | 'desc' | null;
  sortColumn(sheet: number, col: number, direction: 'asc' | 'desc'): void;

  findMatches(sheet: number, query: string, matchCase?: boolean): readonly CellCoord[];
  replaceMatches(
    sheet: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase?: boolean,
  ): number;

  setSelectionState(state: SelectionRenderState): void;
  setPeerPresences(peers: readonly SyncPeerPresence[]): void;
  setFindHighlights(state: FindMatchState): void;

  getPrintSheetSnapshot(sheet: number, workbookTitle?: string): PrintSheetSnapshot;
}

/* ============================================================================
 * 4. WasmBackendAdapter — 1:1 Bridge to `WorkbookEngine` WASM + OLE2 `.xls` Lazy Loader
 * ============================================================================ */

/** Exact §4.3(8) `WorkbookEngine` WASM FFI signature from `docs/ENGINE_DECISION.md`. */
export interface WasmWorkbookEngineInstance {
  save_xlsx(): Uint8Array;
  save_csv(sheetIdx: number, delimiter: number, utf8Bom: boolean): Uint8Array;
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
  insert_cols(sheet: number, atCol: number, count: number, nowMs: number): void;
  delete_cols(sheet: number, atCol: number, count: number, nowMs: number): void;
  set_theme_tokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void;
  render_viewport(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): number;
  render_buffer_ptr(): number;
  undo(nowMs: number): boolean;
  redo(nowMs: number): boolean;
  collab_state_vector?(): Uint8Array;
  collab_export_delta?(remoteSv: Uint8Array): Uint8Array;
  collab_import_delta?(delta: Uint8Array, nowMs: number): number;
  sheet_names?(): readonly string[];
  sheet_count?(): number;
  sheet_name?(sheet: number): string;
  add_sheet?(name?: string): number;
  rename_sheet?(sheet: number, newName: string): void;
  delete_sheet?(sheet: number): boolean;
  free?(): void;
}

export interface WasmWorkbookEngineStatic {
  new (localeId: string): WasmWorkbookEngineInstance;
  load_bytes(bytes: Uint8Array, recalculate: boolean): WasmWorkbookEngineInstance;
}

export interface WasmModuleBinding {
  readonly WorkbookEngine: WasmWorkbookEngineStatic;
  readonly memory: WebAssembly.Memory;
}

export interface XlsDecodedSheet {
  readonly name: string;
  readonly tsv: string;
}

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
}

async function defaultLoadXlsChunk(ole2Bytes: Uint8Array): Promise<XlsLazyLoadResult> {
  const dynamicModuleName = '@rspreadsheet/wasm-xls';
  let mod: Record<string, unknown>;
  try {
    mod = (await import(dynamicModuleName)) as Record<string, unknown>;
  } catch (err) {
    throw new SheetBackendError(
      'XLS_LOADER_UNAVAILABLE',
      `Không tải được mô-đun đọc file .xls cổ điển (${dynamicModuleName}). Hãy cài gói hỗ trợ .xls hoặc lưu file sang .xlsx. (${err instanceof Error ? err.message : String(err)})`,
    );
  }
  if (typeof mod['convertXlsToXlsx'] === 'function') {
    const out = await (mod['convertXlsToXlsx'] as (b: Uint8Array) => Promise<Uint8Array> | Uint8Array)(
      ole2Bytes,
    );
    return { kind: 'xlsx-bytes', bytes: out };
  }
  if (typeof mod['decodeXlsSheetsTsv'] === 'function') {
    const sheets = await (
      mod['decodeXlsSheetsTsv'] as (b: Uint8Array) => Promise<readonly XlsDecodedSheet[]>
    )(ole2Bytes);
    return { kind: 'sheets-tsv', sheets };
  }
  throw new SheetBackendError(
    'XLS_CONVERT_FAILED',
    'Mô-đun .xls không cung cấp hàm chuyển đổi hợp lệ (convertXlsToXlsx / decodeXlsSheetsTsv).',
  );
}

/**
 * Production WASM backend adapter bridging `@rspreadsheet/wasm` `WorkbookEngine` zero-copy
 * linear memory frames and delegating UI metadata state cleanly while keeping WASM FFI calls O(1)/frame.
 */
export class WasmBackendAdapter implements SheetBackend {
  readonly kind = 'wasm' as const;
  readonly instanceId = Symbol('rspreadsheet.wasmBackend');

  private binding: WasmModuleBinding | null = null;
  private engine: WasmWorkbookEngineInstance | null = null;
  private initPromise: Promise<void> | null = null;
  private readonly moduleSource:
    | WasmModuleBinding
    | (() => Promise<WasmModuleBinding>)
    | undefined;
  private readonly xlsLoader: XlsLazyLoaderFn;
  private readonly mirror: StandaloneLightBackend;
  private loadGeneration = 0;
  private themeArgs: {
    readonly darkMode: boolean;
    readonly cellBack: number;
    readonly cellText: number;
    readonly gridLine: number;
  } | null = null;

  constructor(options: WasmBackendAdapterOptions = {}) {
    const locale = options.localeId ?? 'vi-VN';
    this.moduleSource = options.wasmModule;
    this.xlsLoader = options.xlsLazyLoader ?? defaultLoadXlsChunk;
    this.mirror = new StandaloneLightBackend({ localeId: locale });

    if (options.wasmModule && typeof options.wasmModule === 'object') {
      this.binding = options.wasmModule;
      this.engine = new options.wasmModule.WorkbookEngine(locale);
    }
  }

  private applyStoredThemeToEngine(targetEngine: WasmWorkbookEngineInstance): void {
    if (this.themeArgs) {
      targetEngine.set_theme_tokens(
        this.themeArgs.darkMode,
        this.themeArgs.cellBack,
        this.themeArgs.cellText,
        this.themeArgs.gridLine,
      );
    }
  }

  /** Ensures WASM module and `WorkbookEngine` instance are initialized (concurrency-safe — GD5). */
  async init(): Promise<void> {
    if (this.binding && this.engine) {
      return;
    }
    if (this.initPromise) {
      return this.initPromise;
    }
    this.initPromise = (async () => {
      try {
        if (!this.binding) {
          if (typeof this.moduleSource === 'function') {
            this.binding = await this.moduleSource();
          } else if (this.moduleSource) {
            this.binding = this.moduleSource;
          } else {
            const pkgName = '@rspreadsheet/wasm';
            try {
              this.binding = (await import(pkgName)) as unknown as WasmModuleBinding;
            } catch (err) {
              throw new SheetBackendError(
                'WASM_LOAD_FAILED',
                `Không nạp được lõi WASM (${pkgName}): ${err instanceof Error ? err.message : String(err)}`,
              );
            }
          }
        }
        if (!this.engine && this.binding) {
          this.engine = new this.binding.WorkbookEngine(this.mirror.getLocale());
          this.applyStoredThemeToEngine(this.engine);
        }
      } finally {
        this.initPromise = null;
      }
    })();
    return this.initPromise;
  }

  get wasmEngine(): WasmWorkbookEngineInstance | null {
    return this.engine;
  }

  dispose(): void {
    this.engine?.free?.();
    this.engine = null;
  }

  private syncMirrorFromWasmEngine(
    targetEngine: WasmWorkbookEngineInstance,
    sheetNames: readonly string[],
  ): void {
    const names =
      sheetNames.length > 0
        ? sheetNames
        : [this.mirror.getLocale().toLowerCase().startsWith('vi') ? 'Trang tính 1' : 'Sheet1'];

    const csvSheets: { readonly name: string; readonly csvBytes: Uint8Array | null }[] = [];
    for (let sIdx = 0; sIdx < names.length; sIdx++) {
      let csvBytes: Uint8Array | null = null;
      try {
        csvBytes = targetEngine.save_csv(sIdx, 0x09, false);
      } catch {
        csvBytes = null;
      }
      csvSheets.push({ name: names[sIdx]!, csvBytes });
    }
    this.mirror.resetFromDelimitedByteSheets(csvSheets);
  }

  private async resolveEngineSheetNames(
    targetEngine: WasmWorkbookEngineInstance,
    xlsxBytes: Uint8Array,
  ): Promise<readonly string[]> {
    if (typeof targetEngine.sheet_names === 'function') {
      const names = targetEngine.sheet_names();
      if (Array.isArray(names) && names.length > 0) return names;
    }
    if (typeof targetEngine.sheet_count === 'function') {
      const count = targetEngine.sheet_count();
      if (Number.isInteger(count) && count > 0) {
        const names: string[] = [];
        for (let i = 0; i < count; i++) {
          names.push(targetEngine.sheet_name?.(i) || `Sheet${i + 1}`);
        }
        return names;
      }
    }
    const zipNames = await tryExtractXlsxSheetNames(xlsxBytes);
    if (zipNames && zipNames.length > 0) {
      return zipNames;
    }
    return [this.mirror.getLocale().toLowerCase().startsWith('vi') ? 'Trang tính 1' : 'Sheet1'];
  }

  async loadBytes(bytes: Uint8Array, recalculate = false): Promise<void> {
    // Generation token prevents slow earlier file loads from clobbering newer loads (GD5).
    const gen = ++this.loadGeneration;
    if (!this.binding || !this.engine) {
      await this.init();
      if (gen !== this.loadGeneration) return;
    }

    const binding = this.binding!;
    const format = detectSpreadsheetFormat(bytes);

    if (format === 'xls') {
      const converted = await this.xlsLoader(bytes);
      if (gen !== this.loadGeneration) return;

      if (converted.kind === 'xlsx-bytes') {
        const nextEngine = binding.WorkbookEngine.load_bytes(converted.bytes, recalculate);
        this.applyStoredThemeToEngine(nextEngine);
        const sheetNames = await this.resolveEngineSheetNames(nextEngine, converted.bytes);
        if (gen !== this.loadGeneration) {
          nextEngine.free?.();
          return;
        }
        this.engine?.free?.();
        this.engine = nextEngine;
        this.syncMirrorFromWasmEngine(nextEngine, sheetNames);
      } else {
        const nextEngine = new binding.WorkbookEngine(this.mirror.getLocale());
        this.applyStoredThemeToEngine(nextEngine);
        const now = Date.now();
        for (let sIdx = 0; sIdx < converted.sheets.length; sIdx++) {
          const item = converted.sheets[sIdx]!;
          if (sIdx === 0) {
            nextEngine.rename_sheet?.(0, item.name);
          } else {
            nextEngine.add_sheet?.(item.name);
          }
          nextEngine.apply_batch_tsv(sIdx, 0, 0, item.tsv, now);
        }
        if (gen !== this.loadGeneration) {
          nextEngine.free?.();
          return;
        }
        this.engine?.free?.();
        this.engine = nextEngine;
        if (converted.sheets.length > 0) {
          await this.mirror.loadTsvSheets(converted.sheets);
        } else {
          this.mirror.resetFromDelimitedByteSheets([]);
        }
      }
      return;
    }

    const nextEngine = binding.WorkbookEngine.load_bytes(bytes, recalculate);
    this.applyStoredThemeToEngine(nextEngine);

    if (format === 'csv') {
      if (gen !== this.loadGeneration) {
        nextEngine.free?.();
        return;
      }
      this.engine?.free?.();
      this.engine = nextEngine;
      await this.mirror.loadBytes(bytes, recalculate);
      return;
    }

    const sheetNames = await this.resolveEngineSheetNames(nextEngine, bytes);
    if (gen !== this.loadGeneration) {
      nextEngine.free?.();
      return;
    }
    this.engine?.free?.();
    this.engine = nextEngine;
    this.syncMirrorFromWasmEngine(nextEngine, sheetNames);
  }

  async saveXlsx(): Promise<Uint8Array> {
    await this.init();
    return this.engine!.save_xlsx();
  }

  async saveCsv(sheetIdx: number, delimiter = 0x2c, utf8Bom = true): Promise<Uint8Array> {
    await this.init();
    return this.engine!.save_csv(sheetIdx, delimiter, utf8Bom);
  }

  setCellInput(sheet: number, row: number, col: number, input: string, nowMs = Date.now()): void {
    this.engine?.set_cell_input(sheet, row, col, input, nowMs);
    this.mirror.setCellInput(sheet, row, col, input, nowMs);
  }

  applyBatchTsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs = Date.now(),
  ): void {
    this.engine?.apply_batch_tsv(sheet, startRow, startCol, tsv, nowMs);
    this.mirror.applyBatchTsv(sheet, startRow, startCol, tsv, nowMs);
  }

  insertRows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.engine?.insert_rows(sheet, atRow, count, nowMs);
    this.mirror.insertRows(sheet, atRow, count, nowMs);
  }

  deleteRows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.engine?.delete_rows(sheet, atRow, count, nowMs);
    this.mirror.deleteRows(sheet, atRow, count, nowMs);
  }

  insertCols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.engine?.insert_cols(sheet, atCol, count, nowMs);
    this.mirror.insertCols(sheet, atCol, count, nowMs);
  }

  deleteCols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.engine?.delete_cols(sheet, atCol, count, nowMs);
    this.mirror.deleteCols(sheet, atCol, count, nowMs);
  }

  setThemeTokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void {
    this.themeArgs = { darkMode, cellBack, cellText, gridLine };
    this.engine?.set_theme_tokens(darkMode, cellBack, cellText, gridLine);
    this.mirror.setThemeTokens(darkMode, cellBack, cellText, gridLine);
  }

  renderViewportFrame(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): Uint8Array {
    if (this.engine && this.binding) {
      const byteLen = this.engine.render_viewport(sheet, scrollX, scrollY, vw, vh, dpr);
      const ptr = this.engine.render_buffer_ptr() >>> 0;
      // Always read `memory.buffer` AFTER `render_viewport()` in case WASM linear memory grew!
      const wasmBuffer = this.binding.memory.buffer;
      if (byteLen > 0 && ptr + byteLen <= wasmBuffer.byteLength) {
        return new Uint8Array(wasmBuffer, ptr, byteLen);
      }
    }
    return this.mirror.renderViewportFrame(sheet, scrollX, scrollY, vw, vh, dpr);
  }

  undo(nowMs = Date.now()): boolean {
    if (this.engine) {
      const ok = this.engine.undo(nowMs);
      this.mirror.undo(nowMs);
      return ok;
    }
    return this.mirror.undo(nowMs);
  }

  redo(nowMs = Date.now()): boolean {
    if (this.engine) {
      const ok = this.engine.redo(nowMs);
      this.mirror.redo(nowMs);
      return ok;
    }
    return this.mirror.redo(nowMs);
  }

  collabStateVector(): Uint8Array {
    if (this.engine?.collab_state_vector) {
      return this.engine.collab_state_vector();
    }
    return this.mirror.collabStateVector();
  }

  collabExportDelta(remoteSv: Uint8Array): Uint8Array {
    if (this.engine?.collab_export_delta) {
      return this.engine.collab_export_delta(remoteSv);
    }
    return this.mirror.collabExportDelta(remoteSv);
  }

  collabImportDelta(delta: Uint8Array, nowMs = Date.now()): number {
    if (this.engine?.collab_import_delta) {
      return this.engine.collab_import_delta(delta, nowMs);
    }
    return this.mirror.collabImportDelta(delta, nowMs);
  }

  // Delegate UI / layout / metadata queries cleanly
  setDisplayMode(mode: GridDisplayMode): void {
    this.mirror.setDisplayMode(mode);
  }
  getDisplayMode(): GridDisplayMode {
    return this.mirror.getDisplayMode();
  }
  setLocale(localeId: SupportedLocaleId): void {
    this.mirror.setLocale(localeId);
  }
  getLocale(): SupportedLocaleId {
    return this.mirror.getLocale();
  }
  attachPluginRegistry(registry: PluginRegistry | null): void {
    this.mirror.attachPluginRegistry(registry);
  }
  getActiveSheetIndex(): number {
    return this.mirror.getActiveSheetIndex();
  }
  setActiveSheetIndex(index: number): void {
    this.mirror.setActiveSheetIndex(index);
  }
  listSheets(): readonly SheetTabInfo[] {
    return this.mirror.listSheets();
  }
  addSheet(name?: string): number {
    const idx = this.mirror.addSheet(name);
    const createdName = this.mirror.listSheets()[idx]?.name ?? name;
    this.engine?.add_sheet?.(createdName);
    return idx;
  }
  renameSheet(sheet: number, newName: string): void {
    this.mirror.renameSheet(sheet, newName);
    const updatedName = this.mirror.listSheets()[sheet]?.name;
    if (updatedName) {
      this.engine?.rename_sheet?.(sheet, updatedName);
    }
  }
  deleteSheet(sheet: number): boolean {
    const ok = this.mirror.deleteSheet(sheet);
    if (ok) {
      this.engine?.delete_sheet?.(sheet);
    }
    return ok;
  }
  removeSheet(sheet: number): boolean {
    return this.deleteSheet(sheet);
  }
  subscribeSheetChanges(listener: (event: BackendSheetChangeNotification) => void): () => void {
    return this.mirror.subscribeSheetChanges(listener);
  }
  getSheetMetrics(sheet: number): SheetLayoutMetrics {
    return this.mirror.getSheetMetrics(sheet);
  }
  getRowOffsetPx(sheet: number, row: number): number {
    return this.mirror.getRowOffsetPx(sheet, row);
  }
  getRowHeightPx(sheet: number, row: number): number {
    return this.mirror.getRowHeightPx(sheet, row);
  }
  getColOffsetPx(sheet: number, col: number): number {
    return this.mirror.getColOffsetPx(sheet, col);
  }
  getColWidthPx(sheet: number, col: number): number {
    return this.mirror.getColWidthPx(sheet, col);
  }
  isRowHidden(sheet: number, row: number): boolean {
    return this.mirror.isRowHidden(sheet, row);
  }
  isColHidden(sheet: number, col: number): boolean {
    return this.mirror.isColHidden(sheet, col);
  }
  rowAtContentY(sheet: number, contentY: number): { readonly row: number; readonly offsetPx: number } {
    return this.mirror.rowAtContentY(sheet, contentY);
  }
  colAtContentX(sheet: number, contentX: number): { readonly col: number; readonly offsetPx: number } {
    return this.mirror.colAtContentX(sheet, contentX);
  }
  setRowHeight(sheet: number, row: number, heightPx: number): void {
    this.mirror.setRowHeight(sheet, row, heightPx);
  }
  setColWidth(sheet: number, col: number, widthPx: number): void {
    this.mirror.setColWidth(sheet, col, widthPx);
  }
  autoFitColumn(sheet: number, col: number): number {
    return this.mirror.autoFitColumn(sheet, col);
  }
  setFreezePanes(sheet: number, frozenRows: number, frozenCols: number): void {
    this.mirror.setFreezePanes(sheet, frozenRows, frozenCols);
  }
  getCellSnapshot(sheet: number, row: number, col: number): CellSnapshot {
    return this.mirror.getCellSnapshot(sheet, row, col);
  }
  clearRangeContents(sheet: number, range: CellRange, nowMs = Date.now()): void {
    const r = normalizeRange(range);
    for (let row = r.startRow; row <= r.endRow; row++) {
      for (let col = r.startCol; col <= r.endCol; col++) {
        this.engine?.set_cell_input(sheet, row, col, '', nowMs);
      }
    }
    this.mirror.clearRangeContents(sheet, r, nowMs);
  }
  setRangeStyle(sheet: number, range: CellRange, patch: CellStylePatch, nowMs?: number): void {
    this.mirror.setRangeStyle(sheet, range, patch, nowMs);
  }
  setCellComment(sheet: number, row: number, col: number, comment: string | null): void {
    this.mirror.setCellComment(sheet, row, col, comment);
  }
  mergeRange(sheet: number, range: CellRange): boolean {
    return this.mirror.mergeRange(sheet, range);
  }
  unmergeRange(sheet: number, range: CellRange): boolean {
    return this.mirror.unmergeRange(sheet, range);
  }
  getMergedRegionAt(sheet: number, row: number, col: number): CellRange | null {
    return this.mirror.getMergedRegionAt(sheet, row, col);
  }
  listMergedRegions(sheet: number): readonly CellRange[] {
    return this.mirror.listMergedRegions(sheet);
  }
  getSelectionAggregates(sheet: number, ranges: readonly CellRange[]): SelectionAggregates {
    return this.mirror.getSelectionAggregates(sheet, ranges);
  }
  getClipboardBlock(sheet: number, range: CellRange): ClipboardGridBlock {
    return this.mirror.getClipboardBlock(sheet, range);
  }
  applyParsedClipboard(
    sheet: number,
    startRow: number,
    startCol: number,
    parsed: ParsedClipboardGrid,
    nowMs = Date.now(),
  ): CellRange {
    const target = this.mirror.applyParsedClipboard(sheet, startRow, startCol, parsed, nowMs);
    if (this.engine && parsed.rowCount > 0 && parsed.colCount > 0) {
      const tsvLines: string[] = [];
      for (let r = 0; r < parsed.rowCount; r++) {
        const row = parsed.cells[r] ?? [];
        const cols: string[] = new Array(parsed.colCount);
        for (let c = 0; c < parsed.colCount; c++) {
          cols[c] = escapeTsvField(row[c]?.inputText ?? '');
        }
        tsvLines.push(cols.join('\t'));
      }
      this.engine.apply_batch_tsv(sheet, startRow, startCol, tsvLines.join('\r\n'), nowMs);
    }
    return target;
  }
  setAutoFilterRange(sheet: number, range: CellRange | null): void {
    this.mirror.setAutoFilterRange(sheet, range);
  }
  getAutoFilterRange(sheet: number): CellRange | null {
    return this.mirror.getAutoFilterRange(sheet);
  }
  getColumnDistinctValues(sheet: number, col: number): readonly FilterValueEntry[] {
    return this.mirror.getColumnDistinctValues(sheet, col);
  }
  applyColumnFilter(sheet: number, col: number, allowedValues: ReadonlySet<string> | null): void {
    this.mirror.applyColumnFilter(sheet, col, allowedValues);
  }
  isColumnFiltered(sheet: number, col: number): boolean {
    return this.mirror.isColumnFiltered(sheet, col);
  }
  getColumnSortOrder(sheet: number, col: number): 'asc' | 'desc' | null {
    return this.mirror.getColumnSortOrder(sheet, col);
  }
  sortColumn(sheet: number, col: number, direction: 'asc' | 'desc'): void {
    this.mirror.sortColumn(sheet, col, direction);
  }
  findMatches(sheet: number, query: string, matchCase?: boolean): readonly CellCoord[] {
    return this.mirror.findMatches(sheet, query, matchCase);
  }
  replaceMatches(
    sheet: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase?: boolean,
  ): number {
    return this.mirror.replaceMatches(sheet, query, replacement, all, target, matchCase);
  }
  setSelectionState(state: SelectionRenderState): void {
    this.mirror.setSelectionState(state);
  }
  setPeerPresences(peers: readonly SyncPeerPresence[]): void {
    this.mirror.setPeerPresences(peers);
  }
  setFindHighlights(state: FindMatchState): void {
    this.mirror.setFindHighlights(state);
  }
  getPrintSheetSnapshot(sheet: number, workbookTitle?: string): PrintSheetSnapshot {
    return this.mirror.getPrintSheetSnapshot(sheet, workbookTitle);
  }
}

/* ============================================================================
 * 5. RemoteHostBackendAdapter — Desktop `wry` / C# WebView2 `SharedBuffer` IPC Adapter
 * ============================================================================ */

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
  readonly instanceId = Symbol('rspreadsheet.remoteHostBackend');

  private readonly transport: HostSharedBufferTransport;
  private sharedBuffer: ArrayBufferLike | null = null;
  private sharedOffset = 0;
  private sharedByteLength = 0;
  private readonly fallback: StandaloneLightBackend;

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
  }

  async loadBytes(bytes: Uint8Array, recalculate = false): Promise<void> {
    if (this.transport.invokeBinary) {
      await this.transport.invokeBinary({ cmd: 'load_bytes', payload: { recalculate } }, bytes);
      return;
    }
    this.transport.postCommand({ cmd: 'load_bytes', payload: { byteLength: bytes.byteLength, recalculate } });
    await this.fallback.loadBytes(bytes, recalculate);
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
      payload: { sheet, startRow, startCol, rowCount: parsed.rowCount, colCount: parsed.colCount },
    });
    return this.fallback.applyParsedClipboard(sheet, startRow, startCol, parsed, nowMs);
  }
  setAutoFilterRange(sheet: number, range: CellRange | null): void {
    this.fallback.setAutoFilterRange(sheet, range);
  }
  getAutoFilterRange(sheet: number): CellRange | null {
    return this.fallback.getAutoFilterRange(sheet);
  }
  getColumnDistinctValues(sheet: number, col: number): readonly FilterValueEntry[] {
    return this.fallback.getColumnDistinctValues(sheet, col);
  }
  applyColumnFilter(sheet: number, col: number, allowedValues: ReadonlySet<string> | null): void {
    this.fallback.applyColumnFilter(sheet, col, allowedValues);
  }
  isColumnFiltered(sheet: number, col: number): boolean {
    return this.fallback.isColumnFiltered(sheet, col);
  }
  getColumnSortOrder(sheet: number, col: number): 'asc' | 'desc' | null {
    return this.fallback.getColumnSortOrder(sheet, col);
  }
  sortColumn(sheet: number, col: number, direction: 'asc' | 'desc'): void {
    this.fallback.sortColumn(sheet, col, direction);
  }
  findMatches(sheet: number, query: string, matchCase?: boolean): readonly CellCoord[] {
    return this.fallback.findMatches(sheet, query, matchCase);
  }
  replaceMatches(
    sheet: number,
    query: string,
    replacement: string,
    all: boolean,
    target?: CellCoord,
    matchCase?: boolean,
  ): number {
    return this.fallback.replaceMatches(sheet, query, replacement, all, target, matchCase);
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
  getPrintSheetSnapshot(sheet: number, workbookTitle?: string): PrintSheetSnapshot {
    return this.fallback.getPrintSheetSnapshot(sheet, workbookTitle);
  }
}

/* ============================================================================
 * 6. StandaloneLightBackend — Lightweight JS Fallback / Unit-Test Engine
 *    (Encodes real 4-pane RSF1 binary buffers; production attaches WASM/Native)
 * ============================================================================ */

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
  autoFilterRange: CellRange | null;
  columnFilters: Map<number, Set<string>>;
  columnSort: { col: number; direction: 'asc' | 'desc' } | null;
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
  readonly instanceId = Symbol('rspreadsheet.standaloneBackend');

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

  constructor(options: StandaloneLightBackendOptions = {}) {
    this.localeId = options.localeId ?? 'vi-VN';
    this.displayMode = options.mode ?? 'sheet';
    const rowCount = Math.min(EXCEL_MAX_ROWS, Math.max(50, options.initialRowCount ?? 1_000));
    const colCount = Math.min(EXCEL_MAX_COLS, Math.max(10, options.initialColCount ?? 52));
    const names =
      options.sheetNames && options.sheetNames.length > 0
        ? options.sheetNames
        : [this.localeId.startsWith('vi') ? 'Trang tính 1' : 'Sheet1'];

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
      autoFilterRange: null,
      columnFilters: new Map(),
      columnSort: null,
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

  private pushUndoSnapshot(): void {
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
      autoFilterRange: null,
      columnFilters: new Map(),
      columnSort: null,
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

  /** Synchronously resets sheets, undo history, and cells from CSV/TSV byte slices (used by WasmBackendAdapter). */
  resetFromDelimitedByteSheets(
    entries: readonly { readonly name: string; readonly csvBytes: Uint8Array | null }[],
  ): void {
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.findState = { matches: [], currentIndex: -1 };

    if (entries.length === 0) {
      const fallbackName = this.localeId.toLowerCase().startsWith('vi') ? 'Trang tính 1' : 'Sheet1';
      this.sheets = [this.createEmptySheet(fallbackName, 1_000, 52)];
      this.activeSheetIdx = 0;
      this.emitSheetChange('load');
      return;
    }

    const parsedSheets = entries.map((entry, idx) => {
      let rows: string[][] = [];
      if (entry.csvBytes && entry.csvBytes.byteLength > 0) {
        const body =
          entry.csvBytes.byteLength >= 3 &&
          entry.csvBytes[0] === 0xef &&
          entry.csvBytes[1] === 0xbb &&
          entry.csvBytes[2] === 0xbf
            ? entry.csvBytes.subarray(3)
            : entry.csvBytes;
        const text = utf8Decoder.decode(body);
        if (text.length > 0) {
          const delim = detectCsvDelimiter(text);
          rows = parseDelimitedCsv(text, delim);
        }
      }
      const maxColsInRows = rows.reduce((m, r) => (r.length > m ? r.length : m), 0);
      const sheet = this.createEmptySheet(
        entry.name || `Sheet${idx + 1}`,
        Math.max(1_000, rows.length + 100),
        Math.max(52, maxColsInRows + 10),
      );
      return { sheet, rows };
    });

    this.sheets = parsedSheets.map((p) => p.sheet);
    this.activeSheetIdx = 0;

    for (let sIdx = 0; sIdx < parsedSheets.length; sIdx++) {
      const { rows } = parsedSheets[sIdx]!;
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r]!;
        for (let c = 0; c < row.length; c++) {
          const val = row[c]!;
          if (val.length > 0) {
            this.writeCellInternal(sIdx, r, c, val, false);
          }
        }
      }
    }

    this.recalculateAll();
    this.emitSheetChange('load');
  }

  /* --------------------------------------------------------------------------
   * I/O (CSV RFC 4180 + UTF-8 BOM, TSV sheets)
   * -------------------------------------------------------------------------- */

  async loadBytes(bytes: Uint8Array, _recalculate = false): Promise<void> {
    const format = detectSpreadsheetFormat(bytes);
    if (format === 'xls' || format === 'xlsx') {
      throw new SheetBackendError(
        'UNSUPPORTED_BINARY_FORMAT',
        format === 'xls'
          ? 'StandaloneLightBackend không giải mã trực tiếp nhị phân .xls; hãy gắn WasmBackendAdapter hoặc RemoteHostBackendAdapter.'
          : 'StandaloneLightBackend chỉ dùng cho CSV/TSV/fallback; hãy gắn WasmBackendAdapter để đọc/ghi .xlsx đầy đủ.',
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

  async loadTsvSheets(sheets: readonly XlsDecodedSheet[]): Promise<void> {
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    const nextSheets: LightSheetData[] = [];
    for (let idx = 0; idx < sheets.length; idx++) {
      const item = sheets[idx]!;
      const rows = parseTsvRows(item.tsv);
      const s = this.createEmptySheet(
        item.name || `Sheet${idx + 1}`,
        Math.max(1_000, rows.length + 100),
        Math.max(52, (rows[0]?.length ?? 0) + 10),
      );
      nextSheets.push(s);
    }
    if (nextSheets.length > 0) {
      this.sheets = nextSheets;
      this.activeSheetIdx = 0;
      for (let sIdx = 0; sIdx < sheets.length; sIdx++) {
        const rows = parseTsvRows(sheets[sIdx]!.tsv);
        for (let r = 0; r < rows.length; r++) {
          const row = rows[r]!;
          for (let c = 0; c < row.length; c++) {
            const v = row[c]!;
            if (v.length > 0) this.writeCellInternal(sIdx, r, c, v, false);
          }
        }
      }
      this.recalculateAll();
      this.emitSheetChange('load');
    }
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
      if (Object.keys(baseStyle).length === 0 && !existing?.comment) {
        sheet.cells.delete(key);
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

    // Locale-aware number parsing (pinned vi-VN fallback ONLY when locale is vi-*; en-US parses "1,234" = 1234 — TD6)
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
      const rawArgs = splitTopLevelArgs(fnMatch[2]!, this.localeId);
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

  private resolveReferenceToken(
    currentSheetIdx: number,
    token: string,
    evalCell: (s: number, r: number, c: number) => CustomFunctionValue,
  ): CustomFunctionValue | undefined {
    let targetSheetIdx = currentSheetIdx;
    let refPart = token;

    const bangIdx = findSheetBangIndex(token);
    if (bangIdx > 0) {
      let rawSheet = token.slice(0, bangIdx).trim();
      refPart = token.slice(bangIdx + 1).trim();
      if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
        rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
      }
      const foundIdx = this.sheets.findIndex(
        (s) => s.name.toLowerCase() === rawSheet.toLowerCase(),
      );
      if (foundIdx < 0) {
        // ReoGrid NOTICE.md 2026-10-21: missing sheet evaluates to #REF!, never own sheet!
        return { error: '#REF!' };
      }
      targetSheetIdx = foundIdx;
    }

    if (refPart.toUpperCase() === '#REF!') {
      return { error: '#REF!' };
    }

    if (refPart.includes(':')) {
      const range = parseRangeAddress(refPart.replace(/\$/g, ''));
      if (!range) return undefined;
      const matrix: (string | number | boolean | null | { error: '#REF!' })[][] = [];
      for (let r = range.startRow; r <= range.endRow; r++) {
        const rowVals: (string | number | boolean | null | { error: '#REF!' })[] = [];
        for (let c = range.startCol; c <= range.endCol; c++) {
          rowVals.push(evalCell(targetSheetIdx, r, c) as number);
        }
        matrix.push(rowVals);
      }
      return matrix as unknown as CustomFunctionValue;
    }

    const cell = parseCellAddress(refPart);
    if (cell) {
      return evalCell(targetSheetIdx, cell.row, cell.col);
    }
    return undefined;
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
        return rawArgs[1] ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[1], evalCell) : true;
      }
      return rawArgs[2] ? this.evaluateFormulaExpr(sIdx, row, col, rawArgs[2], evalCell) : false;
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
        if (sheet.hiddenRows.has(r)) continue;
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

          const hasExplicitInk = Boolean(rec?.style.fgColor);
          const rawInkArgb = hasExplicitInk ? cssColorToArgb(rec!.style.fgColor!) : 0;
          const resolvedFgArgb =
            snap.valueKind === 'error' && !hasExplicitInk
              ? cssColorToArgb(this.themeTokens.error)
              : this.inkMap.resolveTextArgb(rawFillArgb, hasExplicitInk, rawInkArgb);

          const hAlign = resolveEffectiveHAlign(snap.style.hAlign, snap.valueKind);
          const vAlign = resolveEffectiveVAlign(snap.style.vAlign);

          const hasFilterOnCell =
            sheet.autoFilterRange !== null &&
            targetRow === sheet.autoFilterRange.startRow &&
            targetCol >= sheet.autoFilterRange.startCol &&
            targetCol <= sheet.autoFilterRange.endCol;

          const isCheckbox = Boolean(rec?.style.checkbox);
          const cellIndex = cells.length;

          cells.push({
            xPx,
            yPx,
            wPx,
            hPx,
            bgArgb: paintedBgArgb,
            fgArgb: resolvedFgArgb,
            text: isCheckbox ? '' : snap.displayText,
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

          // Tag coordinate whenPluginRegistry has cell-decorator plugins or cell has special decorations
          if (this.pluginRegistry) {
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
            if (sheet.columnFilters.has(targetCol)) {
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
        if (peer.activeSheetId !== sheet.id && peer.activeSheetId !== sheetIdx) {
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
  }
  getDisplayMode(): GridDisplayMode {
    return this.displayMode;
  }
  setLocale(localeId: SupportedLocaleId): void {
    this.localeId = localeId;
  }
  getLocale(): SupportedLocaleId {
    return this.localeId;
  }
  attachPluginRegistry(registry: PluginRegistry | null): void {
    this.pluginRegistry = registry;
    this.recalculateAll();
  }

  getActiveSheetIndex(): number {
    return this.activeSheetIdx;
  }
  setActiveSheetIndex(index: number): void {
    if (index >= 0 && index < this.sheets.length && index !== this.activeSheetIdx) {
      this.activeSheetIdx = index;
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
    const baseName =
      name?.trim() ||
      (this.localeId.startsWith('vi')
        ? `Trang tính ${this.sheets.length + 1}`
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

  getRowHeightPx(sheetIdx: number, row: number): number {
    const sheet = this.getSheet(sheetIdx);
    if (sheet.hiddenRows.has(row)) return 0;
    return sheet.rowHeights.get(row) ?? DEFAULT_ROW_HEIGHT_PX;
  }

  getColWidthPx(sheetIdx: number, col: number): number {
    const sheet = this.getSheet(sheetIdx);
    if (sheet.hiddenCols.has(col)) return 0;
    return sheet.colWidths.get(col) ?? DEFAULT_COL_WIDTH_PX;
  }

  isRowHidden(sheetIdx: number, row: number): boolean {
    return this.getSheet(sheetIdx).hiddenRows.has(row);
  }

  isColHidden(sheetIdx: number, col: number): boolean {
    return this.getSheet(sheetIdx).hiddenCols.has(col);
  }

  getRowOffsetPx(sheetIdx: number, row: number): number {
    const sheet = this.getSheet(sheetIdx);
    const clamped = Math.max(0, row);
    let offset = clamped * DEFAULT_ROW_HEIGHT_PX;
    for (const [r, h] of sheet.rowHeights.entries()) {
      if (r < clamped && !sheet.hiddenRows.has(r)) {
        offset += h - DEFAULT_ROW_HEIGHT_PX;
      }
    }
    for (const hiddenRow of sheet.hiddenRows) {
      if (hiddenRow < clamped) {
        offset -= DEFAULT_ROW_HEIGHT_PX;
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
    while (lo < sheet.rowCount - 1 && sheet.hiddenRows.has(lo)) {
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

  autoFitColumn(sheetIdx: number, col: number): number {
    const sheet = this.getSheet(sheetIdx);
    let maxChars = colIndexToLetters(col).length + 2;
    for (let r = 0; r <= sheet.maxUsedRow; r++) {
      const snap = this.getCellSnapshot(sheetIdx, r, col);
      if (snap.displayText.length > maxChars) {
        maxChars = snap.displayText.length;
      }
    }
    const filterPad = sheet.autoFilterRange && col >= sheet.autoFilterRange.startCol && col <= sheet.autoFilterRange.endCol ? 24 : 0;
    const targetWidth = Math.min(420, Math.max(MIN_COL_WIDTH_PX, maxChars * 7.5 + 20 + filterPad));
    this.setColWidth(sheetIdx, col, targetWidth);
    return Math.round(targetWidth);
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
    // Format editText using active locale decimal separator without grouping (vi-VN: "12,5", en-US: "12.5" — TD6)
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
      case 'currency':
        return formatNumberForLocale(rec.rawValue, this.localeId, {
          useGrouping: true,
          minFractionDigits: 0,
          maxFractionDigits: 0,
          currencySymbol: this.localeId.startsWith('vi') ? '₫' : '$',
        });
      case 'date': {
        // Excel 1900 serial date preview
        const epochMs = Date.UTC(1899, 11, 30) + Math.round(rec.rawValue) * 86_400_000;
        const dt = new Date(epochMs);
        const dd = String(dt.getUTCDate()).padStart(2, '0');
        const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
        const yyyy = dt.getUTCFullYear();
        return this.localeId.startsWith('vi') ? `${dd}/${mm}/${yyyy}` : `${mm}/${dd}/${yyyy}`;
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
    const r = normalizeRange(range);
    for (let row = r.startRow; row <= r.endRow; row++) {
      for (let col = r.startCol; col <= r.endCol; col++) {
        this.writeCellInternal(sheetIdx, row, col, '', true);
      }
    }
    this.recalculateAll();
  }

  setRangeStyle(
    sheetIdx: number,
    range: CellRange,
    patch: CellStylePatch,
    _nowMs = Date.now(),
  ): void {
    this.pushUndoSnapshot();
    const sheet = this.getSheet(sheetIdx);
    const r = normalizeRange(range);
    for (let row = r.startRow; row <= r.endRow; row++) {
      for (let col = r.startCol; col <= r.endCol; col++) {
        const key = `${row}:${col}`;
        let rec = sheet.cells.get(key);
        if (!rec) {
          rec = {
            rawInput: '',
            valueKind: 'empty',
            rawValue: null,
            style: {},
          };
          sheet.cells.set(key, rec);
        }
        if (row > sheet.maxUsedRow) sheet.maxUsedRow = row;
        if (col > sheet.maxUsedCol) sheet.maxUsedCol = col;

        const st = rec.style;
        if (patch.fontFamily !== undefined) {
          if (patch.fontFamily === null) delete st.fontFamily;
          else st.fontFamily = patch.fontFamily;
        }
        if (patch.fontSizePt !== undefined) st.fontSizePt = patch.fontSizePt;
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
        if (patch.numberFormat !== undefined) st.numberFormat = patch.numberFormat;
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
          st.borders = nextBorders;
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

  mergeRange(sheetIdx: number, range: CellRange): boolean {
    const norm = normalizeRange(range);
    if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
      return false;
    }
    const sheet = this.getSheet(sheetIdx);
    if (sheet.merges.some((m) => rangesIntersect(m, norm))) {
      return false;
    }
    this.pushUndoSnapshot();
    sheet.merges.push(norm);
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
    const seen = new Set<string>();
    let count = 0;
    let numericCount = 0;
    let sum = 0;
    let min = Number.POSITIVE_INFINITY;
    let max = Number.NEGATIVE_INFINITY;

    for (const rawRange of ranges) {
      const r = normalizeRange(rawRange);
      // Clamp aggregation scan to used data bounds so whole-row/column selection finishes in < 1ms!
      const sheet = this.getSheet(sheetIdx);
      const maxR = Math.min(r.endRow, sheet.maxUsedRow);
      const maxC = Math.min(r.endCol, sheet.maxUsedCol);
      for (let row = r.startRow; row <= maxR; row++) {
        for (let col = r.startCol; col <= maxC; col++) {
          const key = `${row}:${col}`;
          if (seen.has(key)) continue;
          seen.add(key);
          const snap = this.getCellSnapshot(sheetIdx, row, col);
          if (snap.valueKind === 'empty') continue;
          count++;
          if (snap.valueKind === 'number' && typeof snap.rawValue === 'number') {
            numericCount++;
            sum += snap.rawValue;
            if (snap.rawValue < min) min = snap.rawValue;
            if (snap.rawValue > max) max = snap.rawValue;
          }
        }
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

    return { rowCount, colCount, cells, merges };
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
        this.writeCellInternal(sheetIdx, rr, cc, cell.inputText, false);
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
            ...(cell.style.numberFormat === '@' ? { numberFormat: 'text' as const } : {}),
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
      sheet.hiddenRows.clear();
      sheet.columnSort = null;
    }
  }

  getAutoFilterRange(sheetIdx: number): CellRange | null {
    return this.getSheet(sheetIdx).autoFilterRange;
  }

  getColumnDistinctValues(sheetIdx: number, col: number): readonly FilterValueEntry[] {
    const sheet = this.getSheet(sheetIdx);
    const startRow = sheet.autoFilterRange ? sheet.autoFilterRange.startRow + 1 : 1;
    const endRow = sheet.autoFilterRange ? sheet.autoFilterRange.endRow : sheet.maxUsedRow;
    const counts = new Map<string, number>();

    for (let r = startRow; r <= endRow; r++) {
      const snap = this.getCellSnapshot(sheetIdx, r, col);
      const label = snap.displayText;
      counts.set(label, (counts.get(label) ?? 0) + 1);
    }

    const activeSet = sheet.columnFilters.get(col);
    return Array.from(counts.entries())
      .sort(([a], [b]) => a.localeCompare(b, this.localeId))
      .map(([displayText, count]) => ({
        displayText,
        count,
        selected: activeSet ? activeSet.has(displayText) : true,
      }));
  }

  applyColumnFilter(
    sheetIdx: number,
    col: number,
    allowedValues: ReadonlySet<string> | null,
  ): void {
    const sheet = this.getSheet(sheetIdx);
    if (allowedValues === null) {
      sheet.columnFilters.delete(col);
    } else {
      sheet.columnFilters.set(col, new Set(allowedValues));
    }
    this.recomputeFilteredHiddenRows(sheetIdx);
  }

  isColumnFiltered(sheetIdx: number, col: number): boolean {
    return this.getSheet(sheetIdx).columnFilters.has(col);
  }

  getColumnSortOrder(sheetIdx: number, col: number): 'asc' | 'desc' | null {
    const cs = this.getSheet(sheetIdx).columnSort;
    return cs && cs.col === col ? cs.direction : null;
  }

  private recomputeFilteredHiddenRows(sheetIdx: number): void {
    const sheet = this.getSheet(sheetIdx);
    sheet.hiddenRows.clear();
    if (sheet.columnFilters.size === 0) return;

    const startRow = sheet.autoFilterRange ? sheet.autoFilterRange.startRow + 1 : 1;
    const endRow = sheet.autoFilterRange ? sheet.autoFilterRange.endRow : sheet.maxUsedRow;

    for (let r = startRow; r <= endRow; r++) {
      for (const [filterCol, allowed] of sheet.columnFilters.entries()) {
        const val = this.getCellSnapshot(sheetIdx, r, filterCol).displayText;
        if (!allowed.has(val)) {
          sheet.hiddenRows.add(r);
          break;
        }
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

  findMatches(sheetIdx: number, query: string, matchCase = false): readonly CellCoord[] {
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
        if (hay.includes(needle)) {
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
  ): number {
    if (!query) return 0;
    const matches = all
      ? this.findMatches(sheetIdx, query, matchCase)
      : target
        ? [target]
        : this.findMatches(sheetIdx, query, matchCase).slice(0, 1);

    if (matches.length === 0) return 0;
    this.pushUndoSnapshot();
    const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(escaped, matchCase ? 'g' : 'gi');

    let count = 0;
    for (const m of matches) {
      const snap = this.getCellSnapshot(sheetIdx, m.row, m.col);
      if (snap.formula) continue;
      const next = snap.displayText.replace(re, replacement);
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
  }
  setPeerPresences(peers: readonly SyncPeerPresence[]): void {
    this.peerPresences = peers;
  }
  setFindHighlights(state: FindMatchState): void {
    this.findState = state;
  }

  /* --------------------------------------------------------------------------
   * Print Sheet Snapshot (Raw Workbook Colors — NEVER Dark Mode CellInkMap!)
   * -------------------------------------------------------------------------- */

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
}

/* ============================================================================
 * Internal Formula & CSV Helpers
 * ============================================================================ */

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

function splitTopLevelArgs(argsStr: string, localeId: SupportedLocaleId = 'vi-VN'): string[] {
  const trimmedAll = argsStr.trim();
  if (trimmedAll.length === 0) return [];

  // Detect whether `;` appears at top level (vi-VN formula list separator, allowing `0,08` decimal commas inside args!)
  let hasTopSemicolon = false;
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
      else if (ch === ';' && depth === 0) {
        hasTopSemicolon = true;
        break;
      }
    }
  }

  // In vi-VN, a single decimal argument like `=ABS(-3,14)` has no `;` and must not split on its decimal comma!
  if (
    !hasTopSemicolon &&
    localeId.toLowerCase().startsWith('vi') &&
    tryReadStrictViDecimalArg(trimmedAll)
  ) {
    return [argsStr];
  }

  const sepChar = hasTopSemicolon ? ';' : ',';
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
      else if (ch === sepChar && depth === 0) {
        out.push(argsStr.slice(start, i));
        start = i + 1;
      }
    }
  }
  out.push(argsStr.slice(start));
  return out;
}

function tryReadStrictViDecimalArg(s: string): boolean {
  return /^[+-]?\d+,\d+(?:[eE][+-]?\d+)?$/.test(s);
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

/**
 * Lightweight PKZIP `xl/workbook.xml` sheet-name extractor (supports Stored `0` and Deflate-raw `8`)
 * so `WasmBackendAdapter` can mirror multi-sheet `.xlsx` tab names when `sheet_names()` is not exposed.
 */
async function tryExtractXlsxSheetNames(zipBytes: Uint8Array): Promise<readonly string[] | null> {
  if (zipBytes.byteLength < 30 || !isZipMagicBytes(zipBytes)) {
    return null;
  }
  try {
    const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
    let offset = 0;
    while (offset + 30 <= zipBytes.byteLength) {
      const sig = view.getUint32(offset, true);
      if (sig !== 0x04034b50) break;
      const method = view.getUint16(offset + 8, true);
      const compSize = view.getUint32(offset + 18, true);
      const nameLen = view.getUint16(offset + 26, true);
      const extraLen = view.getUint16(offset + 28, true);
      const nameStart = offset + 30;
      const dataStart = nameStart + nameLen + extraLen;
      const dataEnd = dataStart + compSize;
      if (dataEnd > zipBytes.byteLength) break;

      const entryName = utf8Decoder.decode(zipBytes.subarray(nameStart, nameStart + nameLen));
      if (entryName.replace(/\\/g, '/').toLowerCase() === 'xl/workbook.xml' && compSize > 0) {
        const compSlice = zipBytes.subarray(dataStart, dataEnd);
        let xmlText: string | null = null;
        if (method === 0) {
          xmlText = utf8Decoder.decode(compSlice);
        } else if (method === 8 && typeof DecompressionStream !== 'undefined') {
          const ds = new DecompressionStream('deflate-raw');
          const writer = ds.writable.getWriter();
          void writer.write(new Uint8Array(compSlice));
          void writer.close();
          const buf = await new Response(ds.readable).arrayBuffer();
          xmlText = utf8Decoder.decode(buf);
        }
        if (xmlText) {
          const names: string[] = [];
          const sheetTagRe = /<(?:[a-zA-Z0-9_]+:)?sheet\b([^>]*?)\/?>/gi;
          let m: RegExpExecArray | null;
          while ((m = sheetTagRe.exec(xmlText)) !== null) {
            const nameMatch = /\bname\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(m[1]!);
            const raw = nameMatch ? (nameMatch[1] ?? nameMatch[2] ?? '') : '';
            if (raw.length > 0) {
              names.push(
                raw
                  .replace(/&quot;/g, '"')
                  .replace(/&apos;/g, "'")
                  .replace(/&lt;/g, '<')
                  .replace(/&gt;/g, '>')
                  .replace(/&amp;/g, '&'),
              );
            }
          }
          if (names.length > 0) return names;
        }
        return null;
      }

      offset = dataEnd;
    }
  } catch {
    return null;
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

export { argbToHex };
