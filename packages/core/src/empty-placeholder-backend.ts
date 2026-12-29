/**
 * Lightweight pre-WASM placeholder `SheetBackend` used before `WasmBackendAdapter` finishes
 * initializing and by browser IIFE bundles (`@rspreadsheet/embed` `rspreadsheet-editor.iife.js`),
 * allowing bundlers to tree-shake the pure-TS `StandaloneLightBackend` out of production bundles.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellCoord, CellRange, PluginRegistry, SyncPeerPresence } from '@rspreadsheet/plugin-sdk';
import type {
  BackendOverlayState,
  CellSnapshot,
  CellStylePatch,
  FilterValueEntry,
  FindMatchState,
  GridDisplayMode,
  PrintCellSnapshot,
  PrintSheetSnapshot,
  SelectionAggregates,
  SelectionRenderState,
  SheetBackend,
  SheetLayoutMetrics,
  SheetTabInfo,
  SheetViewFlags,
  UnsupportedContentReport,
} from './backend.js';
import type { ClipboardGridBlock, ParsedClipboardGrid, SupportedLocaleId } from './clipboard.js';
import { RSF1_HEADER_BYTES, RSF1_MAGIC, Rsf1ViewportFlags } from './rsf1.js';

const DEFAULT_ROW_HEIGHT_PX = 30;
const DEFAULT_COL_WIDTH_PX = 120;
const DEFAULT_ROW_HEADER_WIDTH_PX = 54;
const DEFAULT_COL_HEADER_HEIGHT_PX = 30;
const DEFAULT_ROW_COUNT = 1_000;
const DEFAULT_COL_COUNT = 26;
const EMPTY_STYLE = Object.freeze({});
const EMPTY_CELL_SNAPSHOT: CellSnapshot = Object.freeze({
  row: 0,
  col: 0,
  rawInput: '',
  editText: '',
  displayText: '',
  valueKind: 'empty',
  rawValue: null,
  style: EMPTY_STYLE,
});
const EMPTY_PRINT_CELL: PrintCellSnapshot = Object.freeze({
  row: 0,
  col: 0,
  displayText: '',
  valueKind: 'empty',
  rawValue: null,
  style: EMPTY_STYLE,
});
const EMPTY_UNSUPPORTED: UnsupportedContentReport = Object.freeze({
  hasUnsupported: false,
  protectedSheets: Object.freeze([]),
  externalFormulaCount: 0,
  externalFormulaSheets: Object.freeze([]),
  controlCount: 0,
  controlSheets: Object.freeze([]),
  oleObjectCount: 0,
  oleObjectSheets: Object.freeze([]),
  unshiftedFormulaCount: 0,
  unshiftedFormulaSheets: Object.freeze([]),
});

function defaultSheetNameForLocale(localeId: SupportedLocaleId): string {
  const lc = localeId.toLowerCase();
  if (lc.startsWith('vi')) return 'Trang tính 1';
  if (lc.startsWith('zh')) return '工作表1';
  return 'Sheet1';
}

export class EmptyPlaceholderBackend implements SheetBackend {
  readonly kind = 'standalone-light' as const;
  private localeId: SupportedLocaleId;
  private mode: GridDisplayMode;
  private darkMode = false;
  private selection: SelectionRenderState | null = null;
  private peers: readonly SyncPeerPresence[] = [];
  private findHighlights: FindMatchState = { matches: [], currentIndex: -1 };
  private overlayVersion = 0;
  private showGridlines = true;
  private showFormulas = false;

  constructor(options: { readonly localeId?: SupportedLocaleId; readonly mode?: GridDisplayMode } = {}) {
    this.localeId = options.localeId ?? 'vi-VN';
    this.mode = options.mode ?? 'sheet';
  }

  async loadBytes(): Promise<void> {}
  async saveXlsx(): Promise<Uint8Array> {
    return new Uint8Array(0);
  }
  async saveCsv(): Promise<Uint8Array> {
    return new Uint8Array(0);
  }
  setCellInput(): void {}
  applyBatchTsv(): void {}
  insertRows(): void {}
  deleteRows(): void {}
  insertCols(): void {}
  deleteCols(): void {}
  ensureGridSize(): boolean {
    return false;
  }
  setThemeTokens(darkMode: boolean, _cellBack?: number, _cellText?: number, _gridLine?: number): void {
    this.darkMode = darkMode;
  }
  renderViewportFrame(
    _sheet = 0,
    _scrollX = 0,
    _scrollY = 0,
    _vw = 0,
    _vh = 0,
    _dpr = 1,
  ): Uint8Array {
    let viewportFlags = 0;
    if (this.darkMode) viewportFlags |= Rsf1ViewportFlags.DarkMode;
    if (this.mode === 'table') viewportFlags |= Rsf1ViewportFlags.TableMode;
    if (!this.showGridlines) viewportFlags |= Rsf1ViewportFlags.HideGridlines;
    const out = new Uint8Array(RSF1_HEADER_BYTES);
    const view = new DataView(out.buffer);
    view.setUint32(0, RSF1_MAGIC, true);
    view.setUint16(4, viewportFlags & 0xffff, true);
    view.setUint16(6, 1, true);
    view.setUint32(28, RSF1_HEADER_BYTES, true);
    return out;
  }
  undo(): boolean {
    return false;
  }
  redo(): boolean {
    return false;
  }
  collabStateVector(): Uint8Array {
    return new Uint8Array(0);
  }
  collabExportDelta(): Uint8Array {
    return new Uint8Array(0);
  }
  collabImportDelta(): number {
    return 0;
  }
  collabJoin(): void {}
  collabLeave(): void {}
  batch(edits: () => void): void {
    edits();
  }
  fillRange(): void {}
  setDisplayMode(mode: GridDisplayMode): void {
    this.mode = mode;
  }
  getDisplayMode(): GridDisplayMode {
    return this.mode;
  }
  setLocale(localeId: SupportedLocaleId): void {
    this.localeId = localeId;
  }
  getLocale(): SupportedLocaleId {
    return this.localeId;
  }
  attachPluginRegistry(_registry: PluginRegistry | null): void {}
  getActiveSheetIndex(): number {
    return 0;
  }
  setActiveSheetIndex(): void {}
  listSheets(): readonly SheetTabInfo[] {
    return [{ id: 1, index: 0, name: defaultSheetNameForLocale(this.localeId), hidden: false }];
  }
  addSheet(): number {
    return 0;
  }
  renameSheet(): void {}
  deleteSheet(): boolean {
    return false;
  }
  getSheetMetrics(sheet = 0): SheetLayoutMetrics {
    return {
      sheetIndex: sheet,
      rowCount: DEFAULT_ROW_COUNT,
      colCount: DEFAULT_COL_COUNT,
      defaultRowHeightPx: DEFAULT_ROW_HEIGHT_PX,
      defaultColWidthPx: DEFAULT_COL_WIDTH_PX,
      rowHeaderWidthPx: DEFAULT_ROW_HEADER_WIDTH_PX,
      colHeaderHeightPx: DEFAULT_COL_HEADER_HEIGHT_PX,
      frozenRows: 0,
      frozenCols: 0,
      frozenWidthPx: 0,
      frozenHeightPx: 0,
      totalContentWidthPx: DEFAULT_COL_COUNT * DEFAULT_COL_WIDTH_PX,
      totalContentHeightPx: DEFAULT_ROW_COUNT * DEFAULT_ROW_HEIGHT_PX,
    };
  }
  getLastUsedCell(): CellCoord {
    return { row: 0, col: 0 };
  }
  getUsedVisualBounds(): CellRange | null {
    return null;
  }
  getRowOffsetPx(_sheet: number, row: number): number {
    return Math.max(0, row) * DEFAULT_ROW_HEIGHT_PX;
  }
  getRowHeightPx(_sheet = 0, _row = 0): number {
    return DEFAULT_ROW_HEIGHT_PX;
  }
  getColOffsetPx(_sheet: number, col: number): number {
    return Math.max(0, col) * DEFAULT_COL_WIDTH_PX;
  }
  getColWidthPx(_sheet = 0, _col = 0): number {
    return DEFAULT_COL_WIDTH_PX;
  }
  isRowHidden(): boolean {
    return false;
  }
  isColHidden(): boolean {
    return false;
  }
  rowAtContentY(_sheet: number, contentY: number): { readonly row: number; readonly offsetPx: number } {
    const row = Math.max(0, Math.floor(contentY / DEFAULT_ROW_HEIGHT_PX));
    return { row, offsetPx: row * DEFAULT_ROW_HEIGHT_PX };
  }
  colAtContentX(_sheet: number, contentX: number): { readonly col: number; readonly offsetPx: number } {
    const col = Math.max(0, Math.floor(contentX / DEFAULT_COL_WIDTH_PX));
    return { col, offsetPx: col * DEFAULT_COL_WIDTH_PX };
  }
  setRowHeight(): void {}
  setColWidth(): void {}
  previewRowHeight(): void {}
  previewColWidth(): void {}
  autoFitColumn(): number {
    return DEFAULT_COL_WIDTH_PX;
  }
  setFreezePanes(): void {}
  getCellSnapshot(_sheet: number, row: number, col: number): CellSnapshot {
    return { ...EMPTY_CELL_SNAPSHOT, row, col };
  }
  clearRangeContents(): void {}
  setRangeStyle(_sheet: number, _range: CellRange, _patch: CellStylePatch): void {}
  setCellComment(): void {}
  mergeRange(): boolean {
    return false;
  }
  unmergeRange(): boolean {
    return false;
  }
  getMergedRegionAt(): CellRange | null {
    return null;
  }
  listMergedRegions(): readonly CellRange[] {
    return [];
  }
  getSelectionAggregates(): SelectionAggregates {
    return { count: 0, numericCount: 0, sum: 0, average: null, min: null, max: null };
  }
  getClipboardBlock(): ClipboardGridBlock {
    return { rowCount: 0, colCount: 0, cells: [] };
  }
  applyParsedClipboard(_sheet: number, startRow: number, startCol: number, _parsed: ParsedClipboardGrid): CellRange {
    return { startRow, startCol, endRow: startRow, endCol: startCol };
  }
  setAutoFilterRange(): void {}
  getAutoFilterRange(): CellRange | null {
    return null;
  }
  getColumnDistinctValues(): readonly FilterValueEntry[] {
    return [];
  }
  applyColumnFilter(): void {}
  isColumnFiltered(): boolean {
    return false;
  }
  getColumnSortOrder(): 'asc' | 'desc' | null {
    return null;
  }
  sortColumn(): void {}
  findMatches(): readonly CellCoord[] {
    return [];
  }
  replaceMatches(): number {
    return 0;
  }
  setSelectionState(state: SelectionRenderState | null): void {
    this.selection = state;
    this.overlayVersion += 1;
  }
  setPeerPresences(peers: readonly SyncPeerPresence[]): void {
    this.peers = peers;
    this.overlayVersion += 1;
  }
  setFindHighlights(state: FindMatchState): void {
    this.findHighlights = state;
    this.overlayVersion += 1;
  }
  getContentVersion(): number {
    return 0;
  }
  getOverlayState(): BackendOverlayState {
    return {
      selection: this.selection,
      peers: this.peers,
      find: this.findHighlights,
      overlayVersion: this.overlayVersion,
    };
  }
  getPrintSheetSnapshot(): PrintSheetSnapshot {
    return {
      workbookTitle: 'Workbook',
      sheetName: defaultSheetNameForLocale(this.localeId),
      usedEndRow: 0,
      usedEndCol: 0,
      rowHeightsPx: [],
      colWidthsPx: [],
      hiddenRows: new Set<number>(),
      hiddenCols: new Set<number>(),
      merges: [],
      getCell: (row, col) => ({ ...EMPTY_PRINT_CELL, row, col }),
    };
  }
  getUnsupportedContent(): UnsupportedContentReport {
    return EMPTY_UNSUPPORTED;
  }
  getSheetViewFlags(): SheetViewFlags {
    return { showGridlines: this.showGridlines, showFormulas: this.showFormulas };
  }
  getPersistedSheetViewFlags(): SheetViewFlags {
    return { showGridlines: this.showGridlines, showFormulas: this.showFormulas };
  }
  setSheetShowGridlines(_sheet: number, show: boolean): boolean {
    this.showGridlines = show;
    return true;
  }
  setSheetShowFormulas(_sheet: number, show: boolean): boolean {
    this.showFormulas = show;
    return true;
  }
}

// hygiene-ignore: HYG-DUP-FUNC -- bản thay thế compile-time của default-backend.ts cho gói IIFE @rspreadsheet/embed
export function createDefaultSheetBackend(options: {
  readonly localeId: SupportedLocaleId;
  readonly mode: GridDisplayMode;
}): SheetBackend {
  return new EmptyPlaceholderBackend(options);
}
