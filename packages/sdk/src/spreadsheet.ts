/// <reference lib="esnext.disposable" preserve="true" />

import initWasm, { WorkbookEngine } from '@rspreadsheet/wasm';
import { formatA1, parseCellAddress, parseRangeAddress, quoteSheetName } from './address.js';
import {
  buildObjectsFromSnapshots,
  decodeRawCellValue,
  escapeTsvField,
  formatInputForEngine,
  isCommaDecimalLocale,
  isZipXlsxMagic,
  loadNodeFs,
  type RawCellSnapshotJson,
  type RawUnsupportedJson,
} from './helpers.js';
import { encodeBorderPatchLines, encodeStylePatchLine } from './style-encoder.js';
import type {
  BorderArea,
  BorderLineStyle,
  CellInput,
  CellSnapshot,
  CellValue,
  CreateOptions,
  FromRowsOptions,
  LoadXlsxOptions,
  Rect,
  SaveWarnings,
  StylePatch,
  SupportedLocale,
  ToObjectsOptions,
} from './types.js';

export class Spreadsheet {
  #engine: WorkbookEngine | null;

  private constructor(engine: WorkbookEngine) {
    this.#engine = engine;
  }

  static async create(options: CreateOptions = {}): Promise<Spreadsheet> {
    await initWasm(options.wasm);
    const locale = options.locale ?? 'vi-VN';
    const engine = new WorkbookEngine(locale);
    if (options.sheetName !== undefined && options.sheetName.trim().length > 0) {
      engine.rename_sheet(0, options.sheetName);
    }
    return new Spreadsheet(engine);
  }

  static async fromXlsx(bytes: Uint8Array, options: LoadXlsxOptions = {}): Promise<Spreadsheet> {
    if (!isZipXlsxMagic(bytes)) {
      throw new Error(
        'Invalid .xlsx buffer: expected OpenXML ZIP signature (PK). Use Spreadsheet.fromBytes() for CSV or auto-detection.',
      );
    }
    return Spreadsheet.fromBytes(bytes, options);
  }

  static async fromBytes(bytes: Uint8Array, options: LoadXlsxOptions = {}): Promise<Spreadsheet> {
    await initWasm(options.wasm);
    const engine = WorkbookEngine.load_bytes(bytes, options.recalculate ?? false);
    if (options.locale !== undefined) {
      engine.set_locale(options.locale);
    }
    return new Spreadsheet(engine);
  }

  static async openFile(filePath: string, options: LoadXlsxOptions = {}): Promise<Spreadsheet> {
    const fs = await loadNodeFs();
    const raw = await fs.readFile(filePath);
    const bytes = raw instanceof Uint8Array ? raw : new Uint8Array(raw);
    const lower = filePath.toLowerCase();
    if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
      return Spreadsheet.fromXlsx(bytes, options);
    }
    return Spreadsheet.fromBytes(bytes, options);
  }

  get rawEngine(): WorkbookEngine {
    return this.#requireEngine();
  }

  get locale(): string {
    return this.#requireEngine().get_locale();
  }

  setLocale(locale: SupportedLocale): void {
    this.#requireEngine().set_locale(locale);
  }

  get sheetCount(): number {
    return this.#requireEngine().sheet_count();
  }

  get sheetNames(): string[] {
    return this.#requireEngine().sheet_names();
  }

  get activeSheet(): number {
    return this.#requireEngine().active_sheet();
  }

  setActiveSheet(sheet: number | string): void {
    const idx = this.#resolveSheetIndex(sheet);
    this.#requireEngine().set_active_sheet(idx);
  }

  addSheet(name?: string): number {
    return this.#requireEngine().add_sheet(name);
  }

  renameSheet(sheet: number | string, newName: string): void {
    const idx = this.#resolveSheetIndex(sheet);
    this.#requireEngine().rename_sheet(idx, newName);
  }

  deleteSheet(sheet: number | string): boolean {
    const idx = this.#resolveSheetIndex(sheet);
    return this.#requireEngine().delete_sheet(idx);
  }

  get(address: string): CellSnapshot {
    const engine = this.#requireEngine();
    const parsed = parseCellAddress(address);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    const sheetName = engine.sheet_name(sheetIdx) ?? `Sheet${sheetIdx + 1}`;
    const raw = JSON.parse(
      engine.cell_snapshot(sheetIdx, parsed.row, parsed.col),
    ) as RawCellSnapshotJson;
    return {
      address: `${quoteSheetName(sheetName)}!${formatA1(parsed.row, parsed.col)}`,
      row: raw.row,
      col: raw.col,
      value: decodeRawCellValue(raw),
      formatted: raw.displayText,
      ...(raw.formula !== undefined ? { formula: raw.formula } : {}),
      style: raw.style ?? {},
    };
  }

  getValue(address: string): CellValue {
    return this.get(address).value;
  }

  getFormatted(address: string): string {
    const engine = this.#requireEngine();
    const parsed = parseCellAddress(address);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    return engine.get_cell_display(sheetIdx, parsed.row, parsed.col);
  }

  getFormula(address: string): string | undefined {
    const engine = this.#requireEngine();
    const parsed = parseCellAddress(address);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    return engine.get_cell_formula(sheetIdx, parsed.row, parsed.col);
  }

  set(address: string, value: CellInput): void {
    const engine = this.#requireEngine();
    const parsed = parseCellAddress(address);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    const nowMs = Date.now();
    if (value === null) {
      engine.clear_range(sheetIdx, [parsed.row, parsed.col, parsed.row, parsed.col], nowMs);
      return;
    }
    const text = formatInputForEngine(value, isCommaDecimalLocale(engine.get_locale()));
    engine.set_cell_input(sheetIdx, parsed.row, parsed.col, text, nowMs);
  }

  setText(address: string, text: string): void {
    const engine = this.#requireEngine();
    const parsed = parseCellAddress(address);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    engine.set_cell_input(sheetIdx, parsed.row, parsed.col, `'${text}`, Date.now());
  }

  setFormula(address: string, formula: string): void {
    const engine = this.#requireEngine();
    const parsed = parseCellAddress(address);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    const trimmed = formula.trim();
    const normalized = trimmed.startsWith('=') ? trimmed : `=${trimmed}`;
    engine.set_cell_input(sheetIdx, parsed.row, parsed.col, normalized, Date.now());
  }

  setStyle(rangeAddress: string, patch: StylePatch): void {
    const engine = this.#requireEngine();
    const parsed = parseRangeAddress(rangeAddress);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    const line = encodeStylePatchLine(parsed.rect, patch);
    if (line.length > 0) {
      engine.apply_styles(sheetIdx, line, Date.now());
    }
  }

  setBorders(
    rangeAddress: string,
    area: BorderArea,
    style: BorderLineStyle = 'thin',
    color?: string,
  ): void {
    const engine = this.#requireEngine();
    const parsed = parseRangeAddress(rangeAddress);
    const sheetIdx = this.#resolveOptionalSheet(parsed.sheet);
    const lines = encodeBorderPatchLines(parsed.rect, area, style, color);
    if (lines.length > 0) {
      engine.apply_styles(sheetIdx, lines, Date.now());
    }
  }

  batch<T>(fn: (sheet: this) => T): T {
    const engine = this.#requireEngine();
    engine.begin_edit_group();
    try {
      return fn(this);
    } finally {
      if (this.#engine !== null) {
        engine.end_edit_group();
      }
    }
  }

  recalculate(): number {
    return this.#requireEngine().recalculate();
  }

  fromRows(
    sheet: number | string,
    rows: ReadonlyArray<ReadonlyArray<CellInput>>,
    options: FromRowsOptions = {},
  ): void {
    if (rows.length === 0) {
      return;
    }
    const engine = this.#requireEngine();
    const sheetIdx = this.#resolveSheetIndex(sheet);
    const origin =
      options.startCell !== undefined
        ? parseCellAddress(options.startCell)
        : { row: 0, col: 0 };
    const commaDecimal = isCommaDecimalLocale(engine.get_locale());
    const tsv = rows
      .map((row) =>
        row.map((cell) => escapeTsvField(formatInputForEngine(cell, commaDecimal))).join('\t'),
      )
      .join('\r\n');
    engine.apply_batch_tsv(sheetIdx, origin.row, origin.col, tsv, Date.now());
  }

  toObjects<T extends Record<string, CellValue> = Record<string, CellValue>>(
    sheet: number | string,
    options: ToObjectsOptions = {},
  ): T[] {
    const engine = this.#requireEngine();
    const sheetIdx = this.#resolveSheetIndex(sheet);
    const rect = this.#resolveSnapshotRect(sheetIdx, options.range);
    if (rect === null) {
      return [];
    }
    const snapshots = JSON.parse(
      engine.range_snapshot(sheetIdx, [rect.topRow, rect.leftCol, rect.bottomRow, rect.rightCol]),
    ) as RawCellSnapshotJson[];
    return buildObjectsFromSnapshots<T>(
      snapshots,
      rect,
      options.headerRow ?? rect.topRow,
      options.skipBlankRows ?? true,
    );
  }

  toXlsxBytes(): Uint8Array {
    return this.#requireEngine().save_xlsx();
  }

  async saveFile(filePath: string): Promise<void> {
    const bytes = this.toXlsxBytes();
    const fs = await loadNodeFs();
    await fs.writeFile(filePath, bytes);
  }

  toCsvBytes(
    sheet: number | string = 0,
    options: { readonly delimiter?: string; readonly utf8Bom?: boolean } = {},
  ): Uint8Array {
    const engine = this.#requireEngine();
    const idx = this.#resolveSheetIndex(sheet);
    const delimStr = options.delimiter ?? ',';
    if (delimStr.length !== 1 || delimStr.charCodeAt(0) > 127) {
      throw new RangeError('CSV delimiter must be a single ASCII character');
    }
    return engine.save_csv(idx, delimStr.charCodeAt(0), options.utf8Bom ?? false);
  }

  saveWarnings(): SaveWarnings {
    const engine = this.#requireEngine();
    const raw = JSON.parse(engine.unsupported_content_json()) as RawUnsupportedJson;
    const controlCount = raw.controlCount ?? 0;
    const oleObjectCount = raw.oleObjectCount ?? 0;
    const unshiftedFormulaCount = raw.unshiftedFormulaCount ?? 0;
    const staleExternalFormulaCount = engine.stale_external_formula_count();
    return {
      controlCount,
      controlSheets: raw.controlSheets ?? [],
      oleObjectCount,
      oleObjectSheets: raw.oleObjectSheets ?? [],
      unshiftedFormulaCount,
      unshiftedFormulaSheets: raw.unshiftedFormulaSheets ?? [],
      staleExternalFormulaCount,
      hasWarnings:
        controlCount > 0 ||
        oleObjectCount > 0 ||
        unshiftedFormulaCount > 0 ||
        staleExternalFormulaCount > 0,
    };
  }

  clearSaveWarnings(): void {
    this.#requireEngine().clear_unsupported_content();
  }

  dispose(): void {
    const engine = this.#engine;
    if (engine !== null) {
      this.#engine = null;
      engine.free();
    }
  }

  [Symbol.dispose](): void {
    this.dispose();
  }

  #requireEngine(): WorkbookEngine {
    if (this.#engine === null) {
      throw new Error('Spreadsheet instance has been disposed');
    }
    return this.#engine;
  }

  #resolveOptionalSheet(name?: string): number {
    if (name === undefined) {
      return this.#requireEngine().active_sheet();
    }
    return this.#resolveSheetIndex(name);
  }

  #resolveSheetIndex(sheet: number | string): number {
    const engine = this.#requireEngine();
    if (typeof sheet === 'number') {
      const count = engine.sheet_count();
      if (!Number.isInteger(sheet) || sheet < 0 || sheet >= count) {
        throw new RangeError(`Worksheet index ${sheet} out of range (0..${count - 1})`);
      }
      return sheet;
    }
    const target = sheet.toLowerCase();
    const names = engine.sheet_names();
    const idx = names.findIndex((existing) => existing.toLowerCase() === target);
    if (idx < 0) {
      throw new Error(`Worksheet not found: ${JSON.stringify(sheet)}`);
    }
    return idx;
  }

  #resolveSnapshotRect(sheetIdx: number, range?: string): Rect | null {
    if (range !== undefined) {
      return parseRangeAddress(range).rect;
    }
    const bounds = this.#requireEngine().used_bounds(sheetIdx);
    if (bounds.length < 4) {
      return null;
    }
    const topRow = bounds[0] ?? 0;
    const leftCol = bounds[1] ?? 0;
    const bottomRow = bounds[2] ?? 0;
    const rightCol = bounds[3] ?? 0;
    return { topRow, leftCol, bottomRow, rightCol };
  }
}
