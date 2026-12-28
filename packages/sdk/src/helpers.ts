import type { CellInput, CellStyleInfo, CellValue, Rect } from './types.js';

export interface RawCellSnapshotJson {
  readonly row: number;
  readonly col: number;
  readonly displayText: string;
  readonly formula?: string;
  readonly valueKind: 'empty' | 'number' | 'text' | 'boolean' | 'error';
  readonly rawValue: number | string | boolean | null;
  readonly style?: CellStyleInfo;
}

export interface RawUnsupportedJson {
  readonly controlCount?: number;
  readonly controlSheets?: string[];
  readonly oleObjectCount?: number;
  readonly oleObjectSheets?: string[];
  readonly unshiftedFormulaCount?: number;
  readonly unshiftedFormulaSheets?: string[];
}

export interface NodeFsPromises {
  readFile(path: string): Promise<Uint8Array>;
  writeFile(path: string, data: Uint8Array): Promise<void>;
}

function dynamicImportRuntime(parts: readonly string[]): Promise<unknown> {
  let specifier = '';
  for (let i = 0; i < parts.length; i++) {
    specifier += parts[i];
  }
  return import(/* @vite-ignore */ /* webpackIgnore: true */ specifier);
}

export async function loadNodeFs(): Promise<NodeFsPromises> {
  try {
    return (await dynamicImportRuntime(['node:', 'fs/promises'])) as NodeFsPromises;
  } catch (err) {
    throw new Error(
      'Filesystem I/O (openFile / saveFile) requires a Node.js-compatible runtime supporting node:fs/promises.',
      { cause: err },
    );
  }
}

export function decodeRawCellValue(raw: RawCellSnapshotJson): CellValue {
  switch (raw.valueKind) {
    case 'empty':
      return null;
    case 'number':
      return typeof raw.rawValue === 'number' ? raw.rawValue : Number(raw.rawValue);
    case 'boolean':
      return Boolean(raw.rawValue);
    case 'text':
      return typeof raw.rawValue === 'string' ? raw.rawValue : String(raw.rawValue ?? '');
    case 'error':
      return { error: typeof raw.rawValue === 'string' ? raw.rawValue : '#VALUE!' };
  }
}

export function isZipXlsxMagic(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    return false;
  }
  const b2 = bytes[2];
  const b3 = bytes[3];
  return (b2 === 0x03 && b3 === 0x04) || (b2 === 0x05 && b3 === 0x06) || (b2 === 0x07 && b3 === 0x08);
}

export function isCommaDecimalLocale(locale: string): boolean {
  return locale.trim().toLowerCase().startsWith('vi');
}

export function formatInputForEngine(value: CellInput, commaDecimal: boolean): string {
  if (value === null) {
    return '';
  }
  if (typeof value === 'boolean') {
    return value ? 'TRUE' : 'FALSE';
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      return '#NUM!';
    }
    const canonical = Object.is(value, -0) ? '0' : String(value);
    return commaDecimal ? canonical.replace('.', ',') : canonical;
  }
  return value;
}

export function escapeTsvField(field: string): string {
  if (field.includes('\t') || field.includes('\n') || field.includes('\r') || field.includes('"')) {
    return `"${field.replaceAll('"', '""')}"`;
  }
  return field;
}

function extractHeaders(
  headerMap: Map<number, RawCellSnapshotJson> | undefined,
  leftCol: number,
  rightCol: number,
): string[] {
  const headers: string[] = [];
  const seen = new Map<string, number>();
  for (let c = leftCol; c <= rightCol; c += 1) {
    const cell = headerMap?.get(c);
    const base =
      cell !== undefined && cell.displayText.trim().length > 0
        ? cell.displayText.trim()
        : `col_${c + 1}`;
    const count = seen.get(base) ?? 0;
    seen.set(base, count + 1);
    headers.push(count === 0 ? base : `${base}_${count + 1}`);
  }
  return headers;
}

export function buildObjectsFromSnapshots<T extends Record<string, CellValue>>(
  snapshots: readonly RawCellSnapshotJson[],
  rect: Rect,
  headerRow: number,
  skipBlank: boolean,
): T[] {
  const byRow = new Map<number, Map<number, RawCellSnapshotJson>>();
  for (const snap of snapshots) {
    let rowMap = byRow.get(snap.row);
    if (rowMap === undefined) {
      rowMap = new Map<number, RawCellSnapshotJson>();
      byRow.set(snap.row, rowMap);
    }
    rowMap.set(snap.col, snap);
  }

  const headers = extractHeaders(byRow.get(headerRow), rect.leftCol, rect.rightCol);
  const result: T[] = [];

  for (let r = headerRow + 1; r <= rect.bottomRow; r += 1) {
    const rowMap = byRow.get(r);
    const record: Record<string, CellValue> = {};
    let hasAnyValue = false;
    for (let c = rect.leftCol; c <= rect.rightCol; c += 1) {
      const key = headers[c - rect.leftCol] ?? `col_${c + 1}`;
      const cell = rowMap?.get(c);
      const val = cell !== undefined ? decodeRawCellValue(cell) : null;
      if (val !== null) {
        hasAnyValue = true;
      }
      record[key] = val;
    }
    if (!skipBlank || hasAnyValue) {
      result.push(record as T);
    }
  }
  return result;
}
