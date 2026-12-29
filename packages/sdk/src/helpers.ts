import { dynamicImportRuntime } from '@rspreadsheet/wasm';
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

export interface NodeFileHandle {
  write(
    buffer: Uint8Array,
    offset?: number,
    length?: number,
    position?: number | null,
  ): Promise<{ readonly bytesWritten: number }>;
  sync(): Promise<void>;
  close(): Promise<void>;
}

export interface NodeFileStats {
  readonly mode: number;
  isDirectory(): boolean;
  isSymbolicLink(): boolean;
}

export interface NodeFsPromises {
  readFile(path: string): Promise<Uint8Array>;
  writeFile(path: string, data: Uint8Array): Promise<void>;
  open(path: string, flags: string, mode?: number): Promise<NodeFileHandle>;
  mkdir(path: string, options?: { readonly recursive?: boolean }): Promise<string | undefined>;
  rename(oldPath: string, newPath: string): Promise<void>;
  unlink(path: string): Promise<void>;
  stat(path: string): Promise<NodeFileStats>;
  lstat(path: string): Promise<NodeFileStats>;
  realpath(path: string): Promise<string>;
  chmod(path: string, mode: number): Promise<void>;
}

export interface NodePathModule {
  resolve(...paths: string[]): string;
  dirname(p: string): string;
  join(...paths: string[]): string;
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

async function loadNodePath(): Promise<NodePathModule> {
  try {
    return (await dynamicImportRuntime(['node:', 'path'])) as NodePathModule;
  } catch (err) {
    throw new Error(
      'Filesystem I/O (openFile / saveFile) requires a Node.js-compatible runtime supporting node:path.',
      { cause: err },
    );
  }
}

interface RuntimeGlobalScope {
  readonly setTimeout?: (callback: () => void, ms: number) => unknown;
  readonly process?: {
    readonly pid?: number;
    readonly platform?: string;
  };
}

let tempCounter = 1;

function getErrnoCode(err: unknown): string | undefined {
  if (typeof err === 'object' && err !== null && 'code' in err) {
    const code = (err as { readonly code?: unknown }).code;
    return typeof code === 'string' ? code : undefined;
  }
  return undefined;
}

function sleepMs(ms: number): Promise<void> {
  const timer = (globalThis as RuntimeGlobalScope).setTimeout;
  if (typeof timer !== 'function') {
    return Promise.resolve();
  }
  return new Promise((resolve) => {
    timer(resolve, ms);
  });
}

interface ResolvedWriteTarget {
  readonly targetPath: string;
  readonly parentDir: string;
  readonly existingMode: number | undefined;
}

async function resolveAtomicWriteTarget(
  fs: NodeFsPromises,
  pathMod: NodePathModule,
  filePath: string,
): Promise<ResolvedWriteTarget> {
  let targetPath = pathMod.resolve(filePath);
  try {
    const linkStat = await fs.lstat(targetPath);
    if (linkStat.isSymbolicLink()) {
      targetPath = await fs.realpath(targetPath);
    }
  } catch (err) {
    if (getErrnoCode(err) !== 'ENOENT') {
      throw err;
    }
  }

  let existingMode: number | undefined;
  try {
    const existingStat = await fs.stat(targetPath);
    if (existingStat.isDirectory()) {
      throw Object.assign(
        new Error(`EISDIR: illegal operation on a directory, open '${targetPath}'`),
        { code: 'EISDIR' },
      );
    }
    if ((existingStat.mode & 0o222) === 0) {
      throw Object.assign(
        new Error(`EACCES: permission denied, destination is read-only '${targetPath}'`),
        { code: 'EACCES' },
      );
    }
    existingMode = existingStat.mode & 0o777;
  } catch (err) {
    if (getErrnoCode(err) !== 'ENOENT') {
      throw err;
    }
  }

  const parentDir = pathMod.dirname(targetPath);
  await fs.mkdir(parentDir, { recursive: true });
  return { targetPath, parentDir, existingMode };
}

async function openUniqueSiblingTempFile(
  fs: NodeFsPromises,
  pathMod: NodePathModule,
  parentDir: string,
  mode: number,
): Promise<{ readonly handle: NodeFileHandle; readonly tmpPath: string }> {
  const runtimeProc = (globalThis as RuntimeGlobalScope).process;
  const pidHex =
    runtimeProc !== undefined && typeof runtimeProc.pid === 'number'
      ? runtimeProc.pid.toString(16)
      : '0';

  for (let attempt = 0; attempt < 16; attempt += 1) {
    const seq = (tempCounter = (tempCounter + 1) >>> 0);
    const token = ((Date.now() ^ Math.imul(seq + attempt, 0x9e3779b1)) >>> 0)
      .toString(16)
      .padStart(8, '0');
    const candidate = pathMod.join(parentDir, `.~rs-${pidHex}-${token}.tmp`);
    try {
      const handle = await fs.open(candidate, 'wx', mode);
      return { handle, tmpPath: candidate };
    } catch (err) {
      if (getErrnoCode(err) === 'EEXIST') {
        continue;
      }
      throw err;
    }
  }
  throw new Error(`Failed to allocate unique sibling temporary file in '${parentDir}'.`);
}

async function writeAllAndSyncHandle(
  handle: NodeFileHandle,
  bytes: Uint8Array,
  tmpPath: string,
): Promise<void> {
  let offset = 0;
  while (offset < bytes.byteLength) {
    const { bytesWritten } = await handle.write(bytes, offset, bytes.byteLength - offset, null);
    if (bytesWritten <= 0) {
      throw new Error(`Short write while flushing temporary file '${tmpPath}'.`);
    }
    offset += bytesWritten;
  }
  await handle.sync();
  await handle.close();
}

async function renameWithTransientLockRetry(
  fs: NodeFsPromises,
  tmpPath: string,
  targetPath: string,
): Promise<void> {
  for (let attempt = 0; attempt < 4; attempt += 1) {
    try {
      await fs.rename(tmpPath, targetPath);
      return;
    } catch (err) {
      const code = getErrnoCode(err);
      const retryable = code === 'EPERM' || code === 'EACCES' || code === 'EBUSY';
      if (!retryable || attempt === 3) {
        throw err;
      }
      await sleepMs(15 * (attempt + 1));
    }
  }
}

async function cleanupTempOnFailure(
  fs: NodeFsPromises,
  handle: NodeFileHandle | null,
  tmpPath: string,
): Promise<void> {
  if (handle !== null) {
    try {
      await handle.close();
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- đóng handle tệp tạm trên nhánh dọn lỗi không che khuất ngoại lệ gốc
    }
  }
  try {
    await fs.unlink(tmpPath);
  } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- xóa tệp tạm nỗ lực tối đa trên nhánh dọn lỗi không che khuất ngoại lệ gốc
  }
}

/**
 * Atomically writes `bytes` to `filePath` via a short-named sibling temporary file + `fsync` +
 * atomic `rename`, always removing the temporary file if any write, sync, or rename step fails.
 */
export async function atomicWriteNodeFile(filePath: string, bytes: Uint8Array): Promise<void> {
  if (typeof filePath !== 'string' || filePath.trim().length === 0) {
    throw new RangeError('Target file path must not be empty.');
  }
  const [fs, pathMod] = await Promise.all([loadNodeFs(), loadNodePath()]);
  const { targetPath, parentDir, existingMode } = await resolveAtomicWriteTarget(
    fs,
    pathMod,
    filePath,
  );
  const opened = await openUniqueSiblingTempFile(
    fs,
    pathMod,
    parentDir,
    existingMode ?? 0o666,
  );

  let openHandle: NodeFileHandle | null = opened.handle;
  try {
    await writeAllAndSyncHandle(openHandle, bytes, opened.tmpPath);
    openHandle = null;

    const runtimeProc = (globalThis as RuntimeGlobalScope).process;
    if (
      existingMode !== undefined &&
      (runtimeProc === undefined || runtimeProc.platform !== 'win32')
    ) {
      await fs.chmod(opened.tmpPath, existingMode);
    }
    await renameWithTransientLockRetry(fs, opened.tmpPath, targetPath);
  } catch (err) {
    await cleanupTempOnFailure(fs, openHandle, opened.tmpPath);
    throw err;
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

// hygiene-ignore: HYG-DUP-FUNC -- gói SDK dữ liệu thuần độc lập không kéo gói giao diện DOM @rspreadsheet/core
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
