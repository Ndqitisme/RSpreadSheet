/**
 * `@rspreadsheet/wasm-xls` — Lazy-loaded WebAssembly decoder converting legacy Excel `.xls`
 * (BIFF8/BIFF5 OLE2 Compound File Binary) buffers into standard `.xlsx` OpenXML or per-sheet TSV.
 */

const OLE2_MAGIC_BYTES = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

/** 8-byte OLE2 Compound File Binary magic header (`D0 CF 11 E0 A1 B1 1A E1`). */
export const OLE2_XLS_MAGIC: Readonly<Uint8Array> = new Uint8Array(OLE2_MAGIC_BYTES);

/** Maximum accepted `.xls` input buffer size (`64 MiB`) matching the Rust WASM memory guard. */
export const MAX_XLS_INPUT_BYTES = 64 * 1024 * 1024;

export type XlsWasmInitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface XlsDecodedSheet {
  readonly name: string;
  readonly tsv: string;
}

export class XlsWasmError extends Error {
  readonly code: string;

  constructor(code: string, message: string) {
    super(message);
    this.name = 'XlsWasmError';
    this.code = code;
  }
}

interface WasmXlsBindings {
  default(
    module_or_path?: { module_or_path: XlsWasmInitInput | Promise<XlsWasmInitInput> },
  ): Promise<unknown>;
  convert_xls_to_xlsx(ole2_bytes: Uint8Array): Uint8Array;
  decode_xls_sheets_tsv_json(ole2_bytes: Uint8Array): string;
  is_ole2_xls_bytes(bytes: Uint8Array): boolean;
}

const ERROR_CODE_RE = /^\[(XLS_[A-Z0-9_]+)\]\s*/;

let loadedBindings: WasmXlsBindings | null = null;
let initPromise: Promise<WasmXlsBindings> | null = null;

function toXlsWasmError(err: unknown): XlsWasmError {
  if (err instanceof XlsWasmError) {
    return err;
  }
  const raw = err instanceof Error ? err.message : String(err);
  const match = ERROR_CODE_RE.exec(raw);
  const code = match?.[1] ?? 'XLS_CONVERT_FAILED';
  return new XlsWasmError(code, raw);
}

function assertValidByteInput(bytes: Uint8Array): void {
  if (!(bytes instanceof Uint8Array)) {
    throw new XlsWasmError(
      'XLS_INVALID_INPUT',
      '[XLS_INVALID_INPUT] Đầu vào phải là Uint8Array / Input must be a Uint8Array.',
    );
  }
  if (bytes.byteLength > MAX_XLS_INPUT_BYTES) {
    throw new XlsWasmError(
      'XLS_INPUT_TOO_LARGE',
      `[XLS_INPUT_TOO_LARGE] Kích thước tệp .xls (${bytes.byteLength} byte) vượt giới hạn an toàn WASM (${MAX_XLS_INPUT_BYTES} byte) / XLS input (${bytes.byteLength} bytes) exceeds safe WASM limit (${MAX_XLS_INPUT_BYTES} bytes).`,
    );
  }
}

// hygiene-ignore: HYG-DUP-FUNC -- gói lá zero-dependency độc lập chỉ đóng gói trình chuyển đổi .xls WASM
function dynamicImportRuntime(parts: readonly string[]): Promise<unknown> {
  let specifier = '';
  for (let i = 0; i < parts.length; i++) {
    specifier += parts[i];
  }
  return import(/* @vite-ignore */ /* webpackIgnore: true */ specifier);
}

// hygiene-ignore: HYG-DUP-FUNC -- gói lá zero-dependency độc lập chỉ đóng gói trình chuyển đổi .xls WASM
async function readLocalFileUrl(url: URL): Promise<Uint8Array> {
  const fsMod = (await dynamicImportRuntime(['node:', 'fs/promises'])) as {
    readFile(path: URL): Promise<Uint8Array>;
  };
  return fsMod.readFile(url);
}

// hygiene-ignore: HYG-DUP-FUNC -- gói lá zero-dependency độc lập chỉ đóng gói trình chuyển đổi .xls WASM
async function resolveWasmInput(input?: XlsWasmInitInput): Promise<XlsWasmInitInput> {
  if (input !== undefined) {
    if (input instanceof URL && input.protocol === 'file:') {
      return readLocalFileUrl(input);
    }
    return input;
  }

  const defaultWasmUrl = new URL('./pkg/rspreadsheet_xls_bg.wasm', import.meta.url);
  // Vite's development server moves this module out of the package, away from the binary.
  defaultWasmUrl.pathname = defaultWasmUrl.pathname.replace(
    '/node_modules/.vite/deps/pkg/',
    '/node_modules/@rspreadsheet/wasm-xls/dist/pkg/',
  );
  if (defaultWasmUrl.protocol === 'file:') {
    return readLocalFileUrl(defaultWasmUrl);
  }
  return defaultWasmUrl;
}

function ensureBindings(input?: XlsWasmInitInput): Promise<WasmXlsBindings> {
  if (loadedBindings !== null) {
    return Promise.resolve(loadedBindings);
  }
  if (initPromise !== null) {
    return initPromise;
  }

  const pending = (async (): Promise<WasmXlsBindings> => {
    const pkg = (await import('./pkg/rspreadsheet_xls.js')) as WasmXlsBindings;
    const resolvedInput = await resolveWasmInput(input);
    await pkg.default({ module_or_path: resolvedInput });
    loadedBindings = pkg;
    return pkg;
  })();

  initPromise = pending.catch((err: unknown) => {
    initPromise = null;
    throw toXlsWasmError(err);
  });

  return initPromise;
}

/**
 * Synchronous OLE2 Compound File Binary magic header check (`D0 CF 11 E0 A1 B1 1A E1`).
 * Does not load or initialize the `.wasm` binary.
 */
export function isOle2XlsBytes(bytes: Uint8Array): boolean {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength < OLE2_MAGIC_BYTES.length) {
    return false;
  }
  for (let i = 0; i < OLE2_MAGIC_BYTES.length; i++) {
    if (bytes[i] !== OLE2_MAGIC_BYTES[i]) {
      return false;
    }
  }
  return true;
}

/**
 * Initializes the `.xls` WebAssembly module once (singleton guarded against concurrent calls).
 * Automatically loads `./pkg/rspreadsheet_xls_bg.wasm` via `new URL(..., import.meta.url)` in
 * browsers and falls back to `node:fs/promises` when executed under Node.js (`file:` URLs).
 */
export async function initXlsWasm(input?: XlsWasmInitInput): Promise<void> {
  await ensureBindings(input);
}

/**
 * Converts a legacy Excel `.xls` (BIFF8/BIFF5 OLE2) buffer into a standard `.xlsx` OpenXML buffer
 * preserving sheets, tab order, values, types, 1900/1904 dates, merges, and formulas.
 */
export async function convertXlsToXlsx(ole2Bytes: Uint8Array): Promise<Uint8Array> {
  assertValidByteInput(ole2Bytes);
  const pkg = await ensureBindings();
  try {
    return pkg.convert_xls_to_xlsx(ole2Bytes);
  } catch (err) {
    throw toXlsWasmError(err);
  }
}

/**
 * Decodes a legacy Excel `.xls` (BIFF8/BIFF5 OLE2) buffer into ordered per-sheet TSV entries
 * (tab-delimited, without UTF-8 BOM).
 */
export async function decodeXlsSheetsTsv(
  ole2Bytes: Uint8Array,
): Promise<readonly XlsDecodedSheet[]> {
  assertValidByteInput(ole2Bytes);
  const pkg = await ensureBindings();
  let json: string;
  try {
    json = pkg.decode_xls_sheets_tsv_json(ole2Bytes);
  } catch (err) {
    throw toXlsWasmError(err);
  }

  let parsed: unknown;
  try {
    parsed = JSON.parse(json);
  } catch (err) {
    throw new XlsWasmError(
      'XLS_INVALID_JSON',
      `[XLS_INVALID_JSON] Không thể giải mã kết quả JSON từ WASM (${err instanceof Error ? err.message : String(err)}).`,
    );
  }

  if (!Array.isArray(parsed)) {
    throw new XlsWasmError(
      'XLS_INVALID_JSON',
      '[XLS_INVALID_JSON] Kết quả giải mã TSV từ WASM không phải mảng sheet hợp lệ.',
    );
  }

  const sheets: XlsDecodedSheet[] = [];
  for (const item of parsed) {
    if (
      typeof item !== 'object' ||
      item === null ||
      typeof (item as Record<string, unknown>)['name'] !== 'string' ||
      typeof (item as Record<string, unknown>)['tsv'] !== 'string'
    ) {
      throw new XlsWasmError(
        'XLS_INVALID_JSON',
        '[XLS_INVALID_JSON] Phần tử sheet trong kết quả TSV từ WASM không hợp lệ.',
      );
    }
    sheets.push({
      name: (item as { readonly name: string }).name,
      tsv: (item as { readonly tsv: string }).tsv,
    });
  }

  return sheets;
}
