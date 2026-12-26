// The generated engine types use `Symbol.dispose`.
/// <reference lib="esnext.disposable" preserve="true" />
/**
 * `@rspreadsheet/wasm` — Core WebAssembly spreadsheet engine (`WorkbookEngine`) loader & bindings
 * for Browser (`fetch` / WebView2 virtual host) and Node.js (`node:fs/promises`), zero-copy `RSF1`
 * linear memory frames, 303 Excel 365 formulas, lossless `.xlsx`/`.csv` I/O, and 2D CRDT sync.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { WorkbookEngine as RawWorkbookEngine } from './pkg/rspreadsheet_wasm.js';

/** Maximum accepted raw `.xlsx` / `.csv` / CRDT delta buffer size (`128 MiB`). */
export const MAX_WASM_INPUT_BYTES = 128 * 1024 * 1024;

/** Number of built-in Excel & Excel 365 functions compiled into `rspreadsheet-calc`. */
export const SUPPORTED_EXCEL_FUNCTION_COUNT = 303;

export type WasmInitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

/** Instance created by {@link WasmModuleBinding}, as consumed by `@rspreadsheet/core`. */
export type WasmWorkbookEngineInstance = WorkbookEngine;

/**
 * 1:1 `WorkbookEngine` constructor & static factory contract matching `@rspreadsheet/core` (`WasmWorkbookEngineStatic`).
 */
export interface WasmWorkbookEngineStatic {
  new (localeId: string): WorkbookEngine;
  load_bytes(bytes: Uint8Array, recalculate: boolean): WorkbookEngine;
  join_room(localeId: string, peerId: number, delta: Uint8Array, nowMs: number): WorkbookEngine;
  shift_formula(formula: string, rows: number, cols: number): string;
  supported_function_count(): number;
}

/**
 * Initialized WebAssembly module binding accepted directly by `WasmBackendAdapter` and `host-bridge.js`.
 */
export interface WasmModuleBinding {
  readonly WorkbookEngine: WasmWorkbookEngineStatic;
  readonly memory: WebAssembly.Memory;
}

/** Structured error thrown by `@rspreadsheet/wasm` initialization and FFI calls. */
export class WasmEngineError extends Error {
  readonly code: string;

  constructor(code: string, message: string) {
    super(message);
    this.name = 'WasmEngineError';
    this.code = code;
  }
}

interface RawInitOutput {
  readonly memory: WebAssembly.Memory;
}

interface RawWasmPkgModule {
  default(
    module_or_path?: { module_or_path: WasmInitInput | Promise<WasmInitInput> },
  ): Promise<RawInitOutput>;
  readonly WorkbookEngine: {
    new (locale_id: string): RawWorkbookEngine;
    load_bytes(bytes: Uint8Array, recalculate: boolean): RawWorkbookEngine;
    join_room(
      localeId: string,
      peerId: number,
      delta: Uint8Array,
      nowMs: number,
    ): RawWorkbookEngine;
    shift_formula(formula: string, rows: number, cols: number): string;
    supported_function_count(): number;
    readonly prototype: RawWorkbookEngine;
  };
}

const ERROR_CODE_RE = /^\[(WASM_[A-Z0-9_]+)\]\s*/;

let loadedPkg: RawWasmPkgModule | null = null;
let loadedMemory: WebAssembly.Memory | null = null;
let loadedBinding: WasmModuleBinding | null = null;
let initPromise: Promise<WasmModuleBinding> | null = null;
let pendingRawInstance: RawWorkbookEngine | null = null;

/**
 * Live ES module binding populated once `initWasm()` / `loadWasmModule()` resolves
 * (compatible with `host-bridge.js` `wasmMod.memory ?? initOut.memory` and `WasmBackendAdapter`).
 */
export let memory: WebAssembly.Memory | undefined = undefined;

function toWasmEngineError(err: unknown, fallbackCode = 'WASM_ENGINE_ERROR'): WasmEngineError {
  if (err instanceof WasmEngineError) {
    return err;
  }
  const raw = err instanceof Error ? err.message : String(err);
  const match = ERROR_CODE_RE.exec(raw);
  const code = match?.[1] ?? fallbackCode;
  return new WasmEngineError(code, raw);
}

function requireInitializedPkg(): RawWasmPkgModule {
  if (loadedPkg === null || loadedMemory === null) {
    throw new WasmEngineError(
      'WASM_NOT_INITIALIZED',
      '[WASM_NOT_INITIALIZED] Lõi WebAssembly chưa được khởi tạo; hãy gọi await initWasm() hoặc await loadWasmModule() trước / Core WASM module is not initialized; call await initWasm() first.',
    );
  }
  return loadedPkg;
}

function assertValidWasmBytes(bytes: Uint8Array, label: string): void {
  if (!(bytes instanceof Uint8Array)) {
    throw new WasmEngineError(
      'WASM_INVALID_INPUT',
      `[WASM_INVALID_INPUT] Đầu vào ${label} phải là Uint8Array / Input ${label} must be a Uint8Array.`,
    );
  }
  if (bytes.byteLength > MAX_WASM_INPUT_BYTES) {
    throw new WasmEngineError(
      'WASM_INPUT_TOO_LARGE',
      `[WASM_INPUT_TOO_LARGE] Kích thước dữ liệu ${label} (${bytes.byteLength} byte) vượt giới hạn bộ nhớ an toàn WASM (${MAX_WASM_INPUT_BYTES} byte = 128 MiB) / Input ${label} (${bytes.byteLength} bytes) exceeds safe WASM memory limit (${MAX_WASM_INPUT_BYTES} bytes).`,
    );
  }
}

let forwardEngineMethods: (engine: RawWorkbookEngine) => void;

/** Methods forwarded unchanged to the Rust engine. */
export interface WorkbookEngine
  extends Pick<RawWorkbookEngine, Extract<keyof RawWorkbookEngine, string>> {}

/**
 * Safe TypeScript facade over the Rust `#[wasm_bindgen] WorkbookEngine` instance providing
 * initialization guards, structured `WasmEngineError` diagnostics, and idempotent `free()`.
 */
export class WorkbookEngine {
  #inner: RawWorkbookEngine | null;

  /**
   * Adds every engine method that is not declared below, with the same checks. Runs once, when the
   * module has loaded.
   */
  static #forwardEngineMethods(engine: RawWorkbookEngine): void {
    for (const name of Object.getOwnPropertyNames(engine)) {
      if (name === 'constructor' || name.startsWith('__') || name in WorkbookEngine.prototype) {
        continue;
      }
      Object.defineProperty(WorkbookEngine.prototype, name, {
        configurable: true,
        value(this: WorkbookEngine, ...args: unknown[]): unknown {
          const live = this.#requireLive() as unknown as Record<
            string,
            (...callArgs: unknown[]) => unknown
          >;
          try {
            return live[name]!(...args);
          } catch (err) {
            throw toWasmEngineError(err);
          }
        },
      });
    }
  }

  static {
    forwardEngineMethods = (engine) => WorkbookEngine.#forwardEngineMethods(engine);
  }

  constructor(localeId: string = 'vi-VN') {
    if (pendingRawInstance !== null) {
      this.#inner = pendingRawInstance;
      pendingRawInstance = null;
      return;
    }
    const pkg = requireInitializedPkg();
    try {
      this.#inner = new pkg.WorkbookEngine(localeId);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  #requireLive(): RawWorkbookEngine {
    if (this.#inner === null) {
      throw new WasmEngineError(
        'WASM_ENGINE_FREED',
        '[WASM_ENGINE_FREED] Đối tượng WorkbookEngine đã được giải phóng (free) / WorkbookEngine instance has already been freed.',
      );
    }
    return this.#inner;
  }

  /**
   * Loads an `.xlsx` (`PK\x03\x04`) or `.csv`/`.tsv` buffer into a new `WorkbookEngine`.
   * Rejects legacy `.xls` (`OLE2`) with code `WASM_LEGACY_XLS` and payloads `> 128 MiB` with `WASM_INPUT_TOO_LARGE`.
   */
  static load_bytes(bytes: Uint8Array, recalculate = false): WorkbookEngine {
    assertValidWasmBytes(bytes, 'load_bytes');
    return WorkbookEngine.#wrap((pkg) => pkg.WorkbookEngine.load_bytes(bytes, recalculate));
  }

  /** Opens the workbook of a collaboration room from its answer to an empty state vector. */
  static join_room(
    localeId: string,
    peerId: number,
    delta: Uint8Array,
    nowMs = Date.now(),
  ): WorkbookEngine {
    assertValidWasmBytes(delta, 'join_room');
    return WorkbookEngine.#wrap((pkg) =>
      pkg.WorkbookEngine.join_room(localeId, peerId, delta, nowMs),
    );
  }

  static #wrap(create: (pkg: ReturnType<typeof requireInitializedPkg>) => RawWorkbookEngine): WorkbookEngine {
    const pkg = requireInitializedPkg();
    let raw: RawWorkbookEngine;
    try {
      raw = create(pkg);
    } catch (err) {
      throw toWasmEngineError(err);
    }
    pendingRawInstance = raw;
    try {
      return new WorkbookEngine('vi-VN');
    } finally {
      pendingRawInstance = null;
    }
  }

  /** Moves the relative references of `formula` by the given number of rows and columns. */
  static shift_formula(formula: string, rows: number, cols: number): string {
    return requireInitializedPkg().WorkbookEngine.shift_formula(formula, rows, cols);
  }

  /** Total number of built-in Excel & Excel 365 functions supported by the engine (`303`). */
  static supported_function_count(): number {
    if (loadedPkg !== null) {
      return loadedPkg.WorkbookEngine.supported_function_count();
    }
    return SUPPORTED_EXCEL_FUNCTION_COUNT;
  }

  save_xlsx(): Uint8Array {
    try {
      return this.#requireLive().save_xlsx();
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  save_csv(sheetIdx: number, delimiter = 0x2c, utf8Bom = true): Uint8Array {
    return this.#requireLive().save_csv(sheetIdx, delimiter, utf8Bom);
  }

  set_cell_input(sheet: number, row: number, col: number, input: string, nowMs = Date.now()): void {
    try {
      this.#requireLive().set_cell_input(sheet, row, col, input, nowMs);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  apply_batch_tsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs = Date.now(),
  ): void {
    try {
      this.#requireLive().apply_batch_tsv(sheet, startRow, startCol, tsv, nowMs);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  insert_rows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.#requireLive().insert_rows(sheet, atRow, count, nowMs);
  }

  delete_rows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.#requireLive().delete_rows(sheet, atRow, count, nowMs);
  }

  insert_cols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.#requireLive().insert_cols(sheet, atCol, count, nowMs);
  }

  delete_cols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.#requireLive().delete_cols(sheet, atCol, count, nowMs);
  }

  set_theme_tokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void {
    this.#requireLive().set_theme_tokens(darkMode, cellBack, cellText, gridLine);
  }

  render_viewport(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): number {
    return this.#requireLive().render_viewport(sheet, scrollX, scrollY, vw, vh, dpr);
  }

  render_buffer_ptr(): number {
    return this.#requireLive().render_buffer_ptr();
  }

  undo(nowMs = Date.now()): boolean {
    return this.#requireLive().undo(nowMs);
  }

  redo(nowMs = Date.now()): boolean {
    return this.#requireLive().redo(nowMs);
  }

  sheet_names(): string[] {
    return this.#requireLive().sheet_names();
  }

  sheet_count(): number {
    return this.#requireLive().sheet_count();
  }

  sheet_name(sheet: number): string {
    const live = this.#requireLive();
    if (!Number.isInteger(sheet) || sheet < 0 || sheet > 0xffff) {
      return '';
    }
    return live.sheet_name(sheet) ?? '';
  }

  add_sheet(name?: string): number {
    return this.#requireLive().add_sheet(name);
  }

  rename_sheet(sheet: number, newName: string): void {
    try {
      this.#requireLive().rename_sheet(sheet, newName);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  delete_sheet(sheet: number): boolean {
    return this.#requireLive().delete_sheet(sheet);
  }

  collab_state_vector(): Uint8Array {
    return this.#requireLive().collab_state_vector();
  }

  collab_export_delta(remoteSv: Uint8Array): Uint8Array {
    const live = this.#requireLive();
    assertValidWasmBytes(remoteSv, 'collab_export_delta');
    try {
      return live.collab_export_delta(remoteSv);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  collab_export_deltas(remoteSv: Uint8Array, maxBytes: number): Uint8Array[] {
    const live = this.#requireLive();
    assertValidWasmBytes(remoteSv, 'collab_export_deltas');
    try {
      return live.collab_export_deltas(remoteSv, maxBytes);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  collab_import_delta(delta: Uint8Array, nowMs = Date.now()): number {
    const live = this.#requireLive();
    assertValidWasmBytes(delta, 'collab_import_delta');
    try {
      return live.collab_import_delta(delta, nowMs);
    } catch (err) {
      throw toWasmEngineError(err);
    }
  }

  collab_peer_id(): number {
    return this.#requireLive().collab_peer_id();
  }

  set_collab_peer_id(peerId: number): void {
    this.#requireLive().set_collab_peer_id(peerId);
  }

  get_cell_display(sheet: number, row: number, col: number): string {
    return this.#requireLive().get_cell_display(sheet, row, col);
  }

  get_cell_formula(sheet: number, row: number, col: number): string | undefined {
    return this.#requireLive().get_cell_formula(sheet, row, col);
  }

  set_locale(localeId: string): void {
    this.#requireLive().set_locale(localeId);
  }

  get_locale(): string {
    return this.#requireLive().get_locale();
  }

  recalculate(): number {
    return this.#requireLive().recalculate();
  }

  /** Idempotent destructor releasing the underlying Rust `WorkbookEngine` allocation. */
  free(): void {
    const inner = this.#inner;
    if (inner !== null) {
      this.#inner = null;
      inner.free();
    }
  }
}

async function readLocalFileUrl(url: URL): Promise<Uint8Array> {
  const fsSpecifier = 'node:fs/promises';
  const fsMod = (await import(
    /* @vite-ignore */ /* webpackIgnore: true */ fsSpecifier
  )) as {
    readFile(path: URL): Promise<Uint8Array>;
  };
  return fsMod.readFile(url);
}

async function resolveWasmInput(input?: WasmInitInput): Promise<WasmInitInput> {
  if (input !== undefined) {
    if (input instanceof URL && input.protocol === 'file:') {
      return readLocalFileUrl(input);
    }
    return input;
  }

  const defaultWasmUrl = new URL('./pkg/rspreadsheet_wasm_bg.wasm', import.meta.url);
  // Vite's development server moves this module out of the package, away from the binary.
  defaultWasmUrl.pathname = defaultWasmUrl.pathname.replace(
    '/node_modules/.vite/deps/pkg/',
    '/node_modules/@rspreadsheet/wasm/dist/pkg/',
  );
  if (defaultWasmUrl.protocol === 'file:') {
    return readLocalFileUrl(defaultWasmUrl);
  }
  return defaultWasmUrl;
}

/**
 * Returns the initialized WASM linear `WebAssembly.Memory` backing zero-copy `RSF1` frame views.
 * Throws `WasmEngineError('WASM_NOT_INITIALIZED', ...)` if `initWasm()` has not resolved yet.
 */
export function getWasmMemory(): WebAssembly.Memory {
  if (loadedMemory === null) {
    throw new WasmEngineError(
      'WASM_NOT_INITIALIZED',
      '[WASM_NOT_INITIALIZED] Bộ nhớ WASM chưa sẵn sàng; hãy gọi await initWasm() trước / WASM memory is not initialized; call await initWasm() first.',
    );
  }
  return loadedMemory;
}

/**
 * Initializes the core `RSpreadsheet` WebAssembly module once (concurrency-safe singleton;
 * automatically resets and allows retry if an initialization attempt fails).
 *
 * Works seamlessly in Browsers (`fetch` + `new URL('./pkg/rspreadsheet_wasm_bg.wasm', import.meta.url)`),
 * WinForms WebView2 / Desktop virtual hosts, and Node.js (`node:fs/promises` fallback for `file:` URLs).
 */
export function initWasm(input?: WasmInitInput): Promise<WasmModuleBinding> {
  if (loadedBinding !== null) {
    return Promise.resolve(loadedBinding);
  }
  if (initPromise !== null) {
    return initPromise;
  }

  const pending = (async (): Promise<WasmModuleBinding> => {
    const pkg = (await import('./pkg/rspreadsheet_wasm.js')) as RawWasmPkgModule;
    const resolvedInput = await resolveWasmInput(input);
    const out = await pkg.default({ module_or_path: resolvedInput });
    forwardEngineMethods(pkg.WorkbookEngine.prototype);
    loadedPkg = pkg;
    loadedMemory = out.memory;
    memory = out.memory;
    const binding: WasmModuleBinding = Object.freeze({
      WorkbookEngine,
      memory: out.memory,
    });
    loadedBinding = binding;
    return binding;
  })();

  initPromise = pending.catch((err: unknown) => {
    initPromise = null;
    throw toWasmEngineError(err, 'WASM_LOAD_FAILED');
  });

  return initPromise;
}

/**
 * Loads and returns the `{ WorkbookEngine, memory }` binding matching `@rspreadsheet/core`'s
 * `WasmBackendAdapterOptions.wasmModule` loader signature (`() => Promise<WasmModuleBinding>`).
 */
export function loadWasmModule(input?: WasmInitInput): Promise<WasmModuleBinding> {
  return initWasm(input);
}

export default initWasm;
