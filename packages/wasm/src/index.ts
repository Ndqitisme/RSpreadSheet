// The generated engine types use `Symbol.dispose`.
/// <reference lib="esnext.disposable" preserve="true" />
/**
 * `@rspreadsheet/wasm` — Core WebAssembly spreadsheet engine (`WorkbookEngine`) loader & bindings
 * for Browser (`fetch` / WebView2 virtual host) and Node.js (`node:fs/promises`), zero-copy `RSF1`
 * linear memory frames, 506 Excel 365 formulas, lossless `.xlsx`/`.csv` I/O, and 2D CRDT sync.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type {
  WorkbookEngine as RawWorkbookEngine,
  WorkbookLoadSession as RawWorkbookLoadSession,
} from './pkg/rspreadsheet_wasm.js';

/** Maximum accepted raw `.xlsx` / `.csv` / CRDT delta buffer size (`128 MiB`). */
export const MAX_WASM_INPUT_BYTES = 128 * 1024 * 1024;

/** Number of built-in Excel & Excel 365 functions compiled into `rspreadsheet-calc`. */
export const SUPPORTED_EXCEL_FUNCTION_COUNT = 506;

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
  supported_function_count(): number;
}

export interface WasmWorkbookLoadSessionInstance {
  step(maxItems: number): boolean;
  processed_bytes(): number;
  total_bytes(): number;
  progress(): number;
  phase(): string;
  finish(): WorkbookEngine;
  free(): void;
}

export interface WasmWorkbookLoadSessionStatic {
  start(bytes: Uint8Array, recalculate?: boolean): WasmWorkbookLoadSessionInstance;
}

/**
 * Initialized WebAssembly module binding accepted directly by `WasmBackendAdapter` and `host-bridge.js`.
 */
export interface WasmModuleBinding {
  readonly WorkbookEngine: WasmWorkbookEngineStatic;
  readonly WorkbookLoadSession?: WasmWorkbookLoadSessionStatic;
  readonly memory: WebAssembly.Memory;
}

/** Structured error thrown by `@rspreadsheet/wasm` initialization and FFI calls. */
export class WasmEngineError extends Error {
  readonly code: string;

  constructor(code: string, message: string, options?: ErrorOptions) {
    super(message, options);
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
    supported_function_count(): number;
    readonly prototype: RawWorkbookEngine;
  };
  readonly WorkbookLoadSession?: {
    start(bytes: Uint8Array, recalculate: boolean): RawWorkbookLoadSession;
  };
}

const ERROR_CODE_RE = /^\[(WASM_[A-Z0-9_]+)\]\s*/;

let loadedPkg: RawWasmPkgModule | null = null;
let loadedMemory: WebAssembly.Memory | null = null;
let loadedBinding: WasmModuleBinding | null = null;
let initPromise: Promise<WasmModuleBinding> | null = null;
let pendingRawInstance: RawWorkbookEngine | null = null;
let runtimeGeneration = 0;
let lastReusableInput: WasmInitInput | undefined = undefined;

/**
 * Live ES module binding populated once `initWasm()` / `loadWasmModule()` resolves
 * (compatible with `host-bridge.js` `wasmMod.memory ?? initOut.memory` and `WasmBackendAdapter`).
 */
export let memory: WebAssembly.Memory | undefined = undefined;

/**
 * Returns `true` when `err` represents a fatal WebAssembly runtime trap (`unreachable`,
 * `memory access out of bounds`, table trap) that poisons the active WASM instance.
 */
export function isWasmTrapError(err: unknown): boolean {
  if (err instanceof WasmEngineError && err.code === 'WASM_RUNTIME_TRAP') {
    return true;
  }
  if (typeof WebAssembly !== 'undefined' && err instanceof WebAssembly.RuntimeError) {
    return true;
  }
  return err instanceof Error && err.name === 'RuntimeError';
}

/**
 * Discards the cached WebAssembly instance and advances the runtime generation so the very next
 * `initWasm()` / `loadWasmModule()` call instantiates a fresh `WebAssembly.Instance` and linear
 * memory. Existing `WorkbookEngine` handles from prior generations become inert and safe to `free()`.
 */
export function resetWasmRuntime(): void {
  runtimeGeneration += 1;
  loadedPkg = null;
  loadedMemory = null;
  loadedBinding = null;
  initPromise = null;
  pendingRawInstance = null;
  memory = undefined;
}

function isReusableInitInput(input: WasmInitInput): boolean {
  if (typeof Response !== 'undefined' && input instanceof Response) {
    return false;
  }
  if (typeof Request !== 'undefined' && input instanceof Request) {
    return false;
  }
  if (input instanceof ArrayBuffer) {
    return input.byteLength > 0;
  }
  if (ArrayBuffer.isView(input)) {
    return input.byteLength > 0;
  }
  return true;
}

function toWasmEngineError(err: unknown, fallbackCode = 'WASM_ENGINE_ERROR'): WasmEngineError {
  if (err instanceof WasmEngineError) {
    return err;
  }
  const raw = err instanceof Error ? err.message : String(err);
  const match = ERROR_CODE_RE.exec(raw);
  const code = match?.[1] ?? fallbackCode;
  return new WasmEngineError(code, raw);
}

function handleWasmCallError(err: unknown, fallbackCode = 'WASM_ENGINE_ERROR'): WasmEngineError {
  if (err instanceof WasmEngineError) {
    return err;
  }
  if (isWasmTrapError(err)) {
    resetWasmRuntime();
    const detail = err instanceof Error ? err.message : String(err);
    return new WasmEngineError(
      'WASM_RUNTIME_TRAP',
      `[WASM_RUNTIME_TRAP] Lõi WebAssembly gặp lỗi dừng đột ngột và đã được đặt lại cho lần mở tiếp theo / WebAssembly runtime trapped and was reset for subsequent loads: ${detail}`,
      { cause: err },
    );
  }
  return toWasmEngineError(err, fallbackCode);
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

function localTimezoneOffsetMinutes(): number {
  const offset = -new Date().getTimezoneOffset();
  return offset === 0 ? 0 : offset;
}

function applyInitialTimezoneAndClock(
  raw: RawWorkbookEngine & {
    set_timezone_offset_minutes?: (offset: number) => void;
    set_clock_unix_ms?: (ms: number) => void;
  },
  offsetMinutes: number,
  nowMs: number,
): void {
  raw.set_timezone_offset_minutes?.(offsetMinutes);
  raw.set_clock_unix_ms?.(nowMs);
}

/**
 * Safe TypeScript facade over the Rust `#[wasm_bindgen] WorkbookEngine` instance providing
 * initialization guards, structured `WasmEngineError` diagnostics, automatic trap reset,
 * and idempotent `free()`.
 */
export class WorkbookEngine {
  #inner: RawWorkbookEngine | null;
  #generation: number;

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
            throw handleWasmCallError(err);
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
      this.#generation = runtimeGeneration;
      pendingRawInstance = null;
      return;
    }
    const pkg = requireInitializedPkg();
    const gen = runtimeGeneration;
    try {
      const raw = new pkg.WorkbookEngine(localeId);
      applyInitialTimezoneAndClock(raw, localTimezoneOffsetMinutes(), Date.now());
      this.#inner = raw;
      this.#generation = gen;
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  #requireLive(): RawWorkbookEngine {
    if (this.#inner === null) {
      throw new WasmEngineError(
        'WASM_ENGINE_FREED',
        '[WASM_ENGINE_FREED] Đối tượng WorkbookEngine đã được giải phóng (free) / WorkbookEngine instance has already been freed.',
      );
    }
    if (this.#generation !== runtimeGeneration) {
      this.#inner = null;
      throw new WasmEngineError(
        'WASM_ENGINE_FREED',
        '[WASM_ENGINE_FREED] Phiên bản lõi WebAssembly trước đó đã được đặt lại sau lỗi dừng; hãy khởi tạo lại / Previous WebAssembly runtime was reset after a trap; reinitialize before calling engine methods.',
      );
    }
    return this.#inner;
  }

  #call<T>(fn: (live: RawWorkbookEngine) => T): T {
    const live = this.#requireLive();
    try {
      return fn(live);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  /**
   * Loads an `.xlsx` (`PK\x03\x04`) or `.csv`/`.tsv` buffer into a new `WorkbookEngine`.
   * Rejects legacy `.xls` (`OLE2`) with code `WASM_LEGACY_XLS` and payloads `> 128 MiB` with `WASM_INPUT_TOO_LARGE`.
   */
  static load_bytes(bytes: Uint8Array, recalculate = false): WorkbookEngine {
    assertValidWasmBytes(bytes, 'load_bytes');
    return WorkbookEngine.#wrap((pkg) => {
      const raw = pkg.WorkbookEngine.load_bytes(bytes, false);
      applyInitialTimezoneAndClock(raw, localTimezoneOffsetMinutes(), Date.now());
      if (recalculate) {
        raw.recalculate();
      }
      return raw;
    });
  }

  /** Opens the workbook of a collaboration room from its answer to an empty state vector. */
  static join_room(
    localeId: string,
    peerId: number,
    delta: Uint8Array,
    nowMs = Date.now(),
    roomTimezoneOffsetMinutes = 0,
  ): WorkbookEngine {
    assertValidWasmBytes(delta, 'join_room');
    const clampedTz = Number.isFinite(roomTimezoneOffsetMinutes)
      ? Math.max(-720, Math.min(840, Math.trunc(roomTimezoneOffsetMinutes)))
      : 0;
    return WorkbookEngine.#wrap((pkg) => {
      const raw = pkg.WorkbookEngine.join_room(localeId, peerId, delta, nowMs);
      // Apply the room's canonical timezone offset (UTC 0 by default, or server-configured offset).
      applyInitialTimezoneAndClock(raw, clampedTz === 0 ? 0 : clampedTz, nowMs);
      return raw;
    });
  }

  static #wrap(create: (pkg: ReturnType<typeof requireInitializedPkg>) => RawWorkbookEngine): WorkbookEngine {
    const pkg = requireInitializedPkg();
    let raw: RawWorkbookEngine;
    try {
      raw = create(pkg);
    } catch (err) {
      throw handleWasmCallError(err);
    }
    return WorkbookEngine.#adoptRaw(raw);
  }

  static #adoptRaw(raw: RawWorkbookEngine): WorkbookEngine {
    pendingRawInstance = raw;
    try {
      return new WorkbookEngine('vi-VN');
    } finally {
      pendingRawInstance = null;
    }
  }

  /** @internal Wraps a raw `WorkbookEngine` created by `WorkbookLoadSession.finish()`. */
  static _fromRawForSession(raw: RawWorkbookEngine): WorkbookEngine {
    return WorkbookEngine.#adoptRaw(raw);
  }

  /** Total number of built-in Excel & Excel 365 functions supported by the engine (`506`). */
  static supported_function_count(): number {
    if (loadedPkg !== null) {
      try {
        return loadedPkg.WorkbookEngine.supported_function_count();
      } catch (err) {
        throw handleWasmCallError(err);
      }
    }
    return SUPPORTED_EXCEL_FUNCTION_COUNT;
  }

  save_xlsx(): Uint8Array {
    return this.#call((live) => live.save_xlsx());
  }

  unsupported_content_json(): string {
    return this.#call((live) => live.unsupported_content_json());
  }

  clear_unsupported_content(): void {
    this.#call((live) => live.clear_unsupported_content());
  }

  save_csv(sheetIdx: number, delimiter = 0x2c, utf8Bom = true): Uint8Array {
    return this.#call((live) => live.save_csv(sheetIdx, delimiter, utf8Bom));
  }

  set_cell_input(sheet: number, row: number, col: number, input: string, nowMs = Date.now()): void {
    this.#call((live) => live.set_cell_input(sheet, row, col, input, nowMs));
  }

  apply_batch_tsv(
    sheet: number,
    startRow: number,
    startCol: number,
    tsv: string,
    nowMs = Date.now(),
  ): void {
    this.#call((live) => live.apply_batch_tsv(sheet, startRow, startCol, tsv, nowMs));
  }

  insert_rows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.#call((live) => live.insert_rows(sheet, atRow, count, nowMs));
  }

  delete_rows(sheet: number, atRow: number, count: number, nowMs = Date.now()): void {
    this.#call((live) => live.delete_rows(sheet, atRow, count, nowMs));
  }

  insert_cols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.#call((live) => live.insert_cols(sheet, atCol, count, nowMs));
  }

  delete_cols(sheet: number, atCol: number, count: number, nowMs = Date.now()): void {
    this.#call((live) => live.delete_cols(sheet, atCol, count, nowMs));
  }

  set_theme_tokens(
    darkMode: boolean,
    cellBack: number,
    cellText: number,
    gridLine: number,
  ): void {
    this.#call((live) => live.set_theme_tokens(darkMode, cellBack, cellText, gridLine));
  }

  render_viewport(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
  ): number {
    return this.#call((live) => live.render_viewport(sheet, scrollX, scrollY, vw, vh, dpr));
  }

  render_buffer_ptr(): number {
    return this.#call((live) => live.render_buffer_ptr());
  }

  undo(nowMs = Date.now()): boolean {
    return this.#call((live) => live.undo(nowMs));
  }

  redo(nowMs = Date.now()): boolean {
    return this.#call((live) => live.redo(nowMs));
  }

  sheet_names(): string[] {
    return this.#call((live) => live.sheet_names());
  }

  sheet_count(): number {
    return this.#call((live) => live.sheet_count());
  }

  sheet_name(sheet: number): string {
    return this.#call((live) => {
      if (!Number.isInteger(sheet) || sheet < 0 || sheet > 0xffff) {
        return '';
      }
      return live.sheet_name(sheet) ?? '';
    });
  }

  add_sheet(name?: string): number {
    return this.#call((live) => live.add_sheet(name));
  }

  rename_sheet(sheet: number, newName: string): void {
    this.#call((live) => live.rename_sheet(sheet, newName));
  }

  delete_sheet(sheet: number): boolean {
    return this.#call((live) => live.delete_sheet(sheet));
  }

  collab_state_vector(): Uint8Array {
    return this.#call((live) => live.collab_state_vector());
  }

  collab_export_delta(remoteSv: Uint8Array): Uint8Array {
    const live = this.#requireLive();
    assertValidWasmBytes(remoteSv, 'collab_export_delta');
    try {
      return live.collab_export_delta(remoteSv);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  collab_export_deltas(remoteSv: Uint8Array, maxBytes: number): Uint8Array[] {
    const live = this.#requireLive();
    assertValidWasmBytes(remoteSv, 'collab_export_deltas');
    try {
      return live.collab_export_deltas(remoteSv, maxBytes);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  collab_import_delta(delta: Uint8Array, nowMs = Date.now()): number {
    const live = this.#requireLive();
    assertValidWasmBytes(delta, 'collab_import_delta');
    try {
      return live.collab_import_delta(delta, nowMs);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  collab_peer_id(): number {
    return this.#call((live) => live.collab_peer_id());
  }

  set_collab_peer_id(peerId: number): void {
    this.#call((live) => live.set_collab_peer_id(peerId));
  }

  get_cell_display(sheet: number, row: number, col: number): string {
    return this.#call((live) => live.get_cell_display(sheet, row, col));
  }

  get_cell_formula(sheet: number, row: number, col: number): string | undefined {
    return this.#call((live) => live.get_cell_formula(sheet, row, col));
  }

  set_locale(localeId: string): void {
    this.#call((live) => live.set_locale(localeId));
  }

  get_locale(): string {
    return this.#call((live) => live.get_locale());
  }

  recalculate(): number {
    return this.#call((live) => live.recalculate());
  }

  /** Idempotent destructor releasing the underlying Rust `WorkbookEngine` allocation. */
  free(): void {
    const inner = this.#inner;
    if (inner !== null) {
      const gen = this.#generation;
      this.#inner = null;
      if (gen === runtimeGeneration) {
        try {
          inner.free();
        } catch (err) {
          if (isWasmTrapError(err)) {
            resetWasmRuntime();
          }
        }
      }
    }
  }
}

function dynamicImportRuntime(parts: readonly string[]): Promise<unknown> {
  let specifier = '';
  for (let i = 0; i < parts.length; i++) {
    specifier += parts[i];
  }
  return import(/* @vite-ignore */ /* webpackIgnore: true */ specifier);
}

async function readLocalFileUrl(url: URL): Promise<Uint8Array> {
  const fsMod = (await dynamicImportRuntime(['node:', 'fs/promises'])) as {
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

async function importRawWasmPkg(generation: number): Promise<RawWasmPkgModule> {
  if (generation === 0) {
    return (await import('./pkg/rspreadsheet_wasm.js')) as RawWasmPkgModule;
  }

  // `wasm-bindgen`'s generated glue caches `wasm` at module scope; busting the ESM module URL
  // with `?rspreadsheet_gen=<N>` loads a clean glue instance so `pkg.default()` instantiates a
  // brand-new `WebAssembly.Instance` and linear memory after a trap.
  const freshUrl = new URL('./pkg/rspreadsheet_wasm.js', import.meta.url);
  freshUrl.pathname = freshUrl.pathname.replace(
    '/node_modules/.vite/deps/pkg/',
    '/node_modules/@rspreadsheet/wasm/dist/pkg/',
  );
  freshUrl.searchParams.set('rspreadsheet_gen', String(generation));
  try {
    return (await import(
      /* @vite-ignore */ /* webpackIgnore: true */ freshUrl.href
    )) as RawWasmPkgModule;
  } catch {
    return (await import('./pkg/rspreadsheet_wasm.js')) as RawWasmPkgModule;
  }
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
 * automatically resets and allows retry if an initialization attempt fails or a runtime trap
 * poisons the instance).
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

  const targetGen = runtimeGeneration;
  const effectiveInput = input !== undefined ? input : lastReusableInput;

  const pending = (async (): Promise<WasmModuleBinding> => {
    const pkg = await importRawWasmPkg(targetGen);
    const resolvedInput = await resolveWasmInput(effectiveInput);
    const out = await pkg.default({ module_or_path: resolvedInput });
    if (targetGen !== runtimeGeneration) {
      return initWasm(input);
    }
    forwardEngineMethods(pkg.WorkbookEngine.prototype);
    if (input !== undefined && isReusableInitInput(input)) {
      lastReusableInput = input;
    }
    loadedPkg = pkg;
    loadedMemory = out.memory;
    memory = out.memory;
    const binding: WasmModuleBinding = Object.freeze({
      WorkbookEngine,
      WorkbookLoadSession,
      isStale: () => targetGen !== runtimeGeneration,
      get memory(): WebAssembly.Memory {
        return loadedMemory ?? out.memory;
      },
    });
    loadedBinding = binding;
    return binding;
  })();

  const tracked = pending.catch((err: unknown) => {
    if (initPromise === tracked) {
      initPromise = null;
    }
    throw handleWasmCallError(err, 'WASM_LOAD_FAILED');
  });

  initPromise = tracked;
  return tracked;
}

/**
 * Incremental, resumable `.xlsx`/`.csv` load session allowing UI loops to step parsing in
 * bounded slices, emit real byte progress, and stay responsive without freezing the main thread.
 */
export class WorkbookLoadSession implements WasmWorkbookLoadSessionInstance {
  #inner: RawWorkbookLoadSession | null;
  #generation: number;
  #recalculate: boolean;

  private constructor(raw: RawWorkbookLoadSession, generation: number, recalculate: boolean) {
    this.#inner = raw;
    this.#generation = generation;
    this.#recalculate = recalculate;
  }

  static start(bytes: Uint8Array, recalculate = false): WorkbookLoadSession {
    assertValidWasmBytes(bytes, 'WorkbookLoadSession.start');
    const pkg = requireInitializedPkg();
    if (!pkg.WorkbookLoadSession) {
      throw new WasmEngineError(
        'WASM_SESSION_UNSUPPORTED',
        '[WASM_SESSION_UNSUPPORTED] Phiên bản WASM không hỗ trợ nạp từng phần / WASM build does not expose WorkbookLoadSession.',
      );
    }
    const gen = runtimeGeneration;
    try {
      const raw = pkg.WorkbookLoadSession.start(bytes, false);
      return new WorkbookLoadSession(raw, gen, recalculate);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  #requireLive(): RawWorkbookLoadSession {
    if (this.#inner === null) {
      throw new WasmEngineError(
        'WASM_ENGINE_FREED',
        '[WASM_ENGINE_FREED] Phiên nạp bảng tính đã kết thúc hoặc được giải phóng / WorkbookLoadSession has already been finished or freed.',
      );
    }
    if (this.#generation !== runtimeGeneration) {
      this.#inner = null;
      throw new WasmEngineError(
        'WASM_ENGINE_FREED',
        '[WASM_ENGINE_FREED] Lõi WebAssembly đã được đặt lại / WebAssembly runtime was reset.',
      );
    }
    return this.#inner;
  }

  step(maxItems: number): boolean {
    const live = this.#requireLive();
    try {
      return live.step(maxItems);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  processed_bytes(): number {
    const live = this.#requireLive();
    try {
      return live.processed_bytes();
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  total_bytes(): number {
    const live = this.#requireLive();
    try {
      return live.total_bytes();
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  progress(): number {
    const live = this.#requireLive();
    try {
      return live.progress();
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  phase(): string {
    const live = this.#requireLive();
    try {
      return live.phase();
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  finish(): WorkbookEngine {
    const live = this.#requireLive();
    this.#inner = null;
    try {
      const rawEngine = live.finish();
      applyInitialTimezoneAndClock(rawEngine, localTimezoneOffsetMinutes(), Date.now());
      if (this.#recalculate) {
        rawEngine.recalculate();
      }
      return WorkbookEngine._fromRawForSession(rawEngine);
    } catch (err) {
      throw handleWasmCallError(err);
    }
  }

  free(): void {
    const live = this.#inner;
    this.#inner = null;
    if (live !== null && this.#generation === runtimeGeneration) {
      try {
        live.free();
      } catch {
        // Ignore teardown errors on freed sessions
      }
    }
  }
}

/**
 * Loads and returns the `{ WorkbookEngine, memory }` binding matching `@rspreadsheet/core`'s
 * `WasmBackendAdapterOptions.wasmModule` loader signature (`() => Promise<WasmModuleBinding>`).
 */
export function loadWasmModule(input?: WasmInitInput): Promise<WasmModuleBinding> {
  return initWasm(input);
}

export default initWasm;
