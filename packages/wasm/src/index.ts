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

/** Maximum accepted flat hydrated `RSWB\x01` bundle size (`768 MiB`). */
export const MAX_RSWB_INPUT_BYTES = 768 * 1024 * 1024;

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
  push_chunk?(chunk: Uint8Array): void;
  finish_chunks?(): void;
  finish(): WorkbookEngine;
  free(): void;
}

export interface WasmWorkbookLoadSessionStatic {
  start(bytes: Uint8Array, recalculate?: boolean): WasmWorkbookLoadSessionInstance;
  begin_chunked?(expectedBytes: number, recalculate?: boolean): WasmWorkbookLoadSessionInstance;
}

/**
 * Initialized WebAssembly module binding accepted directly by `WasmBackendAdapter` and `host-bridge.js`.
 */
export interface WasmModuleBinding {
  readonly WorkbookEngine: WasmWorkbookEngineStatic;
  readonly WorkbookLoadSession?: WasmWorkbookLoadSessionStatic;
  readonly memory: WebAssembly.Memory;
  readonly isStale?: () => boolean;
  readonly dispose?: () => void;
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
    begin_chunked?(expected_bytes: number, recalculate: boolean): RawWorkbookLoadSession;
  };
  readonly __rspreadsheet_reset?: () => void;
}

interface IsolatedRuntimeCtx {
  pkg: RawWasmPkgModule | null;
  memory: WebAssembly.Memory | null;
  disposed: boolean;
  reusableGlue: boolean;
}

const ERROR_CODE_RE = /^\[(WASM_[A-Z0-9_]+)\]\s*/;

let loadedPkg: RawWasmPkgModule | null = null;
let loadedMemory: WebAssembly.Memory | null = null;
let loadedBinding: WasmModuleBinding | null = null;
let initPromise: Promise<WasmModuleBinding> | null = null;
let pendingRawInstance: RawWorkbookEngine | null = null;
let pendingIsolatedCtx: IsolatedRuntimeCtx | null = null;
let runtimeGeneration = 0;
let lastReusableInput: WasmInitInput | undefined = undefined;
let cachedCompiledModule: WebAssembly.Module | null = null;
let compiledModulePromise: Promise<WebAssembly.Module> | null = null;
let nextIsolatedGlueSeq = 1;
const recycledIsolatedGluePool: RawWasmPkgModule[] = [];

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
  pendingIsolatedCtx = null;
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

function disposeIsolatedCtx(ctx: IsolatedRuntimeCtx): void {
  if (ctx.disposed) return;
  ctx.disposed = true;
  const pkg = ctx.pkg;
  ctx.pkg = null;
  ctx.memory = null;
  if (pkg) {
    try {
      pkg.__rspreadsheet_reset?.();
    } catch {
      ctx.reusableGlue = false;
    }
    if (
      ctx.reusableGlue &&
      typeof pkg.__rspreadsheet_reset === 'function' &&
      recycledIsolatedGluePool.length < 16
    ) {
      recycledIsolatedGluePool.push(pkg);
    }
  }
}

function handleWasmCallError(
  err: unknown,
  fallbackCode = 'WASM_ENGINE_ERROR',
  isolatedCtx: IsolatedRuntimeCtx | null = null,
): WasmEngineError {
  if (err instanceof WasmEngineError) {
    return err;
  }
  if (isWasmTrapError(err)) {
    if (isolatedCtx !== null) {
      isolatedCtx.reusableGlue = false;
      disposeIsolatedCtx(isolatedCtx);
    } else {
      resetWasmRuntime();
    }
    const detail = err instanceof Error ? err.message : String(err);
    return new WasmEngineError(
      'WASM_RUNTIME_TRAP',
      `[WASM_RUNTIME_TRAP] Lõi WebAssembly gặp lỗi dừng đột ngột và đã được đặt lại cho lần mở tiếp theo / WebAssembly runtime trapped and was reset for subsequent loads: ${detail}`,
      { cause: err },
    );
  }
  return toWasmEngineError(err, fallbackCode);
}

function requireLiveIsolatedPkg(ctx: IsolatedRuntimeCtx): RawWasmPkgModule {
  if (ctx.disposed || ctx.pkg === null || ctx.memory === null) {
    throw new WasmEngineError(
      'WASM_ENGINE_FREED',
      '[WASM_ENGINE_FREED] Phiên WebAssembly cô lập của thẻ đã được giải phóng / Isolated WebAssembly tab runtime has been disposed.',
    );
  }
  return ctx.pkg;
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

function isHydratedRswbMagic(bytes: Uint8Array): boolean {
  return (
    bytes.byteLength >= 5 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x53 &&
    bytes[2] === 0x57 &&
    bytes[3] === 0x42 &&
    bytes[4] === 0x01
  );
}

function assertValidWasmBytes(bytes: Uint8Array, label: string): void {
  if (!(bytes instanceof Uint8Array)) {
    throw new WasmEngineError(
      'WASM_INVALID_INPUT',
      `[WASM_INVALID_INPUT] Đầu vào ${label} phải là Uint8Array / Input ${label} must be a Uint8Array.`,
    );
  }
  const maxBytes = isHydratedRswbMagic(bytes) ? MAX_RSWB_INPUT_BYTES : MAX_WASM_INPUT_BYTES;
  if (bytes.byteLength > maxBytes) {
    const maxMib = Math.round(maxBytes / (1024 * 1024));
    throw new WasmEngineError(
      'WASM_INPUT_TOO_LARGE',
      `[WASM_INPUT_TOO_LARGE] Kích thước dữ liệu ${label} (${bytes.byteLength} byte) vượt giới hạn bộ nhớ an toàn WASM (${maxBytes} byte = ${maxMib} MiB) / Input ${label} (${bytes.byteLength} bytes) exceeds safe WASM memory limit (${maxBytes} bytes).`,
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
/** Threshold above which inputs stream into WASM in bounded chunks to avoid 2x linear-memory spikes. */
const CHUNKED_WASM_INGEST_THRESHOLD_BYTES = 1024 * 1024;
/** Chunk size (`2 MiB`) used when streaming large buffers across the JS -> WASM boundary. */
const WASM_INGEST_CHUNK_BYTES = 2 * 1024 * 1024;

export class WorkbookEngine {
  #inner: RawWorkbookEngine | null;
  #generation: number;
  #isolatedCtx: IsolatedRuntimeCtx | null;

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
          const live = this.#requireLive();
          const fn: unknown = Reflect.get(live, name);
          if (typeof fn !== 'function') {
            return undefined;
          }
          try {
            return fn.apply(live, args);
          } catch (err) {
            throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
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
      this.#isolatedCtx = pendingIsolatedCtx;
      this.#generation = pendingIsolatedCtx !== null ? -1 : runtimeGeneration;
      pendingRawInstance = null;
      pendingIsolatedCtx = null;
      return;
    }
    const isoCtx = pendingIsolatedCtx;
    pendingIsolatedCtx = null;
    if (isoCtx !== null) {
      const isoPkg = requireLiveIsolatedPkg(isoCtx);
      try {
        forwardEngineMethods(isoPkg.WorkbookEngine.prototype);
        const raw = new isoPkg.WorkbookEngine(localeId);
        applyInitialTimezoneAndClock(raw, localTimezoneOffsetMinutes(), Date.now());
        this.#inner = raw;
        this.#isolatedCtx = isoCtx;
        this.#generation = -1;
        return;
      } catch (err) {
        throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', isoCtx);
      }
    }
    const pkg = requireInitializedPkg();
    const gen = runtimeGeneration;
    try {
      const raw = new pkg.WorkbookEngine(localeId);
      applyInitialTimezoneAndClock(raw, localTimezoneOffsetMinutes(), Date.now());
      this.#inner = raw;
      this.#isolatedCtx = null;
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
    if (this.#isolatedCtx !== null) {
      if (this.#isolatedCtx.disposed) {
        this.#inner = null;
        throw new WasmEngineError(
          'WASM_ENGINE_FREED',
          '[WASM_ENGINE_FREED] Phiên WebAssembly cô lập của thẻ đã được giải phóng / Isolated WebAssembly tab runtime has been disposed.',
        );
      }
      return this.#inner;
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
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  /**
   * Loads an `.xlsx` (`PK\x03\x04`), hydrated `RSWB\x01`, or `.csv`/`.tsv` buffer into a new `WorkbookEngine`.
   * Rejects legacy `.xls` (`OLE2`) with code `WASM_LEGACY_XLS` and payloads `> 128 MiB` with `WASM_INPUT_TOO_LARGE`.
   */
  static load_bytes(bytes: Uint8Array, recalculate = false): WorkbookEngine {
    assertValidWasmBytes(bytes, 'load_bytes');
    const pkg = requireInitializedPkg();
    if (
      bytes.byteLength > CHUNKED_WASM_INGEST_THRESHOLD_BYTES &&
      pkg.WorkbookLoadSession &&
      typeof pkg.WorkbookLoadSession.begin_chunked === 'function'
    ) {
      const session = WorkbookLoadSession.start(bytes, recalculate);
      try {
        while (!session.step(65536)) {
          // Step synchronously for blocking `load_bytes` callers without double-buffering `bytes`.
        }
        return session.finish();
      } catch (err) {
        session.free();
        throw handleWasmCallError(err);
      }
    }
    return WorkbookEngine.#wrap((livePkg) => {
      const raw = livePkg.WorkbookEngine.load_bytes(bytes, false);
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

  static #adoptRaw(raw: RawWorkbookEngine, isolatedCtx: IsolatedRuntimeCtx | null = null): WorkbookEngine {
    pendingRawInstance = raw;
    pendingIsolatedCtx = isolatedCtx;
    try {
      return new WorkbookEngine('vi-VN');
    } finally {
      pendingRawInstance = null;
      pendingIsolatedCtx = null;
    }
  }

  /** @internal Wraps a raw `WorkbookEngine` created by `WorkbookLoadSession.finish()` or isolated loaders. */
  static _fromRawForSession(raw: RawWorkbookEngine, isolatedCtx: IsolatedRuntimeCtx | null = null): WorkbookEngine {
    return WorkbookEngine.#adoptRaw(raw, isolatedCtx);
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

  export_rswb(): Uint8Array {
    return this.#call((live) => live.export_rswb());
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

  delete_row_spans(sheet: number, spans: Uint32Array, nowMs = Date.now()): void {
    this.#call((live) => live.delete_row_spans(sheet, spans, nowMs));
  }

  undo_depth(): number {
    return this.#call((live) => live.undo_depth());
  }

  format_like(sheet: number, row: number, col: number, value: number): string {
    return this.#call((live) => live.format_like(sheet, row, col, value));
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
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  collab_export_deltas(remoteSv: Uint8Array, maxBytes: number): Uint8Array[] {
    const live = this.#requireLive();
    assertValidWasmBytes(remoteSv, 'collab_export_deltas');
    try {
      return live.collab_export_deltas(remoteSv, maxBytes);
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  collab_import_delta(delta: Uint8Array, nowMs = Date.now()): number {
    const live = this.#requireLive();
    assertValidWasmBytes(delta, 'collab_import_delta');
    try {
      return live.collab_import_delta(delta, nowMs);
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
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
    if (inner === null) return;
    const gen = this.#generation;
    const isoCtx = this.#isolatedCtx;
    this.#inner = null;
    this.#isolatedCtx = null;
    if (isoCtx !== null) {
      if (isoCtx.disposed) return;
      try {
        inner.free();
      } catch (err) {
        if (isWasmTrapError(err)) {
          isoCtx.reusableGlue = false;
          disposeIsolatedCtx(isoCtx);
        }
      }
      return;
    }
    if (gen !== runtimeGeneration) return;
    try {
      inner.free();
    } catch (err) {
      if (isWasmTrapError(err)) {
        resetWasmRuntime();
      }
    }
  }
}

/**
 * Runtime-computed dynamic import helper that prevents bundler constant-folding of Node-only
 * specifiers (`node:fs/promises`) into browser bundles while remaining CSP-safe.
 */
export function dynamicImportRuntime(parts: readonly string[]): Promise<unknown> {
  let specifier = '';
  for (let i = 0; i < parts.length; i++) {
    specifier += parts[i];
  }
  return import(/* @vite-ignore */ /* webpackIgnore: true */ specifier);
}

export async function readLocalFileUrl(url: URL): Promise<Uint8Array> {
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
  #isolatedCtx: IsolatedRuntimeCtx | null;

  private constructor(
    raw: RawWorkbookLoadSession,
    generation: number,
    recalculate: boolean,
    isolatedCtx: IsolatedRuntimeCtx | null = null,
  ) {
    this.#inner = raw;
    this.#generation = generation;
    this.#recalculate = recalculate;
    this.#isolatedCtx = isolatedCtx;
  }

  private static createFromPkg(
    pkg: RawWasmPkgModule,
    gen: number,
    ctx: IsolatedRuntimeCtx | undefined,
    bytes: Uint8Array,
    recalculate: boolean,
  ): WorkbookLoadSession {
    assertValidWasmBytes(bytes, 'WorkbookLoadSession.start');
    if (!pkg.WorkbookLoadSession) {
      throw new WasmEngineError(
        'WASM_SESSION_UNSUPPORTED',
        '[WASM_SESSION_UNSUPPORTED] Phiên bản WASM không hỗ trợ nạp từng phần / WASM build does not expose WorkbookLoadSession.',
      );
    }
    if (
      bytes.byteLength > CHUNKED_WASM_INGEST_THRESHOLD_BYTES &&
      typeof pkg.WorkbookLoadSession.begin_chunked === 'function'
    ) {
      const session = WorkbookLoadSession.createChunkedFromPkg(
        pkg,
        gen,
        ctx,
        bytes.byteLength,
        recalculate,
      );
      try {
        for (let offset = 0; offset < bytes.byteLength; offset += WASM_INGEST_CHUNK_BYTES) {
          const end = Math.min(bytes.byteLength, offset + WASM_INGEST_CHUNK_BYTES);
          session.push_chunk(bytes.subarray(offset, end));
        }
        session.finish_chunks();
        return session;
      } catch (err) {
        session.free();
        throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
      }
    }
    try {
      const raw = pkg.WorkbookLoadSession.start(bytes, false);
      return new WorkbookLoadSession(raw, gen, recalculate, ctx);
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
    }
  }

  private static createChunkedFromPkg(
    pkg: RawWasmPkgModule,
    gen: number,
    ctx: IsolatedRuntimeCtx | undefined,
    expectedBytes: number,
    recalculate: boolean,
  ): WorkbookLoadSession {
    if (!Number.isFinite(expectedBytes) || expectedBytes < 0) {
      throw new WasmEngineError(
        'WASM_INVALID_INPUT',
        '[WASM_INVALID_INPUT] Kích thước tệp dự kiến không hợp lệ / Invalid expectedBytes for begin_chunked.',
      );
    }
    if (expectedBytes > MAX_RSWB_INPUT_BYTES) {
      throw new WasmEngineError(
        'WASM_INPUT_TOO_LARGE',
        `[WASM_INPUT_TOO_LARGE] Kích thước dữ liệu begin_chunked (${expectedBytes} byte) vượt giới hạn bộ nhớ an toàn WASM (${MAX_RSWB_INPUT_BYTES} byte = 768 MiB) / Input (${expectedBytes} bytes) exceeds safe WASM memory limit (${MAX_RSWB_INPUT_BYTES} bytes).`,
      );
    }
    if (!pkg.WorkbookLoadSession || typeof pkg.WorkbookLoadSession.begin_chunked !== 'function') {
      throw new WasmEngineError(
        'WASM_SESSION_UNSUPPORTED',
        '[WASM_SESSION_UNSUPPORTED] Phiên bản WASM không hỗ trợ nạp theo khối / WASM build does not expose WorkbookLoadSession.begin_chunked.',
      );
    }
    try {
      const raw = pkg.WorkbookLoadSession.begin_chunked(Math.trunc(expectedBytes), false);
      return new WorkbookLoadSession(raw, gen, recalculate, ctx);
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
    }
  }

  /** @internal Creates a load session bound to an isolated per-tab `IsolatedRuntimeCtx`. */
  static _startForCtx(
    ctx: IsolatedRuntimeCtx,
    bytes: Uint8Array,
    recalculate = false,
  ): WorkbookLoadSession {
    return WorkbookLoadSession.createFromPkg(requireLiveIsolatedPkg(ctx), -1, ctx, bytes, recalculate);
  }

  /** @internal Creates a chunked load session bound to an isolated per-tab `IsolatedRuntimeCtx`. */
  static _beginChunkedForCtx(
    ctx: IsolatedRuntimeCtx,
    expectedBytes: number,
    recalculate = false,
  ): WorkbookLoadSession {
    return WorkbookLoadSession.createChunkedFromPkg(
      requireLiveIsolatedPkg(ctx),
      -1,
      ctx,
      expectedBytes,
      recalculate,
    );
  }

  static start(bytes: Uint8Array, recalculate = false): WorkbookLoadSession {
    return WorkbookLoadSession.createFromPkg(
      requireInitializedPkg(),
      runtimeGeneration,
      undefined,
      bytes,
      recalculate,
    );
  }

  static begin_chunked(expectedBytes: number, recalculate = false): WorkbookLoadSession {
    return WorkbookLoadSession.createChunkedFromPkg(
      requireInitializedPkg(),
      runtimeGeneration,
      undefined,
      expectedBytes,
      recalculate,
    );
  }

  push_chunk(chunk: Uint8Array): void {
    assertValidWasmBytes(chunk, 'WorkbookLoadSession.push_chunk');
    const live = this.#requireLive() as RawWorkbookLoadSession & {
      push_chunk: (data: Uint8Array) => void;
    };
    try {
      live.push_chunk(chunk);
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  finish_chunks(): void {
    const live = this.#requireLive() as RawWorkbookLoadSession & {
      finish_chunks: () => void;
    };
    try {
      live.finish_chunks();
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  #requireLive(): RawWorkbookLoadSession {
    if (this.#inner === null) {
      throw new WasmEngineError(
        'WASM_ENGINE_FREED',
        '[WASM_ENGINE_FREED] Phiên nạp bảng tính đã kết thúc hoặc được giải phóng / WorkbookLoadSession has already been finished or freed.',
      );
    }
    if (this.#isolatedCtx !== null) {
      if (this.#isolatedCtx.disposed) {
        this.#inner = null;
        throw new WasmEngineError(
          'WASM_ENGINE_FREED',
          '[WASM_ENGINE_FREED] Phiên WebAssembly cô lập của thẻ đã được giải phóng / Isolated WebAssembly tab runtime has been disposed.',
        );
      }
      return this.#inner;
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
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  processed_bytes(): number {
    const live = this.#requireLive();
    try {
      return live.processed_bytes();
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  total_bytes(): number {
    const live = this.#requireLive();
    try {
      return live.total_bytes();
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  progress(): number {
    const live = this.#requireLive();
    try {
      return live.progress();
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  phase(): string {
    const live = this.#requireLive();
    try {
      return live.phase();
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', this.#isolatedCtx);
    }
  }

  finish(): WorkbookEngine {
    const live = this.#requireLive();
    const isoCtx = this.#isolatedCtx;
    this.#inner = null;
    try {
      const rawEngine = live.finish();
      applyInitialTimezoneAndClock(rawEngine, localTimezoneOffsetMinutes(), Date.now());
      if (this.#recalculate) {
        rawEngine.recalculate();
      }
      return WorkbookEngine._fromRawForSession(rawEngine, isoCtx);
    } catch (err) {
      throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', isoCtx);
    }
  }

  free(): void {
    const live = this.#inner;
    const isoCtx = this.#isolatedCtx;
    this.#inner = null;
    this.#isolatedCtx = null;
    if (live === null) return;
    const canFree = isoCtx !== null ? !isoCtx.disposed : this.#generation === runtimeGeneration;
    if (!canFree) return;
    try {
      live.free();
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- giải phóng phiên nạp WASM là thao tác hủy idempotent không được ném lỗi thứ cấp
      // Session handle already freed or runtime generation reset.
    }
  }
}

async function compileWasmFromResolvedInput(resolved: WasmInitInput): Promise<WebAssembly.Module> {
  if (typeof WebAssembly !== 'undefined' && resolved instanceof WebAssembly.Module) {
    return resolved;
  }
  if (resolved instanceof ArrayBuffer || ArrayBuffer.isView(resolved)) {
    return WebAssembly.compile(resolved as BufferSource);
  }
  const resp =
    typeof Response === 'function' && resolved instanceof Response
      ? resolved
      : await fetch(resolved as RequestInfo | URL);
  if (!resp.ok) {
    throw new Error(`failed to fetch Wasm: ${resp.status} ${resp.statusText} fetching '${resp.url}'`);
  }
  if (typeof WebAssembly.compileStreaming === 'function') {
    try {
      return await WebAssembly.compileStreaming(resp.clone());
    } catch {
      return WebAssembly.compile(await resp.arrayBuffer());
    }
  }
  return WebAssembly.compile(await resp.arrayBuffer());
}

/**
 * Compiles `rspreadsheet_wasm_bg.wasm` once into a reusable `WebAssembly.Module` (`~0 ms` on
 * subsequent calls) so multi-tab hosts can instantiate independent `WebAssembly.Instance`s per tab.
 */
export async function compileSharedWasmModule(input?: WasmInitInput): Promise<WebAssembly.Module> {
  if (input !== undefined) {
    if (input instanceof WebAssembly.Module) {
      cachedCompiledModule ??= input;
      return input;
    }
    const resolved = await resolveWasmInput(input);
    const mod = await compileWasmFromResolvedInput(resolved);
    if (isReusableInitInput(input)) {
      lastReusableInput = input;
      cachedCompiledModule = mod;
    }
    return mod;
  }
  if (cachedCompiledModule !== null) {
    return cachedCompiledModule;
  }
  if (compiledModulePromise !== null) {
    return compiledModulePromise;
  }
  const pending = (async (): Promise<WebAssembly.Module> => {
    const resolved = await resolveWasmInput(lastReusableInput);
    const mod = await compileWasmFromResolvedInput(resolved);
    cachedCompiledModule = mod;
    return mod;
  })();
  const tracked = pending.catch((err: unknown) => {
    if (compiledModulePromise === tracked) {
      compiledModulePromise = null;
    }
    throw toWasmEngineError(err, 'WASM_LOAD_FAILED');
  });
  compiledModulePromise = tracked;
  return tracked;
}

async function acquireIsolatedGluePkg(): Promise<RawWasmPkgModule> {
  const recycled = recycledIsolatedGluePool.pop();
  if (recycled) {
    return recycled;
  }
  const isoId = `iso_${nextIsolatedGlueSeq++}`;
  const freshUrl = new URL('./pkg/rspreadsheet_wasm.js', import.meta.url);
  freshUrl.pathname = freshUrl.pathname.replace(
    '/node_modules/.vite/deps/pkg/',
    '/node_modules/@rspreadsheet/wasm/dist/pkg/',
  );
  freshUrl.searchParams.set('rspreadsheet_gen', isoId);
  return (await import(
    /* @vite-ignore */ /* webpackIgnore: true */ freshUrl.href
  )) as RawWasmPkgModule;
}

/**
 * Instantiates a brand-new isolated `WebAssembly.Instance` and linear `WebAssembly.Memory` from a
 * single shared compiled `WebAssembly.Module` (`~2–5 ms` per tab).
 *
 * Calling `binding.dispose()` resets the isolated glue closures (`__rspreadsheet_reset()`) and
 * releases all references to that tab's `WebAssembly.Instance` and `WebAssembly.Memory` so V8
 * immediately `VirtualFree`s 100% of the tab's linear-memory pages back to the OS on tab close.
 */
export async function createIsolatedWasmModule(input?: WasmInitInput): Promise<WasmModuleBinding> {
  try {
    const [compiledMod, pkg] = await Promise.all([
      compileSharedWasmModule(input),
      acquireIsolatedGluePkg(),
    ]);
    let out: { readonly memory: WebAssembly.Memory };
    try {
      out = await pkg.default({ module_or_path: compiledMod });
    } catch (initErr) {
      pkg.__rspreadsheet_reset?.();
      throw initErr;
    }
    forwardEngineMethods(pkg.WorkbookEngine.prototype);

    const ctx: IsolatedRuntimeCtx = {
      pkg,
      memory: out.memory,
      disposed: false,
      reusableGlue: true,
    };

    class IsolatedWorkbookEngine extends WorkbookEngine {
      constructor(localeId: string = 'vi-VN') {
        pendingIsolatedCtx = ctx;
        try {
          super(localeId);
        } finally {
          pendingIsolatedCtx = null;
        }
      }

      static override load_bytes(bytes: Uint8Array, recalculate = false): WorkbookEngine {
        assertValidWasmBytes(bytes, 'load_bytes');
        const isoPkg = requireLiveIsolatedPkg(ctx);
        if (
          bytes.byteLength > CHUNKED_WASM_INGEST_THRESHOLD_BYTES &&
          isoPkg.WorkbookLoadSession &&
          typeof isoPkg.WorkbookLoadSession.begin_chunked === 'function'
        ) {
          const session = WorkbookLoadSession._startForCtx(ctx, bytes, recalculate);
          try {
            while (!session.step(65536)) {
              // Step synchronously without double-buffering `bytes`
            }
            return session.finish();
          } catch (err) {
            session.free();
            throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
          }
        }
        try {
          const raw = isoPkg.WorkbookEngine.load_bytes(bytes, false);
          applyInitialTimezoneAndClock(raw, localTimezoneOffsetMinutes(), Date.now());
          if (recalculate) {
            raw.recalculate();
          }
          return WorkbookEngine._fromRawForSession(raw, ctx);
        } catch (err) {
          throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
        }
      }

      static override join_room(
        localeId: string,
        peerId: number,
        delta: Uint8Array,
        nowMs = Date.now(),
        roomTimezoneOffsetMinutes = 0,
      ): WorkbookEngine {
        assertValidWasmBytes(delta, 'join_room');
        const isoPkg = requireLiveIsolatedPkg(ctx);
        const clampedTz = Number.isFinite(roomTimezoneOffsetMinutes)
          ? Math.max(-720, Math.min(840, Math.trunc(roomTimezoneOffsetMinutes)))
          : 0;
        try {
          const raw = isoPkg.WorkbookEngine.join_room(localeId, peerId, delta, nowMs);
          applyInitialTimezoneAndClock(raw, clampedTz === 0 ? 0 : clampedTz, nowMs);
          return WorkbookEngine._fromRawForSession(raw, ctx);
        } catch (err) {
          throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
        }
      }

      static override supported_function_count(): number {
        if (!ctx.disposed && ctx.pkg !== null) {
          try {
            return ctx.pkg.WorkbookEngine.supported_function_count();
          } catch (err) {
            throw handleWasmCallError(err, 'WASM_ENGINE_ERROR', ctx);
          }
        }
        return SUPPORTED_EXCEL_FUNCTION_COUNT;
      }
    }

    const isolatedSessionStatic: WasmWorkbookLoadSessionStatic = Object.freeze({
      start(bytes: Uint8Array, recalculate = false): WasmWorkbookLoadSessionInstance {
        return WorkbookLoadSession._startForCtx(ctx, bytes, recalculate);
      },
      begin_chunked(expectedBytes: number, recalculate = false): WasmWorkbookLoadSessionInstance {
        return WorkbookLoadSession._beginChunkedForCtx(ctx, expectedBytes, recalculate);
      },
    });

    return Object.freeze({
      WorkbookEngine: IsolatedWorkbookEngine,
      WorkbookLoadSession: isolatedSessionStatic,
      isStale: () => ctx.disposed,
      dispose: () => disposeIsolatedCtx(ctx),
      get memory(): WebAssembly.Memory {
        if (ctx.disposed || ctx.memory === null) {
          throw new WasmEngineError(
            'WASM_ENGINE_FREED',
            '[WASM_ENGINE_FREED] Bộ nhớ WASM cô lập của thẻ đã được giải phóng / Isolated tab WASM memory has been disposed.',
          );
        }
        return ctx.memory;
      },
    });
  } catch (err) {
    throw toWasmEngineError(err, 'WASM_LOAD_FAILED');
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
