/**
 * `@rspreadsheet/embed` — IIFE-Safe Full Editor WASM Loader (`.wasm.gz` + `DecompressionStream`,
 * raw `.wasm` fallback, Trap Recovery via `__rspreadsheet_reset`, and Lazy `.xls` Loader).
 * Licensed under MIT OR Apache-2.0.
 */

import type { WasmModuleBinding, WasmWorkbookEngineInstance } from '@rspreadsheet/core';
import {
  fetchWasmBinaryWithFallback,
  inflateGzipBytes as inflateGzipBytesShared,
  isGzipBytes,
  isWasmMagic,
  isWasmTrapError,
  lazyConvertXlsToXlsxShared,
  resolveScriptBaseUrl,
  resolveUrlAgainstPage,
  resolveWasmBinaryInput,
} from '@rspreadsheet/viewer/wasm-utils';
import type { EditorErrorCode, EditorWasmBinaryInput } from './types.js';

export { isGzipBytes, isWasmMagic, isWasmTrapError };

declare const __RS_BROWSER_IIFE__: boolean | undefined;
declare const __RS_EDITOR_WASM_GZ__: string | undefined;
declare const __RS_EDITOR_WASM_RAW__: string | undefined;
declare const __RS_XLS_LOADER_JS__: string | undefined;

const EDITOR_WASM_GZ_NAME =
  typeof __RS_EDITOR_WASM_GZ__ === 'string' && __RS_EDITOR_WASM_GZ__.length > 0
    ? __RS_EDITOR_WASM_GZ__
    : 'rspreadsheet_wasm_bg.wasm.gz';
const EDITOR_WASM_RAW_NAME =
  typeof __RS_EDITOR_WASM_RAW__ === 'string' && __RS_EDITOR_WASM_RAW__.length > 0
    ? __RS_EDITOR_WASM_RAW__
    : 'rspreadsheet_wasm_bg.wasm';
const XLS_LOADER_JS_NAME =
  typeof __RS_XLS_LOADER_JS__ === 'string' && __RS_XLS_LOADER_JS__.length > 0
    ? __RS_XLS_LOADER_JS__
    : 'rspreadsheet-xls-loader.js';

export const MAX_EDITOR_INPUT_BYTES = 512 * 1024 * 1024;

export interface RawEditorLoadSession {
  step(maxItems: number): boolean;
  processed_bytes(): number;
  total_bytes(): number;
  progress(): number;
  phase(): string;
  finish(): WasmWorkbookEngineInstance;
  free(): void;
}

export interface EditorPkgGlue {
  default(
    moduleOrPath?: { module_or_path: BufferSource | WebAssembly.Module | Response | URL | string },
  ): Promise<{ readonly memory: WebAssembly.Memory }>;
  readonly WorkbookEngine: {
    new (localeId: string): WasmWorkbookEngineInstance;
    load_bytes(bytes: Uint8Array, recalculate: boolean): WasmWorkbookEngineInstance;
    join_room(
      localeId: string,
      peerId: number,
      delta: Uint8Array,
      nowMs: number,
    ): WasmWorkbookEngineInstance;
    supported_function_count(): number;
    readonly prototype: Record<string, unknown>;
  };
  readonly WorkbookLoadSession?: {
    start(bytes: Uint8Array, recalculate: boolean): RawEditorLoadSession;
  };
  readonly __rspreadsheet_reset?: () => void;
}

export interface LoadEditorWasmOptions {
  readonly wasmUrl?: EditorWasmBinaryInput;
  readonly baseUrl?: string;
  readonly fetch?: typeof fetch;
  readonly pkgLoader?: () => Promise<EditorPkgGlue>;
}

export class CodedEditorError extends Error {
  readonly code: EditorErrorCode;
  override readonly cause?: unknown;

  constructor(code: EditorErrorCode, message: string, cause?: unknown) {
    super(message);
    this.name = 'CodedEditorError';
    this.code = code;
    this.cause = cause;
  }
}

let defaultBaseUrl = '';
let registeredPkgLoader: (() => Promise<EditorPkgGlue>) | null = null;

let runtimeGeneration = 0;
let activePkg: EditorPkgGlue | null = null;
let cachedBinding: WasmModuleBinding | null = null;
let pendingInit: Promise<WasmModuleBinding> | null = null;
let cachedWasmSource: Uint8Array | WebAssembly.Module | null = null;
let cachedXlsConverter: ((bytes: Uint8Array) => Promise<Uint8Array>) | null = null;

/** Registers the synchronously captured script base URL (called by IIFE/ESM entry at parse time). */
export function setDefaultEditorAssetBaseUrl(url: string): void {
  if (url) defaultBaseUrl = url;
}

/** Registers the inlined or imported `rspreadsheet_wasm.js` glue loader. */
export function registerEditorPkgLoader(loader: () => Promise<EditorPkgGlue>): void {
  registeredPkgLoader = loader;
}

/** Resolves the asset base directory for sibling `.wasm.gz` and lazy `.xls` loader scripts. */
export function resolveEditorAssetBaseUrl(explicitBase?: string): string {
  return resolveScriptBaseUrl(explicitBase, defaultBaseUrl, /rspreadsheet[-_]?editor/i);
}

const editorLoadError = (msg: string, cause?: unknown): CodedEditorError =>
  new CodedEditorError('WASM_LOAD_FAILED', msg, cause);

// hygiene-ignore: HYG-DUP-FUNC -- facade API công khai ủy quyền về inflateGzipBytes trong @rspreadsheet/viewer/wasm-utils
export function inflateGzipBytes(gzBytes: Uint8Array): Promise<Uint8Array> {
  return inflateGzipBytesShared(gzBytes, editorLoadError);
}

export function fetchEditorWasmBinary(
  gzUrl: string | URL,
  rawFallbackUrl: string | URL | null,
  fetchImpl?: typeof fetch,
): Promise<Uint8Array> {
  return fetchWasmBinaryWithFallback(gzUrl, rawFallbackUrl, fetchImpl, editorLoadError);
}

async function resolveEditorWasmSource(
  options: LoadEditorWasmOptions,
): Promise<Uint8Array | WebAssembly.Module> {
  const base = resolveEditorAssetBaseUrl(options.baseUrl);
  return resolveWasmBinaryInput({
    input: options.wasmUrl,
    cached: cachedWasmSource,
    defaultGzUrl: `${base}${EDITOR_WASM_GZ_NAME}`,
    defaultRawUrl: `${base}${EDITOR_WASM_RAW_NAME}`,
    fetchImpl: options.fetch,
    createError: editorLoadError,
  });
}

/**
 * Resets cached full-editor WASM runtime state after a trap so the next `initEditorWasm()` or
 * `load()` cleanly instantiates a brand-new `WebAssembly.Instance` & `Memory` inside an IIFE.
 */
function tryEditorWasmCleanup(cleanup: () => void): boolean {
  try {
    cleanup();
    return true;
  } catch {
    return false;
  }
}

export function resetEditorWasmRuntime(): void {
  runtimeGeneration += 1;
  tryEditorWasmCleanup(() => {
    activePkg?.__rspreadsheet_reset?.();
  });
  activePkg = null;
  cachedBinding = null;
  pendingInit = null;
}

function wrapTrappableError(err: unknown): Error {
  if (isWasmTrapError(err)) {
    resetEditorWasmRuntime();
    return Object.assign(
      new CodedEditorError(
        'WASM_TRAPPED',
        err instanceof Error ? err.message : String(err),
        err,
      ),
      { code: 'WASM_RUNTIME_TRAP' },
    );
  }
  if (err instanceof Error) {
    const match = /^\[(WASM_[A-Z0-9_]+)\]\s*/.exec(err.message);
    if (match?.[1] && !('code' in err)) {
      return Object.assign(err, { code: match[1] });
    }
    return err;
  }
  const msg = String(err);
  const match = /^\[(WASM_[A-Z0-9_]+)\]\s*/.exec(msg);
  return Object.assign(new Error(msg), match?.[1] ? { code: match[1] } : {});
}

/**
 * Wraps a raw wasm-bindgen `WorkbookEngine` with generation tracking and trap recovery so a trap
 * resets the WASM module cleanly and older-generation handles become safe no-ops on `free()`.
 */
function createGuardedEngineProxy(
  raw: WasmWorkbookEngineInstance,
  gen: number,
): WasmWorkbookEngineInstance {
  let inner: WasmWorkbookEngineInstance | null = raw;
  const methodCache = new Map<PropertyKey, (...args: unknown[]) => unknown>();

  return new Proxy(raw, {
    get(_target, prop) {
      if (prop === 'free') {
        return () => {
          const live = inner;
          inner = null;
          if (!live) return;
          if (gen === runtimeGeneration) {
            tryEditorWasmCleanup(() => live.free());
          } else {
            tryEditorWasmCleanup(() => {
              (live as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            });
          }
        };
      }
      const cached = methodCache.get(prop);
      if (cached) return cached;
      const val = Reflect.get(raw as object, prop);
      if (typeof val !== 'function') return val;
      const wrapped = (...args: unknown[]): unknown => {
        if (!inner || gen !== runtimeGeneration) {
          const stale = inner;
          inner = null;
          if (stale) {
            tryEditorWasmCleanup(() => {
              (stale as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            });
          }
          throw Object.assign(new Error('WASM engine was reset or freed.'), {
            code: 'WASM_NOT_INITIALIZED',
          });
        }
        try {
          return (val as (...a: unknown[]) => unknown).apply(inner, args);
        } catch (err) {
          throw wrapTrappableError(err);
        }
      };
      methodCache.set(prop, wrapped);
      return wrapped;
    },
  });
}

function applyLocalTimezoneAndClock(raw: WasmWorkbookEngineInstance): void {
  const rawOff = -new Date().getTimezoneOffset();
  raw.set_timezone_offset_minutes?.(rawOff === 0 ? 0 : rawOff);
  raw.set_clock_unix_ms?.(Date.now());
}

function createGuardedSessionProxy(
  raw: RawEditorLoadSession,
  gen: number,
  recalculateOnFinish = false,
): RawEditorLoadSession {
  let inner: RawEditorLoadSession | null = raw;
  const requireLive = (): RawEditorLoadSession => {
    if (!inner || gen !== runtimeGeneration) {
      inner = null;
      throw Object.assign(new Error('WASM load session was reset or freed.'), {
        code: 'WASM_NOT_INITIALIZED',
      });
    }
    return inner;
  };
  return {
    step(maxItems: number): boolean {
      try {
        return requireLive().step(maxItems);
      } catch (err) {
        throw wrapTrappableError(err);
      }
    },
    processed_bytes(): number {
      try {
        return requireLive().processed_bytes();
      } catch (err) {
        throw wrapTrappableError(err);
      }
    },
    total_bytes(): number {
      try {
        return requireLive().total_bytes();
      } catch (err) {
        throw wrapTrappableError(err);
      }
    },
    progress(): number {
      try {
        return requireLive().progress();
      } catch (err) {
        throw wrapTrappableError(err);
      }
    },
    phase(): string {
      try {
        return requireLive().phase();
      } catch (err) {
        throw wrapTrappableError(err);
      }
    },
    finish(): WasmWorkbookEngineInstance {
      const live = requireLive();
      inner = null;
      try {
        const finished = live.finish();
        applyLocalTimezoneAndClock(finished);
        if (recalculateOnFinish) {
          finished.recalculate();
        }
        return createGuardedEngineProxy(finished, gen);
      } catch (err) {
        throw wrapTrappableError(err);
      }
    },
    free(): void {
      const live = inner;
      inner = null;
      if (!live) return;
      if (gen === runtimeGeneration) {
        tryEditorWasmCleanup(() => live.free());
      } else {
        tryEditorWasmCleanup(() => {
          (live as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
        });
      }
    },
  };
}

/**
 * Initializes (or returns cached) full editor WASM binding (`WasmModuleBinding`).
 * Works identically in single-`<script>` IIFE (`import.meta.url === ""`) and ESM/Node.
 */
export function initEditorWasm(options: LoadEditorWasmOptions = {}): Promise<WasmModuleBinding> {
  if (cachedBinding !== null) {
    return Promise.resolve(cachedBinding);
  }
  if (pendingInit !== null) {
    return pendingInit;
  }

  const targetGen = runtimeGeneration;
  const run = (async (): Promise<WasmModuleBinding> => {
    const pkgLoader = options.pkgLoader ?? registeredPkgLoader;
    if (!pkgLoader) {
      throw new CodedEditorError('WASM_LOAD_FAILED', 'Editor WASM glue loader is not registered.');
    }
    const [pkg, wasmSource] = await Promise.all([pkgLoader(), resolveEditorWasmSource(options)]);
    cachedWasmSource = wasmSource;

    const initOut = await pkg.default({ module_or_path: wasmSource });
    if (targetGen !== runtimeGeneration) {
      return initEditorWasm(options);
    }
    activePkg = pkg;

    const GuardedWorkbookEngine: WasmModuleBinding['WorkbookEngine'] = Object.assign(
      function GuardedWorkbookEngineCtor(localeId: string): WasmWorkbookEngineInstance {
        if (targetGen !== runtimeGeneration) {
          throw Object.assign(new Error('WASM runtime was reset.'), {
            code: 'WASM_NOT_INITIALIZED',
          });
        }
        try {
          const raw = new pkg.WorkbookEngine(localeId);
          applyLocalTimezoneAndClock(raw);
          return createGuardedEngineProxy(raw, targetGen);
        } catch (err) {
          throw wrapTrappableError(err);
        }
      } as never,
      {
        load_bytes(bytes: Uint8Array, recalculate: boolean): WasmWorkbookEngineInstance {
          if (targetGen !== runtimeGeneration) {
            throw Object.assign(new Error('WASM runtime was reset.'), {
              code: 'WASM_NOT_INITIALIZED',
            });
          }
          try {
            const raw = pkg.WorkbookEngine.load_bytes(bytes, false);
            applyLocalTimezoneAndClock(raw);
            if (recalculate) {
              raw.recalculate();
            }
            return createGuardedEngineProxy(raw, targetGen);
          } catch (err) {
            throw wrapTrappableError(err);
          }
        },
        join_room(
          localeId: string,
          peerId: number,
          delta: Uint8Array,
          nowMs: number,
        ): WasmWorkbookEngineInstance {
          if (targetGen !== runtimeGeneration) {
            throw Object.assign(new Error('WASM runtime was reset.'), {
              code: 'WASM_NOT_INITIALIZED',
            });
          }
          try {
            return createGuardedEngineProxy(
              pkg.WorkbookEngine.join_room(localeId, peerId, delta, nowMs),
              targetGen,
            );
          } catch (err) {
            throw wrapTrappableError(err);
          }
        },
        supported_function_count: (): number => pkg.WorkbookEngine.supported_function_count(),
      },
    );

    const GuardedLoadSession = pkg.WorkbookLoadSession
      ? {
          start(bytes: Uint8Array, recalculate = false): RawEditorLoadSession {
            if (targetGen !== runtimeGeneration) {
              throw Object.assign(new Error('WASM runtime was reset.'), {
                code: 'WASM_NOT_INITIALIZED',
              });
            }
            try {
              return createGuardedSessionProxy(
                pkg.WorkbookLoadSession!.start(bytes, false),
                targetGen,
                recalculate,
              );
            } catch (err) {
              throw wrapTrappableError(err);
            }
          },
        }
      : undefined;

    const binding: WasmModuleBinding = Object.freeze({
      WorkbookEngine: GuardedWorkbookEngine,
      WorkbookLoadSession: GuardedLoadSession,
      memory: initOut.memory,
      isStale: () => targetGen !== runtimeGeneration,
    });
    cachedBinding = binding;
    return binding;
  })();

  pendingInit = run.catch((err) => {
    if (pendingInit === run) {
      pendingInit = null;
    }
    if (err instanceof CodedEditorError) throw err;
    throw new CodedEditorError(
      'WASM_LOAD_FAILED',
      err instanceof Error ? err.message : String(err),
      err,
    );
  });

  return pendingInit;
}

/**
 * Lazily loads the legacy `.xls` (OLE2 BIFF8/BIFF5) -> `.xlsx` converter ONLY when an `.xls`
 * file is opened (`0 B` downloaded on `.xlsx` startup).
 */
// hygiene-ignore: HYG-DUP-FUNC -- facade API công khai ủy quyền về lazyConvertXlsToXlsxShared trong @rspreadsheet/viewer/wasm-utils
export async function lazyConvertXlsToXlsx(
  ole2Bytes: Uint8Array,
  options: {
    readonly baseUrl?: string;
    readonly xlsLoaderUrl?: string;
    readonly xlsConverter?: (bytes: Uint8Array) => Promise<Uint8Array>;
  } = {},
): Promise<Uint8Array> {
  const base = resolveEditorAssetBaseUrl(options.baseUrl);
  const loaderUrl = options.xlsLoaderUrl
    ? resolveUrlAgainstPage(options.xlsLoaderUrl)
    : `${base}${XLS_LOADER_JS_NAME}`;
  return lazyConvertXlsToXlsxShared({
    ole2Bytes,
    loaderUrl,
    customConverter: options.xlsConverter,
    getCached: () => cachedXlsConverter,
    setCached: (fn) => {
      cachedXlsConverter = fn;
    },
    errors: {
      encrypted: (msg, cause) => new CodedEditorError('ENCRYPTED_FILE', msg, cause),
      corrupt: (msg, cause) => new CodedEditorError('CORRUPT_ZIP', msg, cause),
      budgetExceeded: (msg, cause) => new CodedEditorError('BUDGET_EXCEEDED', msg, cause),
      failed: (msg, cause) => new CodedEditorError('XLS_CONVERSION_FAILED', msg, cause),
    },
  });
}
