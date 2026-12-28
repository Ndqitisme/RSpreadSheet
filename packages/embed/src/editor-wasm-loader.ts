/**
 * `@rspreadsheet/embed` — IIFE-Safe Full Editor WASM Loader (`.wasm.gz` + `DecompressionStream`,
 * raw `.wasm` fallback, Trap Recovery via `__rspreadsheet_reset`, and Lazy `.xls` Loader).
 * Licensed under MIT OR Apache-2.0.
 */

import type { WasmModuleBinding, WasmWorkbookEngineInstance } from '@rspreadsheet/core';
import type { EditorErrorCode, EditorWasmBinaryInput } from './types.js';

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

const GZIP_MAGIC_0 = 0x1f;
const GZIP_MAGIC_1 = 0x8b;
const WASM_MAGIC = [0x00, 0x61, 0x73, 0x6d] as const;

export const MAX_EDITOR_INPUT_BYTES = 128 * 1024 * 1024;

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

function resolveUrlAgainstPage(rawUrl: string): string {
  const baseRef =
    (typeof document !== 'undefined' && document.baseURI) ||
    (typeof location !== 'undefined' && location.href) ||
    '';
  if (baseRef) {
    try {
      return new URL(rawUrl, baseRef).href;
    } catch {
      // fall through to rawUrl
    }
  }
  return rawUrl;
}

/** Resolves the asset base directory for sibling `.wasm.gz` and lazy `.xls` loader scripts. */
export function resolveEditorAssetBaseUrl(explicitBase?: string): string {
  if (explicitBase) {
    const withSlash = explicitBase.endsWith('/') ? explicitBase : `${explicitBase}/`;
    return resolveUrlAgainstPage(withSlash);
  }
  if (defaultBaseUrl) return defaultBaseUrl;
  if (typeof document !== 'undefined') {
    const cur = document.currentScript as HTMLScriptElement | null;
    if (cur?.src) {
      try {
        return new URL('./', cur.src).href;
      } catch {
        // ignore
      }
    }
    const scripts = document.scripts;
    for (let i = scripts.length - 1; i >= 0; i--) {
      const src = scripts[i]?.src;
      if (src && /rspreadsheet[-_]?editor/i.test(src)) {
        try {
          return new URL('./', src).href;
        } catch {
          // ignore
        }
      }
    }
  }
  if (typeof location !== 'undefined' && location.href) {
    try {
      return new URL('./', location.href).href;
    } catch {
      // ignore
    }
  }
  return '';
}

export function isGzipBytes(bytes: Uint8Array): boolean {
  return bytes.byteLength >= 2 && bytes[0] === GZIP_MAGIC_0 && bytes[1] === GZIP_MAGIC_1;
}

export function isWasmMagic(bytes: Uint8Array): boolean {
  return (
    bytes.byteLength >= 4 &&
    bytes[0] === WASM_MAGIC[0] &&
    bytes[1] === WASM_MAGIC[1] &&
    bytes[2] === WASM_MAGIC[2] &&
    bytes[3] === WASM_MAGIC[3]
  );
}

export async function inflateGzipBytes(gzBytes: Uint8Array): Promise<Uint8Array> {
  if (!isGzipBytes(gzBytes)) {
    return gzBytes;
  }
  if (typeof DecompressionStream === 'function') {
    const copy = new Uint8Array(gzBytes.byteLength);
    copy.set(gzBytes);
    const stream = new Blob([copy]).stream().pipeThrough(new DecompressionStream('gzip'));
    const ab = await new Response(stream).arrayBuffer();
    return new Uint8Array(ab);
  }
  if (typeof __RS_BROWSER_IIFE__ === 'undefined') {
    try {
      const zlibName = 'node:zlib';
      const zlib = (await import(/* @vite-ignore */ zlibName)) as {
        gunzipSync(buf: Uint8Array): Uint8Array;
      };
      return new Uint8Array(zlib.gunzipSync(gzBytes));
    } catch (err) {
      throw new CodedEditorError(
        'WASM_LOAD_FAILED',
        'DecompressionStream("gzip") is unavailable in this environment.',
        err,
      );
    }
  }
  throw new CodedEditorError(
    'WASM_LOAD_FAILED',
    'DecompressionStream("gzip") is unavailable in this browser.',
  );
}

async function readLocalFileUrl(url: URL): Promise<Uint8Array> {
  if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
    throw new CodedEditorError('WASM_LOAD_FAILED', 'file:// WASM URLs are unsupported in browser IIFE.');
  }
  const fsName = 'node:fs/promises';
  const fsMod = (await import(/* @vite-ignore */ fsName)) as {
    readFile(p: URL): Promise<Uint8Array>;
  };
  return new Uint8Array(await fsMod.readFile(url));
}

export async function fetchEditorWasmBinary(
  gzUrl: string | URL,
  rawFallbackUrl: string | URL | null,
  fetchImpl?: typeof fetch,
): Promise<Uint8Array> {
  const isNodeEnv = typeof (globalThis as Record<string, unknown>)['process'] !== 'undefined';
  const canDecompress = typeof DecompressionStream === 'function' || isNodeEnv;

  const tryFetch = async (target: string | URL): Promise<Uint8Array> => {
    const urlObj = target instanceof URL ? target : null;
    if (urlObj && urlObj.protocol === 'file:') {
      return readLocalFileUrl(urlObj);
    }
    if (typeof target === 'string' && target.startsWith('file:')) {
      return readLocalFileUrl(new URL(target));
    }
    const fetcher = fetchImpl ?? globalThis.fetch;
    if (typeof fetcher !== 'function') {
      throw new CodedEditorError('WASM_LOAD_FAILED', 'Fetch API is unavailable.');
    }
    const resp = await fetcher(String(target));
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} loading ${String(target)}`);
    }
    return new Uint8Array(await resp.arrayBuffer());
  };

  if (canDecompress) {
    try {
      const bytes = await tryFetch(gzUrl);
      if (isWasmMagic(bytes)) return bytes;
      if (isGzipBytes(bytes)) return await inflateGzipBytes(bytes);
      return bytes;
    } catch (gzErr) {
      if (!rawFallbackUrl) {
        throw new CodedEditorError(
          'WASM_LOAD_FAILED',
          `Failed to load editor WASM binary from ${String(gzUrl)}`,
          gzErr,
        );
      }
    }
  }

  if (rawFallbackUrl) {
    try {
      const rawBytes = await tryFetch(rawFallbackUrl);
      if (isGzipBytes(rawBytes)) return await inflateGzipBytes(rawBytes);
      return rawBytes;
    } catch (rawErr) {
      throw new CodedEditorError(
        'WASM_LOAD_FAILED',
        `Failed to load editor WASM binary from ${String(rawFallbackUrl)}`,
        rawErr,
      );
    }
  }

  throw new CodedEditorError('WASM_LOAD_FAILED', `Failed to resolve editor WASM ${String(gzUrl)}`);
}

async function resolveEditorWasmSource(
  options: LoadEditorWasmOptions,
): Promise<Uint8Array | WebAssembly.Module> {
  const input = options.wasmUrl;
  if (typeof WebAssembly !== 'undefined' && input instanceof WebAssembly.Module) {
    return input;
  }
  if (input instanceof Uint8Array) {
    return isGzipBytes(input) ? inflateGzipBytes(input) : input;
  }
  if (input instanceof ArrayBuffer) {
    const u8 = new Uint8Array(input);
    return isGzipBytes(u8) ? inflateGzipBytes(u8) : u8;
  }
  if (typeof input === 'string' || input instanceof URL) {
    const str = String(input);
    if (str.endsWith('.gz')) {
      return fetchEditorWasmBinary(input, str.slice(0, -3), options.fetch);
    }
    return fetchEditorWasmBinary(input, null, options.fetch);
  }
  if (cachedWasmSource !== null) {
    return cachedWasmSource;
  }
  const base = resolveEditorAssetBaseUrl(options.baseUrl);
  const gzUrl = `${base}${EDITOR_WASM_GZ_NAME}`;
  const rawUrl = `${base}${EDITOR_WASM_RAW_NAME}`;
  return fetchEditorWasmBinary(gzUrl, rawUrl, options.fetch);
}

/** Detects `WebAssembly.RuntimeError` (unreachable / OOB trap) that poisons WASM linear memory. */
export function isWasmTrapError(err: unknown): boolean {
  if (typeof WebAssembly !== 'undefined' && err instanceof WebAssembly.RuntimeError) {
    return true;
  }
  if (err && typeof err === 'object') {
    const code = (err as { code?: unknown }).code;
    if (code === 'WASM_RUNTIME_TRAP' || code === 'WASM_TRAPPED') return true;
  }
  if (err instanceof Error) {
    if (err.name === 'RuntimeError') return true;
    const msg = err.message.toLowerCase();
    if (
      msg.includes('unreachable') ||
      msg.includes('memory access out of bounds') ||
      msg.includes('null function or function signature mismatch')
    ) {
      return true;
    }
  }
  return false;
}

/**
 * Resets cached full-editor WASM runtime state after a trap so the next `initEditorWasm()` or
 * `load()` cleanly instantiates a brand-new `WebAssembly.Instance` & `Memory` inside an IIFE.
 */
export function resetEditorWasmRuntime(): void {
  runtimeGeneration += 1;
  try {
    activePkg?.__rspreadsheet_reset?.();
  } catch {
    // ignore reset errors
  }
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
            try {
              live.free();
            } catch {
              // ignore free error after trap
            }
          } else {
            try {
              (live as unknown as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            } catch {
              // ignore stale unregister error
            }
          }
        };
      }
      const cached = methodCache.get(prop);
      if (cached) return cached;
      const val = Reflect.get(raw as unknown as object, prop);
      if (typeof val !== 'function') return val;
      const wrapped = (...args: unknown[]): unknown => {
        if (!inner || gen !== runtimeGeneration) {
          const stale = inner;
          inner = null;
          if (stale) {
            try {
              (stale as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            } catch {
              // ignore stale unregister error
            }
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
        try {
          live.free();
        } catch {
          // ignore
        }
      } else {
        try {
          (live as unknown as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
        } catch {
          // ignore stale unregister error
        }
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

    const GuardedWorkbookEngine = function GuardedWorkbookEngine(
      this: unknown,
      localeId: string,
    ): WasmWorkbookEngineInstance {
      if (targetGen !== runtimeGeneration) {
        throw Object.assign(new Error('WASM runtime was reset.'), { code: 'WASM_NOT_INITIALIZED' });
      }
      try {
        const raw = new pkg.WorkbookEngine(localeId);
        applyLocalTimezoneAndClock(raw);
        return createGuardedEngineProxy(raw, targetGen);
      } catch (err) {
        throw wrapTrappableError(err);
      }
    } as unknown as WasmModuleBinding['WorkbookEngine'];

    GuardedWorkbookEngine.load_bytes = (
      bytes: Uint8Array,
      recalculate: boolean,
    ): WasmWorkbookEngineInstance => {
      if (targetGen !== runtimeGeneration) {
        throw Object.assign(new Error('WASM runtime was reset.'), { code: 'WASM_NOT_INITIALIZED' });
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
    };

    GuardedWorkbookEngine.join_room = (
      localeId: string,
      peerId: number,
      delta: Uint8Array,
      nowMs: number,
    ): WasmWorkbookEngineInstance => {
      if (targetGen !== runtimeGeneration) {
        throw Object.assign(new Error('WASM runtime was reset.'), { code: 'WASM_NOT_INITIALIZED' });
      }
      try {
        return createGuardedEngineProxy(
          pkg.WorkbookEngine.join_room(localeId, peerId, delta, nowMs),
          targetGen,
        );
      } catch (err) {
        throw wrapTrappableError(err);
      }
    };

    (GuardedWorkbookEngine as unknown as { supported_function_count?: () => number }).supported_function_count =
      (): number => pkg.WorkbookEngine.supported_function_count();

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
export async function lazyConvertXlsToXlsx(
  ole2Bytes: Uint8Array,
  options: {
    readonly baseUrl?: string;
    readonly xlsLoaderUrl?: string;
    readonly xlsConverter?: (bytes: Uint8Array) => Promise<Uint8Array>;
  } = {},
): Promise<Uint8Array> {
  if (options.xlsConverter) {
    return options.xlsConverter(ole2Bytes);
  }
  if (!cachedXlsConverter) {
    const base = resolveEditorAssetBaseUrl(options.baseUrl);
    const loaderUrl = options.xlsLoaderUrl
      ? resolveUrlAgainstPage(options.xlsLoaderUrl)
      : `${base}${XLS_LOADER_JS_NAME}`;
    try {
      const mod = (await import(/* @vite-ignore */ loaderUrl)) as {
        convertXlsToXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
      };
      if (typeof mod.convertXlsToXlsx === 'function') {
        cachedXlsConverter = mod.convertXlsToXlsx;
      }
    } catch (loadErr) {
      if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
        throw new CodedEditorError(
          'XLS_CONVERSION_FAILED',
          `Failed to lazy-load .xls converter from ${loaderUrl}`,
          loadErr,
        );
      }
      try {
        const pkgName = '@rspreadsheet/wasm-xls';
        const mod = (await import(/* @vite-ignore */ pkgName)) as {
          convertXlsToXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
        };
        if (typeof mod.convertXlsToXlsx === 'function') {
          cachedXlsConverter = mod.convertXlsToXlsx;
        }
      } catch (err) {
        throw new CodedEditorError(
          'XLS_CONVERSION_FAILED',
          `Failed to lazy-load .xls converter from ${loaderUrl}`,
          err,
        );
      }
    }
  }
  if (!cachedXlsConverter) {
    throw new CodedEditorError(
      'XLS_CONVERSION_FAILED',
      'Lazy .xls loader missing convertXlsToXlsx export.',
    );
  }
  try {
    return await cachedXlsConverter(ole2Bytes);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (msg.includes('XLS_ENCRYPTED')) {
      throw new CodedEditorError('ENCRYPTED_FILE', msg, err);
    }
    if (msg.includes('XLS_CORRUPTED')) {
      throw new CodedEditorError('CORRUPT_ZIP', msg, err);
    }
    if (msg.includes('XLS_CELL_LIMIT') || msg.includes('XLS_INPUT_TOO_LARGE')) {
      throw new CodedEditorError('BUDGET_EXCEEDED', msg, err);
    }
    throw new CodedEditorError('XLS_CONVERSION_FAILED', msg, err);
  }
}
