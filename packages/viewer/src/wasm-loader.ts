/**
 * `@rspreadsheet/viewer` — Viewer WASM Loader, `.wasm.gz` DecompressionStream Inflater,
 * Trap Recovery, Lazy `.xls` Loader, and Lazy Uncached-Formula Recalculator.
 * Licensed under MIT OR Apache-2.0.
 */

import type { WasmBinaryInput } from './types.js';
import { CodedViewerError } from './sniff.js';

declare const __RS_BROWSER_IIFE__: boolean | undefined;
declare const __RS_VIEWER_WASM_GZ__: string | undefined;
declare const __RS_VIEWER_WASM_RAW__: string | undefined;
declare const __RS_XLS_LOADER_JS__: string | undefined;
declare const __RS_FULL_LOADER_JS__: string | undefined;

const VIEWER_WASM_GZ_NAME =
  typeof __RS_VIEWER_WASM_GZ__ === 'string' && __RS_VIEWER_WASM_GZ__.length > 0
    ? __RS_VIEWER_WASM_GZ__
    : 'rspreadsheet_viewer_bg.wasm.gz';
const VIEWER_WASM_RAW_NAME =
  typeof __RS_VIEWER_WASM_RAW__ === 'string' && __RS_VIEWER_WASM_RAW__.length > 0
    ? __RS_VIEWER_WASM_RAW__
    : 'rspreadsheet_viewer_bg.wasm';
const XLS_LOADER_JS_NAME =
  typeof __RS_XLS_LOADER_JS__ === 'string' && __RS_XLS_LOADER_JS__.length > 0
    ? __RS_XLS_LOADER_JS__
    : 'rspreadsheet-xls-loader.js';
const FULL_LOADER_JS_NAME =
  typeof __RS_FULL_LOADER_JS__ === 'string' && __RS_FULL_LOADER_JS__.length > 0
    ? __RS_FULL_LOADER_JS__
    : 'rspreadsheet-full-loader.js';

export interface RawViewerEngine {
  load_xlsx(bytes: Uint8Array): void;
  has_uncached_formulas(): boolean;
  sheet_count(): number;
  active_sheet_index(): number;
  list_sheets_json(): string;
  set_locale(localeId: string): void;
  get_locale(): string;
  set_dark_mode(dark: boolean): void;
  set_theme_tokens(darkMode: boolean, cellBack: number, cellText: number, gridLine: number): void;
  set_selection(active: Uint32Array, primary: Uint32Array): void;
  set_find_matches(cells: Uint32Array, current: number): void;
  render_viewport(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
    dpr: number,
    zoom: number,
  ): number;
  render_buffer_ptr(): number;
  visible_axis_layout(
    sheet: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
  ): Float64Array;
  sheet_metrics_json(sheet: number): string;
  hit_test(
    sheet: number,
    xPx: number,
    yPx: number,
    scrollX: number,
    scrollY: number,
    vw: number,
    vh: number,
  ): Int32Array;
  cell_rect(sheet: number, row: number, col: number): Float64Array;
  merged_region_at(sheet: number, row: number, col: number): Uint32Array;
  get_cell_display(sheet: number, row: number, col: number): string;
  copy_range_tsv_html(sheet: number, r1: number, c1: number, r2: number, c2: number): string;
  find_matches_json(sheet: number, query: string, matchCase: boolean): string;
  get_sheet_drawings_json(sheet: number): string;
  get_media_bytes(mediaId: number): Uint8Array | undefined;
  set_timezone_offset_minutes?(offsetMinutes: number): void;
  get_timezone_offset_minutes?(): number;
  set_clock_unix_ms?(nowMs: number): void;
  free(): void;
}

export interface ViewerWasmBinding {
  readonly ViewerEngine: new (localeId: string) => RawViewerEngine;
  readonly memory: WebAssembly.Memory;
  readonly isStale?: () => boolean;
}

export interface ViewerPkgGlue {
  default(
    moduleOrPath?: { module_or_path: BufferSource | WebAssembly.Module | Response | URL | string },
  ): Promise<{ readonly memory: WebAssembly.Memory }>;
  readonly ViewerEngine: new (localeId: string) => RawViewerEngine;
  readonly __rspreadsheet_reset?: () => void;
}

export interface LoadViewerWasmOptions {
  readonly wasmUrl?: WasmBinaryInput;
  readonly baseUrl?: string;
  readonly fetch?: typeof fetch;
  /** Optional injected glue module (set by build entry or tests). */
  readonly pkgLoader?: () => Promise<ViewerPkgGlue>;
}

const GZIP_MAGIC_0 = 0x1f;
const GZIP_MAGIC_1 = 0x8b;
const WASM_MAGIC = [0x00, 0x61, 0x73, 0x6d] as const;

let defaultBaseUrl = '';
let registeredPkgLoader: (() => Promise<ViewerPkgGlue>) | null = null;

let viewerRuntimeGeneration = 0;
let cachedBinding: ViewerWasmBinding | null = null;
let pendingInit: Promise<ViewerWasmBinding> | null = null;
let activePkg: ViewerPkgGlue | null = null;

function resolveUrlAgainstPage(rawUrl: string): string {
  const baseRef =
    (typeof document !== 'undefined' && document.baseURI) ||
    (typeof location !== 'undefined' && location.href) ||
    '';
  if (baseRef) {
    try {
      return new URL(rawUrl, baseRef).href;
    } catch {
      // fall through
    }
  }
  return rawUrl;
}

/** Registers the synchronously captured script base URL (called by IIFE/ESM entry at load time). */
export function setDefaultAssetBaseUrl(url: string): void {
  if (url) defaultBaseUrl = url;
}

/** Registers the viewer WASM JS glue provider (inlined in IIFE or relative import in ESM). */
export function registerViewerPkgLoader(loader: () => Promise<ViewerPkgGlue>): void {
  registeredPkgLoader = loader;
}

/** Resolves the asset base directory for sibling `.wasm.gz` and lazy loader scripts. */
export function resolveAssetBaseUrl(explicitBase?: string): string {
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
      if (src && /rspreadsheet[-_]?viewer/i.test(src)) {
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

/** Inflates gzip-compressed bytes using native `DecompressionStream('gzip')` (or Node `zlib`). */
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
  // Node.js test/SSR fallback when DecompressionStream is unavailable
  if (typeof __RS_BROWSER_IIFE__ === 'undefined') {
    try {
      const zlibName = 'node:zlib';
      const zlib = (await import(/* @vite-ignore */ zlibName)) as {
        gunzipSync(buf: Uint8Array): Uint8Array;
      };
      return new Uint8Array(zlib.gunzipSync(gzBytes));
    } catch (err) {
      throw new CodedViewerError(
        'WASM_LOAD_FAILED',
        'DecompressionStream("gzip") is unavailable in this environment.',
        err,
      );
    }
  }
  throw new CodedViewerError(
    'WASM_LOAD_FAILED',
    'DecompressionStream("gzip") is unavailable in this browser.',
  );
}

async function readLocalFileUrl(url: URL): Promise<Uint8Array> {
  if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
    throw new CodedViewerError('WASM_LOAD_FAILED', 'file:// WASM URLs are unsupported in browser IIFE.');
  }
  const fsName = 'node:fs/promises';
  const fsMod = (await import(/* @vite-ignore */ fsName)) as {
    readFile(p: URL): Promise<Uint8Array>;
  };
  return new Uint8Array(await fsMod.readFile(url));
}

/**
 * Fetches a `.wasm.gz` binary (automatically inflating via `DecompressionStream('gzip')`)
 * with transparent fallback to raw `.wasm` when `.wasm.gz` is absent or `DecompressionStream`
 * is unsupported. Handles servers that already transparently decompress `.wasm.gz`!
 */
export async function fetchWasmBinary(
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
      throw new CodedViewerError('WASM_LOAD_FAILED', 'Fetch API is unavailable.');
    }
    const resp = await fetcher(String(target));
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} loading ${String(target)}`);
    }
    const bytes = new Uint8Array(await resp.arrayBuffer());
    return bytes;
  };

  if (canDecompress) {
    try {
      const bytes = await tryFetch(gzUrl);
      if (isWasmMagic(bytes)) return bytes;
      if (isGzipBytes(bytes)) return await inflateGzipBytes(bytes);
      return bytes;
    } catch (gzErr) {
      if (!rawFallbackUrl) {
        throw new CodedViewerError(
          'WASM_LOAD_FAILED',
          `Failed to load WASM binary from ${String(gzUrl)}`,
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
      throw new CodedViewerError(
        'WASM_LOAD_FAILED',
        `Failed to load WASM binary from ${String(rawFallbackUrl)}`,
        rawErr,
      );
    }
  }

  throw new CodedViewerError('WASM_LOAD_FAILED', `Failed to resolve WASM binary ${String(gzUrl)}`);
}

async function resolveWasmModuleSource(
  options: LoadViewerWasmOptions,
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
      return fetchWasmBinary(input, str.slice(0, -3), options.fetch);
    }
    return fetchWasmBinary(input, null, options.fetch);
  }

  const base = resolveAssetBaseUrl(options.baseUrl);
  const gzUrl = `${base}${VIEWER_WASM_GZ_NAME}`;
  const rawUrl = `${base}${VIEWER_WASM_RAW_NAME}`;
  return fetchWasmBinary(gzUrl, rawUrl, options.fetch);
}

/**
 * Detects `WebAssembly.RuntimeError` (e.g. `unreachable` / OOB trap) which poisons a WASM
 * instance's linear memory / stack pointer and requires fresh re-instantiation.
 */
export function isWasmTrapError(err: unknown): boolean {
  if (typeof WebAssembly !== 'undefined' && err instanceof WebAssembly.RuntimeError) {
    return true;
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
 * Resets cached WASM module state after a `WebAssembly.RuntimeError` trap so the very next
 * `load()` cleanly instantiates a fresh WebAssembly instance without reloading the page.
 */
export function resetViewerWasmRuntime(): void {
  viewerRuntimeGeneration += 1;
  try {
    activePkg?.__rspreadsheet_reset?.();
  } catch {
    // ignore
  }
  activePkg = null;
  cachedBinding = null;
  pendingInit = null;
}

function createGuardedViewerEngineProxy(
  raw: RawViewerEngine,
  gen: number,
): RawViewerEngine {
  let inner: RawViewerEngine | null = raw;
  const methodCache = new Map<PropertyKey, (...args: unknown[]) => unknown>();

  return new Proxy(raw, {
    get(_target, prop) {
      if (prop === 'free') {
        return () => {
          const live = inner;
          inner = null;
          if (!live) return;
          if (gen === viewerRuntimeGeneration) {
            try {
              live.free();
            } catch {
              // ignore free error after trap
            }
          } else {
            try {
              (live as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            } catch {
              // ignore stale FinalizationRegistry unregister error
            }
          }
        };
      }
      const cached = methodCache.get(prop);
      if (cached) return cached;
      const val = Reflect.get(raw, prop);
      if (typeof val !== 'function') return val;
      const wrapped = (...args: unknown[]): unknown => {
        if (!inner || gen !== viewerRuntimeGeneration) {
          const stale = inner;
          inner = null;
          if (stale) {
            try {
              (stale as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            } catch {
              // ignore stale FinalizationRegistry unregister error
            }
          }
          throw Object.assign(new Error('Viewer WASM engine was reset or freed.'), {
            code: 'WASM_NOT_INITIALIZED',
          });
        }
        return (val as (...a: unknown[]) => unknown).apply(inner, args);
      };
      methodCache.set(prop, wrapped);
      return wrapped;
    },
  });
}

/** Initializes (or returns cached) ultra-light `ViewerEngine` WASM binding. */
export function initViewerWasm(options: LoadViewerWasmOptions = {}): Promise<ViewerWasmBinding> {
  if (cachedBinding !== null) {
    return Promise.resolve(cachedBinding);
  }
  if (pendingInit !== null) {
    return pendingInit;
  }

  const targetGen = viewerRuntimeGeneration;
  const run = (async (): Promise<ViewerWasmBinding> => {
    const pkgLoader = options.pkgLoader ?? registeredPkgLoader;
    if (!pkgLoader) {
      throw new CodedViewerError(
        'WASM_LOAD_FAILED',
        'Viewer WASM glue loader is not registered.',
      );
    }
    const [pkg, wasmSource] = await Promise.all([pkgLoader(), resolveWasmModuleSource(options)]);
    const initOut = await pkg.default({ module_or_path: wasmSource });
    if (targetGen !== viewerRuntimeGeneration) {
      return initViewerWasm(options);
    }
    activePkg = pkg;
    const GuardedViewerEngine = new Proxy(pkg.ViewerEngine, {
      construct(Target, args, newTarget) {
        if (targetGen !== viewerRuntimeGeneration) {
          throw Object.assign(new Error('Viewer WASM runtime was reset.'), {
            code: 'WASM_NOT_INITIALIZED',
          });
        }
        const raw = Reflect.construct(Target, args, newTarget) as RawViewerEngine;
        return createGuardedViewerEngineProxy(raw, targetGen);
      },
    });
    const binding: ViewerWasmBinding = Object.freeze({
      ViewerEngine: GuardedViewerEngine,
      memory: initOut.memory,
      isStale: () => targetGen !== viewerRuntimeGeneration,
    });
    cachedBinding = binding;
    return binding;
  })();

  const wrappedRun = run.catch((err) => {
    if (pendingInit === wrappedRun) {
      pendingInit = null;
    }
    if (err instanceof CodedViewerError) throw err;
    throw new CodedViewerError(
      'WASM_LOAD_FAILED',
      err instanceof Error ? err.message : String(err),
      err,
    );
  });
  pendingInit = wrappedRun;

  return wrappedRun;
}

/* ============================================================================
 * Lazy Loaders: Legacy `.xls` (OLE2) & Uncached Formula Recalculation
 * ============================================================================ */

let cachedXlsConverter: ((bytes: Uint8Array) => Promise<Uint8Array>) | null = null;
let cachedFullRecalculator: ((bytes: Uint8Array) => Promise<Uint8Array>) | null = null;

/**
 * Lazily loads the `.xls` (OLE2 BIFF8/BIFF5) -> `.xlsx` converter ONLY when an `.xls` file
 * is opened (0 bytes downloaded for standard `.xlsx` files).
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
    const base = resolveAssetBaseUrl(options.baseUrl);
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
        throw new CodedViewerError(
          'XLS_CONVERSION_FAILED',
          `Failed to lazy-load .xls converter from ${loaderUrl}`,
          loadErr,
        );
      }
      // Fallback for ESM/Node environments with workspace package `@rspreadsheet/wasm-xls`
      try {
        const pkgName = '@rspreadsheet/wasm-xls';
        const mod = (await import(/* @vite-ignore */ pkgName)) as {
          convertXlsToXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
        };
        if (typeof mod.convertXlsToXlsx === 'function') {
          cachedXlsConverter = mod.convertXlsToXlsx;
        }
      } catch (err) {
        throw new CodedViewerError(
          'XLS_CONVERSION_FAILED',
          `Failed to lazy-load .xls converter from ${loaderUrl}`,
          err,
        );
      }
    }
  }
  if (!cachedXlsConverter) {
    throw new CodedViewerError('XLS_CONVERSION_FAILED', 'Lazy .xls loader missing convertXlsToXlsx export.');
  }
  try {
    return await cachedXlsConverter(ole2Bytes);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (msg.includes('XLS_ENCRYPTED')) {
      throw new CodedViewerError('ENCRYPTED_FILE', msg, err);
    }
    if (msg.includes('XLS_CORRUPTED')) {
      throw new CodedViewerError('CORRUPT_ZIP', msg, err);
    }
    if (msg.includes('XLS_CELL_LIMIT') || msg.includes('XLS_INPUT_TOO_LARGE')) {
      throw new CodedViewerError('BUDGET_EXCEEDED', msg, err);
    }
    throw new CodedViewerError('XLS_CONVERSION_FAILED', msg, err);
  }
}

/**
 * Lazily loads the full `@rspreadsheet/wasm` calculation engine ONLY when `has_uncached_formulas()`
 * is `true`, evaluates all uncached formulas, saves the evaluated `.xlsx` with populated `<v>`
 * caches, and frees the temporary full engine immediately.
 */
export async function lazyRecalculateUncachedXlsx(
  xlsxBytes: Uint8Array,
  options: {
    readonly baseUrl?: string;
    readonly fullLoaderUrl?: string;
    readonly recalculateXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
  } = {},
): Promise<Uint8Array> {
  if (options.recalculateXlsx) {
    return options.recalculateXlsx(xlsxBytes);
  }
  if (!cachedFullRecalculator) {
    const base = resolveAssetBaseUrl(options.baseUrl);
    const loaderUrl = options.fullLoaderUrl
      ? resolveUrlAgainstPage(options.fullLoaderUrl)
      : `${base}${FULL_LOADER_JS_NAME}`;
    try {
      const mod = (await import(/* @vite-ignore */ loaderUrl)) as {
        recalculateXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
      };
      if (typeof mod.recalculateXlsx === 'function') {
        cachedFullRecalculator = mod.recalculateXlsx;
      }
    } catch {
      if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
        // Non-fatal: if full engine isn't deployed alongside viewer, keep rendering cached values.
        return xlsxBytes;
      }
      // Fallback for ESM/Node environments with workspace package `@rspreadsheet/wasm`
      try {
        const pkgName = '@rspreadsheet/wasm';
        const mod = (await import(/* @vite-ignore */ pkgName)) as {
          initWasm: () => Promise<{
            WorkbookEngine: {
              load_bytes(bytes: Uint8Array, recalc: boolean): {
                set_timezone_offset_minutes?(offset: number): void;
                set_clock_unix_ms?(ms: number): void;
                recalculate(): number;
                save_xlsx(): Uint8Array;
                free(): void;
              };
            };
          }>;
        };
        cachedFullRecalculator = async (bytes: Uint8Array): Promise<Uint8Array> => {
          const binding = await mod.initWasm();
          const full = binding.WorkbookEngine.load_bytes(bytes, false);
          try {
            const rawOff = -new Date().getTimezoneOffset();
            full.set_timezone_offset_minutes?.(rawOff === 0 ? 0 : rawOff);
            full.set_clock_unix_ms?.(Date.now());
            full.recalculate();
            return full.save_xlsx();
          } finally {
            full.free();
          }
        };
      } catch {
        // Non-fatal: if full engine isn't deployed alongside viewer, keep rendering cached values.
        return xlsxBytes;
      }
    }
  }
  if (!cachedFullRecalculator) return xlsxBytes;
  return cachedFullRecalculator(xlsxBytes);
}
