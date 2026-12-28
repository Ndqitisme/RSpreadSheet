/**
 * `@rspreadsheet/viewer` — Viewer WASM Loader, `.wasm.gz` DecompressionStream Inflater,
 * Trap Recovery, Lazy `.xls` Loader, and Lazy Uncached-Formula Recalculator.
 * Licensed under MIT OR Apache-2.0.
 */

import type { WasmBinaryInput } from './types.js';
import { CodedViewerError } from './sniff.js';
import {
  fetchWasmBinaryWithFallback,
  inflateGzipBytes as inflateGzipBytesShared,
  isGzipBytes,
  isWasmMagic,
  isWasmTrapError,
  resolveScriptBaseUrl,
  resolveUrlAgainstPage,
} from './wasm-utils.js';

export { isGzipBytes, isWasmMagic, isWasmTrapError };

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

let defaultBaseUrl = '';
let registeredPkgLoader: (() => Promise<ViewerPkgGlue>) | null = null;

let viewerRuntimeGeneration = 0;
let cachedBinding: ViewerWasmBinding | null = null;
let pendingInit: Promise<ViewerWasmBinding> | null = null;
let activePkg: ViewerPkgGlue | null = null;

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
  return resolveScriptBaseUrl(explicitBase, defaultBaseUrl, /rspreadsheet[-_]?viewer/i);
}

const viewerLoadError = (msg: string, cause?: unknown): CodedViewerError =>
  new CodedViewerError('WASM_LOAD_FAILED', msg, cause);

/** Inflates gzip-compressed bytes using native `DecompressionStream('gzip')` (or Node `zlib`). */
export function inflateGzipBytes(gzBytes: Uint8Array): Promise<Uint8Array> {
  return inflateGzipBytesShared(gzBytes, viewerLoadError);
}

/**
 * Fetches a `.wasm.gz` binary (automatically inflating via `DecompressionStream('gzip')`)
 * with transparent fallback to raw `.wasm` when `.wasm.gz` is absent or `DecompressionStream`
 * is unsupported. Handles servers that already transparently decompress `.wasm.gz`!
 */
export function fetchWasmBinary(
  gzUrl: string | URL,
  rawFallbackUrl: string | URL | null,
  fetchImpl?: typeof fetch,
): Promise<Uint8Array> {
  return fetchWasmBinaryWithFallback(gzUrl, rawFallbackUrl, fetchImpl, viewerLoadError);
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
