/**
 * `@rspreadsheet/viewer` — Viewer WASM Loader, `.wasm.gz` DecompressionStream Inflater,
 * Trap Recovery, Lazy `.xls` Loader, and Lazy Uncached-Formula Recalculator.
 * Licensed under MIT OR Apache-2.0.
 */

import type { DrawChart } from './charts-lite.js';
import type { WasmBinaryInput } from './types.js';
import { CodedViewerError } from './sniff.js';
import {
  dynamicImportRuntime,
  fetchWasmBinaryWithFallback,
  inflateGzipBytes as inflateGzipBytesShared,
  isGzipBytes,
  isWasmMagic,
  isWasmTrapError,
  lazyConvertXlsToXlsxShared,
  resolveScriptBaseUrl,
  resolveUrlAgainstPage,
  resolveWasmBinaryInput,
} from './wasm-utils.js';

export { isGzipBytes, isWasmMagic, isWasmTrapError };

declare const __RS_BROWSER_IIFE__: boolean | undefined;
declare const __RS_VIEWER_WASM_GZ__: string | undefined;
declare const __RS_VIEWER_WASM_RAW__: string | undefined;
declare const __RS_XLS_LOADER_JS__: string | undefined;
declare const __RS_FULL_LOADER_JS__: string | undefined;
declare const __RS_CHARTS_JS__: string | undefined;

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
const CHARTS_JS_NAME =
  typeof __RS_CHARTS_JS__ === 'string' && __RS_CHARTS_JS__.length > 0 ? __RS_CHARTS_JS__ : 'rspreadsheet-charts.js';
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
  ensure_grid?(sheet: number, rows: number, cols: number): boolean;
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
  chart_json?(sheet: number, id: number): string;
  format_values?(code: string, values: Float64Array): string[];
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
let defaultWasmGzUrl = '';
let defaultWasmRawUrl = '';
let registeredPkgLoader: (() => Promise<ViewerPkgGlue>) | null = null;
let lazyChunks: LazyChunks | null = null;

let viewerRuntimeGeneration = 0;
let cachedBinding: ViewerWasmBinding | null = null;
let pendingInit: Promise<ViewerWasmBinding> | null = null;
let activePkg: ViewerPkgGlue | null = null;

/** Registers the synchronously captured script base URL (called by IIFE/ESM entry at load time). */
export function setDefaultAssetBaseUrl(url: string): void {
  if (url) defaultBaseUrl = url;
}

/** Registers bundler-resolvable default `.wasm.gz` and `.wasm` asset URLs (Vite / Webpack / Rollup). */
export function setDefaultWasmAssetUrls(gzUrl: string, rawUrl: string): void {
  if (gzUrl) defaultWasmGzUrl = gzUrl;
  if (rawUrl) defaultWasmRawUrl = rawUrl;
}

/** The parts loaded on demand, when a bundler has packed them with the page. */
export interface LazyChunks {
  charts(): Promise<{ drawChart: DrawChart }>;
  xls(): Promise<{ convertXlsToXlsx(bytes: Uint8Array): Promise<Uint8Array> }>;
  full(): Promise<{ recalculateXlsx(bytes: Uint8Array): Promise<Uint8Array> }>;
}

/** Registers bundler-resolvable lazy chunks. A `baseUrl` or loader URL given by the page comes first. */
export function registerLazyChunks(chunks: LazyChunks): void {
  lazyChunks = chunks;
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
// hygiene-ignore: HYG-DUP-FUNC -- facade API công khai ủy quyền về inflateGzipBytes trong ./wasm-utils.js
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
  const useBundlerAssetUrls =
    !options.baseUrl && (defaultWasmGzUrl.length > 0 || defaultWasmRawUrl.length > 0);
  const base = useBundlerAssetUrls ? '' : resolveAssetBaseUrl(options.baseUrl);
  const defaultGzUrl =
    useBundlerAssetUrls && defaultWasmGzUrl
      ? defaultWasmGzUrl
      : `${base}${VIEWER_WASM_GZ_NAME}`;
  const defaultRawUrl =
    useBundlerAssetUrls && defaultWasmRawUrl
      ? defaultWasmRawUrl
      : `${base}${VIEWER_WASM_RAW_NAME}`;
  return resolveWasmBinaryInput({
    input: options.wasmUrl,
    defaultGzUrl,
    defaultRawUrl,
    fetchImpl: options.fetch,
    createError: viewerLoadError,
  });
}

/**
 * Resets cached WASM module state after a `WebAssembly.RuntimeError` trap so the very next
 * `load()` cleanly instantiates a fresh WebAssembly instance without reloading the page.
 */
function tryViewerWasmCleanup(cleanup: () => void): boolean {
  try {
    cleanup();
    return true;
  } catch {
    return false;
  }
}

export function resetViewerWasmRuntime(): void {
  viewerRuntimeGeneration += 1;
  tryViewerWasmCleanup(() => {
    activePkg?.__rspreadsheet_reset?.();
  });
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
            tryViewerWasmCleanup(() => live.free());
          } else {
            tryViewerWasmCleanup(() => {
              (live as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            });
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
            tryViewerWasmCleanup(() => {
              (stale as { __destroy_into_raw?: () => number }).__destroy_into_raw?.();
            });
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

let cachedXlsConverter: ((bytes: Uint8Array) => Promise<Uint8Array>) | null = null;
let cachedFullRecalculator: ((bytes: Uint8Array) => Promise<Uint8Array>) | null = null;

/**
 * Lazily loads the `.xls` (OLE2 BIFF8/BIFF5) -> `.xlsx` converter ONLY when an `.xls` file
 * is opened (0 bytes downloaded for standard `.xlsx` files).
 */
// hygiene-ignore: HYG-DUP-FUNC -- facade API công khai ủy quyền về lazyConvertXlsToXlsxShared trong ./wasm-utils.js
export async function lazyConvertXlsToXlsx(
  ole2Bytes: Uint8Array,
  options: {
    readonly baseUrl?: string;
    readonly xlsLoaderUrl?: string;
    readonly xlsConverter?: (bytes: Uint8Array) => Promise<Uint8Array>;
  } = {},
): Promise<Uint8Array> {
  const base = resolveAssetBaseUrl(options.baseUrl);
  const loaderUrl = options.xlsLoaderUrl
    ? resolveUrlAgainstPage(options.xlsLoaderUrl)
    : `${base}${XLS_LOADER_JS_NAME}`;
  return lazyConvertXlsToXlsxShared({
    ole2Bytes,
    loaderUrl,
    importLoader: options.baseUrl || options.xlsLoaderUrl ? undefined : lazyChunks?.xls,
    customConverter: options.xlsConverter,
    getCached: () => cachedXlsConverter,
    setCached: (fn) => {
      cachedXlsConverter = fn;
    },
    errors: {
      encrypted: (msg, cause) => new CodedViewerError('ENCRYPTED_FILE', msg, cause),
      corrupt: (msg, cause) => new CodedViewerError('CORRUPT_ZIP', msg, cause),
      budgetExceeded: (msg, cause) => new CodedViewerError('BUDGET_EXCEEDED', msg, cause),
      failed: (msg, cause) => new CodedViewerError('XLS_CONVERSION_FAILED', msg, cause),
    },
  });
}

/** Loads the chart painter, when the first chart comes into view. */
export async function lazyLoadChartPainter(options: { readonly baseUrl?: string; readonly chartsUrl?: string } = {}): Promise<DrawChart> {
  if (lazyChunks && !options.baseUrl && !options.chartsUrl) return (await lazyChunks.charts()).drawChart;
  const url = options.chartsUrl
    ? resolveUrlAgainstPage(options.chartsUrl)
    : `${resolveAssetBaseUrl(options.baseUrl)}${CHARTS_JS_NAME}`;
  const mod = (await dynamicImportRuntime([url])) as { drawChart: DrawChart };
  return mod.drawChart;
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
      const bundled = options.baseUrl || options.fullLoaderUrl ? undefined : lazyChunks?.full;
      const mod = (await (bundled ? bundled() : dynamicImportRuntime([loaderUrl]))) as {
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
        const mod = (await dynamicImportRuntime(['@rspreadsheet/', 'wasm'])) as {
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
