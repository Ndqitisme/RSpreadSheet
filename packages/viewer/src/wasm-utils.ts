/**
 * Shared low-level WASM asset URL resolution, gzip inflation, binary fetching, and trap detection
 * utilities reused by `@rspreadsheet/viewer` and `@rspreadsheet/embed`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

declare const __RS_BROWSER_IIFE__: boolean | undefined;

const GZIP_MAGIC_0 = 0x1f;
const GZIP_MAGIC_1 = 0x8b;
const WASM_MAGIC = [0x00, 0x61, 0x73, 0x6d] as const;

/**
 * Runtime-computed dynamic import helper that prevents esbuild/Vite/Rollup minifiers from
 * constant-folding optional Node-only or lazy peer specifiers into static browser import graphs
 * while remaining 100% CSP-compliant (no `eval` or `new Function`).
 */
// hygiene-ignore: HYG-DUP-FUNC -- gói lá zero-dependency độc lập không kéo chéo runtime @rspreadsheet/wasm
function dynamicImportRuntime(parts: readonly string[]): Promise<unknown> {
  let specifier = '';
  for (let i = 0; i < parts.length; i++) {
    specifier += parts[i];
  }
  return import(/* @vite-ignore */ specifier);
}

function tryResolveUrlHref(rawUrl: string, base?: string): string | null {
  try {
    return base !== undefined ? new URL(rawUrl, base).href : new URL(rawUrl).href;
  } catch {
    return null;
  }
}

export function resolveUrlAgainstPage(rawUrl: string): string {
  const baseRef =
    (typeof document !== 'undefined' && document.baseURI) ||
    (typeof location !== 'undefined' && location.href) ||
    '';
  if (baseRef) {
    const resolved = tryResolveUrlHref(rawUrl, baseRef);
    if (resolved !== null) return resolved;
  }
  return rawUrl;
}

/** Resolves a sibling asset base directory from an explicit option, cached default, or `<script>` tag. */
export function resolveScriptBaseUrl(
  explicitBase: string | undefined,
  defaultBaseUrl: string,
  scriptSrcPattern: RegExp,
): string {
  if (explicitBase) {
    const withSlash = explicitBase.endsWith('/') ? explicitBase : `${explicitBase}/`;
    return resolveUrlAgainstPage(withSlash);
  }
  if (defaultBaseUrl) return defaultBaseUrl;
  if (typeof document !== 'undefined') {
    const cur = document.currentScript as HTMLScriptElement | null;
    if (cur?.src) {
      const resolved = tryResolveUrlHref('./', cur.src);
      if (resolved !== null) return resolved;
    }
    const scripts = document.scripts;
    for (let i = scripts.length - 1; i >= 0; i--) {
      const src = scripts[i]?.src;
      if (src && scriptSrcPattern.test(src)) {
        const resolved = tryResolveUrlHref('./', src);
        if (resolved !== null) return resolved;
      }
    }
  }
  if (typeof location !== 'undefined' && location.href) {
    const resolved = tryResolveUrlHref('./', location.href);
    if (resolved !== null) return resolved;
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

/** Inflates gzip-compressed bytes via native `DecompressionStream('gzip')` (or Node `zlib` outside IIFE). */
export async function inflateGzipBytes(
  gzBytes: Uint8Array,
  createError: (message: string, cause?: unknown) => Error = (m) => new Error(m),
): Promise<Uint8Array> {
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
      const zlib = (await dynamicImportRuntime(['node:', 'zlib'])) as {
        gunzipSync(buf: Uint8Array): Uint8Array;
      };
      return new Uint8Array(zlib.gunzipSync(gzBytes));
    } catch (err) {
      throw createError('DecompressionStream("gzip") is unavailable in this environment.', err);
    }
  }
  throw createError('DecompressionStream("gzip") is unavailable in this browser.');
}

// hygiene-ignore: HYG-DUP-FUNC -- gói lá zero-dependency độc lập không kéo chéo runtime @rspreadsheet/wasm
export async function readLocalFileUrl(
  url: URL,
  createError: (message: string, cause?: unknown) => Error = (m) => new Error(m),
): Promise<Uint8Array> {
  if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
    throw createError('file:// WASM URLs are unsupported in browser IIFE.');
  }
  const fsMod = (await dynamicImportRuntime(['node:', 'fs/promises'])) as {
    readFile(p: URL): Promise<Uint8Array>;
  };
  return new Uint8Array(await fsMod.readFile(url));
}

/**
 * Fetches a `.wasm.gz` binary (inflating via `DecompressionStream('gzip')`) with transparent
 * fallback to raw `.wasm` when `.wasm.gz` is absent or `DecompressionStream` is unsupported.
 */
export async function fetchWasmBinaryWithFallback(
  gzUrl: string | URL,
  rawFallbackUrl: string | URL | null,
  fetchImpl: typeof fetch | undefined,
  createError: (message: string, cause?: unknown) => Error,
): Promise<Uint8Array> {
  const isNodeEnv = typeof (globalThis as Record<string, unknown>)['process'] !== 'undefined';
  const canDecompress = typeof DecompressionStream === 'function' || isNodeEnv;

  const tryFetch = async (target: string | URL): Promise<Uint8Array> => {
    const urlObj = target instanceof URL ? target : null;
    if (urlObj && urlObj.protocol === 'file:') {
      return readLocalFileUrl(urlObj, createError);
    }
    if (typeof target === 'string' && target.startsWith('file:')) {
      return readLocalFileUrl(new URL(target), createError);
    }
    const fetcher = fetchImpl ?? globalThis.fetch;
    if (typeof fetcher !== 'function') {
      throw createError('Fetch API is unavailable.');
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
      if (isGzipBytes(bytes)) return await inflateGzipBytes(bytes, createError);
      return bytes;
    } catch (gzErr) {
      if (!rawFallbackUrl) {
        throw createError(`Failed to load WASM binary from ${String(gzUrl)}`, gzErr);
      }
    }
  }

  if (rawFallbackUrl) {
    try {
      const rawBytes = await tryFetch(rawFallbackUrl);
      if (isGzipBytes(rawBytes)) return await inflateGzipBytes(rawBytes, createError);
      return rawBytes;
    } catch (rawErr) {
      throw createError(`Failed to load WASM binary from ${String(rawFallbackUrl)}`, rawErr);
    }
  }

  throw createError(`Failed to resolve WASM binary ${String(gzUrl)}`);
}

/**
 * Detects `WebAssembly.RuntimeError` (e.g. `unreachable` / OOB trap) which poisons a WASM
 * instance's linear memory / stack pointer and requires fresh re-instantiation.
 */
// hygiene-ignore: HYG-DUP-FUNC -- gói lá zero-dependency độc lập không kéo chéo runtime @rspreadsheet/wasm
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

/** Captures the base directory of the currently executing `<script>` synchronously at load time. */
export function captureCurrentScriptBaseUrl(scriptSrcPattern: RegExp): string {
  if (typeof document !== 'undefined') {
    const cur = document.currentScript as HTMLScriptElement | null;
    if (cur?.src) {
      const resolved = tryResolveUrlHref('./', cur.src);
      if (resolved !== null) return resolved;
    }
    const scripts = document.scripts;
    for (let i = scripts.length - 1; i >= 0; i--) {
      const src = scripts[i]?.src;
      if (src && scriptSrcPattern.test(src)) {
        const resolved = tryResolveUrlHref('./', src);
        if (resolved !== null) return resolved;
      }
    }
  }
  return '';
}

/** Resolves a CSS selector or HTMLElement mount container with a prefixed error message. */
export function resolveContainerElement(
  container: string | HTMLElement,
  productName: string,
): HTMLElement {
  if (typeof container === 'string') {
    const el = document.querySelector<HTMLElement>(container);
    if (!el) {
      throw new Error(`${productName}: container "${container}" not found.`);
    }
    return el;
  }
  if (!container || typeof container.appendChild !== 'function') {
    throw new Error(`${productName}: invalid container element.`);
  }
  return container;
}

/** Resolves a caller-supplied WASM binary input or fetches sibling `.wasm.gz` / `.wasm` assets. */
export async function resolveWasmBinaryInput(params: {
  readonly input: Uint8Array | ArrayBuffer | URL | string | WebAssembly.Module | undefined;
  readonly cached?: Uint8Array | WebAssembly.Module | null;
  readonly defaultGzUrl: string;
  readonly defaultRawUrl: string;
  readonly fetchImpl?: typeof fetch;
  readonly createError: (message: string, cause?: unknown) => Error;
}): Promise<Uint8Array | WebAssembly.Module> {
  const { input, cached, defaultGzUrl, defaultRawUrl, fetchImpl, createError } = params;
  if (typeof WebAssembly !== 'undefined' && input instanceof WebAssembly.Module) {
    return input;
  }
  if (input instanceof Uint8Array) {
    return isGzipBytes(input) ? inflateGzipBytes(input, createError) : input;
  }
  if (input instanceof ArrayBuffer) {
    const u8 = new Uint8Array(input);
    return isGzipBytes(u8) ? inflateGzipBytes(u8, createError) : u8;
  }
  if (typeof input === 'string' || input instanceof URL) {
    const str = String(input);
    if (str.endsWith('.gz')) {
      return fetchWasmBinaryWithFallback(input, str.slice(0, -3), fetchImpl, createError);
    }
    return fetchWasmBinaryWithFallback(input, null, fetchImpl, createError);
  }
  if (cached != null) {
    return cached;
  }
  return fetchWasmBinaryWithFallback(defaultGzUrl, defaultRawUrl, fetchImpl, createError);
}

export interface LazyXlsConversionErrorFactory {
  readonly encrypted: (msg: string, cause?: unknown) => Error;
  readonly corrupt: (msg: string, cause?: unknown) => Error;
  readonly budgetExceeded: (msg: string, cause?: unknown) => Error;
  readonly failed: (msg: string, cause?: unknown) => Error;
}

/**
 * Shared lazy `.xls` -> `.xlsx` converter loader reused by `@rspreadsheet/viewer` and
 * `@rspreadsheet/embed` (`0 B` downloaded on `.xlsx` startup).
 */
export async function lazyConvertXlsToXlsxShared(params: {
  readonly ole2Bytes: Uint8Array;
  readonly loaderUrl: string;
  readonly customConverter?: (bytes: Uint8Array) => Promise<Uint8Array>;
  readonly getCached: () => ((bytes: Uint8Array) => Promise<Uint8Array>) | null;
  readonly setCached: (fn: (bytes: Uint8Array) => Promise<Uint8Array>) => void;
  readonly errors: LazyXlsConversionErrorFactory;
}): Promise<Uint8Array> {
  const { ole2Bytes, loaderUrl, customConverter, getCached, setCached, errors } = params;
  if (customConverter) {
    return customConverter(ole2Bytes);
  }
  let converter = getCached();
  if (!converter) {
    try {
      const mod = (await import(/* @vite-ignore */ loaderUrl)) as {
        convertXlsToXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
      };
      if (typeof mod.convertXlsToXlsx === 'function') {
        converter = mod.convertXlsToXlsx;
        setCached(converter);
      }
    } catch (loadErr) {
      if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
        throw errors.failed(`Failed to lazy-load .xls converter from ${loaderUrl}`, loadErr);
      }
      try {
        const mod = (await dynamicImportRuntime(['@rspreadsheet/', 'wasm-xls'])) as {
          convertXlsToXlsx?: (bytes: Uint8Array) => Promise<Uint8Array>;
        };
        if (typeof mod.convertXlsToXlsx === 'function') {
          converter = mod.convertXlsToXlsx;
          setCached(converter);
        }
      } catch (err) {
        throw errors.failed(`Failed to lazy-load .xls converter from ${loaderUrl}`, err);
      }
    }
  }
  if (!converter) {
    throw errors.failed('Lazy .xls loader missing convertXlsToXlsx export.');
  }
  try {
    return await converter(ole2Bytes);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (msg.includes('XLS_ENCRYPTED')) {
      throw errors.encrypted(msg, err);
    }
    if (msg.includes('XLS_CORRUPTED')) {
      throw errors.corrupt(msg, err);
    }
    if (msg.includes('XLS_CELL_LIMIT') || msg.includes('XLS_INPUT_TOO_LARGE')) {
      throw errors.budgetExceeded(msg, err);
    }
    throw errors.failed(msg, err);
  }
}
