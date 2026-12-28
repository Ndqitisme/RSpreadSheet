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

export function resolveUrlAgainstPage(rawUrl: string): string {
  const baseRef =
    (typeof document !== 'undefined' && document.baseURI) ||
    (typeof location !== 'undefined' && location.href) ||
    '';
  if (baseRef) {
    try {
      return new URL(rawUrl, baseRef).href;
    } catch {
      // Fall through to rawUrl when baseURI is non-hierarchical (e.g. about:blank)
    }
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
      try {
        return new URL('./', cur.src).href;
      } catch {
        // Ignore non-URL script sources
      }
    }
    const scripts = document.scripts;
    for (let i = scripts.length - 1; i >= 0; i--) {
      const src = scripts[i]?.src;
      if (src && scriptSrcPattern.test(src)) {
        try {
          return new URL('./', src).href;
        } catch {
          // Ignore malformed sibling script src
        }
      }
    }
  }
  if (typeof location !== 'undefined' && location.href) {
    try {
      return new URL('./', location.href).href;
    } catch {
      // Ignore non-hierarchical location.href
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
      const zlibName = 'node:zlib';
      const zlib = (await import(/* @vite-ignore */ zlibName)) as {
        gunzipSync(buf: Uint8Array): Uint8Array;
      };
      return new Uint8Array(zlib.gunzipSync(gzBytes));
    } catch (err) {
      throw createError('DecompressionStream("gzip") is unavailable in this environment.', err);
    }
  }
  throw createError('DecompressionStream("gzip") is unavailable in this browser.');
}

export async function readLocalFileUrl(
  url: URL,
  createError: (message: string, cause?: unknown) => Error = (m) => new Error(m),
): Promise<Uint8Array> {
  if (typeof __RS_BROWSER_IIFE__ !== 'undefined') {
    throw createError('file:// WASM URLs are unsupported in browser IIFE.');
  }
  const fsName = 'node:fs/promises';
  const fsMod = (await import(/* @vite-ignore */ fsName)) as {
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
