/**
 * `@rspreadsheet/viewer` — Lazy-loaded full `@rspreadsheet/wasm` uncached-formula evaluator chunk.
 * Fetched ONLY when `ViewerEngine.has_uncached_formulas()` returns `true` (0 bytes on normal files).
 * Licensed under MIT OR Apache-2.0.
 */

import * as fullPkg from '../../wasm/dist/pkg/rspreadsheet_wasm.js';
import { fetchWasmBinary, isWasmTrapError } from './wasm-loader.js';

declare const __RS_FULL_WASM_GZ__: string | undefined;
declare const __RS_FULL_WASM_RAW__: string | undefined;

const FULL_WASM_GZ_NAME =
  typeof __RS_FULL_WASM_GZ__ === 'string' && __RS_FULL_WASM_GZ__.length > 0
    ? __RS_FULL_WASM_GZ__
    : 'rspreadsheet_wasm_bg.wasm.gz';
const FULL_WASM_RAW_NAME =
  typeof __RS_FULL_WASM_RAW__ === 'string' && __RS_FULL_WASM_RAW__.length > 0
    ? __RS_FULL_WASM_RAW__
    : 'rspreadsheet_wasm_bg.wasm';

interface ResettableWasmPkg {
  __rspreadsheet_reset?: () => void;
}

let initPromise: Promise<void> | null = null;
let wasmUrls: readonly [gz: string, raw: string] | null = null;

/** For a bundler, which renames the `.wasm` files. Without it they are next to this script. */
export function setWasmUrls(gzUrl: string, rawUrl: string): void {
  wasmUrls = [gzUrl, rawUrl];
}

function resetFullRuntime(): void {
  initPromise = null;
  try {
    (fullPkg as ResettableWasmPkg).__rspreadsheet_reset?.();
  } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- đặt lại trạng thái glue WASM sau sự cố trap không được ném lỗi thứ cấp
    // Ignore post-trap reset error.
  }
}

async function ensureFullReady(): Promise<void> {
  if (!initPromise) {
    const run = (async () => {
      const base = new URL('./', import.meta.url).href;
      const [gzUrl, rawUrl] = wasmUrls ?? [`${base}${FULL_WASM_GZ_NAME}`, `${base}${FULL_WASM_RAW_NAME}`];
      const bytes = await fetchWasmBinary(gzUrl, rawUrl);
      await fullPkg.default({ module_or_path: bytes });
    })().catch((err) => {
      if (initPromise === run) {
        initPromise = null;
      }
      throw err;
    });
    initPromise = run;
  }
  return initPromise;
}

export async function recalculateXlsx(xlsxBytes: Uint8Array): Promise<Uint8Array> {
  await ensureFullReady();
  let engine: ReturnType<typeof fullPkg.WorkbookEngine.load_bytes> | null = null;
  let trapped = false;
  try {
    engine = fullPkg.WorkbookEngine.load_bytes(xlsxBytes, false);
    const ext = engine as {
      set_timezone_offset_minutes?: (offset: number) => void;
      set_clock_unix_ms?: (ms: number) => void;
      recalculate(): number;
    };
    const rawOff = -new Date().getTimezoneOffset();
    ext.set_timezone_offset_minutes?.(rawOff === 0 ? 0 : rawOff);
    ext.set_clock_unix_ms?.(Date.now());
    ext.recalculate();
    return engine.save_xlsx();
  } catch (err) {
    if (isWasmTrapError(err)) {
      trapped = true;
      resetFullRuntime();
    }
    throw err;
  } finally {
    if (engine && !trapped) {
      try {
        engine.free();
      } catch (freeErr) {
        if (isWasmTrapError(freeErr)) {
          resetFullRuntime();
        }
      }
    }
  }
}
