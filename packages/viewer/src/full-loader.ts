/**
 * `@rspreadsheet/viewer` — Lazy-loaded full `@rspreadsheet/wasm` uncached-formula evaluator chunk.
 * Fetched ONLY when `ViewerEngine.has_uncached_formulas()` returns `true` (0 bytes on normal files).
 * Licensed under MIT OR Apache-2.0.
 */

import * as fullPkg from '../../wasm/dist/pkg/rspreadsheet_wasm.js';
import { fetchWasmBinary } from './wasm-loader.js';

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

let initPromise: Promise<void> | null = null;

async function ensureFullReady(): Promise<void> {
  if (!initPromise) {
    initPromise = (async () => {
      const base = new URL('./', import.meta.url).href;
      const bytes = await fetchWasmBinary(
        `${base}${FULL_WASM_GZ_NAME}`,
        `${base}${FULL_WASM_RAW_NAME}`,
      );
      await fullPkg.default({ module_or_path: bytes });
    })().catch((err) => {
      initPromise = null;
      throw err;
    });
  }
  return initPromise;
}

export async function recalculateXlsx(xlsxBytes: Uint8Array): Promise<Uint8Array> {
  await ensureFullReady();
  const engine = fullPkg.WorkbookEngine.load_bytes(xlsxBytes, false);
  try {
    const ext = engine as unknown as {
      set_timezone_offset_minutes?: (offset: number) => void;
      set_clock_unix_ms?: (ms: number) => void;
      recalculate(): number;
    };
    const rawOff = -new Date().getTimezoneOffset();
    ext.set_timezone_offset_minutes?.(rawOff === 0 ? 0 : rawOff);
    ext.set_clock_unix_ms?.(Date.now());
    ext.recalculate();
    return engine.save_xlsx();
  } finally {
    engine.free();
  }
}
