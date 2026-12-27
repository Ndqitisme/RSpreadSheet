/**
 * `@rspreadsheet/viewer` — Lazy-loaded full `@rspreadsheet/wasm` uncached-formula evaluator chunk.
 * Fetched ONLY when `ViewerEngine.has_uncached_formulas()` returns `true` (0 bytes on normal files).
 * Licensed under MIT OR Apache-2.0.
 */

import * as fullPkg from '../../wasm/dist/pkg/rspreadsheet_wasm.js';
import { fetchWasmBinary } from './wasm-loader.js';

let initPromise: Promise<void> | null = null;

async function ensureFullReady(): Promise<void> {
  if (!initPromise) {
    initPromise = (async () => {
      const base = new URL('./', import.meta.url).href;
      const bytes = await fetchWasmBinary(
        `${base}rspreadsheet_wasm_bg.wasm.gz`,
        `${base}rspreadsheet_wasm_bg.wasm`,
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
  const engine = fullPkg.WorkbookEngine.load_bytes(xlsxBytes, true);
  try {
    return engine.save_xlsx();
  } finally {
    engine.free();
  }
}
