/**
 * `@rspreadsheet/viewer` — Lazy-loaded legacy `.xls` (OLE2 BIFF8/BIFF5) converter chunk.
 * Fetched ONLY when an OLE2 `.xls` file is opened (0 bytes on standard `.xlsx` startup).
 * Licensed under MIT OR Apache-2.0.
 */

import * as xlsPkg from '../../wasm-xls/dist/pkg/rspreadsheet_xls.js';
import { fetchWasmBinary } from './wasm-loader.js';

let initPromise: Promise<void> | null = null;

async function ensureXlsReady(): Promise<void> {
  if (!initPromise) {
    initPromise = (async () => {
      const base = new URL('./', import.meta.url).href;
      const bytes = await fetchWasmBinary(
        `${base}rspreadsheet_xls_bg.wasm.gz`,
        `${base}rspreadsheet_xls_bg.wasm`,
      );
      await xlsPkg.default({ module_or_path: bytes });
    })().catch((err) => {
      initPromise = null;
      throw err;
    });
  }
  return initPromise;
}

export async function convertXlsToXlsx(ole2Bytes: Uint8Array): Promise<Uint8Array> {
  await ensureXlsReady();
  return xlsPkg.convert_xls_to_xlsx(ole2Bytes);
}
