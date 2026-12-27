/**
 * `@rspreadsheet/viewer` — Lazy-loaded legacy `.xls` (OLE2 BIFF8/BIFF5) converter chunk.
 * Fetched ONLY when an OLE2 `.xls` file is opened (0 bytes on standard `.xlsx` startup).
 * Licensed under MIT OR Apache-2.0.
 */

import * as xlsPkg from '../../wasm-xls/dist/pkg/rspreadsheet_xls.js';
import { fetchWasmBinary } from './wasm-loader.js';

declare const __RS_XLS_WASM_GZ__: string | undefined;
declare const __RS_XLS_WASM_RAW__: string | undefined;

const XLS_WASM_GZ_NAME =
  typeof __RS_XLS_WASM_GZ__ === 'string' && __RS_XLS_WASM_GZ__.length > 0
    ? __RS_XLS_WASM_GZ__
    : 'rspreadsheet_xls_bg.wasm.gz';
const XLS_WASM_RAW_NAME =
  typeof __RS_XLS_WASM_RAW__ === 'string' && __RS_XLS_WASM_RAW__.length > 0
    ? __RS_XLS_WASM_RAW__
    : 'rspreadsheet_xls_bg.wasm';

let initPromise: Promise<void> | null = null;

async function ensureXlsReady(): Promise<void> {
  if (!initPromise) {
    initPromise = (async () => {
      const base = new URL('./', import.meta.url).href;
      const bytes = await fetchWasmBinary(
        `${base}${XLS_WASM_GZ_NAME}`,
        `${base}${XLS_WASM_RAW_NAME}`,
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
