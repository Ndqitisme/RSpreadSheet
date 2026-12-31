/**
 * `@rspreadsheet/viewer` — Lazy-loaded legacy `.xls` (OLE2 BIFF8/BIFF5) converter chunk.
 * Fetched ONLY when an OLE2 `.xls` file is opened (0 bytes on standard `.xlsx` startup).
 * Licensed under MIT OR Apache-2.0.
 */

import * as xlsPkg from '../../wasm-xls/dist/pkg/rspreadsheet_xls.js';
import { fetchWasmBinary, isWasmTrapError } from './wasm-loader.js';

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

interface ResettableWasmPkg {
  __rspreadsheet_reset?: () => void;
}

let initPromise: Promise<void> | null = null;
let wasmUrls: readonly [gz: string, raw: string] | null = null;

/** For a bundler, which renames the `.wasm` files. Without it they are next to this script. */
export function setWasmUrls(gzUrl: string, rawUrl: string): void {
  wasmUrls = [gzUrl, rawUrl];
}

function resetXlsRuntime(): void {
  initPromise = null;
  try {
    (xlsPkg as ResettableWasmPkg).__rspreadsheet_reset?.();
  } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- đặt lại trạng thái glue WASM .xls sau sự cố trap không được ném lỗi thứ cấp
    // Ignore post-trap reset error.
  }
}

async function ensureXlsReady(): Promise<void> {
  if (!initPromise) {
    const run = (async () => {
      const base = new URL('./', import.meta.url).href;
      const [gzUrl, rawUrl] = wasmUrls ?? [`${base}${XLS_WASM_GZ_NAME}`, `${base}${XLS_WASM_RAW_NAME}`];
      const bytes = await fetchWasmBinary(gzUrl, rawUrl);
      await xlsPkg.default({ module_or_path: bytes });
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

// hygiene-ignore: HYG-DUP-FUNC -- chunk nạp lười trình duyệt độc lập cho IIFE viewer không kéo gói Node/ESM @rspreadsheet/wasm-xls
export async function convertXlsToXlsx(ole2Bytes: Uint8Array): Promise<Uint8Array> {
  await ensureXlsReady();
  try {
    return xlsPkg.convert_xls_to_xlsx(ole2Bytes);
  } catch (err) {
    if (isWasmTrapError(err)) {
      resetXlsRuntime();
    }
    throw err;
  }
}
