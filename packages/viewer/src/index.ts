/**
 * `@rspreadsheet/viewer` — ESM Entry Point.
 * Licensed under MIT OR Apache-2.0.
 */

import * as viewerPkg from './pkg/rspreadsheet_viewer.js';
import {
  registerLazyChunks,
  registerViewerPkgLoader,
  setDefaultAssetBaseUrl,
  setDefaultWasmAssetUrls,
} from './wasm-loader.js';

/** Vite's development server moves this module out of the package, away from the other files. */
function assetHref(url: URL): string {
  url.pathname = url.pathname.replace('/node_modules/.vite/deps/', '/node_modules/@rspreadsheet/viewer/dist/');
  return url.href;
}

try {
  const metaUrl = typeof import.meta !== 'undefined' ? import.meta.url : '';
  if (metaUrl) {
    setDefaultAssetBaseUrl(new URL('./', metaUrl).href);
    // Bundlers include a file only when its name is written out in `new URL()` or `import()`.
    setDefaultWasmAssetUrls(
      assetHref(new URL('./rspreadsheet_viewer_bg.wasm.gz', import.meta.url)),
      assetHref(new URL('./rspreadsheet_viewer_bg.wasm', import.meta.url)),
    );
    const xlsGz = assetHref(new URL('./rspreadsheet_xls_bg.wasm.gz', import.meta.url));
    const xlsRaw = assetHref(new URL('./rspreadsheet_xls_bg.wasm', import.meta.url));
    const fullGz = assetHref(new URL('./rspreadsheet_wasm_bg.wasm.gz', import.meta.url));
    const fullRaw = assetHref(new URL('./rspreadsheet_wasm_bg.wasm', import.meta.url));
    registerLazyChunks({
      charts: () => import('./rspreadsheet-charts.js'),
      xls: async () => {
        const chunk = await import('./rspreadsheet-xls-loader.js');
        chunk.setWasmUrls(xlsGz, xlsRaw);
        return chunk;
      },
      full: async () => {
        const chunk = await import('./rspreadsheet-full-loader.js');
        chunk.setWasmUrls(fullGz, fullRaw);
        return chunk;
      },
    });
  }
} catch { // hygiene-ignore: HYG-EMPTY-CATCH -- một số bộ nạp module nhúng không cung cấp import.meta.url dạng URL hợp lệ
  // Resolved lazily via resolveScriptBaseUrl.
}

registerViewerPkgLoader(() => Promise.resolve(viewerPkg));

export { init, mount, preview } from './viewer.js';
export {
  initViewerWasm,
  resetViewerWasmRuntime,
  resolveAssetBaseUrl,
  isWasmTrapError,
} from './wasm-loader.js';
export {
  OLE2_MAGIC,
  isOle2Magic,
  isZipMagic,
  hasOle2EncryptedMarker,
  sniffSpreadsheetBytes,
  normalizeViewerSource,
  CodedViewerError,
} from './sniff.js';
export { getViewerStrings, resolveViewerLocale } from './i18n.js';
export { writeClipboardPayload, writeClipboardSyncFallback } from './clipboard-http.js';
export { createVue2Component, createVue3Component } from './vue-core.js';
export type {
  ViewerLocale,
  ViewerTheme,
  ViewerSource,
  ViewerErrorCode,
  ViewerError,
  SheetInfo,
  SheetMetrics,
  SheetDrawingCrop,
  SheetDrawingShape,
  SheetDrawingItem,
  FindMatch,
  ViewerReadyPayload,
  SheetChangePayload,
  ViewerEventMap,
  WasmBinaryInput,
  ViewerInitOptions,
  ViewerOptions,
  ViewerInstance,
} from './types.js';
