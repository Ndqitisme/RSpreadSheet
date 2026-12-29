/**
 * `@rspreadsheet/viewer` — ESM Entry Point.
 * Licensed under MIT OR Apache-2.0.
 */

import * as viewerPkg from './pkg/rspreadsheet_viewer.js';
import {
  registerViewerPkgLoader,
  setDefaultAssetBaseUrl,
} from './wasm-loader.js';

try {
  if (typeof import.meta !== 'undefined' && import.meta.url) {
    setDefaultAssetBaseUrl(new URL('./', import.meta.url).href);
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
