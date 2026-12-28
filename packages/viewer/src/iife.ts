/**
 * `@rspreadsheet/viewer` — Single-`<script>` IIFE Bundle Entry (`window.RSpreadsheetViewer`).
 *
 * Usage:
 * ```html
 * <script src="/lib/rspreadsheet-viewer.iife.js"></script>
 * <script>
 *   RSpreadsheetViewer.preview('#box', fileOrBlobOrUrl, { locale: 'zh-CN' });
 * </script>
 * ```
 * Captures `document.currentScript.src` synchronously at parse time to auto-resolve sibling
 * `rspreadsheet_viewer_bg.wasm.gz` (inflated via native `DecompressionStream('gzip')`) and
 * on-demand lazy `.xls` / uncached-formula loaders with ZERO configuration.
 * Licensed under MIT OR Apache-2.0.
 */

import * as viewerPkg from './pkg/rspreadsheet_viewer.js';
import {
  initViewerWasm,
  registerViewerPkgLoader,
  resetViewerWasmRuntime,
  setDefaultAssetBaseUrl,
} from './wasm-loader.js';
import { captureCurrentScriptBaseUrl } from './wasm-utils.js';
import { init, mount, preview } from './viewer.js';
import { createVue2Component, createVue3Component } from './vue-core.js';

// Capture script base URL synchronously before any async callbacks!
setDefaultAssetBaseUrl(captureCurrentScriptBaseUrl(/rspreadsheet[-_]?viewer/i));

registerViewerPkgLoader(() => Promise.resolve(viewerPkg));

const Vue2Component = createVue2Component(mount);

const api = {
  init,
  mount,
  preview,
  initWasm: initViewerWasm,
  resetWasmRuntime: resetViewerWasmRuntime,
  Vue2Component,
  createVue2Component: () => createVue2Component(mount),
  createVue3Component: (h: Parameters<typeof createVue3Component>[0]) =>
    createVue3Component(h, mount),
};

interface ViewerIifeGlobalScope {
  RSpreadsheetViewer?: typeof api;
  RSpreadsheetViewerVue2?: typeof Vue2Component;
}

const globalScope = globalThis as ViewerIifeGlobalScope;
globalScope.RSpreadsheetViewer = api;
globalScope.RSpreadsheetViewerVue2 = Vue2Component;

export default api;
