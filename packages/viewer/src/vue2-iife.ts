/**
 * `@rspreadsheet/viewer` — Single-`<script>` Vue 2.7 global component (`window.RSpreadsheetViewerVue2`).
 * Load after `rspreadsheet-viewer.iife.js` (or alongside Vue 2.7).
 * Licensed under MIT OR Apache-2.0.
 */

import { createVue2Component, resolveGlobalViewerMount } from './vue-core.js';

interface Vue2GlobalScope {
  RSpreadsheetViewerVue2?: unknown;
}

const RSpreadsheetViewerVue2 = createVue2Component((container, opts) =>
  resolveGlobalViewerMount('RSpreadsheetViewerVue2')(container, opts),
);

(globalThis as Vue2GlobalScope).RSpreadsheetViewerVue2 = RSpreadsheetViewerVue2;

export default RSpreadsheetViewerVue2;
