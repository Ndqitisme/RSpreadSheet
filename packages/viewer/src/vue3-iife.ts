/**
 * `@rspreadsheet/viewer` — Single-`<script>` Vue 3 global component (`window.RSpreadsheetViewerVue3`).
 * Load after `vue.global.js` and `rspreadsheet-viewer.iife.js`.
 * Licensed under MIT OR Apache-2.0.
 */

import { createVue3Component, resolveGlobalViewerMount, type Vue3RenderH } from './vue-core.js';

interface Vue3GlobalScope {
  Vue?: { h?: Vue3RenderH };
  RSpreadsheetViewerVue3?: unknown;
}

const hBridge: Vue3RenderH = (tag, props, children) => {
  const g = globalThis as Vue3GlobalScope;
  if (!g.Vue?.h) {
    throw new Error('RSpreadsheetViewerVue3 requires global Vue 3 (window.Vue.h).');
  }
  return g.Vue.h(tag, props, children);
};

const RSpreadsheetViewerVue3 = createVue3Component(hBridge, (container, opts) =>
  resolveGlobalViewerMount('RSpreadsheetViewerVue3')(container, opts),
);

(globalThis as Vue3GlobalScope).RSpreadsheetViewerVue3 = RSpreadsheetViewerVue3;

export default RSpreadsheetViewerVue3;
