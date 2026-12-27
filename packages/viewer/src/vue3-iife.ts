/**
 * `@rspreadsheet/viewer` — Single-`<script>` Vue 3 global component (`window.RSpreadsheetViewerVue3`).
 * Load after `vue.global.js` and `rspreadsheet-viewer.iife.js`.
 * Licensed under MIT OR Apache-2.0.
 */

import { createVue3Component, type ViewerMountFn, type Vue3RenderH } from './vue-core.js';

function resolveGlobalMount(): ViewerMountFn {
  const g = globalThis as unknown as {
    RSpreadsheetViewer?: { mount?: ViewerMountFn };
  };
  if (!g.RSpreadsheetViewer?.mount) {
    throw new Error(
      'RSpreadsheetViewerVue3 requires rspreadsheet-viewer.iife.js to be loaded first.',
    );
  }
  return g.RSpreadsheetViewer.mount;
}

const hBridge: Vue3RenderH = (tag, props, children) => {
  const g = globalThis as unknown as { Vue?: { h?: Vue3RenderH } };
  if (!g.Vue?.h) {
    throw new Error('RSpreadsheetViewerVue3 requires global Vue 3 (window.Vue.h).');
  }
  return g.Vue.h(tag, props, children);
};

const RSpreadsheetViewerVue3 = createVue3Component(hBridge, (container, opts) =>
  resolveGlobalMount()(container, opts),
);

(globalThis as unknown as Record<string, unknown>)['RSpreadsheetViewerVue3'] =
  RSpreadsheetViewerVue3;

export default RSpreadsheetViewerVue3;
