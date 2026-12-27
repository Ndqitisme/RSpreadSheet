/**
 * `@rspreadsheet/viewer` — Single-`<script>` Vue 2.7 global component (`window.RSpreadsheetViewerVue2`).
 * Load after `rspreadsheet-viewer.iife.js` (or alongside Vue 2.7).
 * Licensed under MIT OR Apache-2.0.
 */

import { createVue2Component, type ViewerMountFn } from './vue-core.js';

function resolveGlobalMount(): ViewerMountFn {
  const g = globalThis as unknown as {
    RSpreadsheetViewer?: { mount?: ViewerMountFn };
  };
  if (!g.RSpreadsheetViewer?.mount) {
    throw new Error(
      'RSpreadsheetViewerVue2 requires rspreadsheet-viewer.iife.js to be loaded first.',
    );
  }
  return g.RSpreadsheetViewer.mount;
}

const RSpreadsheetViewerVue2 = createVue2Component((container, opts) =>
  resolveGlobalMount()(container, opts),
);

(globalThis as unknown as Record<string, unknown>)['RSpreadsheetViewerVue2'] =
  RSpreadsheetViewerVue2;

export default RSpreadsheetViewerVue2;
