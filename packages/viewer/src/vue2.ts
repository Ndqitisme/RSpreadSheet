/**
 * `@rspreadsheet/viewer/vue2` — Vue 2.7 Component wrapper (`RSpreadsheetViewerVue2`).
 * Supports `:src` (ArrayBuffer | Uint8Array | Blob | File | URL), `:locale`, `:theme`, `:zoom`,
 * and emits `rendered`, `ready`, `error`, and `sheet-change`.
 * Licensed under MIT OR Apache-2.0.
 */

import { mount } from './index.js';
import { createVue2Component, type Vue2ViewerComponent } from './vue-core.js';

export const RSpreadsheetViewerVue2: Vue2ViewerComponent = createVue2Component(mount);
export { createVue2Component };
export type { Vue2ViewerComponent };
export default RSpreadsheetViewerVue2;
