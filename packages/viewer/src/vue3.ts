/**
 * `@rspreadsheet/viewer/vue3` — Vue 3 Component wrapper (`RSpreadsheetViewerVue3`).
 * Runtime-only compatible (zero template compiler required). Supports `:src`, `:locale`,
 * `:theme`, `:zoom`, and emits `rendered`, `ready`, `error`, `sheetChange`.
 * Licensed under MIT OR Apache-2.0.
 */

import { h } from 'vue';
import { mount } from './index.js';
import { createVue3Component, type Vue3ViewerComponent } from './vue-core.js';

export const RSpreadsheetViewerVue3: Vue3ViewerComponent = createVue3Component(h, mount);
export { createVue3Component };
export type { Vue3ViewerComponent };
export default RSpreadsheetViewerVue3;
