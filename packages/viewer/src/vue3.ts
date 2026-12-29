/**
 * `@rspreadsheet/viewer/vue3` — Vue 3 Component wrapper (`RSpreadsheetViewerVue3`).
 * Runtime-only compatible (zero template compiler required). Supports `:src`, `:locale`,
 * `:theme`, `:zoom`, and emits `rendered`, `ready`, `error`, `sheetChange`.
 * Licensed under MIT OR Apache-2.0.
 */

import { defineComponent, h as vueH } from 'vue';
import { mount } from './index.js';
import {
  createVue3Component,
  type Vue3RenderH,
  type Vue3ViewerComponent,
  type Vue3ViewerDefinedComponent,
  type Vue3ViewerPublicInstance,
  type Vue3ViewerPublicProps,
} from './vue-core.js';

interface Vue3GlobalScope {
  Vue?: { h?: Vue3RenderH };
}

const hBridge: Vue3RenderH = (tag, props, children) => {
  const hFn =
    (typeof vueH === 'function' ? (vueH as Vue3RenderH) : null) ??
    (globalThis as Vue3GlobalScope).Vue?.h;
  if (typeof hFn !== 'function') {
    throw new Error(
      '@rspreadsheet/viewer/vue3 requires peer dependency "vue" (>= 3.0.0) to be installed.',
    );
  }
  return hFn(tag, props, children);
};

export const RSpreadsheetViewerVue3: Vue3ViewerDefinedComponent = defineComponent(
  createVue3Component(hBridge, mount),
);
export { createVue3Component };
export type {
  Vue3ViewerComponent,
  Vue3ViewerDefinedComponent,
  Vue3ViewerPublicInstance,
  Vue3ViewerPublicProps,
};
export default RSpreadsheetViewerVue3;
