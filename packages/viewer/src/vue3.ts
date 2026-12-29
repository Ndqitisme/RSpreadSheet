/**
 * `@rspreadsheet/viewer/vue3` — Vue 3 Component wrapper (`RSpreadsheetViewerVue3`).
 * Runtime-only compatible (zero template compiler required). Supports `:src`, `:locale`,
 * `:theme`, `:zoom`, and emits `rendered`, `ready`, `error`, `sheetChange`.
 * Licensed under MIT OR Apache-2.0.
 */

import { mount } from './index.js';
import { createVue3Component, type Vue3RenderH, type Vue3ViewerComponent } from './vue-core.js';

interface Vue3GlobalScope {
  Vue?: { h?: Vue3RenderH };
}

let resolvedVueH: Vue3RenderH | null = null;
try {
  const vueMod = (await import('vue')) as { h?: Vue3RenderH };
  if (typeof vueMod.h === 'function') {
    resolvedVueH = vueMod.h;
  }
} catch { // hygiene-ignore: HYG-EMPTY-CATCH -- thăm dò peerDependency tùy chọn vue khi ứng dụng host có thể không cài đặt Vue
  // Optional peerDependency `vue` is not installed (e.g. React/Vanilla SSR entry scan).
}

const hBridge: Vue3RenderH = (tag, props, children) => {
  const hFn = resolvedVueH ?? (globalThis as Vue3GlobalScope).Vue?.h;
  if (typeof hFn !== 'function') {
    throw new Error(
      '@rspreadsheet/viewer/vue3 requires peer dependency "vue" (>= 3.0.0) to be installed.',
    );
  }
  return hFn(tag, props, children);
};

export const RSpreadsheetViewerVue3: Vue3ViewerComponent = createVue3Component(hBridge, mount);
export { createVue3Component };
export type { Vue3ViewerComponent };
export default RSpreadsheetViewerVue3;
