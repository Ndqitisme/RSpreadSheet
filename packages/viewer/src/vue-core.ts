/**
 * `@rspreadsheet/viewer` — Framework-agnostic Vue 2.7 & Vue 3 component option factories.
 * Keeps zero hard dependency on `vue` so it runs cleanly in Vue 2.7 CDN, Vue 2.7 bundlers,
 * Vue 3 runtime-only bundlers, Vue 3 CDN, and Node unit tests.
 * Licensed under MIT OR Apache-2.0.
 */

import type {
  ViewerError,
  ViewerInstance,
  ViewerLocale,
  ViewerOptions,
  ViewerReadyPayload,
  ViewerSource,
  ViewerTheme,
} from './types.js';

export type ViewerMountFn = (
  container: string | HTMLElement,
  options?: ViewerOptions,
) => ViewerInstance;

interface ViewerGlobalScope {
  RSpreadsheetViewer?: { mount?: ViewerMountFn };
  RSpreadsheetViewerVue2?: unknown;
  RSpreadsheetViewerVue3?: unknown;
  Vue?: { h?: Vue3RenderH };
}

/** Resolves `globalThis.RSpreadsheetViewer.mount` for single-`<script>` Vue IIFE wrappers. */
export function resolveGlobalViewerMount(wrapperName: string): ViewerMountFn {
  const g = globalThis as ViewerGlobalScope;
  if (!g.RSpreadsheetViewer?.mount) {
    throw new Error(
      `${wrapperName} requires rspreadsheet-viewer.iife.js to be loaded first.`,
    );
  }
  return g.RSpreadsheetViewer.mount;
}

export interface VueComponentContext {
  $refs: Record<string, HTMLElement | undefined>;
  $emit(event: string, ...args: unknown[]): void;
  src?: ViewerSource | null;
  locale?: ViewerLocale;
  theme?: ViewerTheme;
  zoom?: number;
  wasmUrl?: ViewerOptions['wasmUrl'];
  options?: ViewerOptions;
  _rsvInstance?: ViewerInstance | null;
  _rsvLoad(src: ViewerSource | null | undefined): Promise<void>;
}

const SHARED_PROPS = {
  src: {
    type: [String, Object, ArrayBuffer, Uint8Array] as unknown,
    default: null,
  },
  locale: {
    type: String,
    default: 'vi-VN',
  },
  theme: {
    type: String,
    default: 'light',
  },
  zoom: {
    type: Number,
    default: 1,
  },
  wasmUrl: {
    type: [String, Object] as unknown,
    default: undefined,
  },
  options: {
    type: Object,
    default: undefined,
  },
};

function mountViewerOnVueInstance(vm: VueComponentContext, mountFn: ViewerMountFn): void {
  const host = vm.$refs['host'];
  if (!host) return;
  const mergedOptions: ViewerOptions = {
    ...(vm.options ?? {}),
    locale: vm.locale ?? vm.options?.locale ?? 'vi-VN',
    theme: (vm.theme ?? vm.options?.theme ?? 'light') as ViewerTheme,
    zoom: typeof vm.zoom === 'number' ? vm.zoom : (vm.options?.zoom ?? 1),
    wasmUrl: vm.wasmUrl ?? vm.options?.wasmUrl,
    onReady: (payload: ViewerReadyPayload) => {
      vm.options?.onReady?.(payload);
      vm.$emit('rendered', payload);
      vm.$emit('ready', payload);
    },
    onError: (err: ViewerError) => {
      vm.options?.onError?.(err);
      vm.$emit('error', err);
    },
    onSheetChange: (payload) => {
      vm.options?.onSheetChange?.(payload);
      vm.$emit('sheet-change', payload);
      vm.$emit('sheetChange', payload);
    },
  };
  vm._rsvInstance = mountFn(host, mergedOptions);
  if (vm.src !== null && vm.src !== undefined && vm.src !== '') {
    void vm._rsvLoad(vm.src);
  }
}

function unmountViewerOnVueInstance(vm: VueComponentContext): void {
  vm._rsvInstance?.destroy();
  vm._rsvInstance = null;
}

const SHARED_WATCH = {
  src(this: VueComponentContext, next: ViewerSource | null | undefined) {
    if (next !== null && next !== undefined && next !== '') {
      void this._rsvLoad(next);
    }
  },
  locale(this: VueComponentContext, next: ViewerLocale) {
    this._rsvInstance?.setLocale(next);
  },
  theme(this: VueComponentContext, next: ViewerTheme) {
    this._rsvInstance?.setTheme(next);
  },
  zoom(this: VueComponentContext, next: number) {
    if (typeof next === 'number') this._rsvInstance?.setZoom(next);
  },
};

const SHARED_METHODS = {
  async _rsvLoad(this: VueComponentContext, source: ViewerSource | null | undefined): Promise<void> {
    if (!this._rsvInstance || source === null || source === undefined || source === '') return;
    try {
      await this._rsvInstance.load(source);
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- lỗi nạp tệp đã được phát qua sự kiện error của component khi khởi tạo
      // Already emitted via `error` event listener on mount.
    }
  },
  getViewer(this: VueComponentContext): ViewerInstance | null {
    return this._rsvInstance ?? null;
  },
  selectSheet(this: VueComponentContext, index: number): void {
    this._rsvInstance?.selectSheet(index);
  },
  openFind(this: VueComponentContext): void {
    this._rsvInstance?.openFind();
  },
  copySelection(this: VueComponentContext): Promise<boolean> {
    return this._rsvInstance?.copySelection() ?? Promise.resolve(false);
  },
};

export interface Vue2ViewerComponent {
  readonly name: string;
  readonly props: typeof SHARED_PROPS;
  mounted(this: VueComponentContext): void;
  beforeDestroy(this: VueComponentContext): void;
  readonly watch: typeof SHARED_WATCH;
  readonly methods: typeof SHARED_METHODS;
  render(
    h: (
      tag: string,
      data?: Record<string, unknown>,
      children?: unknown,
    ) => unknown,
  ): unknown;
  install(Vue: { component(name: string, comp: unknown): void }): void;
}

/** Creates a Vue 2.7 component definition (runtime-only compatible via `render(h)`). */
export function createVue2Component(mountFn: ViewerMountFn): Vue2ViewerComponent {
  const component: Vue2ViewerComponent = {
    name: 'RSpreadsheetViewer',
    props: SHARED_PROPS,
    mounted(this: VueComponentContext) {
      mountViewerOnVueInstance(this, mountFn);
    },
    beforeDestroy(this: VueComponentContext) {
      unmountViewerOnVueInstance(this);
    },
    watch: SHARED_WATCH,
    methods: SHARED_METHODS,
    render(h) {
      return h('div', {
        ref: 'host',
        staticClass: 'rspreadsheet-viewer-vue-host',
        style: { width: '100%', height: '100%' },
      });
    },
    install(Vue) {
      Vue.component('RSpreadsheetViewer', component);
      Vue.component('r-spreadsheet-viewer', component);
    },
  };
  return component;
}

export type Vue3RenderH = (
  tag: string,
  props?: Record<string, unknown> | null,
  children?: unknown,
) => unknown;

export interface Vue3ViewerComponent {
  readonly name: string;
  readonly props: typeof SHARED_PROPS;
  readonly emits: readonly string[];
  mounted(this: VueComponentContext): void;
  beforeUnmount(this: VueComponentContext): void;
  readonly watch: typeof SHARED_WATCH;
  readonly methods: typeof SHARED_METHODS;
  render(): unknown;
  install(app: { component(name: string, comp: unknown): unknown }): void;
}

/** Creates a Vue 3 component definition (runtime-only compatible via Vue 3 `h`). */
export function createVue3Component(
  hFn: Vue3RenderH,
  mountFn: ViewerMountFn,
): Vue3ViewerComponent {
  const component: Vue3ViewerComponent = {
    name: 'RSpreadsheetViewer',
    props: SHARED_PROPS,
    emits: ['rendered', 'ready', 'error', 'sheet-change', 'sheetChange'],
    mounted(this: VueComponentContext) {
      mountViewerOnVueInstance(this, mountFn);
    },
    beforeUnmount(this: VueComponentContext) {
      unmountViewerOnVueInstance(this);
    },
    watch: SHARED_WATCH,
    methods: SHARED_METHODS,
    render() {
      return hFn('div', {
        ref: 'host',
        class: 'rspreadsheet-viewer-vue-host',
        style: { width: '100%', height: '100%' },
      });
    },
    install(app) {
      app.component('RSpreadsheetViewer', component);
      app.component('r-spreadsheet-viewer', component);
    },
  };
  return component;
}
