/**
 * `@rspreadsheet/viewer` — Framework-agnostic Vue 2.7 & Vue 3 component option factories.
 * Keeps zero hard dependency on `vue` so it runs cleanly in Vue 2.7 CDN, Vue 2.7 bundlers,
 * Vue 3 runtime-only bundlers, Vue 3 CDN, and Node unit tests.
 * Licensed under MIT OR Apache-2.0.
 */

import { resolveViewerLocale } from './i18n.js';
import type {
  SheetChangePayload,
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

export type ViewerVuePropType<T> =
  | { new (...args: never[]): T & object }
  | { (): T }
  | ReadonlyArray<{ new (...args: never[]): T & object } | { (): T }>;

const SHARED_PROPS = {
  src: {
    type: [String, Object, ArrayBuffer, Uint8Array] as ViewerVuePropType<ViewerSource | null>,
    default: null as ViewerSource | null,
  },
  locale: {
    type: String as ViewerVuePropType<ViewerLocale | undefined>,
    default: undefined as ViewerLocale | undefined,
  },
  theme: {
    type: String as ViewerVuePropType<ViewerTheme | undefined>,
    default: undefined as ViewerTheme | undefined,
  },
  zoom: {
    type: Number as ViewerVuePropType<number | undefined>,
    default: undefined as number | undefined,
  },
  wasmUrl: {
    type: [String, Object] as ViewerVuePropType<ViewerOptions['wasmUrl']>,
    default: undefined as ViewerOptions['wasmUrl'],
  },
  options: {
    type: Object as ViewerVuePropType<ViewerOptions | undefined>,
    default: undefined as ViewerOptions | undefined,
  },
};

const VUE3_EMITS = ['rendered', 'ready', 'error', 'sheet-change', 'sheetChange'] as const;

function mountViewerOnVueInstance(vm: VueComponentContext, mountFn: ViewerMountFn): void {
  const host = vm.$refs['host'];
  if (!host) return;
  const mergedOptions: ViewerOptions = {
    ...(vm.options ?? {}),
    locale: vm.locale ?? vm.options?.locale,
    theme: vm.theme ?? vm.options?.theme,
    zoom: vm.zoom ?? vm.options?.zoom,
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
  locale(this: VueComponentContext, next: ViewerLocale | undefined) {
    this._rsvInstance?.setLocale(resolveViewerLocale(next ?? this.options?.locale));
  },
  theme(this: VueComponentContext, next: ViewerTheme | undefined) {
    this._rsvInstance?.setTheme(next ?? this.options?.theme ?? 'light');
  },
  zoom(this: VueComponentContext, next: number | undefined) {
    this._rsvInstance?.setZoom(next ?? this.options?.zoom ?? 1);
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

export interface Vue3ViewerPublicProps {
  src?: ViewerSource | null;
  locale?: ViewerLocale;
  theme?: ViewerTheme;
  zoom?: number;
  wasmUrl?: ViewerOptions['wasmUrl'];
  options?: ViewerOptions;
  onRendered?: (payload: ViewerReadyPayload) => void;
  onReady?: (payload: ViewerReadyPayload) => void;
  onError?: (err: ViewerError) => void;
  'onSheet-change'?: (payload: SheetChangePayload) => void;
  onSheetChange?: (payload: SheetChangePayload) => void;
  [key: string]: unknown;
}

export interface Vue3ViewerPublicInstance {
  readonly $props: Vue3ViewerPublicProps;
  $emit: {
    (event: 'rendered' | 'ready', payload: ViewerReadyPayload): void;
    (event: 'error', err: ViewerError): void;
    (event: 'sheet-change' | 'sheetChange', payload: SheetChangePayload): void;
  };
  getViewer(): ViewerInstance | null;
  selectSheet(index: number): void;
  openFind(): void;
  copySelection(): Promise<boolean>;
}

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

export type Vue3ViewerDefinedComponent = Vue3ViewerComponent &
  (new () => Vue3ViewerPublicInstance);

/** Creates a Vue 3 component definition (runtime-only compatible via Vue 3 `h`). */
export function createVue3Component(
  hFn: Vue3RenderH,
  mountFn: ViewerMountFn,
): Vue3ViewerComponent {
  const component: Vue3ViewerComponent = {
    name: 'RSpreadsheetViewer',
    props: SHARED_PROPS,
    emits: VUE3_EMITS,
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
