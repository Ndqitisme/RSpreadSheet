# `@rspreadsheet/viewer`

Ultra-light read-only spreadsheet viewer bundle for single-`<script>` static pages, iframe previews, Vue 2.7, Vue 3, and ESM applications.

```bash
npm install @rspreadsheet/viewer
```

For a page without a bundler, copy the files in `dist/` to your static files and add one `<script>` (see [Quick Start](#quick-start)).

## Measured Bundle Sizes

Built with `rspreadsheet-viewer-wasm` (`[profile.viewer-wasm]` + `wasm-opt -Oz --converge`), intentionally excluding the formula engine, CRDT collaboration, `.xls` decoder, and editing/write subsystems from the initial bundle:

| Startup Transfer Mode | Files Loaded Until First Cell | Measured Wire Size |
|---|---|---|
| **Uncompressed HTTP** (`DecompressionStream('gzip')`) | `rspreadsheet-viewer.iife.js` (`89.7 KiB`) + `rspreadsheet_viewer_bg.wasm.gz` (`351.1 KiB`) | **`440.9 KiB`** (`451,435 B`) |
| **Gzip-9 HTTP** | `gz9(rspreadsheet-viewer.iife.js)` (`30.8 KiB`) + `rspreadsheet_viewer_bg.wasm.gz` (`351.1 KiB`) | **`381.9 KiB`** (`391,107 B`) |
| **Uncompressed fallback** (no `DecompressionStream`) | `rspreadsheet-viewer.iife.js` (`89.7 KiB`) + `rspreadsheet_viewer_bg.wasm` (`803.2 KiB`) | **`893.0 KiB`** (`914,392 B`) |

Lazy sibling chunks incur **0 KB** on normal `.xlsx` startup and are fetched only when required:
- Legacy `.xls` converter: `rspreadsheet-xls-loader.js` (`6.9 KiB`) + `rspreadsheet_xls_bg.wasm.gz` (`490.6 KiB`)
- Charts, when a file has one: `rspreadsheet-charts.js` (`36.3 KiB`)
- Uncached-formula recalculator: `rspreadsheet-full-loader.js` (`44.7 KiB`) + `rspreadsheet_wasm_bg.wasm.gz` (`1,722.0 KiB`)

## Features

- **Single `<script>` + 1 call**: `RSpreadsheetViewer.preview(container, source, options)` or `RSpreadsheetViewer.mount(container, options)` accepting `ArrayBuffer`, `Uint8Array`, `ArrayBufferView`, `Blob`, `File`, and URL strings.
- **Chromeless viewer layout**: full-frame canvas grid with sheet tabs (respecting hidden sheets), zoom (`25%`–`400%`), Light/Dark theme, and `Ctrl+F` search — no toolbar or formula bar.
- **Embedded drawings and media**: renders PNG/JPEG/BMP/GIF/WebP images (magic-byte sniffed, even without extensions), preset shapes, textboxes, connectors, `srcRect` crop, rotation, flip, and labeled placeholders for EMF and WMF using a viewport-bounded LRU `ImageBitmap` cache.
- **Charts**: draws column, bar, line, area, pie, doughnut, scatter, and combined charts from the cells; other kinds, or a missing `rspreadsheet-charts.js`, leave a labeled placeholder.
- **Pre-compressed `.wasm.gz` delivery**: automatically resolves sibling assets relative to `document.currentScript.src` and inflates `.wasm.gz` in the browser via native `DecompressionStream('gzip')` (falling back to raw `.wasm` when unavailable).
- **Zero-config `.xls` auto-detection**: sniffs OLE2 magic bytes (`D0 CF 11 E0 A1 B1 1A E1`) by content (not file extension) and lazily loads the `.xls` converter.
- **Uncached formula support**: detects formulas lacking cached `<v>` results (`has_uncached_formulas()`) and lazily evaluates them via the full engine when needed.
- **Non-secure HTTP clipboard**: `Ctrl+C` and right-click Copy export both `text/html` and `text/plain` (preserving rows, columns, Vietnamese, and CJK text) across plain HTTP LAN hosts and iframes, surfacing a localized error toast if blocked.
- **Localized UI**: 32 languages, following the browser language by default with `en-US` as the fallback (Simplified Chinese includes `[$-804]` and `yyyy"年"m"月"d"日"` date formatting).
- **Resilient error handling & WASM trap recovery**: reports structured `ViewerError` codes (`EMPTY_FILE`, `CORRUPT_ZIP`, `ENCRYPTED_FILE`, `UNSUPPORTED_FORMAT`, `BUDGET_EXCEEDED`, `WASM_LOAD_FAILED`, `WASM_TRAPPED`, `FETCH_FAILED`, `XLS_CONVERSION_FAILED`, `COPY_FAILED`, `INVALID_SOURCE`) and resets `WebAssembly.Memory` automatically after any runtime trap so subsequent files load cleanly.
- **CSP note**: requires WebAssembly support (`script-src 'self' 'wasm-unsafe-eval'` if the host sets a Content Security Policy).

## Quick Start

### 1. Single `<script>` Tag (Static HTML / jQuery / Iframe)

Place `rspreadsheet-viewer.iife.js` and its sibling `.wasm.gz` / lazy loader files from `packages/viewer/dist/` in the same directory (e.g., `/lib/`):

```html
<div id="preview" style="width: 100%; height: 600px;"></div>
<script src="/lib/rspreadsheet-viewer.iife.js"></script>
<script>
  // One-line preview from URL, Blob, File, ArrayBuffer, or Uint8Array
  RSpreadsheetViewer.preview('#preview', '/reports/sample.xlsx', {
    locale: 'zh-CN',
    theme: 'light',
    onReady: (info) => console.log('Loaded sheets:', info.visibleSheetCount),
    onError: (err) => console.error(err.code, err.message),
  });
</script>
```

For reusable containers (such as switching files inside an iframe modal), use `mount()` and subscribe to events:

```js
const viewer = RSpreadsheetViewer.mount('#preview', { locale: 'zh-CN' });
const offReady = viewer.on('ready', (info) => console.log('Active sheet:', info.activeSheetIndex));
const offError = viewer.on('error', (err) => console.error(err.code, err.message));

const res = await fetch('/api/files/123');
await viewer.load(await res.blob()); // Blob, File, ArrayBuffer, Uint8Array, or URL

// Cleanup when closing modal
offReady();
offError();
viewer.destroy();
```

### 2. Vue 2.7 (`<script>` or ESM)

`rspreadsheet-viewer.iife.js` automatically exposes `window.RSpreadsheetViewerVue2` (no extra script tag needed):

```html
<div id="app">
  <r-spreadsheet-viewer
    :src="fileBlob"
    locale="zh-CN"
    theme="light"
    :zoom="1"
    @ready="onReady"
    @error="onError"
    @sheet-change="onSheetChange"
  />
</div>
<script src="/lib/vue.min.js"></script>
<script src="/lib/rspreadsheet-viewer.iife.js"></script>
<script>
  new Vue({
    el: '#app',
    components: { RSpreadsheetViewer: window.RSpreadsheetViewerVue2 },
    data: { fileBlob: null },
    methods: {
      onReady(info) { console.log('Ready:', info.visibleSheetCount); },
      onError(err) { console.error(err.code, err.message); },
      onSheetChange(ev) { console.log('Sheet:', ev.name); },
    },
  });
</script>
```

Or via ESM:

```ts
import RSpreadsheetViewer from '@rspreadsheet/viewer/vue2';
```

### 3. Vue 3 (ESM / Vite or `<script>`)

```vue
<script setup lang="ts">
import { ref } from 'vue';
import RSpreadsheetViewer from '@rspreadsheet/viewer/vue3';

const source = ref<string | Blob | ArrayBuffer>('/reports/sample.xlsx');
</script>

<template>
  <div style="width: 100%; height: 600px;">
    <RSpreadsheetViewer
      :src="source"
      locale="zh-CN"
      @ready="(info) => console.log(info.visibleSheetCount)"
      @error="(err) => console.error(err.code, err.message)"
    />
  </div>
</template>
```

For CDN Vue 3 without a bundler, load `vue.global.js`, `rspreadsheet-viewer.iife.js`, and `vue3.iife.js` (exposes `window.RSpreadsheetViewerVue3`).

## API Reference

### `mount(container, options?)` & `preview(container, source, options?)`

- `container`: CSS selector string or `HTMLElement`.
- `source`: `ArrayBuffer | Uint8Array | ArrayBufferView | Blob | File | string` (URL).
- `options` (`ViewerOptions`): `locale` (one of the 32 supported tags, such as `en-US`, `vi-VN`, or `zh-CN` (default: the browser language, otherwise `en-US`)), `theme` (`'light' | 'dark'`), `zoom` (`0.25..4.0`), `showHiddenSheets` (default `false`; `true` lists hidden sheets in the tab bar with a dimmed name), `wasmUrl`, `baseUrl`, `xlsLoaderUrl`, `fullLoaderUrl`, `chartsUrl`, `xlsConverter`, `recalculateXlsx`, `fetch`, `onReady`, `onError`, `onSheetChange`.

### `ViewerInstance` Methods

| Method | Description |
|---|---|
| `load(source)` | Loads a workbook from `ArrayBuffer`, `Uint8Array`, `Blob`, `File`, or URL string; resolves to `ViewerReadyPayload` |
| `setLocale(locale)` | Switches UI and number/date display locale (32 supported tags) |
| `setTheme(theme)` | Switches between `'light'` and `'dark'` |
| `setZoom(zoom)` | Sets zoom level (`0.25..4.0`) |
| `selectSheet(index)` | Activates worksheet by 0-based workbook index |
| `openFind()` / `closeFind()` | Opens or closes the `Ctrl+F` find bar |
| `copySelection()` | Copies the active selection to clipboard (HTML + TSV, HTTP-safe) |
| `getSheets()` / `getActiveSheetIndex()` | Inspects sheets (`SheetInfo[]`, including `hidden`) and active sheet index |
| `on(event, fn)` / `off(event, fn)` | Subscribes/unsubscribes `'ready'`, `'error'`, and `'sheetChange'` |
| `destroy()` | Releases DOM listeners, LRU bitmap cache, and WASM memory |

### Vue Component Props, Events & Methods

- **Props**: `src`, `locale` (default: the browser language, otherwise `en-US`), `theme` (default `'light'`), `zoom` (default `1`), `wasmUrl`, `options` (any other `ViewerOptions`, and the values of the props that are not set, read when the component is mounted, for example `:options="{ showHiddenSheets: true }"`).
- **Events**: `ready` and `rendered` (`ViewerReadyPayload`), `error` (`ViewerError`), `sheet-change` / `sheetChange` (`SheetChangePayload`).
- **Template ref methods**: `getViewer()`, `selectSheet(index)`, `openFind()`, `copySelection()`.

### Subpath Exports

| Subpath | Contents |
|---|---|
| `@rspreadsheet/viewer` | ESM runtime (`mount`, `preview`, `initViewerWasm`, `resetViewerWasmRuntime`, `isWasmTrapError`, `sniffSpreadsheetBytes`, `writeClipboardPayload`, `createVue2Component`, `createVue3Component`, and all TypeScript types) |
| `@rspreadsheet/viewer/vue2` | `RSpreadsheetViewerVue2` component (runtime-only compatible) |
| `@rspreadsheet/viewer/vue3` | `RSpreadsheetViewerVue3` component (runtime-only compatible) |
| `@rspreadsheet/viewer/wasm-utils` | Shared low-level WASM URL resolution, gzip inflation, binary fetching, and trap-detection helpers |
| `@rspreadsheet/viewer/iife` | Prebuilt single-`<script>` browser bundle (`dist/rspreadsheet-viewer.iife.js`) |
| `@rspreadsheet/viewer/wasm` | Prebuilt raw viewer binary (`dist/rspreadsheet_viewer_bg.wasm`) |
| `@rspreadsheet/viewer/wasm.gz` | Pre-compressed gzip-9 viewer binary (`dist/rspreadsheet_viewer_bg.wasm.gz`) |

## Migration & Sample

- Migrating from `jsPreviewExcel` or `@vue-office/excel`? See [`docs/MIGRATION-VIEWER.md`](../../docs/MIGRATION-VIEWER.md).
- Runnable jQuery + Vue 2.7 + iframe + plain HTTP Blob preview sample: [`examples/iframe-vue2-preview/`](../../examples/iframe-vue2-preview/).

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
