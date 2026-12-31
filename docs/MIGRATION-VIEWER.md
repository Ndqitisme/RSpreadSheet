# Migrating to `@rspreadsheet/viewer` (from `jsPreviewExcel` / `@vue-office/excel`)

This guide shows how to migrate an existing Excel preview screen from `jsPreviewExcel` or `@vue-office/excel` to **`@rspreadsheet/viewer`** — RSpreadsheet's ultra-light, read-only WebAssembly + Canvas viewer with native embedded image/drawing rendering, HTTP clipboard copy, Simplified Chinese (`zh-CN`), Vietnamese (`vi-VN`), and English (`en-US`) localization, and automatic `.xls` detection.

---

## 1. Deployment Files & Measured Wire Budget

Copy the built files from `packages/viewer/dist/` into your static assets directory (for example `/lib/rspreadsheet/`):

| File | Required? | Raw Size | Gzip-9 Size | Purpose |
|---|---|---:|---:|---|
| `rspreadsheet-viewer.iife.js` | **Required (startup)** | 89.7 KiB (91,876 B) | 30.8 KiB (31,548 B) | Single `<script>` entry exposing `window.RSpreadsheetViewer` & `window.RSpreadsheetViewerVue2` (includes CSS, Canvas renderer, drawing layer, HTTP clipboard, i18n, WASM glue) |
| `rspreadsheet_viewer_bg.wasm.gz` | **Required (startup)** | 351.1 KiB (359,559 B) | 351.1 KiB (359,559 B) | Pre-compressed viewer WASM inflated in-browser via native `DecompressionStream('gzip')` |
| `rspreadsheet_viewer_bg.wasm` | Recommended fallback | 803.2 KiB (822,516 B) | 351.1 KiB (359,559 B) | Automatic fallback for older browsers without `DecompressionStream` |
| `rspreadsheet-xls-loader.js` + `rspreadsheet_xls_bg.wasm.gz` | Optional (lazy) | 6.9 KiB + 490.6 KiB | 2.8 KiB + 490.6 KiB | Downloaded **only** when a legacy `.xls` (OLE2) workbook is opened (`0 B` on `.xlsx` startup) |
| `rspreadsheet-full-loader.js` + `rspreadsheet_wasm_bg.wasm.gz` | Optional (lazy) | 44.7 KiB + 1,722.0 KiB | 10.0 KiB + 1,722.0 KiB | Downloaded **only** when an `.xlsx` contains uncached formulas missing `<v>` values (`0 B` for normal workbooks) |

**Total initial startup transfer (every byte until the first cell renders):**
- **Uncompressed static HTTP server** (`IIFE + .wasm.gz` via `DecompressionStream`): **440.9 KiB (451,435 B)**
- **Uncompressed HTTP fallback** (`IIFE + raw .wasm`): **893.0 KiB (914,392 B)**
- **Gzip-enabled HTTP server** (`gz9(IIFE) + .wasm.gz`): **381.9 KiB (391,107 B)**

> **Server MIME tip:** Serve `.wasm` as `application/wasm` and `.wasm.gz` as `application/octet-stream` without adding an extra `Content-Encoding: gzip` header (or, if your server sets `Content-Encoding: gzip` automatically, `@rspreadsheet/viewer` sniffs the WASM magic bytes `\0asm` vs gzip `1f 8b` and handles both transparently).

---

## 2. Single `<script>` Tag Migration (`jsPreviewExcel` → `RSpreadsheetViewer`)

`rspreadsheet-viewer.iife.js` captures `document.currentScript.src` synchronously at load time and automatically resolves sibling `rspreadsheet_viewer_bg.wasm.gz` (and lazy `.xls` / full-engine chunks) with **zero configuration** and **no separate CSS `<link>` tag**.

### Before (`jsPreviewExcel`)

```html
<link rel="stylesheet" href="/lib/js-preview-excel/lib/index.css" />
<script src="/lib/js-preview-excel/lib/index.umd.js"></script>

<div id="excel-box" style="width: 100%; height: 100vh;"></div>

<script>
  var previewer = jsPreviewExcel.init(document.getElementById('excel-box'));
  previewer
    .preview('/api/files/order.xlsx')
    .then(function () {
      console.log('Preview rendered');
    })
    .catch(function (err) {
      console.error('Preview failed', err);
    });
</script>
```

### After (`@rspreadsheet/viewer` — One `<script>` Tag, One Line)

```html
<!-- ONE script tag: CSS, Canvas renderer, drawings, HTTP copy & Vue 2.7 component included -->
<script src="/lib/rspreadsheet/rspreadsheet-viewer.iife.js"></script>

<div id="excel-box" style="width: 100%; height: 100vh;"></div>

<script>
  RSpreadsheetViewer.preview('#excel-box', '/api/files/order.xlsx', {
    locale: 'zh-CN', // 32 supported tags; default: the browser language, otherwise 'en-US'
    onReady: function (info) {
      console.log('Visible sheets:', info.visibleSheetCount, '/', info.sheetCount);
    },
    onError: function (err) {
      console.error('[' + err.code + '] ' + err.message);
    },
  });
</script>
```

### Reusable Instance (`mount` + `load` + `destroy`)

When switching files inside the same container (e.g., a reusable preview panel or modal), mount once and call `load()` for each document:

```html
<script src="/lib/rspreadsheet/rspreadsheet-viewer.iife.js"></script>
<script>
  var viewer = RSpreadsheetViewer.mount('#excel-box', {
    locale: 'zh-CN',
    theme: 'light', // 'light' | 'dark'
  });

  viewer.on('ready', function (info) {
    console.log('Loaded', info.sheets.length, 'sheets (active:', info.activeSheetIndex + ')');
  });
  viewer.on('error', function (err) {
    // Structured codes: EMPTY_FILE, CORRUPT_ZIP, ENCRYPTED_FILE, UNSUPPORTED_FORMAT,
    // BUDGET_EXCEEDED, WASM_LOAD_FAILED, WASM_TRAPPED, FETCH_FAILED, XLS_CONVERSION_FAILED, COPY_FAILED
    alert(err.message);
  });
  viewer.on('sheetChange', function (ev) {
    console.log('Switched to sheet:', ev.name);
  });

  // Accepts URL string, Blob, File, ArrayBuffer, or Uint8Array:
  viewer.load('/api/files/order.xlsx');

  // Switch locale or theme at runtime without reloading the workbook:
  // viewer.setLocale('vi-VN');
  // viewer.setTheme('dark');

  // Always call destroy() when closing a modal or unmounting:
  // viewer.destroy();
</script>
```

---

## 3. Input Sources (`ArrayBuffer`, `Blob`, `File`, URL)

`preview()` and `load()` accept all four source types directly — no manual `FileReader` or base64 conversion required:

```js
// 1. Authenticated fetch -> Blob
const blob = await fetch('/api/download?id=42', { credentials: 'include' }).then((r) => r.blob());
await viewer.load(blob);

// 2. Fetch -> ArrayBuffer (or Uint8Array)
const buffer = await fetch('/api/download?id=42').then((r) => r.arrayBuffer());
await viewer.load(buffer);

// 3. Local <input type="file"> -> File
inputEl.addEventListener('change', (e) => {
  const file = e.target.files?.[0];
  if (file) viewer.load(file);
});

// 4. Direct URL string
await viewer.load('/static/samples/report.xlsx');
```

---

## 4. Vue 2.7 Migration (Global `<script>` & Bundler)

`window.RSpreadsheetViewerVue2` is already bundled inside `rspreadsheet-viewer.iife.js` (zero extra script required). For ESM bundlers, import from `@rspreadsheet/viewer/vue2`.

### Before (`@vue-office/excel` in Vue 2.7)

```html
<script src="/lib/vue-2.7.min.js"></script>
<link rel="stylesheet" href="/lib/vue-office-excel/index.css" />
<script src="/lib/vue-office-excel/index.umd.js"></script>

<div id="app">
  <vue-office-excel
    :src="fileBlob"
    style="height: 100vh;"
    @rendered="onRendered"
    @error="onError"
  />
</div>
```

### After (`@rspreadsheet/viewer` in Vue 2.7 — Global `<script>`)

```html
<script src="/lib/vue-2.7.min.js"></script>
<script src="/lib/rspreadsheet/rspreadsheet-viewer.iife.js"></script>

<div id="app">
  <r-spreadsheet-viewer
    ref="sheet"
    :src="fileBlob"
    :locale="locale"
    :theme="theme"
    style="height: 100vh;"
    @rendered="onRendered"
    @ready="onReady"
    @error="onError"
    @sheet-change="onSheetChange"
  ></r-spreadsheet-viewer>
</div>

<script>
  Vue.use(window.RSpreadsheetViewerVue2);

  new Vue({
    el: '#app',
    data: {
      fileBlob: null,
      locale: 'zh-CN',
      theme: 'light',
    },
    methods: {
      onRendered: function (info) {
        console.log('Rendered', info.visibleSheetCount, 'visible sheets');
      },
      onReady: function (info) {
        // Identical payload to @rendered
      },
      onError: function (err) {
        console.error(err.code, err.message);
      },
      onSheetChange: function (ev) {
        console.log('Sheet:', ev.index, ev.name);
      },
    },
  });
</script>
```

### After (`@rspreadsheet/viewer/vue2` — Bundler / SFC)

```vue
<template>
  <RSpreadsheetViewer
    ref="viewerRef"
    :src="source"
    locale="zh-CN"
    theme="light"
    style="width: 100%; height: 100vh;"
    @rendered="onReady"
    @error="onError"
  />
</template>

<script>
import RSpreadsheetViewer from '@rspreadsheet/viewer/vue2';

export default {
  components: { RSpreadsheetViewer },
  props: { source: { default: null } },
  methods: {
    onReady(info) {
      console.log('Sheets:', info.visibleSheetCount);
    },
    onError(err) {
      console.error(err.code, err.message);
    },
  },
};
</script>
```

---

## 5. Vue 3 Migration (ESM & Global `<script>`)

`@rspreadsheet/viewer/vue3` is runtime-only compatible (uses Vue 3's `h()` directly, requiring no template compiler).

### Before (`@vue-office/excel` in Vue 3)

```vue
<script setup lang="ts">
import VueOfficeExcel from '@vue-office/excel';
import '@vue-office/excel/lib/index.css';

defineProps<{ src: string | ArrayBuffer | Blob }>();
</script>

<template>
  <VueOfficeExcel :src="src" style="height: 100vh" @rendered="onDone" @error="onFail" />
</template>
```

### After (`@rspreadsheet/viewer/vue3` in Vue 3)

```vue
<script setup lang="ts">
import RSpreadsheetViewer from '@rspreadsheet/viewer/vue3';
import type { ViewerError, ViewerReadyPayload, ViewerSource } from '@rspreadsheet/viewer';

defineProps<{ src: ViewerSource }>();

function onReady(payload: ViewerReadyPayload) {
  console.log('Ready:', payload.visibleSheetCount, 'visible sheets');
}

function onError(err: ViewerError) {
  console.error(err.code, err.message);
}
</script>

<template>
  <RSpreadsheetViewer
    :src="src"
    locale="zh-CN"
    theme="light"
    style="width: 100%; height: 100vh"
    @rendered="onReady"
    @error="onError"
  />
</template>
```

For Vue 3 without a bundler, load `vue.global.js`, `rspreadsheet-viewer.iife.js`, and `vue3.iife.js` (`window.RSpreadsheetViewerVue3`), or call `RSpreadsheetViewer.createVue3Component(Vue.h)`.

---

## 6. jQuery + Modal `<iframe>` + Plain HTTP `Blob` Pattern

Many enterprise web applications open document previews inside a modal dialog (`<iframe>`) from a jQuery host page over plain LAN HTTP (`http://...`, where `window.isSecureContext === false`).

A complete, runnable example is included in [`examples/iframe-vue2-preview/`](../examples/iframe-vue2-preview/):

```bash
node scripts/build-viewer.mjs
node examples/iframe-vue2-preview/server.mjs
# Open http://127.0.0.1:4173/
```

Key pattern used in `examples/iframe-vue2-preview/`:
1. The host page fetches the workbook as a `Blob` or `ArrayBuffer` and opens a modal `<iframe src="/preview-frame.html?locale=zh-CN">`.
2. When `preview-frame.html` mounts, it notifies `window.parent` (`rsv-frame-mounted`).
3. The host sends the `Blob` / `ArrayBuffer` via `iframe.contentWindow.postMessage({ type: 'rsv-load', source: blob, locale: 'zh-CN' }, location.origin)` (structured clone, no base64 overhead).
4. Inside the iframe, `<r-spreadsheet-viewer>` loads the workbook, renders cells and drawings, supports `Ctrl+C` and right-click **Copy** over HTTP, and posts `ready`, `error`, and `sheet-change` events back to the host.

---

## 7. Key Feature & Compatibility Checklist

### Simplified Chinese (`zh-CN`), Vietnamese (`vi-VN`), English (`en-US`)
- Pass `locale: 'zh-CN'` (default: the browser language, otherwise `'en-US'`).
- All UI controls (Find bar, right-click menu, zoom tooltips, sheet loading/error banners, toasts) are localized with zero untranslated fallback strings.
- Excel Chinese date formats (`yyyy"年"m"月"d"日"`, `[$-804]`, `[$¥-804]`, CJK built-in date/time IDs `27..36`, `50..58`) format accurately in the Rust locale engine.

### Automatic `.xls` Detection (No Extension or Config Needed)
- `@rspreadsheet/viewer` inspects the file's leading magic bytes — **not** the filename extension.
- If the bytes begin with the OLE2 signature (`D0 CF 11 E0 A1 B1 1A E1`) without Office encryption markers, the viewer automatically lazy-loads `rspreadsheet-xls-loader.js` + `rspreadsheet_xls_bg.wasm.gz`, converts BIFF8/BIFF5 `.xls` to `.xlsx` in memory, and renders the workbook directly.
- Password-protected OLE2/OOXML workbooks are rejected immediately with error code `ENCRYPTED_FILE` and a clear localized message.

### Plain HTTP Clipboard Copy (`isSecureContext === false`)
- On HTTPS / `localhost`, copy uses `navigator.clipboard.write` with both `text/html` and `text/plain`.
- On plain LAN HTTP (`!window.isSecureContext` or missing `navigator.clipboard`), both `Ctrl+C` and right-click → **Copy** run a synchronous user-gesture `document.execCommand('copy')` + capture-phase `copy` listener directly on `document.body`, writing **both `text/html` (with borders, spans, and `mso-number-format:'\@'` for leading zeros) and `text/plain` (TSV)** with full Vietnamese and Simplified Chinese support inside iframes and Shadow DOM.
- Copy failures are never swallowed: if the browser blocks copy, a localized error toast is shown and an `error` event (`code: 'COPY_FAILED'`) is emitted.

### Drawings, Embedded Images & Hidden Sheets
- Renders embedded PNG, JPEG, BMP, GIF, and WebP pictures (including extensionless media identified by magic bytes, `srcRect` crops, rotation, flip, freeze panes, and z-order) via a viewport-bounded LRU `ImageBitmap` cache (auto-closing bitmaps when offscreen, on sheet switch, and on `destroy()`).
- Renders DrawingML shapes, textboxes, and connectors.
- Draws column, bar, line, area, pie, doughnut, scatter, and combined charts from the cells. `rspreadsheet-charts.js` is loaded only when a file has a chart.
- Renders crisp labeled placeholder frames for EMF, WMF, and the kinds of charts that are not drawn (radar, bubble, stock, surface) instead of leaving silent blank gaps.
- Hidden worksheets (`state="hidden"` / `veryHidden`) stay hidden in the tab bar, matching Excel. Pass `showHiddenSheets: true` to list them with a dimmed name; the workbook still opens on its active visible sheet.

### Content Security Policy (CSP) & Browser Requirements
- **Browser requirement:** Any modern browser with WebAssembly (Chrome/Edge 80+, Firefox 78+, Safari 14+; `DecompressionStream('gzip')` is used automatically in Chrome/Edge 80+, Firefox 113+, Safari 16.4+, with transparent fallback to raw `.wasm`).
- **CSP header:** If your host page sets a strict `Content-Security-Policy`, allow WebAssembly compilation with `'wasm-unsafe-eval'` in `script-src`:

```http
Content-Security-Policy: default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; img-src 'self' blob: data:;
```

- `'unsafe-eval'` is **not** required.

### Full Editor Viewer-Only Mode (`@rspreadsheet/core` & `@rspreadsheet/react`)
If your application already bundles the full `<r-spreadsheet>` Web Component or `<RSpreadsheet />` React component and simply wants a chromeless read-only view without switching packages, enable `viewer` mode:

```html
<!-- Web Component (@rspreadsheet/core) -->
<r-spreadsheet viewer locale="zh-CN"></r-spreadsheet>
<!-- or -->
<r-spreadsheet mode="viewer" locale="zh-CN"></r-spreadsheet>
```

```tsx
// React (@rspreadsheet/react)
<RSpreadsheet viewer locale="zh-CN" />
```

---

## 8. API Quick Reference (`jsPreviewExcel` / `@vue-office/excel` → `@rspreadsheet/viewer`)

| Capability | `jsPreviewExcel` / `@vue-office/excel` | `@rspreadsheet/viewer` |
|---|---|---|
| Script include | JS + separate CSS | **1 `<script>`** (`rspreadsheet-viewer.iife.js`, inline CSS) |
| Imperative mount | `jsPreviewExcel.init(el).preview(src)` | `RSpreadsheetViewer.preview(el, src, opts)` or `mount(el, opts)` |
| Vue 2.7 component | `<vue-office-excel :src="..." />` | `<r-spreadsheet-viewer :src="..." locale="zh-CN" />` (`window.RSpreadsheetViewerVue2` / `@rspreadsheet/viewer/vue2`) |
| Vue 3 component | `<VueOfficeExcel :src="..." />` | `<RSpreadsheetViewer :src="..." locale="zh-CN" />` (`@rspreadsheet/viewer/vue3`) |
| Supported sources | URL / `ArrayBuffer` / `Blob` | URL / `ArrayBuffer` / `Uint8Array` / `Blob` / `File` |
| Ready callback / event | `.then(...)` / `@rendered` | `onReady` / `viewer.on('ready', ...)` / Vue `@rendered` & `@ready` |
| Error callback / event | `.catch(...)` / `@error` | `onError` / `viewer.on('error', ...)` / Vue `@error` (structured `code` + localized `message`) |
| Hidden sheets | Often shown | **Kept hidden**; listed with `showHiddenSheets: true` |
| Legacy `.xls` | Extra configuration / partial | **Automatic magic-byte detection**, lazy-loaded on demand |
| HTTP LAN `Ctrl+C` & context-menu Copy | Broken on non-secure HTTP | **Works on HTTP**, inside iframes & Shadow DOM, HTML + TSV |
| Cleanup | `destroy()` | `viewer.destroy()` (releases DOM, Canvas, `ImageBitmap`s, and WASM memory) |
