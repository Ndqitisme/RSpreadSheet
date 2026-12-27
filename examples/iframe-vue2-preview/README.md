# jQuery + Vue 2.7 + iframe Modal Preview Example (`examples/iframe-vue2-preview`)

Runnable plain-HTTP integration sample demonstrating `@rspreadsheet/viewer` inside a modal `<iframe>` driven by a jQuery host page and a Vue 2.7 preview frame.

## What this example demonstrates

- **Single `<script>` tag inside the iframe:** `preview-frame.html` loads `/lib/rspreadsheet-viewer.iife.js` (registering both `window.RSpreadsheetViewer` and `window.RSpreadsheetViewerVue2`) and automatically fetches sibling `/lib/rspreadsheet_viewer_bg.wasm.gz`, inflating it in-browser via native `DecompressionStream('gzip')` even when the HTTP server does not compress static files.
- **Vue 2.7 component wrapper (`RSpreadsheetViewerVue2`):** mounts `<r-spreadsheet-viewer>` with reactive `:src`, `:locale` (`zh-CN` / `vi-VN` / `en-US`), `:theme` (`light` / `dark`), and emits `ready`, `error`, and `sheet-change` events back to the host via `window.postMessage`.
- **Blob / ArrayBuffer / File passing into an iframe:** the host page (`index.html`) fetches `/api/files/sample-order.xlsx` as a `Blob` or `ArrayBuffer` (or opens a local `.xlsx`/`.xls` `File`) and sends it to `preview-frame.html` without base64 encoding.
- **Synthetic workbook coverage:** `server.mjs` generates a 100% synthetic `.xlsx` file containing Vietnamese and Simplified Chinese text, `[$-804]yyyy"年"m"月"d"日"` dates, a non-ASCII `definedName`, an embedded PNG graphic, a rounded-rectangle textbox shape, a connector line, a chart placeholder, and a hidden worksheet (which stays hidden in the tab bar).
- **HTTP clipboard copy inside an iframe:** both `Ctrl+C` and right-click → **Copy** write `text/html` and `text/plain` (preserving rows, columns, leading zeros, Vietnamese, and Chinese) over plain HTTP, even when `navigator.clipboard` is unavailable (`isSecureContext === false`).
- **Clean error recovery:** test buttons for `corrupt.xlsx` and `empty.xlsx` emit structured `error` events (`CORRUPT_ZIP`, `EMPTY_FILE`) without hanging the page, and subsequent valid files open cleanly.

## Prerequisites & Run

1. Build `@rspreadsheet/viewer` from the repository root:

```bash
node scripts/build-viewer.mjs
```

2. Start the local plain-HTTP server:

```bash
node examples/iframe-vue2-preview/server.mjs
```

3. Open in your browser:

```text
http://127.0.0.1:4173/
```

Optional flags: `--host 127.0.0.1 --port 4173` (or environment variables `HOST` and `PORT`).

## Production drop-in note

To keep this example 100% offline-runnable with zero `npm install` or external CDN requests, `server.mjs` serves minimal Vue 2.7 / jQuery API shims at `/vendor/vue2-compat.js` and `/vendor/jquery-compat.js`. In your production web application, simply point those two `<script>` tags to your existing `jquery.min.js` and `vue@2.7.min.js` — no changes to the Vue 2.7 component usage or `RSpreadsheetViewer` integration are required.

See [`docs/MIGRATION-VIEWER.md`](../../docs/MIGRATION-VIEWER.md) for a full before/after migration guide from `jsPreviewExcel` and `@vue-office/excel`.
