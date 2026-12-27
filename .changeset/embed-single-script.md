---
"@rspreadsheet/embed": minor
"@rspreadsheet/viewer": minor
"@rspreadsheet/core": patch
---

### Single-Script Embeddable Editor & Deployment Bundle (`@rspreadsheet/embed`)
- Added `@rspreadsheet/embed` (`window.RSpreadsheetEditor`) for legacy single-`<script>` web pages without bundlers, shipping self-contained Viewer and Editor IIFEs, content-hashed `.wasm` / `.wasm.gz` binaries, lazy `.xls` / uncached-formula loaders, `VERSION.json` (with clean/dirty git commit stamping), `README.zh-CN.md`, and dual MIT / Apache-2.0 licenses in both `packages/embed/dist/` and `artifacts/embed/rspreadsheet/`.
- Added `RSpreadsheetViewer.init(container, options)` with `.preview(source)` alias and unknown legacy option tolerance in `@rspreadsheet/viewer`.
- Added overwrite save-warning confirmation to `saveBlob()` / `saveBytes()` with `SaveCancelledError` / `RSpreadsheetEditor.isSaveCancelled(err)`, sync/async `onSaveWarning` interception (`preventDefault`, `cancel`, `proceed`, `respondWith`), and optional `onSaveAs` (hiding Save As in the built-in embed modal by default).
