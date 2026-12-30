# `@rspreadsheet/embed`

Self-contained single-`<script>` embeddable spreadsheet editor (`RSpreadsheetEditor`) and static deployment bundle builder for legacy web applications (jQuery, Bootstrap, Vue 2, or static HTML pages without a bundler).

For the Simplified Chinese intranet integration guide, see [`README.zh-CN.md`](./README.zh-CN.md).

> **Note:** `@rspreadsheet/embed` is at version `0.1.0` and is not published to npm yet. Build from the [RSpreadsheet monorepo](https://github.com/Ndqitisme/RSpreadSheet) with `pnpm run build:embed` (outputs both `packages/embed/dist/` and `artifacts/embed/rspreadsheet/`).

## Measured Deployment Bundle Sizes

Built with `scripts/build-embed.mjs` (excluding `StandaloneLightBackend` via `EmptyPlaceholderBackend`, zero `.map` files, zero leaked host paths, content-hashed `.wasm`/`.wasm.gz` and lazy chunks):

| File | Raw Size | Gzip-9 Size | Loaded When |
|---|---:|---:|---|
| `rspreadsheet-editor.iife.js` | 793.9 KiB (812,949 B) | 231.8 KiB (237,397 B) | Editor page startup |
| `rspreadsheet_wasm_bg.<hash>.wasm.gz` | 1,273.7 KiB (1,304,288 B) | 1,273.7 KiB (1,304,288 B) | Editor page startup (via `DecompressionStream`) |
| `rspreadsheet-viewer.iife.js` | 72.0 KiB (73,734 B) | 25.2 KiB (25,760 B) | Preview page startup |
| `rspreadsheet_viewer_bg.<hash>.wasm.gz` | 336.7 KiB (344,783 B) | 336.7 KiB (344,783 B) | Preview page startup |
| `rspreadsheet-xls-loader.<hash>.js` + `rspreadsheet_xls_bg.<hash>.wasm.gz` | 6.3 KiB + 464.6 KiB | 2.6 KiB + 464.6 KiB | Only when opening legacy `.xls` (`0 B` on `.xlsx` startup) |
| `rspreadsheet-editor-extras.<hash>.js` | 110.8 KiB | — | When the editor opens a data dialog or shows a chart |
| `rspreadsheet-charts.<hash>.js` | 35.9 KiB | — | When the preview page opens a file with a chart |

## Quick Start

Deploy the generated `artifacts/embed/rspreadsheet/` directory to your static web root (e.g. `/lib/rspreadsheet/`):

```html
<div id="editor" style="width: 100%; height: 640px;"></div>
<script src="/lib/rspreadsheet/rspreadsheet-editor.iife.js"></script>
<script>
  const editor = RSpreadsheetEditor.init('#editor', {
    locale: 'en-US',
    theme: 'light',
    onChange: (ev) => console.log('Dirty:', ev.dirty),
    onSaveWarning: (ev) => console.log('Unsupported content:', ev.report),
  });

  editor.load('/reports/budget.xlsx').then(() => {
    console.log('Loaded');
  });
</script>
```

## Key Capabilities

- **Zero bundler required:** single `<script>` tag with Shadow DOM CSS isolation (`hide-app-actions` + `flat` enabled by default so host Bootstrap/jQuery styles never collide).
- **Full editing & preservation-aware `.xlsx` save:** 506 Excel & Google Sheets functions, structured table references, stale cached formula indicator, embedded drawings/images, plain-HTTP `Ctrl+C`/`Ctrl+V`, charts drawn from the cells and edited in place, round-trip preservation of untouched charts/pivots/VBA/sheet protection/external links, and pre-save warning hooks (`onSaveWarning`, `SaveCancelledError`, `RSpreadsheetEditor.isSaveCancelled(err)`) before dropping unsupported `<controls>` or `<oleObjects>`.
- **Automatic WASM trap recovery:** resets linear memory cleanly across single or multiple editor instances without leaving stale handles.
- **Content-hashed sidecars + `VERSION.json`:** safe cache busting across static CDN/intranet deployments.

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
