# `@rspreadsheet/embed`

Self-contained single-`<script>` embeddable spreadsheet editor (`RSpreadsheetEditor`) and static deployment bundle builder for legacy web applications (jQuery, Bootstrap, Vue 2, or static HTML pages without a bundler).

For the Simplified Chinese intranet integration guide, see [`README.zh-CN.md`](./README.zh-CN.md).

```bash
npm install @rspreadsheet/embed
```

To build the static files from the [RSpreadsheet monorepo](https://github.com/Ndqitisme/RSpreadSheet), run `pnpm run build:embed` (outputs both `packages/embed/dist/` and `artifacts/embed/rspreadsheet/`).

## Measured Deployment Bundle Sizes

Built with `scripts/build-embed.mjs` (excluding `StandaloneLightBackend` via `EmptyPlaceholderBackend`, zero `.map` files, zero leaked host paths, content-hashed `.wasm`/`.wasm.gz` and lazy chunks):

| File | Raw Size | Gzip-9 Size | Loaded When |
|---|---:|---:|---|
| `rspreadsheet-editor.iife.js` | 797.5 KiB (816,654 B) | 271.8 KiB (278,339 B) | Editor page startup |
| `rspreadsheet_wasm_bg.<hash>.wasm.gz` | 1,396.0 KiB (1,429,524 B) | 1,396.0 KiB (1,429,524 B) | Editor page startup (via `DecompressionStream`) |
| `rspreadsheet-viewer.iife.js` | 89.3 KiB (91,471 B) | 30.7 KiB (31,485 B) | Preview page startup |
| `rspreadsheet_viewer_bg.<hash>.wasm.gz` | 333.9 KiB (341,877 B) | 333.9 KiB (341,877 B) | Preview page startup |
| `rspreadsheet-xls-loader.<hash>.js` + `rspreadsheet_xls_bg.<hash>.wasm.gz` | 6.4 KiB + 470.8 KiB | 2.7 KiB + 470.8 KiB | Only when opening legacy `.xls` (`0 B` on `.xlsx` startup) |
| `rspreadsheet-editor-extras.<hash>.js` | 201.5 KiB | — | When the editor opens a data dialog or shows a chart |
| `rspreadsheet-charts.<hash>.js` | 36.3 KiB | — | When the preview page opens a file with a chart |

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
- **LAN sharing on request:** the LAN Share command is hidden by default. Pass `isShareLan: true` to `RSpreadsheetEditor.init` to show it on the Ribbon and in the File menu; it requires a running `@rspreadsheet/server`.
- **Ribbon folded by default:** the editor starts with the ribbon tabs only, which leaves more rows visible. Choosing a tab unfolds it. Pass `ribbonCollapsed: false` to start with it unfolded.
- **Your own order and buttons in the ribbon's tab row:** `ribbonBar` lists the row from start to end, for example `['undo', 'redo', 'locale', 'tabs', 'collapse', { label: 'Save', icon: 'save', run }]`. What comes before `'tabs'` is on the left, and a part that is not listed is not drawn. Parts: `file`, `undo`, `redo`, `tabs`, `theme`, `locale`, `share`, `collapse`. A button with `menu: [{ label, icon, run }]` in place of `run` opens a menu.
- **Ctrl+S:** calls `onSave`, for example to upload `await editor.saveBlob()`. Without `onSave` it downloads the workbook.
- **Full editing & preservation-aware `.xlsx` save:** 506 Excel & Google Sheets functions, structured table references, stale cached formula indicator, embedded drawings/images, plain-HTTP `Ctrl+C`/`Ctrl+V`, charts drawn from the cells and edited in place, round-trip preservation of untouched charts/pivots/VBA/sheet protection/external links, and pre-save warning hooks (`onSaveWarning`, `SaveCancelledError`, `RSpreadsheetEditor.isSaveCancelled(err)`) before dropping unsupported `<controls>` or `<oleObjects>`.
- **Automatic WASM trap recovery:** resets linear memory cleanly across single or multiple editor instances without leaving stale handles.
- **Content-hashed sidecars + `VERSION.json`:** safe cache busting across static CDN/intranet deployments.

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
