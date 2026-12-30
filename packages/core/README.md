# `@rspreadsheet/core`

Core browser runtime and `<r-spreadsheet>` Web Component for **RSpreadsheet**.

Provides the zero-copy `RSF1` binary viewport decoder, 4-viewport HTML5 Canvas renderer, viewport-bounded LRU `DrawingLayer` (embedded images, preset shapes, textboxes, connectors, and EMF/WMF/chart placeholders), Excel-grade IME input controller, 506-function Formula Autocomplete & Point Mode, searchable Data Validation dropdowns with colored chips, Focus Crosshair, Flash Fill (`Ctrl+E`), Smart Data Cleanup, Column Stats, Randomize Range, Local Filter Views, two-way HTML/TSV clipboard with non-secure HTTP fallback, vector print preview and pagination, `vi-VN`/`en-US`/`zh-CN` localization, and backend adapters (`WasmBackendAdapter`, `RemoteHostBackendAdapter`, `StandaloneLightBackend`).

> **Note:** `@rspreadsheet/core` is at version `0.1.0` and is not published to npm yet. Build from the [RSpreadsheet monorepo](https://github.com/Ndqitisme/RSpreadSheet) and pack locally with `pnpm pack`.

## Usage

```html
<r-spreadsheet id="sheet" locale="en-US" theme="light" style="display: block; height: 600px"></r-spreadsheet>
```

```ts
import { WasmBackendAdapter, defineSpreadsheetElement } from '@rspreadsheet/core';
import '@rspreadsheet/theme/tokens.css';

defineSpreadsheetElement();

const backend = new WasmBackendAdapter({ localeId: 'en-US' });
await backend.init();

backend.setCellInput(0, 0, 0, '10');
backend.setCellInput(0, 1, 0, '=A1*2');

const el = document.getElementById('sheet');
el.backend = backend;

// Load .xlsx, .xls, or .csv and export .xlsx
await backend.loadBytes(new Uint8Array(await file.arrayBuffer()));
const xlsxBytes = await backend.saveXlsx();
```

## Element Attributes & Events

- **Attributes:**
  - `locale`: `vi-VN` (default), `en-US`, `zh-CN`
  - `theme`: `light` (default), `dark`, `auto`
  - `mode`: `sheet` (default), `table`, `viewer`
  - `viewer`: present or absent (chromeless read-only viewer mode hiding toolbar and formula bar while keeping selection, Copy, Find, Zoom, and sheet tabs)
  - `readonly`: present or absent (blocks interactive edits; keeps selection, Copy, Filter Views, and Column Stats)
  - `compact-toolbar`: present or absent
  - `hide-app-actions`: present or absent (hides Open, Save, Print, LAN Share, and Theme toolbar actions for host shells)
  - `flat`: present or absent (removes outer border, border-radius, and shadow for full-bleed embeds)
  - `ribbon`: `top` keeps the command categories in a bar on top; by default they stand in a rail on the left when the element is at least 1100 × 560 px
- **Events:** `rs-cell-change`, `rs-selection-change`, `rs-sheet-change`, `rs-hyperlink-open`, `rs-print-request`, `rs-save-warning`, `rs-paste-notice`, `rs-view-change`, `rs-export`, `rs-error`.
- **Imperative helpers:** `getUnsupportedContent()`, `clearUnsupportedContent()`, `resizeViewport()`, `openPrintPreview()`, `setAnimationsPaused(paused)`.

## Subpath Exports

| Subpath | Contents |
| --- | --- |
| `@rspreadsheet/core` | Full public API (`RSpreadsheetElement`, `defineSpreadsheetElement`, `RSpreadsheetController`, backends, renderer, formula refs/Point Mode, DV chips, clipboard, print, `SheetDrawingItem`, `MediaAsset`, `LocalFilterView`) |
| `@rspreadsheet/core/element` | `RSpreadsheetElement`, `RSpreadsheetController`, `defineSpreadsheetElement`, `ElementDisplayMode` |
| `@rspreadsheet/core/backend` | `WasmBackendAdapter`, `RemoteHostBackendAdapter`, `StandaloneLightBackend`, `detectSpreadsheetFormat`, `SheetDrawingItem`, `MediaAsset` |
| `@rspreadsheet/core/rsf1` | `decodeRsf1Frame`, `encodeRsf1Frame`, `Rsf1FrameView`, `Rsf1DecodeError` |
| `@rspreadsheet/core/canvas-renderer` | `CanvasViewportRenderer`, `crispLine`, `splitCjkTextRuns` |
| `@rspreadsheet/core/input-controller` | `SpreadsheetInputController`, `toggleFormulaReferenceLock` |
| `@rspreadsheet/core/clipboard` | `parseClipboardData`, `serializeClipboardData`, `VI_VN_NUMBER_CULTURE`, `EN_US_NUMBER_CULTURE`, `ZH_CN_NUMBER_CULTURE`, `parseCellAddress`, `formatRangeAddress` |
| `@rspreadsheet/core/chrome` | `getChromeMessages`, `VI_VN_MESSAGES`, `EN_US_MESSAGES`, `ZH_CN_MESSAGES`, `BUILTIN_FORMULA_CATALOG` (506 functions), `queryFormulaAutocomplete`, `getFormulaParameterHint`, `buildSpreadsheetShadowCss` |
| `@rspreadsheet/core/print` | `generatePrintDocumentHtml` (including embedded drawings & placeholders), `paginateSheetForPrint`, `printVectorHtmlInIframe` |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
