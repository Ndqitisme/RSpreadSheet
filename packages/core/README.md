# `@rspreadsheet/core`

Core browser runtime and `<r-spreadsheet>` Web Component for **RSpreadsheet**.

Provides the zero-copy `RSF1` binary viewport decoder, 4-viewport HTML5 Canvas renderer, Excel-grade IME input controller, two-way HTML/TSV clipboard, print preview and pagination, and backend adapters (`WasmBackendAdapter`, `RemoteHostBackendAdapter`, `StandaloneLightBackend`).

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

- **Attributes:** `locale` (`vi-VN` default, `en-US`), `theme` (`light` default, `dark`, `auto`), `mode` (`sheet`, `table`), `readonly`, `compact-toolbar`.
- **Events:** `rs-cell-change`, `rs-selection-change`, `rs-sheet-change`, `rs-hyperlink-open`, `rs-export`, `rs-error`.

## Subpath Exports

| Subpath | Contents |
| --- | --- |
| `@rspreadsheet/core` | Full public API (`RSpreadsheetElement`, `defineSpreadsheetElement`, `RSpreadsheetController`, backends, renderer, clipboard, print) |
| `@rspreadsheet/core/element` | `RSpreadsheetElement`, `RSpreadsheetController`, `defineSpreadsheetElement` |
| `@rspreadsheet/core/backend` | `WasmBackendAdapter`, `RemoteHostBackendAdapter`, `StandaloneLightBackend`, `detectSpreadsheetFormat` |
| `@rspreadsheet/core/rsf1` | `decodeRsf1Frame`, `encodeRsf1Frame`, `Rsf1FrameView`, `Rsf1DecodeError` |
| `@rspreadsheet/core/canvas-renderer` | `CanvasViewportRenderer`, `crispLine`, `splitCjkTextRuns` |
| `@rspreadsheet/core/input-controller` | `SpreadsheetInputController`, `toggleFormulaReferenceLock` |
| `@rspreadsheet/core/clipboard` | `parseClipboardData`, `serializeClipboardData`, `parseCellAddress`, `formatRangeAddress` |
| `@rspreadsheet/core/chrome` | `getChromeMessages`, `queryFormulaAutocomplete`, `buildSpreadsheetShadowCss` |
| `@rspreadsheet/core/print` | `generatePrintDocumentHtml`, `paginateSheetForPrint`, `printVectorHtmlInIframe` |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
