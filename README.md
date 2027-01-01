<img src="docs/images/logo.svg" alt="RSpreadsheet logo" width="160">

# RSpreadsheet

[![CI](https://github.com/Ndqitisme/RSpreadSheet/actions/workflows/ci.yml/badge.svg)](https://github.com/Ndqitisme/RSpreadSheet/actions/workflows/ci.yml)
[![License: MIT OR Apache-2.0](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue.svg)](#license)

RSpreadsheet is an embeddable spreadsheet engine and grid component written in Rust and compiled to WebAssembly. It is available as a Web Component, a React component, an ultra-light single-`<script>` + Vue 2.7/Vue 3 read-only viewer, a WinForms control, and a standalone desktop application.

**[Help](docs/HELP.md)** · [Function reference](docs/FUNCTIONS.md) · [Downloads](https://github.com/Ndqitisme/RSpreadSheet/releases)

![RSpreadsheet running in the browser](docs/images/screenshot.png)

> [!NOTE]
> RSpreadsheet is at version 0.1. The public API may change before 1.0. See [Differences from Excel](#differences-from-excel) before replacing Excel in an existing workflow.

## Table of contents

- [Features](#features)
- [Differences from Excel](#differences-from-excel)
- [Packages](#packages)
- [Building from source](#building-from-source)
- [Usage](#usage)
- [Development](#development)
- [Documentation](#documentation)
- [Contributing](#contributing)
- [Supporting the project](#supporting-the-project)
- [License](#license)

## Features

**Calculation and files**

- **Formula engine**: 506 built-in Excel and Google Sheets functions (including full statistical distributions, regression `LINEST`/`LOGEST`/`TREND`/`GROWTH`, bond/coupon/T-bill/depreciation financial functions, 49 engineering/complex/Bessel/unit `CONVERT` functions, 12 database `D*` functions, matrix `MDETERM`/`MINVERSE`/`MMULT`, and byte-mode text functions), Excel structured table references (`Table1[Col]`, `Table1[[#This Row],[Col]]`, `[@Col]`, `#All`, `#Headers`, `#Data`, `#Totals`), dynamic arrays (`FILTER`, `SORT`, `SORTN`, `UNIQUE`, `GROUPBY`, `PIVOTBY`, `SPLIT`, `JOIN`, `FLATTEN`, `FREQUENCY`, `ARRAYFORMULA`), criteria array spilling for `SUMIF`/`COUNTIF`/`AVERAGEIF`/`*IFS`, `XLOOKUP` and `XMATCH` (with regex `match_mode=3`), `REGEXMATCH`/`REGEXTEST`/`REGEXEXTRACT`/`REGEXREPLACE`, `COUNTUNIQUE`/`COUNTUNIQUEIFS`, `MODE.MULT`, `LET`, and `LAMBDA`, zero-overhead `ErrorDiagnostic` side-map, and incremental recalculation. Host applications can register their own functions.
- **File formats**: reads and writes `.xlsx` and `.csv`, and reads legacy `.xls` (auto-detected by magic bytes and lazy-loaded on demand). Parts of an `.xlsx` package that the engine does not modify, such as untouched charts, pivot tables, and VBA projects, are preserved byte-for-byte when the file is saved. Macros are never executed.
- **Embedded drawings and media**: renders `.xlsx` embedded images (PNG, JPEG, BMP, GIF, WebP — detected by magic bytes even when extensionless), preset shapes, textboxes, connectors, and grouped drawings with crop (`srcRect`), rotation, horizontal/vertical flip, zoom, freeze-pane clipping, and viewport-bounded LRU decoding. Non-browser vector formats (EMF, WMF) render as labeled placeholders. Drawings remain intact when saving `.xlsx` and shift anchors automatically when rows or columns are inserted or deleted.
- **Charts**: draws column, bar, line, area, pie, doughnut, scatter, and combined charts (stacked and 100% forms, secondary axis) from the current cells, with titles, legends, data labels, and theme colours. Charts are inserted from the selection (`Alt+F1` or a dialog with a live preview), moved, resized, edited, printed, and saved as Excel charts; their references follow inserted and deleted rows and columns and renamed sheets.
- **Printing**: vector print preview (including embedded drawings and placeholders on light paper regardless of Dark Mode), and PDF export from the desktop application and WinForms control.

**Editing and formula UX**

- Formatting, merged cells, frozen panes, row and column sizing, fill handle with number and date series, notes, hyperlinks, defined names, and checkboxes.
- **506-function autocomplete and Point Mode**: localized signature and parameter hints for all 506 built-in functions, color-coded formula reference highlights, and click-or-drag Point Mode range insertion while editing formulas.
- **Focus Crosshair and view flags**: optional row/column Focus Crosshair highlight, plus persistent `showGridlines` and `showFormulas` (`Ctrl+\``) view flags round-tripped with `.xlsx`.
- **Paste Special and HTTP clipboard**: Paste Special (values, formulas, formats, notes, validation, column widths, arithmetic operations, and transpose), per-operation Undo/Redo, and two-way HTML/TSV clipboard with a non-secure HTTP fallback so `Ctrl+C` and context-menu Copy work over plain HTTP LAN hosts, iframes, and Shadow DOM.

**Data tools**

- **Phones**: in a place up to 640px wide the editor has one row of buttons, the formula bar, the sheet and its tabs; one finger scrolls, two zoom, a held finger opens the menu. The page that embeds it needs `<meta name="viewport" content="width=device-width, initial-scale=1">`.
- **Flash Fill (`Ctrl+E`)**: learns from one or more examples how to split, join and reorder columns, change case, drop Vietnamese accents, and rewrite dates, numbers and phone numbers, with conditions where needed. From two examples it also rounds times and numbers, converts units and moves dates. It skips rows that do not fit and tells which filled cells to check.
- **Smart Data Cleanup**: Trim Whitespace, Cleanup Suggestions, Convert Text to Numbers, Change Case (Unicode and Vietnamese-aware), and Remove Blank Rows.
- **Column Stats and Randomize Range**: summary metrics and top values per column, plus Fisher-Yates range shuffling.
- **Local Filter Views**: per-viewer local filtering applied directly to the viewport spatial index without mutating shared sheet filters or emitting collaboration operations.
- **Data validation**: searchable dropdown lists (diacritic-insensitive matching), colored chips, input messages, and error alerts.
- **Text to Columns** (by delimiter or fixed width with preview), **Remove Duplicates**, **Filters** (by value, condition, top/bottom items, date period such as "this month", color, and conditional formatting icon), **multi-level sorting** (by value or color), **Conditional formatting** (rules, color scales, data bars, and icon sets), **Subtotal**, **Group and Ungroup** (rows and columns, up to 7 levels, with collapse buttons), **Goal Seek**, and **pivot summaries** based on `GROUPBY` and `PIVOTBY`.

**Integration**

- **Hosts**: `<r-spreadsheet>` Web Component (including `viewer`-only mode, `hide-app-actions`, and `flat`), React 18/19 (`<RSpreadsheet />`), ultra-light standalone `@rspreadsheet/viewer` (single `<script>` tag plus Vue 2.7 and Vue 3 components), WinForms (.NET 8/10 WebView2), and standalone Desktop application for Windows and, as a beta, macOS (native file dialogs with 0% idle/dialog CPU, custom brand logo, binary crash-recovery IPC, and 1-click LAN Share).
- **Localization**: 32 languages (including `en-US`, `vi-VN`, `zh-CN`, `zh-TW`, `ja-JP`, `ko-KR`, European, South/Southeast Asian, and RTL locales) with automatic browser/OS locale detection (`en-US` fallback), lazy locale packs, and a Ribbon globe language switcher across UI chrome, dialogs, number/date formatting, argument separators, and formula autocomplete.
- **Themes**: Warm Stone light and dark themes with WCAG 2.1 contrast-lifting `CellInkMap`, adjustable design tokens, and shared brand logo.
- **Collaboration**: 2D CRDT synchronization through a self-hosted server (`RSWS v2` protocol with version-compatibility handshake, room time zone sync, bounded attachment chunking, and rejected-op quarantine), with PIN, bearer token, or HMAC authentication. Per-peer Undo affects only the user's own changes.
- **Plugins**: typed plugin SDK for custom functions, cell decorators, toolbar and menu items, locales, themes, and synchronization adapters.

## Differences from Excel

- **Charts**: radar, bubble, stock, surface, pie-of-pie, and the newer Excel chart types (`chartex`: waterfall, treemap, and others) render as labeled placeholders. 3-D charts are drawn flat. Trendlines, error bars, and drop lines are kept in the file but not drawn.
- **Drawings and media**: embedded images (PNG, JPEG, BMP, GIF, WebP), preset shapes, textboxes, connectors, crop/rotation/flip, and print/PDF rendering are supported. EMF/WMF media render as labeled placeholders and are preserved intact when saving `.xlsx`. Interactive image/shape insertion and editing are not included.
- **Drawings and attachments in LAN collaboration**: drawings, embedded media, tables, protection, and external links are replicated across collaboration rooms (`RSMD\x01` snapshot trailer, `BaselineSyncChunk`, and bounded `RSOP` attachment chunking up to 64 MiB per part / 128 MiB in flight). If an attachment exceeds transfer caps, `SheetBaseline` metadata is still preserved and joining clients receive a localized `ATTACHMENTS_OMITTED` notice. Clients and servers validate compatibility during the `RSWS v2` handshake and report whether the client or server must be updated; newer servers continue opening legacy `0.1.0` snapshots and delta-only WAL files.
- **Row and column grouping**: ungrouping or clearing an outline shows the rows it had hidden, where Excel leaves them hidden. A selection that is not whole columns groups rows without asking. Auto Outline is not included, and the side of the summary (`<outlinePr>`) is honored and kept but cannot be changed. In read-only mode the groups are shown but cannot be collapsed, as hiding rows is an edit. `@rspreadsheet/viewer` keeps collapsed rows hidden and has no buttons.
- **PivotTables**: pivot summaries are formula-based (`GROUPBY`/`PIVOTBY`) and hold their settings in the formula, so they save as ordinary Excel 365 formulas. Existing PivotTables in a file are preserved on save but cannot be refreshed or changed.
- **Filters**: filters on the icon sets that Excel 2010 added (stars, triangles, boxes) are kept with the rows they hide, but not applied again, because these icons are not shown. Date period and icon filters need every client and the server of a collaboration room to be on a version that knows them.
- **Worksheet protection and external workbook formulas (preserved on save)**: `<sheetProtection>` (passthrough — preserved verbatim with password hashes/flags on `.xlsx` save without blocking edits to locked cells in the UI yet), cell `<xf>` `<protection locked/hidden>` attributes, and external workbook formulas (e.g. `[1]Sheet1!A:A`, cached values, and `externalLinks`) are preserved when saving `.xlsx` without auto-opening external files; local references in mixed formulas shift on row/column/sheet edits while external `[n]...` references remain untouched. When `xl/externalLinks/externalLink*.xml` carries cached values, mixed formulas recalculate live against that read-only cache; when the cache is missing, the previous cached value is kept and marked stale in the formula bar. Entering `[n]` referencing a non-existent external link is rejected, and pasting external workbook formulas from another workbook pastes cached values with a notice instead of rebinding links.
- **Unsupported `.xlsx` features on save (with overwrite warning)**: saving `.xlsx` drops form/ActiveX `<controls>` and embedded `<oleObjects>`, and warns if any unparseable verbatim formulas could not be shifted after row/column/sheet edits. When saving over an opened `.xlsx` that contains any of these items, RSpreadsheet warns specifically what will be lost or needs review and offers **Save As** (to keep the original file intact) or **Continue** (to overwrite). Embedded hosts can inspect or intercept this via `<r-spreadsheet>`'s cancelable `rs-save-warning` event (and `getUnsupportedContent()`), `RSpreadsheetEditor`'s `onSaveWarning` / `SaveCancelledError` (`isSaveCancelled`), React's `onSaveWarning` prop (`handle.getUnsupportedContent()`), and WinForms' `SaveWarning` event (`GetUnsupportedContentAsync()`).
- **Timezone for `NOW()` / `TODAY()`**: standalone workbooks (Web, Desktop, WinForms, Viewer) evaluate `NOW()`, `TODAY()`, and `TimePeriod` conditional formatting in the host's local timezone (updating dynamically across DST changes). Active collaboration rooms default to canonical **UTC (`+00:00`)** and can be configured to a shared room timezone via `--timezone` (e.g. `--timezone +07:00`) or `RSPREADSHEET_TIMEZONE=+07:00`. The room timezone is synced to every client in `SERVER_WELCOME` so all participants and server-exported `.xlsx` files compute identical `TODAY()`/`NOW()` values, restoring local timezone upon disconnect.
- **Overwriting referenced cells**: pasting over cells that another formula refers to keeps the reference instead of turning it into `#REF!`.
- **Function accuracy**: [`docs/FUNCTION_ACCURACY.md`](docs/FUNCTION_ACCURACY.md) lists for each function whether its results match Excel (or Google Sheets for its own functions) and which source they were checked against.
- **Speed and functions next to IronCalc**: [`docs/IRONCALC_COMPARISON.md`](docs/IRONCALC_COMPARISON.md) (Vietnamese), with a benchmark to run again.
- **Known function gaps**: regular expressions have no lookaround, backreferences or `\p{…}`; `GROUPBY` and `PIVOTBY` take a horizontal but not a vertical vector of functions; a whole column inside an array calculation ends at its last used row.
- **Circular references** return `#CALC!` instead of a warning and `0`.
- **Redundant parentheses and spaces** typed in a formula are not kept.
- **Conflict resolution**: conflicting edits of the same cell by two collaborators are resolved deterministically by Hybrid Logical Clock (later edit wins).
- **WebAssembly & CSP**: browser hosts require WebAssembly support. If the host page sets a Content Security Policy, include `'wasm-unsafe-eval'` in `script-src`.

Not planned: VBA execution, Power Query, Power Pivot (DAX), and Python in Excel.

## Packages

For a web page, a React or Vue application, or Node.js, install one package from npm:

```sh
npm install rspreadsheet
```

| To | Import |
|---|---|
| Edit spreadsheets in any web page (Web Component) | `rspreadsheet` |
| Edit spreadsheets in React 18 or 19 | `rspreadsheet/react` |
| Show Excel files read-only, in plain JavaScript or Vue | `rspreadsheet/viewer`, `rspreadsheet/viewer/vue2`, `rspreadsheet/viewer/vue3` |
| Read, calculate, and write files without an interface | `rspreadsheet/sdk`, `rspreadsheet/sdk/node` |
| Write plugins | `rspreadsheet/plugin-sdk` |

Install [`@rspreadsheet/embed`](packages/embed) instead for a page without a bundler, and [`@rspreadsheet/server`](packages/server) to run the collaboration server.

### All packages

`rspreadsheet` contains the parts below that a web page or Node.js needs. They are also on npm separately, for projects that need only one of them. The NuGet packages and the Rust crates are not published yet; build them from this repository.

| Package | Description |
|---|---|
| [`rspreadsheet`](packages/rspreadsheet) (npm) | Editor, React component, viewer, and headless SDK in one package without dependencies |
| [`@rspreadsheet/viewer`](packages/viewer) | Ultra-light read-only single-`<script>` + Vue 2.7 / Vue 3 embeddable viewer (`~473 KiB` startup transfer over uncompressed HTTP via `DecompressionStream`, `~384 KiB` gzip-9) |
| [`@rspreadsheet/embed`](packages/embed) | Self-contained single-`<script>` embeddable editor (`RSpreadsheetEditor`, `~812 KiB` IIFE + `~1.37 MiB` `.wasm.gz`) and static deployment bundle builder (`artifacts/embed/rspreadsheet/`) |
| [`@rspreadsheet/core`](packages/core) | `<r-spreadsheet>` Web Component (`viewer`, `hide-app-actions`, `is-share-lan`, `flat`), Canvas + Drawing renderer, and HTTP-safe clipboard |
| [`@rspreadsheet/react`](packages/react) | React 18 and 19 component and hooks |
| [`@rspreadsheet/sdk`](packages/sdk) | High-level headless TypeScript/JavaScript SDK over `@rspreadsheet/wasm` (A1 addressing, typed values, `fromRows`/`toObjects`, zero DOM dependency) |
| [`@rspreadsheet/wasm`](packages/wasm) | Full WebAssembly engine (506 functions) |
| [`@rspreadsheet/wasm-xls`](packages/wasm-xls) | Optional `.xls` reader, loaded on demand |
| [`@rspreadsheet/theme`](packages/theme) | Design tokens, WCAG 2.1 palettes, Lucide SVG icons, and the brand logo (`BRAND_LOGO_SVG`) |
| [`@rspreadsheet/plugin-sdk`](packages/plugin-sdk) | Plugin interfaces and error-isolated `PluginRegistry` |
| [`@rspreadsheet/collab`](packages/collab) | Collaboration client (`RSWS v2` + IndexedDB offline & rejected-op quarantine store) |
| [`@rspreadsheet/server`](packages/server) | Node.js wrapper and Docker bundle for the collaboration server |
| [`rspreadsheet`](crates/rspreadsheet) (Rust) | High-level headless Rust spreadsheet facade (`A1` addressing, styles, batching, `.xlsx`/`.xls`/`.csv` I/O) |
| [`apps/cli`](apps/cli) | Headless batch CLI (`rspreadsheet-cli`: `inspect`, `eval`, `convert`, `recalc`) |
| [`bindings/ffi`](bindings/ffi) | Panic-safe C-ABI shared library (`rspreadsheet.h` / `rspreadsheet_ffi`) |
| [`bindings/python`](bindings/python) | Zero-dependency Python `ctypes` headless SDK over `bindings/ffi` |
| [`bindings/dotnet-headless`](bindings/dotnet-headless) | Cross-platform .NET P/Invoke headless SDK (`RSpreadsheet.Headless`) over `bindings/ffi` |
| [`RSpreadsheet.WinForms`](dotnet/RSpreadsheet.WinForms) | WinForms control for .NET 8 and .NET 10, based on WebView2 (atomic save + `vi-VN`/`en-US`/`zh-CN` dialogs) |
| [`apps/desktop`](apps/desktop) | Standalone native desktop application (with leftover LAN WAL recovery to new tab) |

The Rust crates (15 workspace members plus standalone [`bindings/ffi`](bindings/ffi)) are located in [`crates/`](crates), [`apps/cli`](apps/cli), [`apps/desktop`](apps/desktop), and [`bindings/`](bindings), and the 12 NPM packages live under [`packages/`](packages). See [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) and [`docs/CODEBASE_MAP_AND_GLOSSARY.md`](docs/CODEBASE_MAP_AND_GLOSSARY.md) for architecture boundaries and shared contracts.

## Building from source

### Prerequisites

- **Rust MSRV**: `1.75` for the core pure-Rust library crates (`rspreadsheet-model`, `rspreadsheet-locale`, `rspreadsheet-calc`, `rspreadsheet-layout`, `rspreadsheet-collab`), `1.89` for the headless facade, I/O, CLI, FFI, server, and WASM crates (`rspreadsheet`, `rspreadsheet-xlsx`, `rspreadsheet-io-xls`, `rspreadsheet-server`, `rspreadsheet-wasm`, `rspreadsheet-xls-wasm`, `rspreadsheet-viewer-wasm`, `rspreadsheet-cli`, `bindings/ffi`), and `1.92` for the desktop application (`apps/desktop`), with the `wasm32-unknown-unknown` target installed
- [wasm-pack](https://github.com/rustwasm/wasm-pack) 0.13 or later
- Node.js 20 or later and [pnpm](https://pnpm.io)
- .NET SDK 10.0 (WinForms control only)
- `libgtk-3-dev` and `libwebkit2gtk-4.1-dev` (desktop application on Linux only)

### Build

```bash
git clone https://github.com/Ndqitisme/RSpreadSheet.git
cd RSpreadSheet
rustup target add wasm32-unknown-unknown

pnpm install
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
node scripts/build-viewer.mjs
pnpm build
```

To try a local build in another project, run `pnpm pack` in `packages/rspreadsheet` and install the resulting `.tgz` file.

```bash
# NuGet package
dotnet pack dotnet/RSpreadsheet.WinForms/RSpreadsheet.WinForms.csproj -c Release -o artifacts/nuget

# Collaboration server and desktop application (the desktop executable contains the interface built by `pnpm build`)
cargo build --release -p rspreadsheet-server -p rspreadsheet-desktop
```

## Usage

### Web Component

```html
<r-spreadsheet id="sheet" locale="en-US" theme="light" style="display: block; height: 600px"></r-spreadsheet>
```

```js
import { WasmBackendAdapter } from 'rspreadsheet';
import 'rspreadsheet/tokens.css';

const backend = new WasmBackendAdapter({ localeId: 'en-US' });
await backend.init();

backend.setCellInput(0, 0, 0, '10');
backend.setCellInput(0, 1, 0, '=A1*2');

document.getElementById('sheet').backend = backend;
```

Sheets, rows and columns are numbered from 0. Vite and webpack 5 bundle the WebAssembly file without configuration. For a page without a build step, see [`examples/vanilla-html`](examples/vanilla-html).

Open and save files through the backend:

```js
await backend.loadBytes(new Uint8Array(await file.arrayBuffer())); // .xlsx, .xls or .csv
const bytes = await backend.saveXlsx();
```

Formulas in a file show the results saved with it. For files written by a library that does not save results, such as openpyxl, call `loadBytes(bytes, true)` to calculate them.

| Attribute | Values |
|---|---|
| `locale` | One of the 32 supported tags, such as `en-US`, `vi-VN`, or `zh-CN`. Default: the browser language, otherwise `en-US`. |
| `theme` | `light` (default), `dark`, `auto` |
| `mode` | `sheet` (default), `table`, `viewer` |
| `viewer` | Present or absent. Enables chromeless read-only viewer mode (hides toolbar and formula bar; keeps selection, Copy, Find, Zoom, and sheet tabs). |
| `readonly` | Present or absent. Blocks every edit made through the interface; scripts can still edit. |
| `compact-toolbar` | Present or absent |
| `hide-app-actions` | Present or absent. Hides host-level actions (Open, Save, Print, Theme) for embedded or desktop shells. |
| `is-share-lan` | Present or absent. Shows the LAN Share command on the Ribbon and in the File menu; hidden by default. Requires a running [collaboration server](#collaboration-server). |
| `flat` | Present or absent. Removes outer border, border-radius, and shadow for full-bleed containers. |

| Event | Raised when |
|---|---|
| `rs-cell-change` | The workbook is edited, by the user, a script, or a collaborator |
| `rs-selection-change` | The selection changes |
| `rs-sheet-change` | A sheet is added, renamed, deleted, or activated, or a file is opened |
| `rs-hyperlink-open` | The user follows a link. Call `preventDefault()` to handle it yourself. |
| `rs-print-request` | The user triggers Print (`Ctrl+P` or toolbar). Call `preventDefault()` to handle printing in the host shell. |
| `rs-save-request` | The user presses `Ctrl+S`. Call `preventDefault()` to save in the host page; otherwise the workbook is exported as `.xlsx`. |
| `rs-save-warning` | Overwriting/exporting an `.xlsx` with unsupported features (`<controls>`, `<oleObjects>`, unshifted formulas). Call `preventDefault()` (and optional `respondWith(...)`) to handle in the host shell. |
| `rs-paste-notice` | Pasting external workbook formulas from another workbook downgrades them to cached display values |
| `rs-view-change` | `showGridlines` or `showFormulas` changes for the active sheet |
| `rs-export` | The user saves or exports a file from the toolbar. Without `preventDefault()`, the browser downloads the file. |
| `rs-locale-change` | The interface language changes |
| `rs-error` | An operation fails |

With a content security policy, allow WebAssembly: `script-src 'self' 'wasm-unsafe-eval'`. Neither `unsafe-eval` nor inline styles are required for `<r-spreadsheet>`.

### Single-`<script>` Embeddable Viewer (`@rspreadsheet/viewer`)

For static pages, legacy jQuery/Vue 2.7 apps, or iframe preview dialogs without a bundler:

```html
<div id="preview" style="width: 100%; height: 600px;"></div>
<script src="/lib/rspreadsheet-viewer.iife.js"></script>
<script>
  RSpreadsheetViewer.preview('#preview', '/reports/sample.xlsx', {
    locale: 'zh-CN',
    onReady: (info) => console.log('Visible sheets:', info.visibleSheetCount),
    onError: (err) => console.error(err.code, err.message),
  });
</script>
```

`RSpreadsheetViewer.preview` and `RSpreadsheetViewer.mount` accept `ArrayBuffer`, `Uint8Array`, `Blob`, `File`, and URL strings, auto-detect `.xls` files by content, support `Ctrl+C` and right-click Copy over plain HTTP, and include Vue 2.7 (`window.RSpreadsheetViewerVue2` / `@rspreadsheet/viewer/vue2`) and Vue 3 (`@rspreadsheet/viewer/vue3`) wrappers. See [`packages/viewer/README.md`](packages/viewer/README.md), [`docs/MIGRATION-VIEWER.md`](docs/MIGRATION-VIEWER.md), and the runnable jQuery + Vue 2.7 + iframe sample in [`examples/iframe-vue2-preview/`](examples/iframe-vue2-preview/).

### React

```tsx
import { useEffect, useState } from 'react';
import { WasmBackendAdapter } from 'rspreadsheet';
import { RSpreadsheet, useRSpreadsheet } from 'rspreadsheet/react';
import 'rspreadsheet/tokens.css';

export function Sheet() {
  const { ref, api } = useRSpreadsheet();
  const [backend, setBackend] = useState<WasmBackendAdapter>();

  useEffect(() => {
    const adapter = new WasmBackendAdapter({ localeId: 'en-US' });
    void adapter.init().then(() => setBackend(adapter));
    return () => adapter.dispose();
  }, []);

  return (
    <div style={{ height: 600, display: 'flex', flexDirection: 'column' }}>
      <button onClick={() => void api.saveXlsx()}>Save</button>
      <RSpreadsheet ref={ref} backend={backend} locale="en-US" />
    </div>
  );
}
```

The component accepts `readOnly`, `viewer`, `mode` (`'sheet' | 'table' | 'viewer'`), `compactToolbar`, `hideAppActions`, `isShareLan` (shows LAN Share; off by default), `flat`, `locale` (32 supported tags), `theme`, `collab`, and `plugins`, and reports changes through `onCellChange`, `onSelectionChange`, `onSheetChange`, `onHyperlinkOpen`, `onPrintRequest`, `onSaveWarning`, `onExport`, and `onError`. The ref handle also exposes `getUnsupportedContent()`. A complete project is available in [`examples/react-vite`](examples/react-vite).

### WinForms

The control requires the [Microsoft Edge WebView2 Runtime](https://developer.microsoft.com/microsoft-edge/webview2/).

```csharp
using RSpreadsheet.WinForms;

var sheet = new RSpreadsheetControl { Dock = DockStyle.Fill, Culture = "en-US" };
Controls.Add(sheet);

await sheet.EnsureInitializedAsync();
await sheet.LoadFileAsync("report.xlsx");
byte[] bytes = await sheet.ExportXlsxBytesAsync();
await sheet.PrintToPdfAsync("report.pdf");
```

Call these methods on the UI thread, for example from the form's `Load` event. Set `ReadOnly` (or `DisplayMode = RSpreadsheetDisplayMode.Viewer`) to restrict edits, `Culture` (`"vi-VN"`, `"en-US"`, `"zh-CN"`) for localization, `IsShareLan = true` to show the LAN Share command (hidden by default), and handle `CellChanged`, `SelectionChanged`, `HyperlinkOpening`, and `ErrorOccurred` to follow the user.

The package copies a `wwwroot` directory to the build output. Deploy it next to the executable, including when publishing as a single file. If the application already uses WebView2, call `SharedWebViewEnvironment.Configure(userDataFolder: ...)` before creating the first control to set the user data folder.

A complete project is available in [`examples/winforms-net10`](examples/winforms-net10).

### Collaboration server

```bash
RSPREADSHEET_PIN=482910 ./target/release/rspreadsheet-server --bind 127.0.0.1 --port 8787 --room demo
```

See [`docs/SELF_HOSTING.md`](docs/SELF_HOSTING.md) for authentication, persistence, and Docker, and [`examples/collab-lan`](examples/collab-lan) for a client.

## Desktop application on macOS (beta)

The macOS application requires macOS 12 or later and runs on Apple silicon and Intel. It is a beta: report problems in the issue tracker.

1. Open `RSpreadsheet-<version>-macos.dmg` and drag RSpreadsheet to Applications.
2. Open RSpreadsheet. macOS blocks the first start, because the application is not notarized by Apple.
3. In System Settings → Privacy & Security, select **Open Anyway** next to RSpreadsheet, then confirm.

To build it on a Mac, run `pnpm build`, then `cargo build --release -p rspreadsheet-desktop` and `bash apps/desktop/installer/macos.sh <output folder> target/release/rspreadsheet`.

## Development

```bash
cargo test --workspace
cargo clippy --workspace --all-targets -- -D warnings
pnpm -r run typecheck
pnpm test
dotnet test dotnet/RSpreadsheet.sln -c Release
```

End-to-end tests drive the built packages. Run them after `pnpm build`; they require Chrome or Edge.

```bash
cargo build --release -p rspreadsheet-server  # rebuild after any change to crates/: collab tests run target/release
pnpm --filter rspreadsheet-e2e run e2e        # user interface and collaboration
pnpm --filter rspreadsheet-e2e run consumer   # installation into an empty project (Vite, webpack, SSR)

cargo build -p rspreadsheet-desktop           # rebuild after any change to apps/desktop: desktop test runs target/debug
pnpm --filter rspreadsheet-e2e run windows    # WinForms control and desktop application (Windows only)
RSPREADSHEET_APP=<path to RSpreadsheet.app> pnpm --filter rspreadsheet-e2e run macos  # desktop application (macOS only)
E2E_BROWSER=webkit pnpm --filter rspreadsheet-e2e run e2e  # user interface on WebKit; clipboard and touch tests need Chrome
```

## Documentation

- [Help](docs/HELP.md): using the spreadsheet, keyboard shortcuts, embedding, troubleshooting
- [Function reference](docs/FUNCTIONS.md): all 506 functions with their arguments
- [Viewer migration guide](docs/MIGRATION-VIEWER.md) (migrating from `jsPreviewExcel` / `@vue-office/excel` to `@rspreadsheet/viewer`)
- [Iframe + Vue 2.7 preview sample](examples/iframe-vue2-preview/)
- [Architecture](docs/ARCHITECTURE.md) *(Vietnamese)*
- [Plugin guide](docs/PLUGIN_GUIDE.md) *(Vietnamese)*
- [Self-hosting](docs/SELF_HOSTING.md) *(Vietnamese)*

## Contributing

Bug reports and pull requests are welcome. See [CONTRIBUTING.md](CONTRIBUTING.md) for the development setup and required checks.

## Supporting the project

RSpreadsheet is free, open-source software maintained independently. If it saves you time or supports your work, there are two ways to help improve it:

- **Contribute to the source code:** fix a bug, add a feature, or improve the tests, documentation, and translations. Start with [CONTRIBUTING.md](CONTRIBUTING.md), then open a [pull request](https://github.com/Ndqitisme/RSpreadSheet/pulls) or report a problem in [Issues](https://github.com/Ndqitisme/RSpreadSheet/issues).
- **Donate:** support ongoing development via Wise or Remitly, using the details below.

**Donate via Wise / Remitly (Vietnam Bank Transfer)**

- **Recipient's Currency:** `VND` (Vietnamese Dong)
- **Account Holder Name:** `NGUYEN DUC QUI`
- **Bank Name:** `VietinBank` (Vietnam Joint Stock Commercial Bank for Industry and Trade)
- **Account Number:** `106875866606`
- **Reference / Message:** Your name or message

## License

Licensed under either of

- [Apache License, Version 2.0](LICENSE-APACHE)
- [MIT License](LICENSE-MIT)

at your option.
