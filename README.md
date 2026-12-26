# RSpreadsheet

[![CI](https://github.com/Ndqitisme/RSpreadSheet/actions/workflows/ci.yml/badge.svg)](https://github.com/Ndqitisme/RSpreadSheet/actions/workflows/ci.yml)
[![License: MIT OR Apache-2.0](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue.svg)](#license)

RSpreadsheet is an embeddable spreadsheet engine and grid component written in Rust and compiled to WebAssembly. It is available as a Web Component, a React component, a WinForms control and a standalone desktop application.

![RSpreadsheet running in the browser](docs/images/screenshot.png)

> [!NOTE]
> RSpreadsheet is at version 0.1.0. The public API may change before 1.0. See [Differences from Excel](#differences-from-excel) before replacing Excel in an existing workflow.

## Table of contents

- [Features](#features)
- [Differences from Excel](#differences-from-excel)
- [Packages](#packages)
- [Building from source](#building-from-source)
- [Usage](#usage)
- [Development](#development)
- [Documentation](#documentation)
- [Contributing](#contributing)
- [License](#license)

## Features

**Calculation and files**

- **Formula engine**: 303 Excel functions, including dynamic arrays (`FILTER`, `SORT`, `UNIQUE`, `GROUPBY`), `XLOOKUP`, `LET` and `LAMBDA`, with incremental recalculation. Host applications can register their own functions.
- **File formats**: reads and writes `.xlsx` and `.csv`, reads legacy `.xls`. Parts of an `.xlsx` package that the engine does not interpret, such as charts, pivot tables and VBA projects, are kept when the file is saved. Macros are never executed.
- **Printing**: print preview, and PDF export from the WinForms control.

**Editing**

- Formatting, merged cells, frozen panes, row and column sizing, fill handle with number and date series, notes, hyperlinks and defined names.
- Paste Special: values, formulas, formats, notes, validation, column widths, arithmetic operations and transpose.
- Undo and redo for every operation, including sheet and structure changes. The clipboard exchanges tables with Excel and other applications.

**Data tools**

- **Text to Columns**, by delimiter or fixed width, with a preview.
- **Remove Duplicates** over the columns you choose.
- **Filters** by value, condition, top or bottom items and color, and **multi-level sorting** by value or color.
- **Data validation** with drop-down lists, input messages and error alerts.
- **Conditional formatting**: rules, color scales, data bars and icon sets.
- **Subtotal**, **Goal Seek** and **pivot summaries** based on `GROUPBY` and `PIVOTBY`.

**Integration**

- **Hosts**: Web Component, React, WinForms and desktop, with the same commands, events and read-only mode.
- **Localization**: `vi-VN` and `en-US` number formats, argument separators and user interface.
- **Themes**: light and dark, with adjustable design tokens.
- **Collaboration**: CRDT-based synchronization through a self-hosted server, with PIN, bearer token or HMAC authentication. Undo affects only the user's own changes.
- **Plugins**: typed plugin SDK for custom functions, cell decorators, toolbar and menu items, locales, themes and synchronization adapters.

## Differences from Excel

- Charts, images and shapes are kept in the file but are not drawn.
- Row and column grouping is kept in the file but has no outline controls.
- Pivot summaries are formulas. PivotTables already in a file are kept but cannot be refreshed.
- Dynamic date filters (such as "this month") and icon filters are dropped when a file is opened.
- Pasting over cells that another formula refers to keeps the reference instead of turning it into `#REF!`.
- Conflicting edits of the same cell by two collaborators are resolved in favor of the later one.

Not planned: VBA execution, Power Query, Power Pivot (DAX) and Python in Excel.

## Packages

The packages are not published to npm, NuGet or crates.io yet. Build them from this repository.

| Package | Description |
|---|---|
| [`@rspreadsheet/core`](packages/core) | `<r-spreadsheet>` Web Component, Canvas renderer and input handling |
| [`@rspreadsheet/react`](packages/react) | React 18 and 19 component and hooks |
| [`@rspreadsheet/wasm`](packages/wasm) | WebAssembly engine (2.4 MB, 890 kB gzipped) |
| [`@rspreadsheet/wasm-xls`](packages/wasm-xls) | Optional `.xls` reader, loaded on demand (790 kB, 400 kB gzipped) |
| [`@rspreadsheet/theme`](packages/theme) | Design tokens and icons |
| [`@rspreadsheet/plugin-sdk`](packages/plugin-sdk) | Plugin interfaces and registry |
| [`@rspreadsheet/collab`](packages/collab) | Collaboration client |
| [`@rspreadsheet/server`](packages/server) | Node.js wrapper for the collaboration server |
| [`RSpreadsheet.WinForms`](dotnet/RSpreadsheet.WinForms) | WinForms control for .NET 8 and .NET 10, based on WebView2 |
| [`apps/desktop`](apps/desktop) | Standalone desktop application |

The Rust crates are located in [`crates/`](crates). See [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) for their responsibilities.

## Building from source

### Prerequisites

- Rust 1.92 or later (desktop app; the library, server and WASM crates build with 1.89) with the `wasm32-unknown-unknown` target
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
pnpm build
```

To use the packages in another project, create tarballs with `pnpm pack` in each package directory and install them together.

```bash
# NuGet package
dotnet pack dotnet/RSpreadsheet.WinForms/RSpreadsheet.WinForms.csproj -c Release -o artifacts/nuget

# Collaboration server and desktop application
cargo build --release -p rspreadsheet-server -p rspreadsheet-desktop
```

## Usage

### Web Component

```html
<r-spreadsheet id="sheet" locale="en-US" theme="light" style="display: block; height: 600px"></r-spreadsheet>
```

```js
import { WasmBackendAdapter, defineSpreadsheetElement } from '@rspreadsheet/core';
import '@rspreadsheet/theme/tokens.css';

defineSpreadsheetElement();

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
| `locale` | `vi-VN` (default), `en-US` |
| `theme` | `light` (default), `dark`, `auto` |
| `readonly` | Present or absent. Blocks every edit made through the interface; scripts can still edit. |
| `compact-toolbar` | Present or absent |

| Event | Raised when |
|---|---|
| `rs-cell-change` | The workbook is edited, by the user, a script or a collaborator |
| `rs-selection-change` | The selection changes |
| `rs-sheet-change` | A sheet is added, renamed, deleted or activated, or a file is opened |
| `rs-hyperlink-open` | The user follows a link. Call `preventDefault()` to handle it yourself. |
| `rs-export` | The user exports a file from the toolbar |
| `rs-error` | An operation fails |

With a content security policy, allow WebAssembly: `script-src 'self' 'wasm-unsafe-eval'`. Neither `unsafe-eval` nor inline styles are required.

### React

```tsx
import { useEffect, useState } from 'react';
import { WasmBackendAdapter } from '@rspreadsheet/core';
import { RSpreadsheet, useRSpreadsheet } from '@rspreadsheet/react';
import '@rspreadsheet/theme/tokens.css';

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

The component accepts `readOnly`, `theme`, `collab` and `plugins`, and reports changes through `onCellChange`, `onSelectionChange`, `onSheetChange`, `onHyperlinkOpen` and `onError`. A complete project is available in [`examples/react-vite`](examples/react-vite).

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

Call these methods on the UI thread, for example from the form's `Load` event. Set `ReadOnly` to block edits, and handle `CellChanged`, `SelectionChanged`, `HyperlinkOpening` and `ErrorOccurred` to follow the user.

The package copies a `wwwroot` directory to the build output. Deploy it next to the executable, including when publishing as a single file. If the application already uses WebView2, call `SharedWebViewEnvironment.Configure(userDataFolder: ...)` before creating the first control to set the user data folder.

A complete project is available in [`examples/winforms-net10`](examples/winforms-net10).

### Collaboration server

```bash
RSPREADSHEET_PIN=482910 ./target/release/rspreadsheet-server --bind 127.0.0.1 --port 8787 --room demo
```

See [`docs/SELF_HOSTING.md`](docs/SELF_HOSTING.md) for authentication, persistence and Docker, and [`examples/collab-lan`](examples/collab-lan) for a client.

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
```

## Documentation

The following documents are written in Vietnamese.

- [Architecture](docs/ARCHITECTURE.md)
- [Plugin guide](docs/PLUGIN_GUIDE.md)
- [Self-hosting](docs/SELF_HOSTING.md)

## Contributing

Bug reports and pull requests are welcome. See [CONTRIBUTING.md](CONTRIBUTING.md) for the development setup and required checks.

## License

Licensed under either of

- [Apache License, Version 2.0](LICENSE-APACHE)
- [MIT License](LICENSE-MIT)

at your option.
