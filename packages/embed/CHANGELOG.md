# @rspreadsheet/embed

## 0.1.5

### Patch Changes

- `Ctrl+S` calls the new `onSave` option of `RSpreadsheetEditor.init`, or downloads the workbook without it.
- The editor starts with the ribbon folded to its tabs, which leaves more rows visible. Pass `ribbonCollapsed: false` to start with it unfolded.
- The `ribbonBar` option of `RSpreadsheetEditor.init` sets the order of the ribbon's tab row and adds buttons of the page to it, with or without a menu: `['undo', 'redo', 'locale', 'tabs', 'collapse', { label: 'Save', icon: 'save', run }]`. What comes before `'tabs'` is on the left.
- Opening and editing workbooks with many formulas, merged cells, defined names, conditional formats, subtotals or spilled arrays no longer slows down with the square of their number.
- In a low container the ribbon is no longer covered by the formula bar.
- Updated dependencies
  - @rspreadsheet/core@0.1.5
  - @rspreadsheet/wasm-xls@0.1.5
  - @rspreadsheet/viewer@0.1.5
  - @rspreadsheet/wasm@0.1.5

## 0.1.3

### Patch Changes

- LAN Share is hidden by default. Turn it on with `isShareLan: true` in `RSpreadsheetEditor.init`, the `isShareLan` prop of `<RSpreadsheet />`, or the `is-share-lan` attribute of `<r-spreadsheet>`; the Ribbon button and the File menu entry then appear, also together with `hide-app-actions`. The single-`<script>` editor now includes the LAN client, loaded only when the user connects.
- Files of up to 512 MiB open, four times the previous limit of 128 MiB. Loading grows the WebAssembly memory in larger steps, and cells and strings written with a namespace prefix, as the Open XML SDK writes them, take the fast path: a 361 MiB workbook of 951,774 rows loads about three times faster.
- On phones, and in any place up to 640px wide, the editor has one row of buttons, the formula bar, the sheet and its tabs; the format button opens the Ribbon. One finger scrolls, two zoom, a tap selects, a second tap types, a held finger opens the menu, and the round handle extends the selection. The page needs `<meta name="viewport" content="width=device-width, initial-scale=1">`.
- While a formula is typed, the function list and the argument hint no longer cover the formula, neither in its cell nor in the formula bar, and stay inside the grid. The hint has a line for each argument that says what to enter, marks the one being typed, also for repeated arguments such as `criteria_range2`, and can be collapsed. A long formula in the last row shows whole.
- The viewer: on touch screens one finger scrolls, two zoom, a tap selects and a held finger offers Copy.
- The messages of `editor.on('error')` and of the rejected calls are in the language of the editor for all 32 languages, not only Vietnamese, English and Chinese.
- Updated dependencies
- Updated dependencies
  - @rspreadsheet/core@0.1.3
  - @rspreadsheet/wasm-xls@0.1.3
  - @rspreadsheet/viewer@0.1.3
  - @rspreadsheet/wasm@0.1.3

## 0.1.2

### Patch Changes

- Add 32 world languages (including Vietnamese `vi-VN`, English `en-US`, Simplified/Traditional Chinese, Japanese, Korean, European, South/Southeast Asian, and RTL Arabic/Hebrew/Persian/Urdu) with automatic initial locale detection: explicit `locale` on init wins, otherwise web detects browser language (`navigator.languages` / `navigator.language`) and Desktop detects OS language (`GetUserDefaultLocaleName` / `GetUserDefaultUILanguage`), falling back to `en-US`. Reorder the Ribbon right cluster to place the searchable globe language switcher (`[Globe + Current Language]`) left of `[Share]` and move the Ribbon collapse toggle (`^`) to the far right, with lazy per-locale packs keeping startup bundle size within budget.
- Updated dependencies
  - @rspreadsheet/core@0.1.2
  - @rspreadsheet/viewer@0.1.2
  - @rspreadsheet/wasm@0.1.2
  - @rspreadsheet/wasm-xls@0.1.2

## 0.1.1

### Patch Changes

- Updated dependencies [5191a15]
  - @rspreadsheet/viewer@0.1.1
  - @rspreadsheet/core@0.1.1
  - @rspreadsheet/wasm@0.1.1
  - @rspreadsheet/wasm-xls@0.1.1

## 0.1.0

### Minor Changes

- e121aa8: ### Charts are drawn from the cells, and can be made and edited
  - **Opened files:** column, bar, line, area, pie, doughnut, scatter and combined charts are drawn from the current values, on the sheet, on paper and in the viewer. Radar, bubble, stock, surface and the newer Excel kinds keep their placeholder.
  - **References:** charts follow inserted and deleted rows and columns and renamed sheets, on screen and in the saved file. A chart nobody touched is saved byte for byte.
  - **New charts:** `Alt+F1`, or Chart on the Insert tab, which asks for the kind, range, titles, legend and labels and shows the result. A double click on a chart opens the same dialog. All of it can be undone and is saved as an Excel chart.
  - **Viewer and embed:** copy the new `rspreadsheet-charts.js` (`rspreadsheet-charts.<hash>.js` in the embed) along with the other files; it is loaded only for files with charts. `chartsUrl` tells the viewer where it is.
- 99d4311: ### Single-Script Embeddable Editor & Deployment Bundle (`@rspreadsheet/embed`)
  - Added `@rspreadsheet/embed` (`window.RSpreadsheetEditor`) for legacy single-`<script>` web pages without bundlers, shipping self-contained Viewer and Editor IIFEs, content-hashed `.wasm` / `.wasm.gz` binaries, lazy `.xls` / uncached-formula loaders, `VERSION.json` (with clean/dirty git commit stamping), `README.zh-CN.md`, and dual MIT / Apache-2.0 licenses in both `packages/embed/dist/` and `artifacts/embed/rspreadsheet/`.
  - Added `RSpreadsheetViewer.init(container, options)` with `.preview(source)` alias and unknown legacy option tolerance in `@rspreadsheet/viewer`.
  - Added overwrite save-warning confirmation to `saveBlob()` / `saveBytes()` with `SaveCancelledError` / `RSpreadsheetEditor.isSaveCancelled(err)`, sync/async `onSaveWarning` interception (`preventDefault`, `cancel`, `proceed`, `respondWith`), and optional `onSaveAs` (hiding Save As in the built-in embed modal by default).
- e121aa8: ### Pivot tables that can be changed
  - **Pivot Table:** up to three row and two column fields, several values with their own summary, parts of a total, dates by day, month, quarter or year, filters, sorting, subtotals and the highest or lowest groups, with a preview.
  - **Edit Pivot Table:** the settings are read back from the formula, also after `.xlsx` or in a shared workbook, and changed in place.
  - **Engine:** `WorkbookEngine` has `evaluate`, `tables` and `formula_area`, all read-only.
- e121aa8: ### Dialogs load when they are first used
  - **Startup:** the dialogs of Print Preview, formatting rules, Name Manager, Column Stats, Data Cleanup, Text to Columns, filter conditions, Filter Views, Goal Seek, Subtotal and Pivot Table are in a file of their own. The embedded editor starts no heavier than before, charts and row groups included.
  - **Embed:** copy the new `rspreadsheet-editor-extras.<hash>.js` along with the other files. `setExtrasLoader` tells `@rspreadsheet/core` where the file is on a page without a bundler.
  - **`openPrintPreview()`** returns before the dialog is there the first time it is used.
- e121aa8: ### Text in alphabetical order
  - `SORT`, `SORTBY`, `GROUPBY`, `PIVOTBY`, `<` and `>`, and approximate lookups put accented letters where a dictionary has them, as Excel does: `Áo` before `Bát`, `Đinh` before `Gạo`. They used to come after `z`.
  - A range that a formula fills has one outline instead of one around every cell.

### Patch Changes

- d991b8f: ### Structured tables, collaboration hardening, safety limits, and code hygiene
  - **Excel structured table references & stale-value indicator:** Parse, evaluate, shift, undo, collaborate, and round-trip Excel table references (`Table1[Col]`, `Table1[[#This Row],[Col]]`, `[@Col]`, `#All`, `#Headers`, `#Data`, `#Totals`) in `.xlsx` and CRDT rooms. Mark unparseable/verbatim formulas and their downstream dependents with the formula-bar stale-value indicator (`vi-VN`, `en-US`, `zh-CN`).
  - **RSWS v2 version compatibility handshake:** Negotiate `protocol_version` during `CLIENT_HELLO` handshake and return structured `INVALID_PROTOCOL` (`1001`) directional upgrade messages (`client` vs `server`) across `vi-VN`, `en-US`, and `zh-CN` while preserving backward-compatible loading of legacy `0.1.0` snapshots and delta-only WAL files.
  - **Quarantine server-rejected collaboration ops:** Retain ops rejected with `FORBIDDEN_WRITE`, `FRAME_TOO_LARGE`, or `MALFORMED_FRAME` in a dedicated `rejected_deltas` store instead of silently discarding them, match ACKs by exact client sequence, keep subsequent edits flowing, and show localized backup guidance.
  - **Configurable collaboration room time zone:** Add `--timezone` / `RSPREADSHEET_TIMEZONE` (defaulting to UTC) synced via `SERVER_WELCOME` so all participants and server-exported `.xlsx` files compute identical `TODAY()`/`NOW()` values.
  - **Large attachment chunking & omission notice:** Chunk oversized collaboration attachments safely (64 MiB/part, 128 MiB in-flight cap), preserve `SheetBaseline` when omitting attachments, and notify joining peers via localized notices when attachments exceed transfer caps.
  - **Core security, stability & viewer hardening:** Enforce `peer_id` ownership and `StateVector` peer caps in `rspreadsheet-server`, bound DrawingML recursion depth and multi-sheet axis allocation in `rspreadsheet-xlsx`, enforce Excel's 32,767-char string cap and integer overflow guards in `rspreadsheet-calc`, guard multi-instance `ViewerEngine` trap recovery, isolate `readOnly` view toggles, localize structured `[WASM_*]` engine errors across 3 locales, and remove `StandaloneLightBackend` from `rspreadsheet-editor.iife.js`.
- 55a7491: ### Balanced ribbon
  - **Top row:** the tabs stand in the middle of the window with search beside them, File and the quick buttons on the left, Share on the right.
  - **Commands:** large buttons line up with the two rows of small ones, groups keep the same gap on every tab and stay together in the middle of a wide window. When room runs out, pairs of buttons fold into icons one after another before anything else shrinks.
  - **More commands in view:** Insert has delete rows and columns, paste special, fill, tab colour and hide sheet; Formulas has more functions and column statistics; View has the three view modes.
  - **Name box and formula box** are two fields that line up with the ribbon card. The grid keeps its height.
  - New tokens: `--rs-bar`, `--rs-bar-hover`, `--rs-toggle`, `--rs-line`.
- 95b6b62: ### External workbooks, collaboration and saving
  - Formulas that read other workbooks use the values cached in the file. A value that cannot be refreshed is kept and marked as outdated.
  - Collaboration rooms carry the parts of the `.xlsx` file the editor does not edit (images, tables, protection, external links). Rooms and clients must run the same version: older clients cannot read the new messages.
  - A room opens when one attached part is larger than a message. The room keeps that part when it saves the file.
  - The server keeps the saved results of functions it does not support, such as add-in functions, instead of writing `#NAME?`.
  - Filling or pasting a formula with a reference moved off the sheet gives `#REF!` instead of the value of the source cell.
- 07c28f7: Large workbooks respond faster, with the same results. Lookups, running totals, `COUNTIF`/`SUMIFS` and `RANK` over a long column share one index of it, inserting or deleting rows and columns leaves unaffected formulas alone, and `.xlsx` files open and save about 2.5 times faster. The engine download grows by 18% (gzip), and files saved in the browser by 1 to 2%. A circular reference through a cell that a lookup or conditional sum does not look at now stays `#CALC!` after an edit.
- 8a499a9: Recalculating a whole workbook takes about half the time, and inserting or deleting rows and columns no longer recalculates formulas that only read single cells. A formula typed into a General cell brings a number format, as in Excel: `=TODAY()` shows a date, and `=A1+7` or `=SUM(A1:A9)` follow the cells they read. Ctrl+Shift+Enter formulas fill their whole area, with `#N/A` where the result is too short. `PERMUT` with huge arguments no longer freezes, and `COMBIN`, `COMBINA`, `MULTINOMIAL`, `GAMMA`, `RANK`, `DATE`, `CHOOSE`, `ADDRESS`, `MATCH`, `SEQUENCE`, `RANDARRAY` and `NUMBERVALUE` follow Excel in more cases, as does `@` inside functions that need a reference.
- dad21c8: ### One colour family and motion that follows the work
  - **Palette:** light and dark take every grey from the hue of one petrol-blue accent, the complement of the logo's rust. New tokens: `--rs-ember`, `--rs-desk`, `--rs-scrim`, `--rs-duration-glide`, `--rs-duration-dialog-out`, `--rs-ease-pop`. Hosts that override `--rs-*` tokens or pass theme overrides keep their colours.
  - **Motion:** the ribbon and sheet tab line, the row under the pointer in a menu and the chosen suggestion slide to their new place; popups and dialogs fade out; a fill shows where it landed. Typing, selecting and scrolling stay without animation, and `prefers-reduced-motion` leaves only short fades.
  - **Suggestions:** the arrow keys keep the chosen function in view while typing in the formula bar, as they already did in a cell.
- Updated dependencies [d991b8f]
- Updated dependencies [55a7491]
- Updated dependencies [e121aa8]
- Updated dependencies [95b6b62]
- Updated dependencies [99d4311]
- Updated dependencies [07c28f7]
- Updated dependencies [9879076]
- Updated dependencies [3e356ac]
- Updated dependencies [d202600]
- Updated dependencies [8a499a9]
- Updated dependencies [dad21c8]
- Updated dependencies [e121aa8]
- Updated dependencies [e121aa8]
- Updated dependencies [e121aa8]
- Updated dependencies [e121aa8]
- Updated dependencies [d446436]
- Updated dependencies [7bcb757]
  - @rspreadsheet/wasm@0.1.0
  - @rspreadsheet/wasm-xls@0.1.0
  - @rspreadsheet/core@0.1.0
  - @rspreadsheet/viewer@0.1.0
