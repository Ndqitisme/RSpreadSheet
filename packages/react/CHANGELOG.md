# @rspreadsheet/react

## 0.1.5

### Patch Changes

- Updated dependencies
  - @rspreadsheet/core@0.1.5
  - @rspreadsheet/collab@0.1.5
  - @rspreadsheet/plugin-sdk@0.1.5

## 0.1.3

### Patch Changes

- LAN Share is hidden by default. Turn it on with `isShareLan: true` in `RSpreadsheetEditor.init`, the `isShareLan` prop of `<RSpreadsheet />`, or the `is-share-lan` attribute of `<r-spreadsheet>`; the Ribbon button and the File menu entry then appear, also together with `hide-app-actions`. The single-`<script>` editor now includes the LAN client, loaded only when the user connects.
- Files of up to 512 MiB open, four times the previous limit of 128 MiB. Loading grows the WebAssembly memory in larger steps, and cells and strings written with a namespace prefix, as the Open XML SDK writes them, take the fast path: a 361 MiB workbook of 951,774 rows loads about three times faster.
- Save, Export XLSX and Export CSV download the file when the page does not handle `rs-export`. A page that saves the file itself calls `preventDefault()` on the event, or uses `onExport` in React.
- Updated dependencies
  - @rspreadsheet/core@0.1.3
  - @rspreadsheet/collab@0.1.3
  - @rspreadsheet/plugin-sdk@0.1.3

## 0.1.2

### Patch Changes

- Updated dependencies
  - @rspreadsheet/core@0.1.2
  - @rspreadsheet/collab@0.1.2
  - @rspreadsheet/plugin-sdk@0.1.2

## 0.1.1

### Patch Changes

- @rspreadsheet/collab@0.1.1
- @rspreadsheet/core@0.1.1
- @rspreadsheet/plugin-sdk@0.1.1

## 0.1.0

### Minor Changes

- d446436: ### Ultra-Light Embeddable Viewer (`@rspreadsheet/viewer`)

  - Added `crates/rspreadsheet-viewer-wasm` (`ViewerEngine`, compiled with `[profile.viewer-wasm]` + `wasm-opt -Oz --converge`) and the `@rspreadsheet/viewer` package for single-`<script>` static pages, iframe previews, Vue 2.7 (`window.RSpreadsheetViewerVue2` / `@rspreadsheet/viewer/vue2`), Vue 3 (`@rspreadsheet/viewer/vue3`), and ESM hosts.
  - Ships pre-compressed `rspreadsheet_viewer_bg.wasm.gz` decoded via `DecompressionStream('gzip')` (`~370 KB` startup wire transfer over uncompressed HTTP, `~325 KB` gzip-9), with zero-config OLE2 `.xls` auto-detection and lazy recalculation for workbooks with uncached formula values.

  ### Embedded Drawings, Shapes & Print/PDF Support

  - Added OpenXML DrawingML parsing and lazy-DEFLATE `MediaStore` (`>= 256 KiB` kept compressed in RAM, magic-byte MIME sniffing for PNG/JPEG/BMP/GIF/WebP/EMF/WMF even without file extensions) with lossless `.xlsx` round-trip and automatic anchor shifting on row/column insert/delete.
  - Added viewport-bounded LRU `DrawingLayer` (`1.5×` prefetch, 32-bitmap / 48 MiB RGBA budget with explicit `bitmap.close()`) rendering images (with `srcRect` crop, rotation, and flip), preset shapes, textboxes, connectors, and labeled EMF/WMF/Chart placeholders across 4 freeze panes and Light-Paper vector print/PDF exports.

  ### 313 Built-In Functions, Smart Data Tools & Formula UX

  - Expanded the calculation engine to 313 Excel and Google Sheets functions (`REGEXMATCH`, `SPLIT`, `JOIN`, `FLATTEN`, `COUNTUNIQUE`, `COUNTUNIQUEIFS`, `SORTN`, `MODE.MULT`, `FREQUENCY`, `ARRAYFORMULA`, regex `XLOOKUP`/`XMATCH`).
  - Added pure-Rust `smart_data.rs`: Flash Fill (`Ctrl+E`), Smart Data Cleanup (Trim Whitespace, Cleanup Suggestions, Convert Text to Numbers, Change Case, Remove Blank Rows), Column Stats, Randomize Range, Fill Down/Right, and strictly local per-viewer Filter Views.
  - Added 313-function Formula Autocomplete with parameter hints, color-coded reference highlights and Point Mode, Searchable Data Validation dropdowns with colored chips, Focus Crosshair, and persistent `showGridlines`/`showFormulas` (`Ctrl+\``) view flags.

  ### Viewer Mode, `zh-CN` Locale, HTTP Clipboard, Reliability & Desktop Polish

  - Added chromeless `viewer` / `mode="viewer"` support across `<r-spreadsheet>`, `<RSpreadsheet />`, and `RSpreadsheet.WinForms`, plus `hide-app-actions` / `flat` embedding attributes and `rs-print-request` / `onPrintRequest`.
  - Added full Simplified Chinese (`zh-CN`) localization (including `[$-804]` and `yyyy"年"m"月"d"日"` date formatting, 313-function catalog docs, and case-insensitive `PluginRegistry` lookup) alongside `vi-VN` (default) and `en-US`.
  - Added non-secure HTTP clipboard copy fallback (`Ctrl+C` and context-menu Copy exporting HTML + TSV across plain HTTP hosts, iframes, and Shadow DOM) with explicit error notifications.
  - Hardened UTF-8 string slicing across all Rust crates (`rspreadsheet_model::utf8`, including server authentication credential parsing) and added automatic WASM trap recovery (`isWasmTrapError` / `resetWasmRuntime`) allocating a fresh `WebAssembly.Memory` after runtime traps.
  - Added shared Rust-"R" brand emblem (`BRAND_LOGO_SVG` / `renderBrandLogoSvg`) in `@rspreadsheet/theme`, plus native Windows COM STA `IFileOpenDialog`/`IFileSaveDialog` (0% idle/dialog CPU) and binary `POST /__ipc/recovery-save` in `apps/desktop`.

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
- dad21c8: ### One colour family and motion that follows the work
  - **Palette:** light and dark take every grey from the hue of one petrol-blue accent, the complement of the logo's rust. New tokens: `--rs-ember`, `--rs-desk`, `--rs-scrim`, `--rs-duration-glide`, `--rs-duration-dialog-out`, `--rs-ease-pop`. Hosts that override `--rs-*` tokens or pass theme overrides keep their colours.
  - **Motion:** the ribbon and sheet tab line, the row under the pointer in a menu and the chosen suggestion slide to their new place; popups and dialogs fade out; a fill shows where it landed. Typing, selecting and scrolling stay without animation, and `prefers-reduced-motion` leaves only short fades.
  - **Suggestions:** the arrow keys keep the chosen function in view while typing in the formula bar, as they already did in a cell.
- Updated dependencies [d991b8f]
- Updated dependencies [55a7491]
- Updated dependencies [e121aa8]
- Updated dependencies [95b6b62]
- Updated dependencies [99d4311]
- Updated dependencies [9879076]
- Updated dependencies [3e356ac]
- Updated dependencies [dad21c8]
- Updated dependencies [e121aa8]
- Updated dependencies [e121aa8]
- Updated dependencies [e121aa8]
- Updated dependencies [e121aa8]
- Updated dependencies [d446436]
  - @rspreadsheet/core@0.1.0
  - @rspreadsheet/collab@0.1.0
  - @rspreadsheet/plugin-sdk@0.1.0
