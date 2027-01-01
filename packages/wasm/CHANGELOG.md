# @rspreadsheet/wasm

## 0.1.5

### Patch Changes

- Opening and editing workbooks with many formulas, merged cells, defined names, conditional formats, subtotals or spilled arrays no longer slows down with the square of their number.

## 0.1.3

### Patch Changes

- Files of up to 512 MiB open, four times the previous limit of 128 MiB. Loading grows the WebAssembly memory in larger steps, and cells and strings written with a namespace prefix, as the Open XML SDK writes them, take the fast path: a 361 MiB workbook of 951,774 rows loads about three times faster.

## 0.1.2

### Patch Changes

- Add 32 world languages (including Vietnamese `vi-VN`, English `en-US`, Simplified/Traditional Chinese, Japanese, Korean, European, South/Southeast Asian, and RTL Arabic/Hebrew/Persian/Urdu) with automatic initial locale detection: explicit `locale` on init wins, otherwise web detects browser language (`navigator.languages` / `navigator.language`) and Desktop detects OS language (`GetUserDefaultLocaleName` / `GetUserDefaultUILanguage`), falling back to `en-US`. Reorder the Ribbon right cluster to place the searchable globe language switcher (`[Globe + Current Language]`) left of `[Share]` and move the Ribbon collapse toggle (`^`) to the far right, with lazy per-locale packs keeping startup bundle size within budget.

## 0.1.1

## 0.1.0

### Minor Changes

- d991b8f: ### Structured tables, collaboration hardening, safety limits, and code hygiene
  - **Excel structured table references & stale-value indicator:** Parse, evaluate, shift, undo, collaborate, and round-trip Excel table references (`Table1[Col]`, `Table1[[#This Row],[Col]]`, `[@Col]`, `#All`, `#Headers`, `#Data`, `#Totals`) in `.xlsx` and CRDT rooms. Mark unparseable/verbatim formulas and their downstream dependents with the formula-bar stale-value indicator (`vi-VN`, `en-US`, `zh-CN`).
  - **RSWS v2 version compatibility handshake:** Negotiate `protocol_version` during `CLIENT_HELLO` handshake and return structured `INVALID_PROTOCOL` (`1001`) directional upgrade messages (`client` vs `server`) across `vi-VN`, `en-US`, and `zh-CN` while preserving backward-compatible loading of legacy `0.1.0` snapshots and delta-only WAL files.
  - **Quarantine server-rejected collaboration ops:** Retain ops rejected with `FORBIDDEN_WRITE`, `FRAME_TOO_LARGE`, or `MALFORMED_FRAME` in a dedicated `rejected_deltas` store instead of silently discarding them, match ACKs by exact client sequence, keep subsequent edits flowing, and show localized backup guidance.
  - **Configurable collaboration room time zone:** Add `--timezone` / `RSPREADSHEET_TIMEZONE` (defaulting to UTC) synced via `SERVER_WELCOME` so all participants and server-exported `.xlsx` files compute identical `TODAY()`/`NOW()` values.
  - **Large attachment chunking & omission notice:** Chunk oversized collaboration attachments safely (64 MiB/part, 128 MiB in-flight cap), preserve `SheetBaseline` when omitting attachments, and notify joining peers via localized notices when attachments exceed transfer caps.
  - **Core security, stability & viewer hardening:** Enforce `peer_id` ownership and `StateVector` peer caps in `rspreadsheet-server`, bound DrawingML recursion depth and multi-sheet axis allocation in `rspreadsheet-xlsx`, enforce Excel's 32,767-char string cap and integer overflow guards in `rspreadsheet-calc`, guard multi-instance `ViewerEngine` trap recovery, isolate `readOnly` view toggles, localize structured `[WASM_*]` engine errors across 3 locales, and remove `StandaloneLightBackend` from `rspreadsheet-editor.iife.js`.
- e121aa8: ### Charts are drawn from the cells, and can be made and edited
  - **Opened files:** column, bar, line, area, pie, doughnut, scatter and combined charts are drawn from the current values, on the sheet, on paper and in the viewer. Radar, bubble, stock, surface and the newer Excel kinds keep their placeholder.
  - **References:** charts follow inserted and deleted rows and columns and renamed sheets, on screen and in the saved file. A chart nobody touched is saved byte for byte.
  - **New charts:** `Alt+F1`, or Chart on the Insert tab, which asks for the kind, range, titles, legend and labels and shows the result. A double click on a chart opens the same dialog. All of it can be undone and is saved as an Excel chart.
  - **Viewer and embed:** copy the new `rspreadsheet-charts.js` (`rspreadsheet-charts.<hash>.js` in the embed) along with the other files; it is loaded only for files with charts. `chartsUrl` tells the viewer where it is.
- 07c28f7: Large workbooks respond faster, with the same results. Lookups, running totals, `COUNTIF`/`SUMIFS` and `RANK` over a long column share one index of it, inserting or deleting rows and columns leaves unaffected formulas alone, and `.xlsx` files open and save about 2.5 times faster. The engine download grows by 18% (gzip), and files saved in the browser by 1 to 2%. A circular reference through a cell that a lookup or conditional sum does not look at now stays `#CALC!` after an edit.
- 9879076: ### Flash Fill makes fewer mistakes without telling
  - From two examples it converts units, shows amounts in thousands or millions, adds a percentage, rounds times and numbers, writes ranges such as `20-29`, and moves dates by days or months or to the end of the month.
  - Takes the whole house number of `45/7 Nguyễn Huệ`, company names without `Công ty TNHH` or `Ltd`, weeks of the year and the month, and writes `camelCase`.
  - With two or more examples, marks a cell as uncertain when only one example shows its side of a condition, when it is written unlike every example, or when it holds a part of a longer number.
  - `flashFill()` also returns `uncertainRows`, and the notice names the uncertain cells when there are up to six.
  - The `.wasm.gz` of the engine is about 3% smaller.
- 3e356ac: ### Flash Fill learns more from fewer examples
  - Learns from all examples at once how to split, join and reorder columns, take initials and parts of codes, change case, drop Vietnamese accents, and rewrite dates, numbers and phone numbers. When one rule is not enough it learns a condition, or one result for each value of a column.
  - Uses the rows still to fill to choose between rules that fit the examples equally well.
  - Leaves a row as it is when it lacks what the pattern needs, and never writes over values typed by hand when nothing explains the examples.
  - Tells which filled cells are uncertain. Correct one of them and press `Ctrl+E` again to fill the rest from the correction.
  - Fills dates and formatted numbers as values with the number format of the examples, not as text.
  - `flashFill()` also returns `skipped`, `uncertain` and `checkRow`.
- d202600: ### Function results checked against Excel
  - Every built-in function now has reference cases from outside the code base (`crates/rspreadsheet-calc/tests/conformance`); `docs/FUNCTION_ACCURACY.md` lists the result for each one.
  - Statistical, financial and engineering functions spill when they are given an array or a range.
  - `COUNTIF`/`SUMIF` criteria, `AGGREGATE`, `SUBTOTAL` on filtered tables, `INDIRECT` with R1C1 text, `XLOOKUP`/`XMATCH` on mixed data, `WORKDAY.INTL` weekend codes, `DATEDIF`, `COMPLEX` and `TEXT` follow Excel in more cases.
  - `General` shows at most 11 characters, as in Excel (`31.66666667`).
  - Text dates and numbers in formulas follow the workbook language: `"3/4/2026"` is 3 April in `vi-VN` and March 4 in `en-US`.
  - In `GROUPBY` and `PIVOTBY`, and in the pivot table dialog that uses them, the total row of a group shows the key and an empty second column, and the last row reads `Grand Total` (`Tổng Cuối` in `vi-VN`).
- 8a499a9: Recalculating a whole workbook takes about half the time, and inserting or deleting rows and columns no longer recalculates formulas that only read single cells. A formula typed into a General cell brings a number format, as in Excel: `=TODAY()` shows a date, and `=A1+7` or `=SUM(A1:A9)` follow the cells they read. Ctrl+Shift+Enter formulas fill their whole area, with `#N/A` where the result is too short. `PERMUT` with huge arguments no longer freezes, and `COMBIN`, `COMBINA`, `MULTINOMIAL`, `GAMMA`, `RANK`, `DATE`, `CHOOSE`, `ADDRESS`, `MATCH`, `SEQUENCE`, `RANDARRAY` and `NUMBERVALUE` follow Excel in more cases, as does `@` inside functions that need a reference.
- e121aa8: ### Pivot tables that can be changed
  - **Pivot Table:** up to three row and two column fields, several values with their own summary, parts of a total, dates by day, month, quarter or year, filters, sorting, subtotals and the highest or lowest groups, with a preview.
  - **Edit Pivot Table:** the settings are read back from the formula, also after `.xlsx` or in a shared workbook, and changed in place.
  - **Engine:** `WorkbookEngine` has `evaluate`, `tables` and `formula_area`, all read-only.
- e121aa8: ### Row and column groups
  - **Buttons:** sheets with groups show brackets, `+`/`−` buttons and level buttons beside the headers, also for groups made by Subtotal.
  - **Commands:** Group, Ungroup, Clear Outline, Show Detail and Hide Detail in the Data menu and the header menus; Shift+Alt+Right and Shift+Alt+Left.
  - **Files:** `collapsed`, `outlineLevelRow`, `outlineLevelCol` and `<outlinePr>` are read and saved.
  - **Other edits:** a row inserted inside a group belongs to it, and a second Subtotal goes one level deeper instead of flattening the first.
- e121aa8: ### Text in alphabetical order
  - `SORT`, `SORTBY`, `GROUPBY`, `PIVOTBY`, `<` and `>`, and approximate lookups put accented letters where a dictionary has them, as Excel does: `Áo` before `Bát`, `Đinh` before `Gạo`. They used to come after `z`.
  - A range that a formula fills has one outline instead of one around every cell.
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

- 95b6b62: ### External workbooks, collaboration and saving
  - Formulas that read other workbooks use the values cached in the file. A value that cannot be refreshed is kept and marked as outdated.
  - Collaboration rooms carry the parts of the `.xlsx` file the editor does not edit (images, tables, protection, external links). Rooms and clients must run the same version: older clients cannot read the new messages.
  - A room opens when one attached part is larger than a message. The room keeps that part when it saves the file.
  - The server keeps the saved results of functions it does not support, such as add-in functions, instead of writing `#NAME?`.
  - Filling or pasting a formula with a reference moved off the sheet gives `#REF!` instead of the value of the source cell.
