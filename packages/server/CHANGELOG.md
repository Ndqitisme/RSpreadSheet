# @rspreadsheet/server

## 0.1.5

### Patch Changes

- Opening and editing workbooks with many formulas, merged cells, defined names, conditional formats, subtotals or spilled arrays no longer slows down with the square of their number.

## 0.1.3

## 0.1.2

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
- 95b6b62: ### External workbooks, collaboration and saving
  - Formulas that read other workbooks use the values cached in the file. A value that cannot be refreshed is kept and marked as outdated.
  - Collaboration rooms carry the parts of the `.xlsx` file the editor does not edit (images, tables, protection, external links). Rooms and clients must run the same version: older clients cannot read the new messages.
  - A room opens when one attached part is larger than a message. The room keeps that part when it saves the file.
  - The server keeps the saved results of functions it does not support, such as add-in functions, instead of writing `#NAME?`.
  - Filling or pasting a formula with a reference moved off the sheet gives `#REF!` instead of the value of the source cell.

### Patch Changes

- e121aa8: ### Charts are drawn from the cells, and can be made and edited
  - **Opened files:** column, bar, line, area, pie, doughnut, scatter and combined charts are drawn from the current values, on the sheet, on paper and in the viewer. Radar, bubble, stock, surface and the newer Excel kinds keep their placeholder.
  - **References:** charts follow inserted and deleted rows and columns and renamed sheets, on screen and in the saved file. A chart nobody touched is saved byte for byte.
  - **New charts:** `Alt+F1`, or Chart on the Insert tab, which asks for the kind, range, titles, legend and labels and shows the result. A double click on a chart opens the same dialog. All of it can be undone and is saved as an Excel chart.
  - **Viewer and embed:** copy the new `rspreadsheet-charts.js` (`rspreadsheet-charts.<hash>.js` in the embed) along with the other files; it is loaded only for files with charts. `chartsUrl` tells the viewer where it is.
