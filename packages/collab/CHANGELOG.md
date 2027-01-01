# @rspreadsheet/collab

## 0.1.5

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
