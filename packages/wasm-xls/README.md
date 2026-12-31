# `@rspreadsheet/wasm-xls`

Lazy-loaded WebAssembly chunk (`~1,033 KiB` raw / `~487 KiB` gzip-9) for decoding legacy Excel `.xls` (BIFF8/BIFF5 OLE2 Compound File Binary) workbooks in **RSpreadsheet**.

Isolates `calamine::Xls` and legacy codepage tables (`encoding_rs`) out of both `@rspreadsheet/wasm` and `@rspreadsheet/viewer` so web applications incur **0 KB** overhead until a user actually opens an `.xls` file (`D0 CF 11 E0 A1 B1 1A E1`).

## API

- `isOle2XlsBytes(bytes: Uint8Array): boolean` — Synchronous magic-byte check (`D0 CF 11 E0 A1 B1 1A E1`) without loading WASM.
- `initXlsWasm(input?: RequestInfo | URL | Response | BufferSource | WebAssembly.Module): Promise<void>` — Idempotent singleton initializer supporting browser `fetch` / streaming compilation and Node.js local file fallback (`node:fs/promises`).
- `convertXlsToXlsx(ole2Bytes: Uint8Array): Promise<Uint8Array>` — Converts `.xls` (BIFF8/BIFF5) into a standard `.xlsx` OpenXML archive preserving sheets, tab order, values, types, 1900/1904 dates, merges, and formulas.
- `decodeXlsSheetsTsv(ole2Bytes: Uint8Array): Promise<readonly XlsDecodedSheet[]>` — Decodes each worksheet to `{ name, tsv }` (tab-delimited, no UTF-8 BOM).

## License

Dual-licensed under either of:

- MIT License (`LICENSE-MIT`)
- Apache License, Version 2.0 (`LICENSE-APACHE`)
