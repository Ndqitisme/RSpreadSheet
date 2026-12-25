# `@rspreadsheet/wasm`

Core WebAssembly spreadsheet engine (`WorkbookEngine`) for **RSpreadsheet**.

Provides a single compact `.wasm` binary uniting:

- **Sparse 2D Grid Model** (`rspreadsheet-model`): `StableId` row/column axes, 64-row sparse chunks with `DenseNumericRow` numeric fast-paths, and lossless OpenXML `UnknownPartsStore`.
- **Locale & SSF Formatting** (`rspreadsheet-locale`): Pinned `vi-VN` (`1.234,5`) and `en-US` `NumberCulture`, 1900/1904 serial dates, and IEEE 754 15-digit Excel arithmetic.
- **Incremental DAG & 303 Excel 365 Functions** (`rspreadsheet-calc`): `XLOOKUP`, `FILTER`, `SORT`, `UNIQUE`, `LET`, `LAMBDA`, `GROUPBY`, `PIVOTBY`, `REGEX*`, dynamic array spill (`#SPILL!`, `A1#`).
- **60 FPS Zero-Copy `RSF1` Layout** (`rspreadsheet-layout`): `O(log N)` Fenwick pixel spatial index, 4-pane Freeze Panes, WCAG 4.5:1 Dark Mode `CellInkMap`, and Little-Endian `RSF1` v1 binary command frames read directly from `WebAssembly.Memory`.
- **Lossless OpenXML `.xlsx` & Fast CSV I/O** (`rspreadsheet-xlsx`): Preserves Charts, PivotTables, VBA `vbaProject.bin`, Drawings, `_xlfn.`/`_xlws.`/`_xlpm.` prefixes, and `xl/metadata.xml` (`XLDAPR`). Legacy `.xls` (OLE2 BIFF8) is kept out of this core bundle (`0 KB` overhead) and delegated on demand to `@rspreadsheet/wasm-xls`.
- **2D Spreadsheet CRDT** (`rspreadsheet-collab`): Hybrid Logical Clocks, fractional indexing, per-peer transaction Undo/Redo, and `RSOP v1` delta synchronization.

## Usage

```ts
import initWasm, { WorkbookEngine, getWasmMemory, loadWasmModule } from '@rspreadsheet/wasm';
import { WasmBackendAdapter, decodeRsf1Frame } from '@rspreadsheet/core';

// Option 1: Plug directly into WasmBackendAdapter
const backend = new WasmBackendAdapter({
  localeId: 'vi-VN',
  wasmModule: loadWasmModule,
});
await backend.init();

// Option 2: Low-level direct WorkbookEngine + zero-copy RSF1 access
await initWasm();
const engine = new WorkbookEngine('vi-VN');
engine.set_cell_input(0, 0, 0, '1.234,5', Date.now());
const byteLen = engine.render_viewport(0, 0, 0, 1280, 720, 1);
const frame = decodeRsf1Frame(
  new Uint8Array(getWasmMemory().buffer, engine.render_buffer_ptr() >>> 0, byteLen),
);
```

## License

Dual-licensed under either of:

- MIT License (`LICENSE-MIT`)
- Apache License, Version 2.0 (`LICENSE-APACHE`)
