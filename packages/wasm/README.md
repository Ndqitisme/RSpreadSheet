# `@rspreadsheet/wasm`

Core WebAssembly spreadsheet engine (`WorkbookEngine`) for **RSpreadsheet** (`~4.45 MiB` raw / `~1.67 MiB` gzip-9).

Provides a single compact `.wasm` binary uniting:

- **Sparse 2D Grid Model & Media** (`rspreadsheet-model`): `StableId` row/column axes, 64-row sparse chunks with `DenseNumericRow` numeric fast-paths, UTF-8-safe prefix/suffix slicing (`rspreadsheet_model::utf8`), lossless OpenXML `UnknownPartsStore` (`Arc<[u8]>`), and lazy-DEFLATE `MediaStore` + CRDT-anchored `SheetDrawing`.
- **Locale & SSF Formatting** (`rspreadsheet-locale`): `vi-VN` (`1.234,5`, default), `en-US`, and `zh-CN` (`[$-804]`, `yyyy"年"m"月"d"日"`, `¥`) `NumberCulture`, 1900/1904 serial dates, and IEEE 754 15-digit Excel arithmetic.
- **Incremental DAG & 506 Excel/Sheets Functions** (`rspreadsheet-calc`): `XLOOKUP`/`XMATCH` (including regex `match_mode=3`), `FILTER`, `SORT`, `SORTN`, `UNIQUE`, `LET`, `LAMBDA`, `GROUPBY`, `PIVOTBY`, `REGEXMATCH`/`REGEXTEST`/`REGEXEXTRACT`/`REGEXREPLACE`, `SPLIT`, `JOIN`, `FLATTEN`, `COUNTUNIQUE`/`COUNTUNIQUEIFS`, `MODE.MULT`, `FREQUENCY`, `ARRAYFORMULA`, full statistical distributions & regression (`LINEST`/`LOGEST`/`TREND`/`GROWTH`), bond/coupon/T-bill financial functions, 49 engineering/complex/Bessel/`CONVERT` functions, 12 `D*` database functions, matrix `MDETERM`/`MINVERSE`, and dynamic array spill (`#SPILL!`, `A1#`).
- **Smart Data Engine & Local Filter Views** (`smart_data.rs`): pure-Rust Flash Fill (`Ctrl+E`), Smart Data Cleanup (`trim_whitespace`, `change_case`, `convert_text_to_numbers`, `remove_blank_rows`, `inspect_cleanup_suggestions`), `column_stats`, Fisher-Yates `randomize_range`, Fill Down/Right, and strictly local per-viewer Filter Views.
- **60 FPS Zero-Copy `RSF1` Layout** (`rspreadsheet-layout`): `O(log N)` Fenwick pixel spatial index, 4-pane Freeze Panes, persistent `showGridlines`/`showFormulas` view flags, WCAG 4.5:1 Dark Mode `CellInkMap`, and Little-Endian `RSF1` v1 binary command frames read directly from `WebAssembly.Memory`.
- **Preservation-Aware OpenXML `.xlsx` & Fast CSV I/O** (`rspreadsheet-xlsx`): parses SpreadsheetDrawing (`xl/drawings/drawing*.xml` + `.rels` + `xl/media/*`) with lazy-DEFLATE media (`>= 256 KiB`), exposes `get_sheet_drawings_json` / `get_media_bytes` / `get_media_mime` / `has_uncached_formulas`, shifts anchors automatically on row/column insert/delete, moves the references of charts with their cells (`chart_json` / `set_chart`), preserves untouched Charts, PivotTables, VBA `vbaProject.bin`, sheet protection, external workbook links, `_xlfn.`/`_xlws.`/`_xlpm.` prefixes, and `xl/metadata.xml` (`XLDAPR`), and surfaces pre-save warnings for unsupported `<controls>` / `<oleObjects>`. Legacy `.xls` (OLE2 BIFF8) is kept out of this core bundle (`0 KB` overhead) and delegated on demand to `@rspreadsheet/wasm-xls`.
- **2D Spreadsheet CRDT** (`rspreadsheet-collab`): Hybrid Logical Clocks, fractional indexing, per-peer transaction Undo/Redo, and `RSOP v1` / `RSSN v2` delta synchronization.
- **Automatic WASM Trap Recovery**: wraps `WorkbookEngine` calls with `isWasmTrapError` / `resetWasmRuntime` so any `WebAssembly.RuntimeError` resets linear memory and instantiates a fresh `WebAssembly.Instance` on the next call.

## Usage

```ts
import initWasm, {
  WorkbookEngine,
  getWasmMemory,
  isWasmTrapError,
  resetWasmRuntime,
  SUPPORTED_EXCEL_FUNCTION_COUNT,
} from '@rspreadsheet/wasm';
import { WasmBackendAdapter, decodeRsf1Frame } from '@rspreadsheet/core';

// Option 1: Plug directly into WasmBackendAdapter (auto-loads @rspreadsheet/wasm)
const backend = new WasmBackendAdapter({ localeId: 'vi-VN' });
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
