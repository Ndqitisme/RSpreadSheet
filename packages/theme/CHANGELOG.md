# @rspreadsheet/theme

## 0.1.1

## 0.1.0

### Minor Changes

- dad21c8: ### One colour family and motion that follows the work
  - **Palette:** light and dark take every grey from the hue of one petrol-blue accent, the complement of the logo's rust. New tokens: `--rs-ember`, `--rs-desk`, `--rs-scrim`, `--rs-duration-glide`, `--rs-duration-dialog-out`, `--rs-ease-pop`. Hosts that override `--rs-*` tokens or pass theme overrides keep their colours.
  - **Motion:** the ribbon and sheet tab line, the row under the pointer in a menu and the chosen suggestion slide to their new place; popups and dialogs fade out; a fill shows where it landed. Typing, selecting and scrolling stay without animation, and `prefers-reduced-motion` leaves only short fades.
  - **Suggestions:** the arrow keys keep the chosen function in view while typing in the formula bar, as they already did in a cell.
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
