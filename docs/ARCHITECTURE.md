# Kiến trúc Kỹ thuật RSpreadsheet

Tài liệu này trình bày kiến trúc tổng thể của monorepo RSpreadsheet: đồ thị phụ thuộc **15 Rust workspace crates** (kèm `bindings/ffi`, `bindings/python`, `bindings/dotnet-headless`) và **12 NPM packages** (kèm `@rspreadsheet/sdk`), giao thức khung vẽ nhị phân zero-copy `RSF1`, tầng ảnh & hình vẽ DrawingML (`MediaStore` lazy-DEFLATE + `DrawingLayer` LRU theo viewport), gói xem siêu nhẹ `rspreadsheet-viewer-wasm` / `@rspreadsheet/viewer`, gói nhúng đơn script `@rspreadsheet/embed`, an toàn chuỗi UTF-8 (`rspreadsheet_model::utf8`) & phục hồi bẫy WASM, động cơ dữ liệu thông minh (`smart_data.rs`), bộ 2D CRDT `RSOP`/`RSWS v2` (bắt tay kiểm tra tương thích phiên bản, múi giờ phòng, chia mảnh đính kèm và cách ly op bị từ chối), tầng hiển thị `CellInkMap` Dark Mode đạt chuẩn WCAG 2.1, bản địa hóa 32 ngôn ngữ, bảo toàn OPC *Unknown Parts*, `XLRICHVALUE`, `x14:conditionalFormattings` & `XLDAPR`, chiến lược tách chunk `.xls` tải lười, và cầu nối Desktop COM STA + khôi phục sự cố nhị phân. Xem thêm [`docs/CODEBASE_MAP_AND_GLOSSARY.md`](CODEBASE_MAP_AND_GLOSSARY.md) để tra cứu bản đồ 1 nguồn chân lý và từ điển thuật ngữ.

---

## 1. Sơ đồ Kiến trúc Toàn hệ thống

```mermaid
flowchart TD
    subgraph RustCore["Rust Workspace — 15 Crates (+ standalone bindings/ffi)"]
        MODEL["rspreadsheet-model (MSRV 1.75, utf8, drawing, DenseNumericRow)"]
        LOCALE["rspreadsheet-locale (MSRV 1.75, 32 ngôn ngữ)"]
        CALC["rspreadsheet-calc (506 Excel & Sheets fns)"]
        LAYOUT["rspreadsheet-layout (Fenwick, CellInkMap, RSF1)"]
        XLSX["rspreadsheet-xlsx (OPC miniz_oxide, DrawingML, XLRICHVALUE, x14, CSV)"]
        IOXLS["rspreadsheet-io-xls (calamine BIFF8/BIFF5)"]
        COLLAB["rspreadsheet-collab (2D CRDT + RSOP + RSWS v2)"]
        FACADE["rspreadsheet (Headless Rust Facade)"]
        CLI["rspreadsheet-cli (apps/cli batch CLI)"]
        WASM["rspreadsheet-wasm (Full WorkbookEngine + smart_data)"]
        VIEWERWASM["rspreadsheet-viewer-wasm (Ultra-light ViewerEngine)"]
        XLSWASM["rspreadsheet-xls-wasm (Lazy .xls decoder)"]
        SERVER["rspreadsheet-server (Axum + WAL + Atomic XLSX)"]
        DESKTOP["rspreadsheet-desktop (wry + tao + WebView2 COM)"]
    end

    subgraph NpmPkgs["NPM Workspace — 12 Packages (rspreadsheet, @rspreadsheet/*)"]
        THEME["@rspreadsheet/theme (tokens + BRAND_LOGO_SVG)"]
        SDK["@rspreadsheet/plugin-sdk"]
        HEADLESSSDK["@rspreadsheet/sdk (Headless JS/TS SDK)"]
        JSCOLLAB["@rspreadsheet/collab"]
        JSWASM["@rspreadsheet/wasm (trap recovery)"]
        JSXLS["@rspreadsheet/wasm-xls (lazy)"]
        CORE["@rspreadsheet/core (<r-spreadsheet> Canvas + DrawingLayer)"]
        REACT["@rspreadsheet/react (<RSpreadsheet />)"]
        VIEWER["@rspreadsheet/viewer (1-script IIFE + Vue 2.7/3)"]
        EMBED["@rspreadsheet/embed (1-script Editor + static bundle)"]
        JSSERVER["@rspreadsheet/server (CLI + Docker)"]
        SINGLE["rspreadsheet (gói gộp để cài một lần)"]
    end

    subgraph Hosts["Desktop & .NET Hosts"]
        WINFORMS["RSpreadsheet.WinForms (net8/net10 + SharedBuffer)"]
        PORTABLE["Desktop Portable (rspreadsheet.exe)"]
    end

    MODEL --> CALC
    LOCALE --> CALC
    MODEL --> LAYOUT
    LOCALE --> LAYOUT
    MODEL --> XLSX
    LOCALE --> XLSX
    MODEL --> IOXLS
    MODEL --> COLLAB

    MODEL --> WASM
    LOCALE --> WASM
    CALC --> WASM
    LAYOUT --> WASM
    XLSX --> WASM
    COLLAB --> WASM

    MODEL --> VIEWERWASM
    LOCALE --> VIEWERWASM
    LAYOUT --> VIEWERWASM
    XLSX --> VIEWERWASM

    MODEL --> XLSWASM
    IOXLS --> XLSWASM
    XLSX --> XLSWASM

    MODEL --> SERVER
    LOCALE --> SERVER
    CALC --> SERVER
    COLLAB --> SERVER
    XLSX --> SERVER

    MODEL --> DESKTOP
    XLSX --> DESKTOP
    IOXLS --> DESKTOP
    SERVER --> DESKTOP

    WASM --> JSWASM
    VIEWERWASM --> VIEWER
    XLSWASM --> JSXLS
    SERVER --> JSSERVER

    JSXLS -. "lazy .xls on OLE2" .-> VIEWER
    JSWASM -. "lazy recalc if uncached" .-> VIEWER

    THEME --> CORE
    SDK --> CORE
    JSCOLLAB -. "optional sync" .-> CORE
    JSWASM --> CORE
    JSXLS -. "dynamic import on OLE2" .-> CORE
    CORE --> REACT
    CORE --> EMBED
    VIEWER --> EMBED
    JSWASM --> EMBED
    JSXLS --> EMBED

    CORE --> WINFORMS
    JSWASM --> WINFORMS
    JSXLS --> WINFORMS

    DESKTOP --> PORTABLE
    CORE --> PORTABLE
    JSWASM --> PORTABLE
    JSXLS --> PORTABLE
```

---

## 2. Danh mục 15 Rust Workspace Crates (+ `bindings/ffi`)

Toàn bộ **12 crate dưới `crates/`** và **`apps/cli`** bật `#![forbid(unsafe_code)]` (chỉ `apps/desktop` gọi FFI Windows COM, `bindings/ffi` xuất C-ABI và `bindings/wasm-heap` xin bộ nhớ WASM dùng `unsafe`, trong phạm vi rõ ràng). Các profile tối ưu tại `Cargo.toml` gốc:
- `[profile.release]`: `opt-level = 3`, `lto = true`, `codegen-units = 1`, `panic = "abort"`, `strip = "debuginfo"`.
- `[profile.wasm-release]`: kế thừa `release` với `opt-level = "z"`, riêng `rspreadsheet-calc` và `rspreadsheet-model` ở mức `2`, `miniz_oxide` ở mức `3`: nhanh hơn khoảng 1,5 lần, đổi lại `.wasm` nén gzip lớn hơn khoảng 18% (mức `3` cho mọi crate lớn hơn 52%).
- `[profile.wasm-compact]`: cùng engine với `opt-level = "z"` (trừ `miniz_oxide`), chỉ dùng cho `packages/embed` vì gói editor phải khởi động với tối đa 2,2 MiB. `build:wasm` của `@rspreadsheet/wasm` tạo cả hai bản (`packages/wasm/dist/pkg` và `packages/wasm/compact/pkg`) và kiểm tra glue JS của chúng giống hệt nhau. `wasm-opt` xếp hàm theo tên (`profile.custom` trong `crates/rspreadsheet-wasm/Cargo.toml`), nhờ vậy các hàm giống nhau nằm cạnh nhau và bản nén gzip nhỏ hơn khoảng 3%.
- `[profile.viewer-wasm]`: kế thừa `release` với `opt-level = "z"`, `strip = true`, kết hợp `wasm-opt -Oz --converge`.

Để `.wasm` không phình to, engine sắp xếp danh sách bằng `CompactSort` của `rspreadsheet-model` (một bản mã sắp xếp dùng chung) thay cho `slice::sort*`, vốn được biên dịch lại cho từng kiểu dữ liệu. Chỉ những danh sách rất dài và được sắp xếp thường xuyên mới dùng `slice::sort*`.

Trong một lượt tính lại, các công thức cùng đọc một cột dùng chung chỉ mục và tổng dồn của cột đó (`crates/rspreadsheet-calc/src/column_index.rs`). Các quy tắc giữ cho thao tác trên sổ lớn có chi phí theo phần thay đổi:
- `SheetStore::formulas_cleared_since` cho `CalcGraph` biết ô nào vừa mất công thức, để không quét lại toàn bộ công thức.
- Ô gộp chỉ đổi qua `add_merge`, `add_merges`, `set_merges`. Thêm nhiều ô gộp thì gọi `add_merges` một lần với cả danh sách. `CollabReplica` ghi ô gộp vào sổ đang mở, không dựng lại sổ.
- Chèn dòng ở nhiều chỗ gọi `insert_row_runs` một lần. `layout_epoch` tăng đúng một bước cho mỗi chỗ chèn giữa trục, vì AST neo dựa vào số bước này.
- `Workbook::defined_name` tra tên qua chỉ mục của `DefinedNames`. Sửa danh sách tên trực tiếp sẽ bỏ chỉ mục, lần tra sau dựng lại.
- `CalcGraph` tìm các mảng tràn gần một vùng qua `spread_index.rs`. Khi gộp hoặc bỏ gộp ô, chỉ những mảng chạm tới ô đó được tính lại.
- Khung vẽ chỉ xét các quy tắc định dạng có điều kiện chạm tới dải dòng đang vẽ.

Đo tốc độ trên bản build thật: `node scripts/bench/engine-bench.mjs`, thêm `--root <thư mục bản khác>` và `--compare <số đo cũ>.json` để so hai bản.

| Crate | MSRV | Phụ thuộc nội bộ | Trách nhiệm cốt lõi |
|---|---:|---|---|
| `rspreadsheet-model` | `1.75` | *(thuần `std`)* | Định danh ổn định `RowId(u64)`/`ColId(u64)`/`SheetId(u16)`, `AxisIndex`, khối hàng thưa kèm `Vec<f64>`, `StyleInterner`, `StringInterner`, `UnknownPartsStore` (`Arc<[u8]>`), helper cắt chuỗi an toàn `utf8`, và mô hình `drawing` (`MediaStore`, `MediaPayload::{Raw, Deflated}`, `SheetDrawing`). |
| `rspreadsheet-locale` | `1.75` | *(thuần `std`)* | `LocaleId` & `NumberCulture` (32 ngôn ngữ), định dạng SSF (gồm `[$-804]`, `yyyy"年"m"月"d"日"`, `aaa`/`aaaa`), lịch 1900/1904, làm tròn 15 chữ số có nghĩa, bảo vệ số `0` đầu chuỗi. |
| `rspreadsheet-calc` | `1.75` | `model`, `locale` | Lexer/Parser an toàn UTF-8, AST neo theo `StableAxisRef`, máy trạng thái heap-stack cho `LAMBDA`/`MAP`/`REDUCE`/`SCAN`, Incremental Dirty-Subgraph DAG, `SpillRegion`, side-map chẩn đoán lỗi 0 byte `ErrorDiagnostic`, **506 hàm Excel & Google Sheets** (`XLOOKUP`/`XMATCH` hỗ trợ regex `match_mode=3`, `FILTER`, `SORT`, `SORTN`, `GROUPBY`, `PIVOTBY`, `REGEXMATCH`/`REGEXTEST`/`REGEXEXTRACT`/`REGEXREPLACE`, `SPLIT`, `JOIN`, `FLATTEN`, `COUNTUNIQUE`, `COUNTUNIQUEIFS`, `MODE.MULT`, `FREQUENCY`, `ARRAYFORMULA`, 86 hàm thống kê/hồi quy, 49 hàm kỹ thuật/số phức/Bessel/`CONVERT`, 30 hàm trái phiếu/khấu hao, 12 hàm cơ sở dữ liệu `D*`, ma trận `MDETERM`/`MINVERSE`). |
| `rspreadsheet-layout` | `1.75` | `model`, `locale` | Fenwick tree pixel spatial index (`O(log N)` hit-test/scroll), 4 khung đóng băng, `CellInkMap` WCAG Dark Mode, cờ hiển thị `show_gridlines`/`show_formulas`, `CellLookProvider`, phân trang in toàn ô, bộ mã hóa nhị phân `RSF1`. |
| `rspreadsheet-collab` | `1.75` | `model` | 2D CRDT thuần `std`: `Hlc`, `FracKey` cơ số 256 kèm `rebalance_window`, `LwwReg`, Tombstones, `RSOP v1` / `RSSV` / `RSSN v2` (kèm trailer `RSMD\x01` cho `media`/`drawings` và chia mảnh đính kèm có trần), `PeerUndoManager`, `checkout(hlc)`, codec `RSWS v2` (kiểm tra phiên bản lúc bắt tay, múi giờ phòng, khung lỗi gắn seq `0x7D`). |
| `rspreadsheet-xlsx` | `1.89` | `model`, `locale` | Container OPC ZIP thuần Rust (`miniz_oxide` + `crc32fast`, chặn ZIP-Slip & `DecompressionBudget` `256 MiB` buffered / `8 GiB` streamed, chặn tràn độ sâu nhóm hình `64` và khuếch đại trục `4.000.000` ô) + `quick-xml`, đọc/ghi DrawingML (`xl/drawings/*`, `xl/media/*` lazy-DEFLATE `>= 256 KiB`, `add_precompressed_deflate`, dịch neo khi chèn/xóa dòng cột), bảng cấu trúc `<tableColumns>`, bảo toàn *Unknown Parts* & `extLst`, `_xlfn.`/`_xlpm.`/`_xlws.` (dùng nguồn chung `rspreadsheet-model::xlfn`), `XLDAPR`, và `.csv`/`.tsv` SIMD `memchr`. |
| `rspreadsheet-io-xls` | `1.89` | `model` | Đọc tệp `.xls` BIFF8/BIFF5 cổ điển qua `calamine::Xls` (`default-features = false`), giải mã codepage di sản (gồm Windows-1258 tiếng Việt), ngày 1900/1904, công thức và vùng trộn ô. |
| `rspreadsheet-wasm` | `1.89` | `model`, `locale`, `calc`, `layout`, `xlsx`, `collab` (optional) | Xuất `#[wasm_bindgen] WorkbookEngine`, `RSF1` zero-copy, động cơ dữ liệu thông minh `smart_data.rs` (Flash Fill, Smart Data Cleanup, Column Stats, Randomize, Local Filter Views), API vẽ ảnh/media (`get_sheet_drawings_json`, `get_media_bytes`, `get_media_mime`, `has_uncached_formulas`), hoàn toàn không chứa `calamine`/`encoding_rs`. |
| `rspreadsheet-viewer-wasm` | `1.89` | `model`, `locale`, `layout`, `xlsx` | Xuất `#[wasm_bindgen] ViewerEngine` chỉ đọc siêu nhẹ: loại bỏ hoàn toàn `calc`, `collab`, `io-xls`, regex và bộ ghi/chỉnh sửa; hỗ trợ `RSF1`, định dạng có điều kiện phi công thức, DrawingML/media, sheet ẩn, tìm kiếm `Ctrl+F`, copy HTML/TSV, và mã lỗi có cấu trúc. |
| `rspreadsheet-xls-wasm` | `1.89` | `model`, `io-xls`, `xlsx` | Chunk WASM tách rời chuyển đổi `.xls` OLE2 sang `.xlsx` hoặc TSV theo từng sheet. |
| `rspreadsheet-wasm-heap` (`bindings/wasm-heap`) | `1.89` | *(không)* | `#[global_allocator]` chung của ba crate WASM: mỗi lần xin thêm một phần tư dung lượng đang có (từ 1 đến 16 MiB) thay vì 64 KiB. Mỗi lần `memory.grow` có chi phí theo toàn bộ dung lượng đang có, nên xin từng 64 KiB làm thời gian mở tệp lớn tăng theo bình phương kích thước. |
| `rspreadsheet-server` | `1.89` | `model`, `locale`, `calc`, `collab`, `xlsx` | Máy chủ Axum/Tungstenite `RSWS v2` vừa nhúng in-process trong Desktop vừa chạy độc lập, xác thực PIN/Bearer/HMAC-SHA256 an toàn UTF-8, WAL `.rswal` CRC-32 và lưu `.xlsx` nguyên tử. |
| `rspreadsheet` | `1.89` | `model`, `locale`, `calc`, `xlsx`, `io-xls` (optional) | Mặt tiền Rust không giao diện (`Spreadsheet`) chuẩn địa chỉ A1, kiểu hóa giá trị ô, kiểu định dạng/viền 10 chế độ, cảnh báo lưu và đọc/ghi `.xlsx`/`.xls`/`.csv`. |
| `rspreadsheet-cli` (`apps/cli`) | `1.89` | `rspreadsheet` | Công cụ dòng lệnh xử lý hàng loạt (`inspect`, `eval`, `convert`, `recalc`) không cần giao diện đồ họa. |
| `rspreadsheet-desktop` (`apps/desktop`) | `1.92` | `model`, `xlsx`, `io-xls`, `server` | Ứng dụng Desktop gốc `wry 0.58` + `tao 0.38` + WebView2 COM (`SharedBuffer`, `PrintToPdf`, hộp thoại tệp COM STA `IFileOpenDialog`/`IFileSaveDialog`, khôi phục sự cố nhị phân `POST /__ipc/recovery-save`, biểu tượng Rust-"R", multi-tab, 1-click LAN Share + QR). |

Ngoài ra, [`bindings/ffi`](../bindings/ffi) cung cấp thư viện động C-ABI (`rspreadsheet.h`) làm nền chung cho [`bindings/python`](../bindings/python) (Python `ctypes` 0 phụ thuộc) và [`bindings/dotnet-headless`](../bindings/dotnet-headless) (.NET P/Invoke đa nền tảng).

---

## 3. Danh mục 12 NPM Packages (`rspreadsheet`, `@rspreadsheet/*`)

| Gói | Vai trò & Hợp đồng chính |
|---|---|
| `rspreadsheet` | Gói gộp cho người dùng npm: `scripts/build-single-package.mjs` chép `dist` của `core`, `react`, `viewer`, `sdk`, `wasm`, `wasm-xls`, `theme`, `collab`, `plugin-sdk` vào một gói không phụ thuộc gói nào khác và đổi import nội bộ sang đường dẫn tương đối. Không có mã nguồn riêng; `embed` và `server` cài riêng. |
| `@rspreadsheet/theme` | Token màu *Warm Stone* Light/Dark (`tokens.css`), `LIGHT_CANVAS_TOKENS`, `DARK_CANVAS_TOKENS`, `PEER_PRESENCE_PALETTE` (12 slot), hàm `wcagContrastRatio` / `meetsWcagAA` / `toRustThemeArgs`, bộ icon SVG Lucide tự lưu trữ, và biểu tượng thương hiệu nguồn duy nhất `BRAND_LOGO_SVG` / `BRAND_LOGO_SMALL_SVG` (dưới `32px`) / `renderBrandLogoSvg`. |
| `@rspreadsheet/plugin-sdk` | Hợp đồng TypeScript không phụ thuộc ngoài cho 5 điểm mở rộng (`custom-function`, `cell-decorator`, `ui-slot`, `locale-theme`, `sync-adapter`), `BuiltinLocaleId` (`vi-VN`/`en-US`/`zh-CN`), tra cứu `i18n` không phân biệt hoa thường & theo tiền tố ngôn ngữ, trình kiểm `SemVer 2.0.0`, và `PluginRegistry` cách ly lỗi. |
| `@rspreadsheet/collab` | Codec nhị phân `RSWS v2` khớp byte 100% với Rust `rspreadsheet-collab`, `LanCollabClient` (bắt tay kiểm tra phiên bản, backoff + jitter, presence throttle `>= 50 ms`, cách ly op bị từ chối vào `rejected_deltas`), và kho lưu ngoại tuyến `IndexedDbOpStore` / `MemoryOpStore`. |
| `@rspreadsheet/core` | Bộ giải mã `RSF1` zero-copy, `CanvasViewportRenderer` 4 khung 60 FPS, tầng ảnh `DrawingLayer` LRU theo viewport, `SpreadsheetInputController` (IME tiếng Việt/CJK + Point Mode), danh mục tự hoàn thành 506 hàm (`vi-VN`/`en-US`/`zh-CN`), chuẩn hóa lỗi `[WASM_*]` 3 ngôn ngữ (`engine-errors.ts`), Dropdown tìm kiếm + Colored Chips, Focus Crosshair, clipboard 2 chiều HTML/TSV hỗ trợ dự phòng trên HTTP không bảo mật, động cơ phân trang in vector (kèm ảnh/hình nền sáng), `WasmBackendAdapter` / `StandaloneLightBackend` (cùng `EmptyPlaceholderBackend` nội bộ cho gói nhúng), và Web Component `<r-spreadsheet>` (`viewer`, `hide-app-actions`, `is-share-lan`, `flat`). |
| `@rspreadsheet/sdk` | SDK TypeScript/JavaScript không giao diện bọc `@rspreadsheet/wasm` cho Node.js, Edge và Web Worker (địa chỉ A1, `fromRows`/`toObjects`, `batch()`, `Symbol.dispose`). |
| `@rspreadsheet/react` | Thành phần `<RSpreadsheet />` an toàn SSR & React 18/19 StrictMode (hỗ trợ `viewer`, `mode="viewer"`, `hideAppActions`, `isShareLan`, `flat`, `zh-CN`, `onPrintRequest`, `onSaveWarning`, `onExport`, `getUnsupportedContent`, `setAnimationsPaused`) cùng 3 hook `useRSpreadsheet`, `useSheetSelection`, `useSheetCollabStatus`. |
| `@rspreadsheet/viewer` | Gói xem chỉ đọc siêu nhẹ nhúng bằng 1 thẻ `<script>` (`rspreadsheet-viewer.iife.js` + `rspreadsheet_viewer_bg.wasm.gz` giải nén qua `DecompressionStream`), xuất tiện ích dùng chung `@rspreadsheet/viewer/wasm-utils`, ESM và component Vue 2.7 (`window.RSpreadsheetViewerVue2` / `@rspreadsheet/viewer/vue2`) + Vue 3 (`@rspreadsheet/viewer/vue3`), tự nhận `.xls` và tính lại công thức thiếu cache khi cần. |
| `@rspreadsheet/embed` | Gói nhúng trình chỉnh sửa 1 thẻ `<script>` (`rspreadsheet-editor.iife.js`, đã tách sạch `StandaloneLightBackend` qua `EmptyPlaceholderBackend`, kèm `rspreadsheet-viewer.iife.js`, tệp `.wasm`/`.wasm.gz` gắn hash nội dung và `VERSION.json`) dành cho trang web truyền thống không có bundler. |
| `@rspreadsheet/wasm` | Wrapper TypeScript (`initWasm`, `loadWasmModule`, `WorkbookEngine`, `getWasmMemory`, `isWasmTrapError`, `resetWasmRuntime`, `WasmEngineError`) chạy trên Browser & Node.js kèm tự động phục hồi bẫy WASM và `dist/pkg/rspreadsheet_wasm_bg.wasm`. |
| `@rspreadsheet/wasm-xls` | Loader tải lười (`isOle2XlsBytes`, `initXlsWasm`, `convertXlsToXlsx`, `decodeXlsSheetsTsv`, `XlsWasmError`) dùng chung cho cả `@rspreadsheet/core`, `@rspreadsheet/viewer` và `@rspreadsheet/embed`, chỉ tải `dist/pkg/rspreadsheet_xls_bg.wasm` khi gặp tệp `.xls`. |
| `@rspreadsheet/server` | CLI `rspreadsheet-server` & API Node.js (`startRSpreadsheetServer`, `buildServerArgs`, `buildServerEnv` gồm `--timezone` và `--allowed-origin`), luôn đẩy bí mật sang biến môi trường `RSPREADSHEET_*` kèm `Dockerfile` & `docker-compose.yml`. |

### Lệnh trong menu (`packages/core/src/features/`)

Mỗi lệnh (Flash Fill, Dọn dữ liệu thông minh, Thống kê cột, Chế độ xem bộ lọc cục bộ, Tách cột, Xóa trùng, Dán đặc biệt, Cờ hiển thị…) là một tệp xuất ra một `Feature`: nhãn đa ngôn ngữ (`vi-VN`, `en-US`, `zh-CN`), vị trí trong menu, phím tắt, điều kiện hỗ trợ và hàm `run(host)`. Lệnh được liệt kê trong `features/index.ts`; phím tắt khai báo trong `COMMAND_KEYS` của `input-controller.ts`. `FeatureHost` cung cấp vùng chọn, hộp thoại và `edit()` để gộp mọi thay đổi vào một bước hoàn tác.

---

## 4. Giao thức `RSF1` Zero-Copy Render Command Buffer

Để giữ 60 FPS mà không cấp phát hàng nghìn đối tượng JS mỗi khung hình, Rust `WorkbookEngine::render_viewport(...)` (và `ViewerEngine::render_viewport(...)`) ghi thẳng lệnh vẽ vào một bộ đệm nhị phân Little-Endian nằm trong WASM linear memory (`render_buffer_ptr()`), còn `@rspreadsheet/core` / `@rspreadsheet/viewer` đọc trực tiếp qua `DataView` không sao chép (chỉ gọi `O(1)` lệnh FFI mỗi frame):

```mermaid
flowchart LR
    ENGINE["Rust rspreadsheet-layout\nFrameEncoder::encode()"] -->|"Ghi trực tiếp vào WASM Linear Memory"| BUF["RSF1 Binary Buffer\n(Header 32B + Cells + Borders + Overlays + UTF-8 Pool)"]
    BUF -->|"render_viewport() trả byte_len\nrender_buffer_ptr() trả offset"| VIEW["JS DataView Zero-Copy\nRsf1FrameView"]
    VIEW -->|"Vẽ 4 viewport đóng băng"| CANVAS["HTML5 Canvas 2D (60 FPS)"]
```

### Bố cục byte `RSF1` (Little-Endian, giới hạn an toàn `128 MiB`)

1. **Header (`32 byte`):**
   - `[0..4]` `u32 magic = 0x31465352` (`"RSF1"`)
   - `[4..6]` `u16 viewport_flags` (`bit0`: bóng hàng đóng băng, `bit1`: bóng cột đóng băng, `bit2`: Dark Mode, `bit3`: Table Mode, `bit4`: ẩn đường lưới)
   - `[6..8]` `u16 pane_count` (`1..=4`)
   - `[8..12]` `f32 frozen_x_px` · `[12..16]` `f32 frozen_y_px`
   - `[16..20]` `u32 cell_count` · `[20..24]` `u32 border_count` · `[24..28]` `u32 overlay_count` · `[28..32]` `u32 string_pool_off`
2. **Mảng `CellDrawCmd` (`32 byte/phần tử`):** `x_px, y_px, w_px, h_px` (`4 × f32`), `bg_argb` (`u32`), `fg_argb` (`u32`), `str_offset` (`u32`), `str_byte_len` (`u16`), `style_flags` (`u16`: căn ngang/dọc, bold/italic/underline/strike, wrap, spill ghost, filter button, comment dot, indent 4-bit).
3. **Mảng `BorderSegCmd` (`24 byte/phần tử`):** `x1_px, y1_px, x2_px, y2_px` (`4 × f32`), `color_argb` (`u32`), `line_style` (`u8`), `pane` (`u8`), `width_q8` (`u16`).
4. **Mảng `OverlayCmd` (`32 byte/phần tử`):** vùng chọn, viền peer cộng tác, thanh DataBar, checkbox, kết quả tìm kiếm, viền đứt nét copy/cut, khung spill.
5. **UTF-8 String Pool (`[string_pool_off .. byte_len]`):** toàn bộ văn bản hiển thị của các ô nhìn thấy ghép liên tiếp không phân mảnh.

---

## 5. Gói xem siêu nhẹ `rspreadsheet-viewer-wasm` & `@rspreadsheet/viewer`

Để đáp ứng các màn xem trước tệp Excel nhúng qua 1 thẻ `<script>` trên máy chủ tĩnh không nén HTTP, hệ thống tách riêng một đường build chỉ đọc độc lập với bản chỉnh sửa đầy đủ:

- **Crate `crates/rspreadsheet-viewer-wasm`:** chỉ liên kết `rspreadsheet-model`, `rspreadsheet-locale`, `rspreadsheet-layout`, `rspreadsheet-xlsx` và `wasm-bindgen`; hoàn toàn không chứa `rspreadsheet-calc`, `rspreadsheet-collab`, `rspreadsheet-io-xls`, `regex-lite` hay mã ghi `.xlsx`. Biên dịch bằng `[profile.viewer-wasm]` và hậu xử lý `wasm-opt -Oz --converge` (tự động đóng gói sẵn `rspreadsheet_viewer_bg.wasm.gz` mức nén gzip-9).
- **Gói `packages/viewer` (`@rspreadsheet/viewer`):**
  - Xuất bản đơn tệp IIFE (`dist/rspreadsheet-viewer.iife.js`) tự ghi lại `document.currentScript.src` đồng bộ lúc nạp để định vị các tệp đi kèm không cần cấu hình.
  - Tự giải nén `rspreadsheet_viewer_bg.wasm.gz` ngay trong trình duyệt bằng API chuẩn `DecompressionStream('gzip')` (tự lùi về `.wasm` thô khi trình duyệt thiếu API), giúp tổng truyền tải khởi động trên HTTP không nén đạt `~473 KiB` (`~384 KiB` với gzip-9).
  - Tự nhận biết `.xls` OLE2 theo magic byte (`D0 CF 11 E0 A1 B1 1A E1`) để tải lười `rspreadsheet-xls-loader.js` + `rspreadsheet_xls_bg.wasm.gz`, và gọi `has_uncached_formulas()` để tải lười `rspreadsheet-full-loader.js` + `rspreadsheet_wasm_bg.wasm.gz` chỉ khi tệp có công thức chưa lưu giá trị `<v>`.
  - Cung cấp sẵn wrapper runtime-only cho **Vue 2.7** (`window.RSpreadsheetViewerVue2`, `@rspreadsheet/viewer/vue2`) và **Vue 3** (`@rspreadsheet/viewer/vue3`, `dist/vue3.iife.js`), cùng dự phòng clipboard HTTP (`Ctrl+C` & menu chuột phải Copy giữ cả `text/html` và `text/plain` trong iframe).

---

## 6. DrawingML, `MediaStore` Lazy-DEFLATE & `DrawingLayer` LRU theo Viewport

Hỗ trợ hình ảnh và hình vẽ Excel được thiết kế xoay quanh hai ràng buộc: giữ RAM thấp ngay cả với tệp chứa hàng chục MB ảnh `.bmp`/`.png`, và không làm chậm thao tác cuộn 60 FPS.

```mermaid
flowchart LR
    OPC["rspreadsheet-xlsx\nread_entry_lazy_if_large (>= 256 KiB)"] -->|"Giữ nguyên luồng DEFLATE nén\nchỉ giải nén 64 B đầu đoán MIME"| STORE["rspreadsheet-model\nMediaStore (Raw | Deflated)"]
    DRAW["xl/drawings/drawing*.xml + .rels\n(twoCell/oneCell/absolute, grpSp, mc:AlternateContent)"] --> MODEL["SheetStore::drawings\n(Neo RowId/ColId + EMU)"]
    STORE --> WASM["WASM API\nget_sheet_drawings_json + get_media_bytes"]
    MODEL --> WASM
    WASM -->|"Chỉ nạp ảnh trong cửa sổ 1.5× viewport"| LAYER["@rspreadsheet/core DrawingLayer\nLRU 32 bitmap / 48 MiB + bitmap.close()"]
    LAYER -->|"Vẽ giữa fgLayer và Pass G\ncắt theo 4 khung đóng băng"| CANVAS["Canvas 2D & Print/PDF nền sáng"]
```

- **Tầng Rust (`rspreadsheet-model::drawing` & `rspreadsheet-xlsx::xlsx::drawing`):**
  - `MediaStore` quản lý `MediaId(u32)` với `MediaPayload::{Raw(Arc<[u8]>), Deflated { compressed: Arc<[u8]>, uncompressed_len, crc32 }}`. Mọi media nén DEFLATE `>= 256 KiB` được đọc bằng `OpcPackage::read_entry_lazy_if_large`: giữ nguyên luồng nén trong RAM và chỉ giải nén 64 byte đầu để nhận dạng MIME theo magic byte (`PNG`, `JPEG`, `BMP`, `GIF`, `WebP`, `EMF`, `WMF` — chạy đúng ngay cả khi tệp ảnh trong ZIP không có phần mở rộng).
  - Bộ đọc DrawingML hỗ trợ `twoCellAnchor`, `oneCellAnchor`, `absoluteAnchor`, `pic` (`srcRect`, `rot`, `flipH`/`flipV`), `sp` (textbox & hình khối cơ bản kèm bảng màu DrawingML `srgbClr`/`schemeClr`/`sysClr`/`prstClr` và `alpha`/`tint`/`shade`/`lumMod`/`lumOff`), đường nối `cxnSp`, làm phẳng đệ quy nhóm hình `<xdr:grpSp>` theo biến đổi affine (`chOff`/`chExt`), biểu đồ `<xdr:graphicFrame>` (`DrawingChart`: XML gốc kèm công thức của nó), và xử lý `<mc:AlternateContent>` không trùng lặp.
  - Khi lưu `.xlsx`, `OpcWriter::add_precompressed_deflate` ghi thẳng media nén lười không cần giải nén hay nén lại; `drawing*.xml` không đổi vị trí được giữ nguyên từng byte, còn khi có chèn/xóa dòng cột thì `rewrite_drawing_xml_anchors` cập nhật đúng `<from>`/`<to>` (`<col>`/`<row>`).
  - Trong cộng tác LAN, `WorkbookBaseline` đồng bộ ảnh, hình vẽ, bảng cấu trúc, bảo vệ trang tính và liên kết tệp ngoài qua trailer snapshot `RSMD\x01`, `BaselineSyncChunk` và cơ chế chia mảnh đính kèm `RSOP` có chặn trần (`64 MiB`/phần, `128 MiB` đang truyền). Khi đính kèm vượt ngưỡng không thể đồng bộ, `SheetBaseline` vẫn được bảo toàn nguyên vẹn và máy khách vào phòng nhận mã thông báo `ATTACHMENTS_OMITTED` (`4002`) đa ngôn ngữ.
- **Tầng Canvas & In ấn (`packages/core/src/drawing-layer.ts`, `canvas-renderer.ts`, `print.ts`):**
  - `DrawingLayer` được vẽ **sau `fgLayer` và trước Pass G** (vùng chọn, ô đang kích hoạt, viền peer, tiêu đề), cắt gọn theo từng khung trong 4 khung đóng băng.
  - Chỉ giải mã ảnh nằm trong cửa sổ `1.5×` viewport (ưu tiên vùng đang thấy trước vùng đệm), giới hạn tối đa **6** tác vụ giải mã đồng thời (`createImageBitmap` có dự phòng `HTMLImageElement`), và dùng bộ đệm LRU chặn trần **32 bitmap / 48 MiB RGBA** tự gọi `bitmap.close()` ngay khi loại bỏ, đổi sheet, tải tệp mới hoặc `dispose()`.
  - Khi giải mã xong một ảnh, `onImageDecoded` chỉ gọi `invalidateOverlay()` (không chạy lại `render_viewport` phía WASM). Ảnh EMF/WMF, loại biểu đồ chưa vẽ được (radar, bong bóng, chứng khoán, bề mặt, `chartex`) hoặc ảnh hỏng hiển thị khung giữ chỗ có nhãn định dạng đạt tương phản Light/Dark.
  - **Biểu đồ (`packages/core/src/charts/`):** lõi WASM chỉ trả XML của biểu đồ và giá trị các vùng mà nó trỏ tới (`chart_json`); đọc XML, tính thang trục, vẽ và hộp thoại nằm trong `extras.ts`, chỉ tải khi trang tính có biểu đồ hoặc người dùng tạo biểu đồ. `ChartPictures` giữ ảnh đã vẽ, mỗi khung hình chỉ chép lại; ảnh vẽ lại sau khung hình khi dữ liệu, kích thước hoặc màu nền đổi. In ấn dùng cùng bộ vẽ qua bút SVG.
  - **Tham chiếu của biểu đồ** dịch theo chèn/xóa dòng cột và đổi tên trang tính trong `rspreadsheet-model`; phần `xl/charts/*` chỉ ghi lại khi công thức hoặc XML đã đổi, còn lại giữ nguyên từng byte. Trong phòng cộng tác, XML biểu đồ đi dưới dạng một ô văn bản ở dòng dành riêng `RowId::LAST` để phiên bản cũ vẫn vào phòng và chuyển tiếp được.
  - **Trình xem** đọc biểu đồ bằng `crates/rspreadsheet-viewer-wasm/src/charts.rs` và tải lười `rspreadsheet-charts.js`; tệp không có biểu đồ không tải thêm gì.
  - Bộ in vector `print.ts` tự mở rộng vùng in khi hình vẽ vượt khỏi `usedEndRow`/`usedEndCol`, cắt ảnh/SVG theo trang và luôn bỏ qua Dark Mode (in trên nền giấy sáng).

---

## 7. An toàn UTF-8 (`rspreadsheet_model::utf8`) & Phục hồi bẫy WASM

- **Tầng Rust (`crates/rspreadsheet-model/src/utf8.rs`, MSRV 1.75, 0 phụ thuộc):** cung cấp 4 hàm cắt chuỗi theo ranh giới ký tự UTF-8 hợp lệ: `strip_ascii_prefix_ignore_case`, `strip_ascii_suffix_ignore_case`, `starts_with_ascii_ignore_case`, và `prefix_at_most_bytes`. Toàn bộ các vị trí cắt chuỗi theo byte trên dữ liệu đầu vào trong `rspreadsheet-xlsx` (`prefix.rs`), `rspreadsheet-calc` (`xlfn.rs`, `parser.rs`, `text_regex.rs`), `rspreadsheet-io-xls`, `rspreadsheet-locale` (`ssf.rs`), `rspreadsheet-collab` (`records.rs`), và `rspreadsheet-server` (`auth.rs`, `room.rs`) đã được thống nhất qua helper này — loại bỏ hoàn toàn nguy cơ panic trên tên vùng/công thức/mã định dạng có chữ Hán, tiếng Việt hoặc emoji, cũng như lỗ hổng DoS từ xa qua thông tin đăng nhập UTF-8 khi máy chủ chạy `panic = "abort"`.
- **Tầng WASM (`packages/wasm/src/index.ts`, `packages/viewer/src/wasm-loader.ts`):** mọi lệnh gọi vào `WorkbookEngine` và `ViewerEngine` đều qua lớp phát hiện bẫy `isWasmTrapError` (`WebAssembly.RuntimeError` / `WASM_RUNTIME_TRAP`). Khi xảy ra bẫy, `resetWasmRuntime()` (hoặc `resetViewerWasmRuntime()`) lập tức xóa trạng thái module cũ, tăng `runtimeGeneration` và khởi tạo một `WebAssembly.Instance` + `WebAssembly.Memory` mới sạch cho lần mở tệp kế tiếp; các handle cũ gọi `.free()` trở thành no-op an toàn.

---

## 8. Động cơ Dữ liệu Thông minh (`smart_data.rs`) & Bản địa hóa `zh-CN`

- **Động cơ Dữ liệu Thông minh (`crates/rspreadsheet-wasm/src/smart_data.rs`):**
  - **Flash Fill (`Ctrl+E`):** `smart_data.rs` chọn cột nguồn, ô ví dụ và ô cần điền; `src/flash_fill/` học một chương trình viết ra được mọi ví dụ rồi chạy nó trên từng dòng.
    - `candidates.rs` tìm mọi mảnh của ô nguồn có mặt trong kết quả mẫu: phần tách theo dấu phân cách, từ, chữ cái đầu, dãy số, số điện thoại, ngày giờ, số, đoạn giữa hai mốc; kèm cách đổi hoa thường và bỏ dấu.
    - `linear.rs` tìm phép nhân và cộng (đổi đơn vị, đồng ra triệu, thêm thuế) khớp với số đã làm tròn trong mọi ví dụ; `moment.rs` tìm cách dời ngày giờ (làm tròn giờ, cuối tháng, thêm ngày hay tháng). Hai loại này cần ít nhất hai ví dụ, vì một ví dụ không phân biệt được phép tính với trùng hợp.
    - `search.rs` ghép các mảnh với chữ cố định trên tất cả ví dụ cùng lúc, chọn cách ghép có chi phí thấp nhất, và dùng các dòng chưa điền để phân định khi ví dụ còn mơ hồ.
    - `branches.rs` thêm điều kiện khi một công thức chung không giải thích hết ví dụ, hoặc khi giá trị của một cột quyết định kết quả.
    - Dòng thiếu thành phần cần thiết được bỏ qua. Dòng mà cách hiểu khác cho kết quả khác được đếm trong `uncertain`. Khi chỉ có một ví dụ, dòng có kết quả viết khác kiểu với ví dụ, hoặc ví dụ có số hay tên tháng không rõ lấy từ đâu, cũng được đếm. Từ hai ví dụ trở lên, ba loại dòng nữa được đếm: dòng rơi vào nhánh điều kiện mà chỉ một ví dụ cho thấy, dòng có kết quả viết khác mọi ví dụ trong khi phần lớn dòng khác viết giống, và dòng chỉ lấy được một phần của số dài hơn (`45` trong `45/7`). `uncertainRows` liệt kê 1.000 dòng đầu. Sửa một ô vừa điền rồi nhấn lại `Ctrl+E` thì ô đó thành ví dụ mới.
    - Mẫu thử nằm ở `tests/flash_fill_cases.txt`, mỗi dòng là `nguồn | nguồn => kết quả`; thêm mẫu không cần sửa mã.
  - **Dọn dữ liệu thông minh:** `trim_whitespace`, `change_case` (hiểu dấu tiếng Việt & Unicode), `convert_text_to_numbers`, `remove_blank_rows`, `inspect_cleanup_suggestions`.
  - **Thống kê cột, Trộn ngẫu nhiên & Điền nhanh:** `column_stats` (chỉ số tóm tắt + top 10 giá trị), `randomize_range` (Fisher-Yates tất định), Fill Down/Right (`Ctrl+D`/`Ctrl+R`) dịch tham chiếu công thức tương đối.
  - **Chế độ xem bộ lọc cục bộ (`LocalFilterViewsState`):** áp bộ lọc trực tiếp lên `ViewportSpatialIndex` của phiên cục bộ, không sửa `AutoFilter` trong CRDT và không phát op sang phòng cộng tác LAN.
- **Bản địa hóa đầy đủ `zh-CN`** (ngôn ngữ mặc định theo trình duyệt hoặc hệ điều hành, dự phòng `en-US`):
  - `rspreadsheet-locale`: `LocaleId::ZhCn`, `NumberCulture::ZH_CN` (dấu thập phân `.`, nhóm `,`, tiền tệ `¥`, ngày `yyyy/m/d`), phân tích đầu vào `yyyy年m月d日`, mã vùng `[$-804]`/`[$¥-804]`, mã thứ CJK `aaa`/`aaaa`, và `numFmtId` nội trú cho tiếng Trung.
  - `@rspreadsheet/core`, `@rspreadsheet/plugin-sdk`, `@rspreadsheet/react`, `@rspreadsheet/viewer`, Desktop và WinForms: đồng bộ 100% nhãn giao diện, 21 mô-đun lệnh trong `features/` (29 tệp `.ts` kèm trợ giúp/kiểu), danh mục tự hoàn thành 506 hàm (`summaryZh`), nhận dạng ký hiệu toàn chiều rộng `￥`, và thông báo ARIA.

---

## 9. Kiến trúc 2D CRDT (`RSOP`) & Giao thức Đồng bộ `RSWS v2`

Thay vì dùng CRDT văn bản tổng quát nặng bộ nhớ, `rspreadsheet-collab` mô hình hóa bảng tính thành đúng cấu trúc 2D phẳng:

- **Định danh bất biến:** Hàng và cột dùng `RowId(u64)` / `ColId(u64)` kết hợp khóa thứ tự **Fractional Indexing cơ số 256 (`FracKey`)** có tự động tái cân bằng cửa sổ (`rebalance_window`) khi độ dài khóa vượt ngưỡng, đi kèm Tombstone gắn `Hlc`. Công thức giữ `StableAxisRef` trong AST nên chèn/xóa dòng đồng thời từ nhiều máy không làm lệch tham chiếu `=SUM(A1:A10)`.
- **Thanh ghi ô LWW bằng HLC:** Mỗi ô `(SheetId, RowId, ColId)` giải quyết xung đột tất định theo **Hybrid Logical Clock (`Hlc`)** kết hợp `(wall_ms, logical, peer_id)`.
- **Hoàn tác theo từng người dùng (`PeerUndoManager`):** Mỗi giao dịch cục bộ lưu `applied_hlc`; khi Peer A bấm `Ctrl+Z`, hệ thống chỉ phát sinh op đảo cho các ô chưa bị Peer B ghi đè bằng `Hlc` mới hơn.
- **Đóng gói lịch sử (`RSOP v1`, `RSSV`, `RSSN v2`):** `StateVector` (`RSSV`) tóm tắt chuỗi `PeerId -> max_seq`, chỉ trao đổi phần chênh lệch `export_delta(remote_sv)` dạng `RSOP v1` và hỗ trợ nén trạng thái (`CompactedState` / `RSSN v2`) cùng xem lại quá khứ (`checkout(target_hlc)`).

### Khung nhị phân `RSWS v2` (Little-Endian, giới hạn tối đa `16 MiB/khung`)

| Tag | Tên khung | Trường chính |
|---|---|---|
| `0x01` | `CLIENT_HELLO` | `protocol_version` (`2`, kiểm tra tương thích với v1/v2 lúc bắt tay), `flags`, `roomId`, `auth` (PIN / Bearer / HMAC), `stateVector`, `displayName?` |
| `0x02` | `SERVER_WELCOME` | `assignedPeerId`, `colorSlot (0..11)`, `missingDelta`, `activePeers[]`, phần mở rộng `roomTimezoneOffsetMinutes` (`0x08`) |
| `0x03` | `OP_DELTA` | `flags`, `delta (RSOP)`, `originPeerId?`, `clientSeq?` |
| `0x04` | `PRESENCE_UPDATE` | `flags` (cursor/selection/leaving/stableU64), `peerId`, `colorSlot`, `sheetId`, `name`, tọa độ |
| `0x05` | `ACK_CHECKPOINT` | `flags`, `serverStateVector`, `serverTimestampMs?`, `ackedClientSeq?` (chỉ xóa hàng đợi IndexedDB khi khớp đúng seq) |
| `0x7D` | `ATTRIBUTED_ERROR` | Khung lỗi gắn đích danh `clientSeq` để máy khách cách ly đúng op bị từ chối (`rejected_deltas`) mà không xóa nhầm op phía sau |
| `0x7F` | `ERROR_FRAME` | `errorCode (u16)` (gồm `INVALID_PROTOCOL = 1001` cho sai lệch phiên bản, `ATTACHMENTS_OMITTED = 4002`, `FORBIDDEN_WRITE`, `FRAME_TOO_LARGE`) + `reason` UTF-8 có cấu trúc |

---

## 10. `CellInkMap` — WCAG 2.1 Dark Mode Không Đụng Dữ liệu

`CellInkMap` (trong `crates/rspreadsheet-layout/src/ink_map.rs` và bản phản chiếu ở `@rspreadsheet/core`) xử lý bài toán bảng tính có màu chữ tối hoặc màu nền sáng từ Excel khi người dùng bật giao diện tối (*Warm Stone Dark* `#221F1C` / `#2B2724`):

- **Chỉ tác động ở tầng hiển thị (render-only):** biến đổi màu chữ/nền theo không gian HSL ngay trước khi ghi `bg_argb` / `fg_argb` vào khung `RSF1` để đạt tỷ lệ tương phản đọc được theo WCAG 2.1.
- **Bất biến dữ liệu gốc:** không bao giờ sửa `StyleInterner`, không đưa vào lịch sử `Undo`, không ghi màu đảo ngược vào tệp `.xlsx`, và **luôn bỏ qua hoàn toàn khi In ấn / Xuất PDF** (bản in luôn dùng nền giấy trắng `#FFFFFF` và mực tối `#22252A`).

---

## 11. Bảo toàn OPC *Unknown Parts* & Mảng Động `XLDAPR`

`rspreadsheet-xlsx` đọc và ghi `.xlsx` trực tiếp trên container ZIP OPC tự cài đặt (`miniz_oxide` + `crc32fast` + `quick-xml`):

- **Bảo toàn nguyên vẹn phần chưa chỉnh sửa:** Mọi part không nằm trong lớp ô/style đã sửa (`xl/vbaProject.bin`, `xl/charts/*` chưa bị đổi tham chiếu, `xl/pivotTables/*`, `xl/pivotCache/*`, `xl/slicers/*`) cùng `[Content_Types].xml`, `.rels` và khối `<extLst>` được lưu dạng `Arc<[u8]>` trong `UnknownPartsStore` (không sao chép sâu khi đồng bộ CRDT) và xuất lại y nguyên byte khi lưu. Phần ảnh `xl/media/*` nằm riêng trong `MediaStore` (không lưu trùng trong `UnknownPartsStore`).
- **Tương thích công thức Excel 365:** Bộ xuất công thức tự gắn tiền tố `_xlfn.` (như `_xlfn.XLOOKUP`, `_xlfn.GROUPBY`, `_xlfn.LET`), `_xlpm.` cho tham số `LAMBDA`, `_xlws.` cho `FILTER`/`SORT`, và đồng bộ `xl/metadata.xml` chứa định danh `XLDAPR` (`{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`) cùng thuộc tính `cm` trên ô công thức mảng động để Microsoft Excel mở lên không sinh lỗi `#NAME?` hay bọc dấu `{...}` kiểu mảng cũ.

---

## 12. Tách Chunk Tải Lười `.xls` (BIFF8 / BIFF5)

Hỗ trợ tệp Excel 97–2003 (`.xls`) đòi hỏi bộ giải mã OLE2 CFB và toàn bộ bảng mã ký tự di sản (`encoding_rs` — gồm Windows-1258 tiếng Việt và CJK). Để không làm phình gói lõi cho người dùng chỉ dùng `.xlsx`/`.csv`:

- `crates/rspreadsheet-wasm` và `crates/rspreadsheet-viewer-wasm` **không** phụ thuộc `rspreadsheet-io-xls` hay `calamine` (đã xác minh `0` ký hiệu `calamine`/`encoding_rs` trong cả hai tệp `.wasm`).
- `crates/rspreadsheet-xls-wasm` biên dịch thành gói độc lập `@rspreadsheet/wasm-xls`.
- Khi mở dữ liệu, `@rspreadsheet/core` và `@rspreadsheet/viewer` kiểm tra 8 byte đầu đồng bộ:
  - `50 4B 03 04` (`PK\x03\x04`) → đi thẳng vào engine `.xlsx`.
  - `D0 CF 11 E0 A1 B1 1A E1` (OLE2) → kiểm tra dấu mã hóa (`EncryptedPackage`/`EncryptionInfo`); nếu là `.xls` hợp lệ mới kích hoạt tải lười `@rspreadsheet/wasm-xls`, gọi `convertXlsToXlsx(bytes)` rồi nạp tiếp.
- Trên **Desktop Native (`apps/desktop`)**, `rspreadsheet-io-xls` được liên kết trực tiếp trong `rspreadsheet.exe` nên chuyển đổi `.xls` hoàn toàn in-process.

---

## 13. Desktop Native (`apps/desktop`): COM STA File Dialogs & Binary Recovery IPC

- **Hộp thoại tệp COM STA (`win_webview2.rs`, `webview_host.rs`):** thay vì gọi dialog chặn vòng lặp sự kiện `tao` hay đốt CPU polling, ứng dụng tách luồng `rs-file-dialog` riêng khởi tạo căn hộ COM đơn luồng qua RAII `ComStaGuard` (`COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE`), gọi trực tiếp Common Item Dialog hiện đại (`IFileOpenDialog` / `IFileSaveDialog`) và giải phóng mọi con trỏ COM trước `CoUninitialize`. `DialogLifecycleGuard` chặn đóng cửa sổ khi hộp thoại đang giữ `owner_hwnd`, đếm tham chiếu `PrintToPdf` song song, và xếp hàng sự kiện `SingleInstanceWake` / kéo thả tệp cho tới khi hộp thoại đóng; kết hợp `setAnimationsPaused(true)` để giữ mức sử dụng CPU ~0% khi nhàn rỗi hoặc mở hộp thoại.
- **Khôi phục sự cố nhị phân (`POST /__ipc/recovery-save`):** giao thức tùy biến của WebView2 mở điểm cuối nhị phân `POST /__ipc/recovery-save?tabId=<id>[&seq=<n>]` được bảo vệ bằng khóa ngẫu nhiên theo phiên chạy ở header `X-RS-IPC-Token`, cho phép UI gửi thẳng mảng byte `.xlsx` không mã hóa Base64 và ghi nguyên tử ra đĩa trên luồng nền không chặn UI.
- **macOS (`macos.rs`, bản beta):** cùng giao diện và cùng vòng lặp sự kiện trên WKWebView. Tệp mở từ Finder đi theo đường của lần khởi động thứ hai; lệnh Thoát từ menu, Dock và khi đăng xuất đi theo đường của nút đóng cửa sổ nên vẫn hỏi về thay đổi chưa lưu. Xuất PDF dùng `NSPrintOperation` với khổ giấy của bảng thiết lập in. `installer/macos.sh` ghép bản Apple silicon và Intel thành `RSpreadsheet.app` và tệp `.dmg`; chữ ký tại chỗ, không công chứng với Apple.
- **Nhận diện thương hiệu đồng nhất:** tệp nguồn biểu tượng đa độ phân giải (`16/20/24/32/40/48/64` DIB + `256` PNG; dưới `32px` dùng bản chữ R lớn hơn) nhúng qua tài nguyên PE `1 ICON` (`apps/desktop/build.rs`) được đồng bộ với `BRAND_LOGO_SVG` của `@rspreadsheet/theme`.
