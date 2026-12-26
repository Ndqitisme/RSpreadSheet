# Kiến trúc Kỹ thuật RSpreadsheet

Tài liệu này trình bày kiến trúc tổng thể của monorepo RSpreadsheet: đồ thị phụ thuộc 11 Rust crates và 8 NPM packages, giao thức khung vẽ nhị phân zero-copy `RSF1`, bộ 2D CRDT `RSOP`/`RSWS v1`, tầng hiển thị `CellInkMap` Dark Mode đạt chuẩn WCAG 2.1, bảo toàn OPC *Unknown Parts* & `XLDAPR`, và chiến lược tách chunk `.xls` tải lười.

---

## 1. Sơ đồ Kiến trúc Toàn hệ thống

```mermaid
flowchart TD
    subgraph RustCore["Rust Workspace — 11 Crates"]
        MODEL["rspreadsheet-model (MSRV 1.75)"]
        LOCALE["rspreadsheet-locale (MSRV 1.75)"]
        CALC["rspreadsheet-calc (303 Excel 365 fns)"]
        LAYOUT["rspreadsheet-layout (Fenwick, CellInkMap, RSF1)"]
        XLSX["rspreadsheet-xlsx (OPC miniz_oxide + SIMD CSV)"]
        IOXLS["rspreadsheet-io-xls (calamine BIFF8/BIFF5)"]
        COLLAB["rspreadsheet-collab (2D CRDT + RSOP + RSWS v1)"]
        WASM["rspreadsheet-wasm (Core WorkbookEngine)"]
        XLSWASM["rspreadsheet-xls-wasm (Lazy .xls decoder)"]
        SERVER["rspreadsheet-server (Axum + WAL + Atomic XLSX)"]
        DESKTOP["rspreadsheet-desktop (wry + tao + WebView2)"]
    end

    subgraph NpmPkgs["NPM Workspace — 8 Packages (@rspreadsheet/*)"]
        THEME["@rspreadsheet/theme"]
        SDK["@rspreadsheet/plugin-sdk"]
        JSCOLLAB["@rspreadsheet/collab"]
        JSWASM["@rspreadsheet/wasm"]
        JSXLS["@rspreadsheet/wasm-xls (lazy)"]
        CORE["@rspreadsheet/core (<r-spreadsheet> Canvas)"]
        REACT["@rspreadsheet/react (<RSpreadsheet />)"]
        JSSERVER["@rspreadsheet/server (CLI + Docker)"]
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
    XLSWASM --> JSXLS
    SERVER --> JSSERVER

    THEME --> CORE
    SDK --> CORE
    JSCOLLAB -. "optional sync" .-> CORE
    JSWASM --> CORE
    JSXLS -. "dynamic import on OLE2" .-> CORE
    CORE --> REACT

    CORE --> WINFORMS
    JSWASM --> WINFORMS
    JSXLS --> WINFORMS

    DESKTOP --> PORTABLE
    CORE --> PORTABLE
    JSWASM --> PORTABLE
    JSXLS --> PORTABLE
```

---

## 2. Danh mục 11 Rust Crates

Toàn bộ 10 crate dưới `crates/` bật `#![forbid(unsafe_code)]`. Profile release hợp nhất tại `Cargo.toml` gốc: `opt-level = "z"`, `lto = true`, `codegen-units = 1`, `panic = "abort"`, `strip = "debuginfo"`.

| Crate | MSRV | Phụ thuộc nội bộ | Trách nhiệm cốt lõi |
|---|---:|---|---|
| `rspreadsheet-model` | `1.75` | *(thuần `std`)* | Định danh ổn định `RowId(u64)`/`ColId(u64)`/`SheetId(u16)`, `AxisIndex`, khối hàng thưa kèm nhánh mảng phẳng `Vec<f64>`, `StyleInterner`, `StringInterner`, `UnknownPartsStore`. |
| `rspreadsheet-locale` | `1.75` | *(thuần `std`)* | `NumberCulture` (`vi-VN`, `en-US`), định dạng mã số SSF, hệ lịch 1900/1904, làm tròn chuẩn 15 chữ số có nghĩa, bảo vệ số `0` đầu chuỗi. |
| `rspreadsheet-calc` | `1.75` | `model`, `locale` | Lexer/Parser, AST neo theo `StableAxisRef`, máy trạng thái heap-stack cho `LAMBDA`/`MAP`/`REDUCE`/`SCAN` (chống tràn stack), Incremental Dirty-Subgraph DAG, `SpillRegion`, **303 hàm Excel & Excel 365** (`XLOOKUP`, `FILTER`, `GROUPBY`, `PIVOTBY`, `REGEX*` dùng `regex-lite`). |
| `rspreadsheet-layout` | `1.75` | `model`, `locale` | Fenwick tree pixel spatial index (`O(log N)` hit-test/scroll), chia 4 khung đóng băng, `CellInkMap` WCAG Dark Mode, `CellLookProvider` (view-only), phân trang in toàn ô, bộ mã hóa nhị phân `RSF1`. |
| `rspreadsheet-collab` | `1.75` | `model` | 2D CRDT thuần `std`: `Hlc`, `FracKey` cơ số 256 kèm `rebalance_window`, `LwwReg`, Tombstones, `RSOP v1` / `RSSV` / `RSSN v2` snapshot compaction, `PeerUndoManager`, `checkout(hlc)`, codec `RSWS v1`. |
| `rspreadsheet-xlsx` | `1.89` | `model`, `locale` | Container OPC ZIP thuần Rust (`miniz_oxide` + `crc32fast`, chặn ZIP-Slip & giới hạn giải nén) + `quick-xml`, bảo toàn *Unknown Parts* & `extLst`, `_xlfn.`/`_xlpm.`/`_xlws.`, `XLDAPR`, cùng tầng `.csv`/`.tsv` SIMD `memchr`. |
| `rspreadsheet-io-xls` | `1.89` | `model` | Đọc tệp `.xls` BIFF8/BIFF5 cổ điển qua `calamine::Xls` (`default-features = false`), giải mã codepage di sản (gồm Windows-1258 tiếng Việt), ngày 1900/1904, công thức và vùng trộn ô. |
| `rspreadsheet-wasm` | `1.89` | `model`, `locale`, `calc`, `layout`, `xlsx`, `collab` (optional) | Xuất `#[wasm_bindgen] WorkbookEngine`, quản lý bộ đệm `RSF1` trên WASM linear memory, hoàn toàn không chứa `calamine`/`encoding_rs`. |
| `rspreadsheet-xls-wasm` | `1.89` | `model`, `io-xls`, `xlsx` | Chunk WASM tách rời chuyển đổi `.xls` OLE2 sang `.xlsx` hoặc TSV theo từng sheet. |
| `rspreadsheet-server` | `1.89` | `model`, `locale`, `calc`, `collab`, `xlsx` | Máy chủ Axum/Tungstenite `RSWS v1` vừa nhúng in-process trong Desktop vừa chạy độc lập, xác thực PIN/Bearer/HMAC-SHA256, WAL `.rswal` CRC-32 và lưu `.xlsx` nguyên tử (tự chiếu & tính công thức CRDT `\x1fRSF1:`). |
| `rspreadsheet-desktop` (`apps/desktop`) | `1.92` | `model`, `xlsx`, `io-xls`, `server` | Ứng dụng Desktop gốc `wry 0.58` + `tao 0.38` + WebView2 COM (`SharedBuffer`, `PrintToPdf`, multi-tab, crash recovery, 1-click LAN Share + QR). |

---

## 3. Danh mục 8 NPM Packages (`@rspreadsheet/*`)

| Gói | Vai trò & Hợp đồng chính |
|---|---|
| `@rspreadsheet/theme` | Token màu *Warm Stone* Light/Dark (`tokens.css`), `LIGHT_CANVAS_TOKENS`, `DARK_CANVAS_TOKENS`, `PEER_PRESENCE_PALETTE` (12 slot), hàm `wcagContrastRatio` / `meetsWcagAA` / `toRustThemeArgs`, và bộ icon SVG Lucide tự lưu trữ. |
| `@rspreadsheet/plugin-sdk` | Hợp đồng TypeScript không phụ thuộc ngoài cho 5 điểm mở rộng (`custom-function`, `cell-decorator`, `ui-slot`, `locale-theme`, `sync-adapter`), trình kiểm `SemVer 2.0.0` (`PLUGIN_SDK_API_VERSION = "1.0.0"`), và `PluginRegistry` cách ly lỗi. |
| `@rspreadsheet/collab` | Codec nhị phân `RSWS v1` khớp byte 100% với Rust `rspreadsheet-collab`, `LanCollabClient` (backoff + jitter, presence throttle `>= 50 ms`), và kho lưu ngoại tuyến `IndexedDbOpStore` / `MemoryOpStore` (`createOfflineOpStore`). |
| `@rspreadsheet/core` | Bộ giải mã `RSF1` zero-copy, `CanvasViewportRenderer` 4 khung 60 FPS, `SpreadsheetInputController` (IME tiếng Việt/CJK + ARIA live), clipboard 2 chiều HTML/TSV, động cơ phân trang in vector luôn nền sáng, `WasmBackendAdapter` / `StandaloneLightBackend`, và Web Component `<r-spreadsheet>`. |
| `@rspreadsheet/react` | Thành phần `<RSpreadsheet />` an toàn SSR & React 18/19 StrictMode cùng 3 hook `useRSpreadsheet`, `useSheetSelection`, `useSheetCollabStatus`. |
| `@rspreadsheet/wasm` | Wrapper TypeScript (`initWasm`, `loadWasmModule`, `WorkbookEngine`, `getWasmMemory`, `WasmEngineError`) chạy trên cả Browser (`fetch`) lẫn Node.js (`node:fs/promises`), đính kèm `dist/pkg/rspreadsheet_wasm_bg.wasm`. |
| `@rspreadsheet/wasm-xls` | Loader tải lười (`isOle2XlsBytes`, `initXlsWasm`, `convertXlsToXlsx`, `decodeXlsSheetsTsv`, `XlsWasmError`) chỉ tải `dist/pkg/rspreadsheet_xls_bg.wasm` khi thực sự gặp tệp `.xls`. |
| `@rspreadsheet/server` | CLI `rspreadsheet-server` & API Node.js (`startRSpreadsheetServer`, `buildServerArgs`, `buildServerEnv`), luôn đẩy bí mật sang biến môi trường `RSPREADSHEET_*` kèm `Dockerfile` & `docker-compose.yml`. |

### Lệnh trong menu (`packages/core/src/features/`)

Mỗi lệnh (Tách cột, Xóa trùng, Dán đặc biệt…) là một tệp xuất ra một `Feature`: nhãn hai ngôn ngữ, vị trí trong menu, phím tắt, điều kiện hỗ trợ và hàm `run(host)`. Lệnh được liệt kê trong `features/index.ts`; phím tắt khai báo trong `COMMAND_KEYS` của `input-controller.ts`. `FeatureHost` cung cấp vùng chọn, hộp thoại và `edit()` để gộp mọi thay đổi vào một bước hoàn tác. Các phương thức backend mà lệnh cần là phần tùy chọn của `SheetBackend`: backend không có thì lệnh tự ẩn.

---

## 4. Giao thức `RSF1` Zero-Copy Render Command Buffer

Để giữ 60 FPS mà không cấp phát hàng nghìn đối tượng JS mỗi khung hình, Rust `WorkbookEngine::render_viewport(...)` ghi thẳng lệnh vẽ vào một bộ đệm nhị phân Little-Endian nằm trong WASM linear memory (`render_buffer_ptr()`), còn `@rspreadsheet/core` đọc trực tiếp qua `DataView` không sao chép (chỉ gọi `O(1)` lệnh FFI mỗi frame):

```mermaid
flowchart LR
    ENGINE["Rust rspreadsheet-layout\nFrameEncoder::encode()"] -->|"Ghi trực tiếp vào WASM Linear Memory"| BUF["RSF1 Binary Buffer\n(Header 32B + Cells + Borders + Overlays + UTF-8 Pool)"]
    BUF -->|"render_viewport() trả byte_len\nrender_buffer_ptr() trả offset"| VIEW["JS DataView Zero-Copy\nRsf1FrameView (@rspreadsheet/core)"]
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

## 5. Kiến trúc 2D CRDT (`RSOP`) & Giao thức Đồng bộ `RSWS v1`

Thay vì dùng CRDT văn bản tổng quát nặng bộ nhớ, `rspreadsheet-collab` mô hình hóa bảng tính thành đúng cấu trúc 2D phẳng:

- **Định danh bất biến:** Hàng và cột dùng `RowId(u64)` / `ColId(u64)` kết hợp khóa thứ tự **Fractional Indexing cơ số 256 (`FracKey`)** có tự động tái cân bằng cửa sổ (`rebalance_window`) khi độ dài khóa vượt ngưỡng, đi kèm Tombstone gắn `Hlc`. Công thức giữ `StableAxisRef` trong AST nên chèn/xóa dòng đồng thời từ nhiều máy không bao giờ làm lệch tham chiếu `=SUM(A1:A10)`.
- **Thanh ghi ô LWW bằng HLC:** Mỗi ô `(SheetId, RowId, ColId)` giải quyết xung đột tất định theo **Hybrid Logical Clock (`Hlc`)** kết hợp `(wall_ms, logical, peer_id)`.
- **Hoàn tác theo từng người dùng (`PeerUndoManager`):** Mỗi giao dịch cục bộ lưu `applied_hlc`; khi Peer A bấm `Ctrl+Z`, hệ thống chỉ phát sinh op đảo cho các ô chưa bị Peer B ghi đè bằng `Hlc` mới hơn.
- **Đóng gói lịch sử (`RSOP v1`, `RSSV`, `RSSN v2`):** `StateVector` (`RSSV`) tóm tắt chuỗi `PeerId -> max_seq`, chỉ trao đổi phần chênh lệch `export_delta(remote_sv)` dạng `RSOP v1` và hỗ trợ nén trạng thái (`CompactedState` / `RSSN v2`) cùng xem lại quá khứ (`checkout(target_hlc)`).

### 6 khung nhị phân `RSWS v1` (Little-Endian, giới hạn tối đa `16 MiB/khung`)

| Tag | Tên khung | Trường chính |
|---|---|---|
| `0x01` | `CLIENT_HELLO` | `version=1`, `flags`, `roomId`, `auth` (PIN / Bearer / HMAC), `stateVector`, `displayName?` |
| `0x02` | `SERVER_WELCOME` | `assignedPeerId`, `colorSlot (0..11)`, `missingDelta`, `activePeers[]` |
| `0x03` | `OP_DELTA` | `flags`, `delta (RSOP)`, `originPeerId?`, `clientSeq?` |
| `0x04` | `PRESENCE_UPDATE` | `flags` (cursor/selection/leaving/stableU64), `peerId`, `colorSlot`, `sheetId`, `name`, tọa độ |
| `0x05` | `ACK_CHECKPOINT` | `flags`, `serverStateVector`, `serverTimestampMs?`, `ackedClientSeq?` (chỉ xóa hàng đợi IndexedDB khi khớp ACK) |
| `0x7F` | `ERROR_FRAME` | `errorCode (u16)` + `reason` UTF-8 có cấu trúc |

---

## 6. `CellInkMap` — WCAG 2.1 Dark Mode Không Đụng Dữ liệu

`CellInkMap` (trong `crates/rspreadsheet-layout/src/ink_map.rs` và bản phản chiếu ở `@rspreadsheet/core`) xử lý bài toán quen thuộc của bảng tính có màu chữ tối hoặc màu nền sáng từ Excel khi người dùng bật giao diện tối (*Warm Stone Dark* `#221F1C` / `#2B2724`):

- **Chỉ tác động ở tầng hiển thị (render-only):** biến đổi màu chữ/nền theo không gian HSL ngay trước khi ghi `bg_argb` / `fg_argb` vào khung `RSF1` để đạt tỷ lệ tương phản đọc được theo WCAG 2.1.
- **Bất biến dữ liệu gốc:** không bao giờ sửa `StyleInterner`, không đưa vào lịch sử `Undo`, không ghi màu đảo ngược vào tệp `.xlsx`, và **luôn bỏ qua hoàn toàn khi In ấn / Xuất PDF** (bản in luôn dùng nền giấy trắng `#FFFFFF` và mực tối `#22252A`).

---

## 7. Bảo toàn OPC *Unknown Parts* & Mảng Động `XLDAPR`

`rspreadsheet-xlsx` đọc và ghi `.xlsx` trực tiếp trên container ZIP OPC tự cài đặt (`miniz_oxide` + `crc32fast` + `quick-xml`):

- **Bảo toàn nguyên vẹn phần chưa chỉnh sửa:** Mọi part không nằm trong lớp ô/style đã sửa (`xl/vbaProject.bin`, `xl/charts/*`, `xl/pivotTables/*`, `xl/pivotCache/*`, `xl/slicers/*`, `xl/drawings/*`, `xl/media/*`) cùng `[Content_Types].xml`, `.rels` và khối `<extLst>` được giữ trong `UnknownPartsStore` và xuất lại y nguyên byte khi lưu.
- **Tương thích công thức Excel 365:** Bộ xuất công thức tự gắn tiền tố `_xlfn.` (như `_xlfn.XLOOKUP`, `_xlfn.GROUPBY`, `_xlfn.LET`), `_xlpm.` cho tham số `LAMBDA`, `_xlws.` cho `FILTER`/`SORT`, và đồng bộ `xl/metadata.xml` chứa định danh `XLDAPR` (`{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`) cùng thuộc tính `cm` trên ô công thức mảng động để Microsoft Excel mở lên không sinh lỗi `#NAME?` hay bọc dấu `{...}` kiểu mảng cũ.

---

## 8. Tách Chunk Tải Lười `.xls` (BIFF8 / BIFF5)

Hỗ trợ tệp Excel 97–2003 (`.xls`) đòi hỏi bộ giải mã OLE2 CFB và toàn bộ bảng mã ký tự di sản (`encoding_rs` — gồm Windows-1258 tiếng Việt và CJK). Để không làm phình gói lõi cho người dùng chỉ dùng `.xlsx`/`.csv`:

- `crates/rspreadsheet-wasm` **không** phụ thuộc `rspreadsheet-io-xls` hay `calamine` (đã xác minh `0` ký hiệu `calamine`/`encoding_rs` trong `rspreadsheet_wasm_bg.wasm`).
- `crates/rspreadsheet-xls-wasm` biên dịch thành gói độc lập `@rspreadsheet/wasm-xls`.
- Khi gọi `loadBytes(bytes)`, `@rspreadsheet/core` kiểm tra 8 byte đầu đồng bộ bằng `detectSpreadsheetFormat(bytes)` (`isOle2XlsBytes`):
  - `50 4B 03 04` (`PK\x03\x04`) → đi thẳng vào `@rspreadsheet/wasm`.
  - `D0 CF 11 E0 A1 B1 1A E1` (OLE2) → mới kích hoạt `dynamic import('@rspreadsheet/wasm-xls')`, gọi `convertXlsToXlsx(bytes)` rồi nạp vào `WorkbookEngine`.
- Trên **Desktop Native (`apps/desktop`)**, `rspreadsheet-io-xls` được liên kết trực tiếp trong `rspreadsheet.exe` nên chuyển đổi `.xls` hoàn toàn in-process (và vẫn giữ fallback `@rspreadsheet/wasm-xls` cho đồng nghiệp mở qua trình duyệt LAN).
