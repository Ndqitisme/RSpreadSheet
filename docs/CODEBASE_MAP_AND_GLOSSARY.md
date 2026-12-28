# Bản đồ nguồn chân lý và Từ điển thuật ngữ dự án (RSpreadsheet)

> **Bắt buộc đọc tệp này trước khi tạo hàm tiện ích, kiểu dữ liệu, chuỗi giao diện, hoặc quy tắc đồng bộ mới.**
> Cập nhật ngay khi thêm module dùng chung, thay đổi ranh giới gói, hoặc bổ sung thuật ngữ nghiệp vụ.

- **Tên dự án:** RSpreadsheet (Rust / WebAssembly Spreadsheet Engine, Headless Multi-Platform SDKs & CLI, Web/React/Viewer/Embed Components, Collaboration Server, WinForms & Desktop App)
- **Ngôn ngữ / Stack:** Rust (`14` workspace crates + `bindings/ffi` độc lập, MSRV `1.75` / `1.89` / `1.92`) · TypeScript / ESM (`11` `@rspreadsheet/*` NPM packages gồm `@rspreadsheet/sdk`) · Python (`bindings/python`, `ctypes` 0 phụ thuộc) · C# / .NET 8 & .NET 10 (`RSpreadsheet.WinForms` + `bindings/dotnet-headless`) · Desktop (`wry` + `tao` + WebView2 COM)
- **Cập nhật lần cuối:** 2026-12-28

---

## 1. Bản đồ một nguồn chân lý (*Single Source of Truth*)

Mọi nơi trong mã nguồn phải import từ đúng đường dẫn gốc dưới đây; **cấm định nghĩa lại bản sao cục bộ** (trừ các gói không phụ thuộc ngoài có chủ đích ở Mục 3).

### 1.1 Lõi Rust (`crates/` & `apps/desktop/`)

| Nhóm đối tượng | Đường dẫn gốc trong repo | Ghi chú sử dụng |
|---|---|---|
| Cắt chuỗi an toàn UTF-8 (`strip_ascii_*`, `prefix_at_most_bytes`) | `crates/rspreadsheet-model/src/utf8.rs` | MSRV `1.75`, 0 phụ thuộc; mọi thao tác cắt chuỗi đầu vào đều đi qua đây |
| Bảng hàm OpenXML `_xlfn.` / `_xlfn._xlws.` (`153 + 3` hàm) & `strip_openxml_prefix` | `crates/rspreadsheet-model/src/xlfn.rs` | Nguồn duy nhất cho `rspreadsheet-calc::xlfn` và `rspreadsheet-xlsx::xlsx::prefix` |
| Trait giải tham chiếu sheet/link ngoài (`SheetReferenceResolver`) | `crates/rspreadsheet-model/src/lib.rs` | Re-export từ `rspreadsheet-calc::ast`; cài trực tiếp trên `ExternalLinkCache` |
| Danh mục 506 hàm Excel & Google Sheets | `crates/rspreadsheet-calc/src/functions/mod.rs` | Khớp 1:1 với `packages/core/src/formula-catalog.ts` và `SUPPORTED_EXCEL_FUNCTION_COUNT = 506` (`packages/wasm/src/index.ts`) |
| Mặt tiền Rust headless & CLI hàng loạt | `crates/rspreadsheet/src/`, `apps/cli/src/` | Facade cấp cao `#![forbid(unsafe_code)]` (địa chỉ A1, kiểu hóa, `SaveWarnings`) và `rspreadsheet-cli` (`inspect`, `eval`, `convert`, `recalc`) |
| Ràng buộc C-ABI, Python & .NET Headless | `bindings/ffi/` (`include/rspreadsheet.h`), `bindings/python/`, `bindings/dotnet-headless/` | Thư viện chia sẻ C-ABI chống panic (`bindings/ffi` tách khỏi `crates/` để giữ `#![forbid(unsafe_code)]` tuyệt đối trong `crates/`), SDK Python `ctypes` và .NET P/Invoke |
| Codec công thức CRDT neo trục (`\x1fRSF1:`) | `crates/rspreadsheet-calc/src/formula_codec.rs` | Nguồn duy nhất sau feature `collab`, dùng chung cho `rspreadsheet-server` và `rspreadsheet-wasm` |
| Giao thức 2D CRDT (`RSOP v1`, `RSSV`, `RSSN v2`, `RSWS v2`, chunking) | `crates/rspreadsheet-collab/src/` | Khớp byte 100% với `packages/collab/src/protocol.ts` |
| Giới hạn an toàn đọc/ghi `.xlsx` & DrawingML | `crates/rspreadsheet-xlsx/src/opc.rs`, `crates/rspreadsheet-xlsx/src/lib.rs`, `crates/rspreadsheet-xlsx/src/xlsx/{drawing.rs, reader.rs}` | Trần giải nén `256 MiB` buffered / `1,536 MiB` streamed, `MAX_DRAWING_NESTING_DEPTH = 64`, `DEFAULT_MAX_TOTAL_AXIS_SLOTS = 4_000_000` |
| Mã lỗi lõi WASM có cấu trúc (`[WASM_*]`) | `crates/rspreadsheet-wasm/src/error.rs` | Mọi lỗi WASM gắn mã `[WASM_*]` cố định để tầng UI dịch trực tiếp sang `vi-VN`/`en-US`/`zh-CN` |
| Dọn thư mục tạm trong kiểm thử máy chủ | `crates/rspreadsheet-server/tests/common/mod.rs` (`TempDirGuard`) | Đảm bảo 0 thư mục tạm sót lại trong `%TEMP%` sau mọi ca kiểm thử |
| Bản địa hóa hộp thoại COM Desktop | `apps/desktop/src/win_webview2.rs` (`DialogLocaleStrings`) | Chọn tiêu đề/bộ lọc theo `vi-VN` / `en-US` / `zh-CN` đồng bộ qua IPC `app.setLocale` |

### 1.2 TypeScript / Web / Build Scripts / .NET

| Nhóm đối tượng | Đường dẫn gốc trong repo | Ghi chú sử dụng |
|---|---|---|
| Tiện ích nạp WASM / `.wasm.gz` / `DecompressionStream` / trap | `packages/viewer/src/wasm-utils.ts` (`@rspreadsheet/viewer/wasm-utils`) | Nguồn dùng chung cho `@rspreadsheet/viewer` và `@rspreadsheet/embed` |
| Nhận diện định dạng magic bytes (`.xls` OLE2 / `.xlsx` ZIP / `.csv`) | `packages/core/src/backend.ts` (`isOle2MagicBytes`, `isZipMagicBytes`, `detectSpreadsheetFormat`) | Dùng chung trong `@rspreadsheet/core` và `@rspreadsheet/embed` |
| Backend giữ chỗ siêu nhẹ trước khi nạp WASM | `packages/core/src/empty-placeholder-backend.ts` | Dùng cho `WasmBackendAdapter.blank` và `rspreadsheet-editor.iife.js` (loại `StandaloneLightBackend` khỏi bundle sản xuất) |
| Chuẩn hóa lỗi lõi WASM 3 ngôn ngữ (`[WASM_*]`) | `packages/core/src/engine-errors.ts` | Bảng ánh xạ tĩnh/động theo mã lỗi cho `vi-VN` / `en-US` / `zh-CN` (không dùng regex vá ngược) |
| Chuỗi giao diện 3 ngôn ngữ & định dạng cảnh báo lưu/cộng tác | `packages/core/src/chrome.ts` | `VI_VN_MESSAGES`, `EN_US_MESSAGES`, `ZH_CN_MESSAGES`, `formatUnsupportedContentItems`, `formatCollabProtocolMismatchError`, `formatCollabRejectedOpError` |
| Thoát ký tự HTML dùng cho Clipboard & In ấn | `packages/core/src/html-escape.ts` | Dùng chung bởi `clipboard.ts` và `print.ts` |
| Token màu Light/Dark, Lucide SVG, biểu tượng thương hiệu | `packages/theme/src/` (`palette.ts`, `icons.ts`, `tokens.css`) | Nguồn duy nhất cho màu WCAG 2.1 và `BRAND_LOGO_SVG` (đặt trong `icons.ts`) |
| Hợp đồng mở rộng Plugin SDK | `packages/plugin-sdk/src/types.ts` | Hợp đồng chuẩn 0 phụ thuộc ngoài |
| SDK JS/TS không giao diện (headless) | `packages/sdk/src/` (`@rspreadsheet/sdk`) | Bọc `@rspreadsheet/wasm` cho Node.js/Edge/Web Worker (0 phụ thuộc DOM, hỗ trợ `fromRows`/`toObjects` và `Symbol.dispose`) |
| Kiểm tra đối xứng khóa i18n & văn phong tiếng Việt | `scripts/lint-i18n.mjs`, `scripts/test-lint-i18n.mjs` | Kiểm đối xứng khóa `vi-VN`/`en-US`/`zh-CN` và chuẩn từ vựng ("dòng", "Xóa", không khẩu ngữ) |
| Hạ tầng script build WASM / Viewer / Embed | `scripts/lib/build-common.mjs` | Dùng chung bởi `build-wasm.mjs`, `build-viewer.mjs`, `build-embed.mjs` (đồng bộ cờ `wasm-opt`, `--remap-path-prefix`, trap reset patch) |
| Ghi tệp nguyên tử & chuỗi bản địa hóa WinForms | `dotnet/RSpreadsheet.WinForms/AtomicFileWriter.cs`, `RSpreadsheetLocalizedStrings.cs` | Ghi tệp tạm cùng thư mục + flush + thay thế nguyên tử; bộ lọc/thông báo `vi-VN`/`en-US`/`zh-CN` |

---

## 2. Thư viện và chính sách đóng gói đã chốt (*Approved Stack*)

| Nhóm chức năng | Công nghệ đang dùng | Ràng buộc bắt buộc |
|---|---|---|
| Nén / Giải nén OPC ZIP | `miniz_oxide` + `crc32fast` | Không kéo thêm thư viện ZIP thứ hai vào `rspreadsheet-xlsx` |
| Giải mã `.xls` cổ điển | `rspreadsheet-io-xls` (`calamine` `default-features = false`) | **Cấm** đưa vào đồ thị phụ thuộc của `rspreadsheet-wasm` và `rspreadsheet-viewer-wasm` (luôn tải lười qua `@rspreadsheet/wasm-xls`) |
| Đóng gói IIFE trình duyệt | `esbuild` qua `scripts/lib/build-common.mjs` | Không phát sinh tệp `.map` trong `dist/` và `artifacts/`; không để lọt `StandaloneLightBackend` vào `rspreadsheet-editor.iife.js` |
| An toàn bộ nhớ Rust | `#![forbid(unsafe_code)]` ở toàn bộ 12 crate trong `crates/` và `apps/cli` | Chỉ `apps/desktop/src/win_webview2.rs` (Windows COM) và `bindings/ffi` (ràng buộc C-ABI độc lập ngoài `crates/`) dùng `unsafe` có phạm vi kiểm soát |
| Không panic ở mã nguồn sản xuất | `#![cfg_attr(not(test), deny(clippy::unwrap_used, clippy::expect_used))]` ở `rspreadsheet-server`, `rspreadsheet-wasm`, `rspreadsheet-viewer-wasm`, `rspreadsheet-xls-wasm` | Lỗi đầu vào/mạng/file luôn trả về `Result` có mã lỗi cấu trúc |

---

## 3. Ranh giới kiến trúc (ai được gọi ai)

- **5 crate lõi MSRV `1.75`** (`rspreadsheet-model`, `rspreadsheet-locale`, `rspreadsheet-calc`, `rspreadsheet-layout`, `rspreadsheet-collab`): thuần `std`, không phụ thuộc `wasm-bindgen`, `tokio`, `quick-xml`, hay API hệ điều hành.
- **4 gói NPM không phụ thuộc runtime ngoài (zero-dep có chủ đích):** `@rspreadsheet/theme`, `@rspreadsheet/plugin-sdk`, `@rspreadsheet/collab`, `@rspreadsheet/viewer`. Việc khai báo lại tối thiểu các kiểu cấu trúc tương thích giữa `@rspreadsheet/collab` ↔ `@rspreadsheet/plugin-sdk` hoặc `@rspreadsheet/viewer` ↔ `@rspreadsheet/core` là có chủ đích để giữ từng gói cài đặt độc lập 0 dependency; mọi thay đổi trường dữ liệu trên kiểu chung phải cập nhật đồng thời và có test kiểm chứng tương thích cấu trúc.
- **`@rspreadsheet/embed` → `@rspreadsheet/core` & `@rspreadsheet/viewer`:** gọi API công khai (`RSpreadsheetElement.resizeViewport()`, `isZipMagicBytes`, `@rspreadsheet/viewer/wasm-utils`), không chọc trường riêng tư bằng ép kiểu `as unknown as`.
- **Tầng hiển thị (`CellInkMap` Dark Mode, `LocalFilterView`, chế độ `readOnly`):** tuyệt đối không ghi ngược màu đảo sáng/tối hay trạng thái xem cục bộ vào dữ liệu `.xlsx` lưu ra hoặc luồng đồng bộ CRDT.

---

## 4. Từ điển thuật ngữ nghiệp vụ (*Domain Glossary — `vi-VN` / `en-US` / `zh-CN`*)

Một đối tượng nghiệp vụ dùng **đúng một tên nhất quán** trên toàn bộ giao diện, hộp thoại, tài liệu và thông báo lỗi. Giọng văn chuẩn công nghiệp: trung tính, ngắn gọn, hướng thao tác, không dùng emoji, không từ đệm khẩu ngữ (`vui lòng`, `hãy `, `nhé`, `nha`), không sáo ngữ quảng bá (`seamlessly`, `magic`).

| Tiếng Việt (`vi-VN`) | Tiếng Anh (`en-US`) | Tiếng Trung (`zh-CN`) | Ký hiệu mã nguồn | Cấm dùng thay thế |
|---|---|---|---|---|
| Bảng tính | Workbook | 工作簿 | `Workbook` | Sổ tính (dùng lẫn) |
| Trang tính | Worksheet / Sheet | 工作表 | `Sheet` / `Worksheet` | Trang bảng, Tab dữ liệu |
| Dòng | Row | 行 | `row` / `RowId` | Hàng *(trừ cụm từ ghép ngoài bảng như "đặt hàng")* |
| Cột | Column | 列 | `col` / `ColId` | — |
| Xóa | Delete / Clear | 删除 / 清除 | `delete` / `clear` | Xoá *(chính tả dấu cũ)* |
| Bảo vệ trang tính | Sheet protection | 工作表保护 | `sheetProtection` | Khóa bảng |
| Công thức tệp ngoài | External workbook formula | 外部工作簿公式 | `externalFormula` | Công thức liên kết ngoài |
| Giá trị cũ | Outdated / Stale value | 过时值 | `staleExternalFormula` / `stale_cached_value` | Giá trị hết hạn |
| Tham chiếu bảng có cấu trúc | Structured table reference | 结构化表引用 | `TableDef` / `StructuredRef` | — |
| Phòng cộng tác | Collaboration room | 协作房间 | `room` / `roomId` | Nhóm chat |
| Người tham gia | Participant / Collaborator | 协作成员 | `peer` / `SyncPeerPresence` | Bạn bè, Đồng nghiệp *(dùng lẫn với Kết nối)* |
| Múi giờ phòng | Room time zone | 房间时区 | `roomTimezoneOffsetMinutes` / `--timezone` | — |
| Thay đổi chưa đồng bộ | Unsynced local change | 未同步的本地更改 | `rejected_deltas` / `localChangeUnsynced` | Mất đồng bộ |
| Khôi phục ra bản mới | Restore as new workbook | 恢复为新工作簿 | `lanRecovery` | Khôi phục đè |

### Quy ước tên nút chuẩn
- Lưu: `Lưu` / `Save` / `保存`
- Lưu thành tệp khác: `Lưu thành...` / `Save As...` / `另存为...`
- Xác nhận tiếp tục ghi đè: `Tiếp tục lưu` / `Continue saving` / `继续保存`
- Đóng / Hủy thao tác: `Hủy` / `Cancel` / `取消`
- Khôi phục bản nháp/nhật ký: `Khôi phục ra bản mới` / `Restore as new` / `恢复为新文件`
- Bỏ qua và dọn nhật ký: `Bỏ qua & dọn` / `Discard & clean` / `忽略并清理`
