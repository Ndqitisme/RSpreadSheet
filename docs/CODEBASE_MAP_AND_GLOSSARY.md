# Bản đồ nguồn chân lý và Từ điển thuật ngữ dự án (RSpreadsheet)

> **Bắt buộc đọc tệp này trước khi tạo hàm tiện ích, kiểu dữ liệu, chuỗi giao diện, hoặc quy tắc đồng bộ mới.**
> Cập nhật ngay khi thêm module dùng chung, thay đổi ranh giới gói, hoặc bổ sung thuật ngữ nghiệp vụ.

- **Tên dự án:** RSpreadsheet (Rust / WebAssembly Spreadsheet Engine, Headless Multi-Platform SDKs & CLI, Web/React/Viewer/Embed Components, Collaboration Server, WinForms & Desktop App)
- **Ngôn ngữ / Stack:** Rust (`15` workspace crates + `bindings/ffi` độc lập, MSRV `1.75` / `1.89` / `1.92`) · TypeScript / ESM (`11` `@rspreadsheet/*` NPM packages gồm `@rspreadsheet/sdk`) · Python (`bindings/python`, `ctypes` 0 phụ thuộc) · C# / .NET 8 & .NET 10 (`RSpreadsheet.WinForms` + `bindings/dotnet-headless`) · Desktop (`wry` + `tao` + WebView2 COM)
- **Cập nhật lần cuối:** 2026-12-31

---

## 1. Bản đồ một nguồn chân lý (*Single Source of Truth*)

Mọi nơi trong mã nguồn phải import từ đúng đường dẫn gốc dưới đây; **cấm định nghĩa lại bản sao cục bộ** (trừ các gói không phụ thuộc ngoài có chủ đích ở Mục 3).

### 1.1 Lõi Rust (`crates/` & `apps/desktop/`)

| Nhóm đối tượng | Đường dẫn gốc trong repo | Ghi chú sử dụng |
|---|---|---|
| Lưu trữ dòng hỗn hợp nén `DenseMixedRow` (`4 B/slot` & `8 B` pool) | `crates/rspreadsheet-model/src/sheet.rs` | Hàng chữ/số/công thức mật độ cao dùng chung `Arc<[ColId]>` + đa số Boyer-Moore `default_style`/`other_styles`; nạp trực tiếp qua `try_bulk_load_row_cells` và `try_bulk_load_row_mixed_raw` |
| Bảng chuỗi nội trú `StringInterner` (byte-arena + `OnceLock` + `SeededStrBuildHasher`) | `crates/rspreadsheet-model/src/intern.rs` | `StringInterner::from_entries` khởi tạo lười `O(1)` không băm lúc mở tệp; dùng chung toàn bộ `Workbook` & `CollabReplica` |
| Nhận diện số có số 0 đứng đầu có nghĩa (`has_significant_leading_zero`) | `crates/rspreadsheet-locale/src/culture.rs` | Xuất lại tại `rspreadsheet-locale::has_significant_leading_zero`; nguồn duy nhất cho `rspreadsheet-viewer-wasm`, `rspreadsheet-wasm` & `rspreadsheet-calc::typed_input` (bản trong `rspreadsheet-xlsx/src/csv.rs` khác quy tắc có chủ đích: chỉ xét hai ký tự đầu của trường CSV) |
| Phân loại nội dung nhập vào ô (`classify_user_input`: số, phần trăm, ngày, giờ, công thức, văn bản) | `crates/rspreadsheet-calc/src/typed_input.rs` | Nguồn duy nhất cho `rspreadsheet` (native) và `rspreadsheet-wasm`; định dạng số kèm theo lấy từ `typed_format.rs` |
| Đổi ngày ↔ số ngày lịch (`civil_from_days`, `days_from_civil`) | `crates/rspreadsheet-locale` | Dùng chung cho `rspreadsheet-calc` và `rspreadsheet-layout` |
| Địa chỉ vùng dạng A1 (`format_rect_a1`) | `crates/rspreadsheet-model/src/ids.rs` | Dùng chung cho bộ ghi `.xlsx`, facade, máy chủ và WASM |
| Nhóm dòng và cột (outline): tìm nhóm, luật nhóm đang đóng, cờ `<outlinePr>`, bit truyền cho bản cũ | `crates/rspreadsheet-model/src/outline.rs`, `crates/rspreadsheet-wasm/src/ui/outline.rs` (lệnh) | Nhóm đóng khi mọi dòng của nó đều ẩn và dòng tổng có `AxisMetric.collapsed`, hoặc có dòng ẩn bằng tay (nhiều phần mềm bỏ trống thuộc tính này); dòng chỉ do bộ lọc ẩn không tính. Bộ ghi `.xlsx` và rãnh nút đều hỏi `outline_groups` |
| Cắt chuỗi an toàn UTF-8 (`strip_ascii_*`, `prefix_at_most_bytes`) | `crates/rspreadsheet-model/src/utf8.rs` | MSRV `1.75`, 0 phụ thuộc; mọi thao tác cắt chuỗi đầu vào đều đi qua đây |
| Bảng hàm OpenXML `_xlfn.` / `_xlfn._xlws.` (`153 + 3` hàm), `strip_openxml_prefix` & `strip_openxml_formula_prefixes` | `crates/rspreadsheet-model/src/xlfn.rs` | Nguồn duy nhất cho `rspreadsheet-calc::xlfn`, `rspreadsheet-xlsx::xlsx::prefix` và `rspreadsheet-io-xls` |
| Trait giải tham chiếu sheet/link ngoài (`SheetReferenceResolver`) | `crates/rspreadsheet-model/src/lib.rs` | Re-export từ `rspreadsheet-calc::ast`; cài trực tiếp trên `ExternalLinkCache` |
| Đồ thị tính toán `CalcGraph`, `ExprAst` (`<= 48 B`), `SmallDepSet`, `RecalcPassCaches` | `crates/rspreadsheet-calc/src/{graph.rs, ast.rs, eval.rs}` | `mark_all_loaded_formulas_cached` tránh tính thừa công thức đã có `<v>` lúc nạp; hỗ trợ DBCS `*B` theo locale (`zh-CN` / `en-US` / `vi-VN`) và năm nhuận 1900 khớp Excel |
| Danh mục 506 hàm Excel & Google Sheets & bộ ép kiểu số dùng chung (`arg_num`, `arg_num_no_bool`, `finite_or_num`) | `crates/rspreadsheet-calc/src/functions/mod.rs` | Khớp 1:1 với `packages/core/src/formula-catalog.ts` và `SUPPORTED_EXCEL_FUNCTION_COUNT = 506` (`packages/wasm/src/index.ts`) |
| Giao thức nhị phân phẳng `RSWB\x01`, `RswbStreamDecoder` & biến đổi độ sáng màu `transform_argb_lightness` | `crates/rspreadsheet-xlsx/src/hydrated.rs`, `crates/rspreadsheet-xlsx/src/xlsx/styles.rs` | `RSWB_MAGIC`, `encode_hydrated_xlsx_bundle`, `decode_hydrated_xlsx_bundle`; `transform_argb_lightness` dùng chung cho OpenXML `tint` & DrawingML `lumMod`/`lumOff` |
| Giới hạn an toàn đọc/ghi `.xlsx` & DrawingML | `crates/rspreadsheet-xlsx/src/opc.rs`, `crates/rspreadsheet-xlsx/src/lib.rs`, `crates/rspreadsheet-xlsx/src/xlsx/{drawing.rs, reader.rs}` | Trần giải nén `256 MiB` buffered / `8 GiB` streamed, `MAX_DRAWING_NESTING_DEPTH = 64`, `DEFAULT_MAX_TOTAL_AXIS_SLOTS = 4_000_000` |
| Hoàn tác cục bộ nhẹ `LocalDeltaUndo` & chuyển tiếp `CollabReplica` theo yêu cầu | `crates/rspreadsheet-wasm/src/local_undo.rs`, `crates/rspreadsheet-wasm/src/lib.rs` | Chế độ đơn lẻ không bootstrap CRDT; bảo toàn từng bước Undo, `baseline_freezes`, `MAX_BASELINE_ENTRIES = 500_000`, thăng cấp liền mạch sang `CollabReplica` khi bật chia sẻ LAN |
| Điền nhanh thông minh (`Ctrl+E` Flash Fill & `RecentFlashSeeds`) | `crates/rspreadsheet-wasm/src/flash_fill/` (học mẫu), `crates/rspreadsheet-wasm/src/smart_data.rs` (chọn cột, ví dụ và ghi kết quả) | Hỗ trợ ghi đè thông minh cột điền sẵn, dò nguồn trái/phải cách 1 cột trống, bảo vệ ô công thức/spill/gộp ô, báo ô chưa chắc, sửa một ô rồi điền lại, hoàn tác 1 bước |
| Giao thức 2D CRDT (`RSOP v1`, `RSSV`, `RSSN v2`, `RSWS v2`, stream encode) | `crates/rspreadsheet-collab/src/{replica.rs, oplog.rs, snapshot.rs}` | Stream trực tiếp `RSOP v1`/`RSSN v2` không qua `BTreeMap` trung gian; khớp byte 100% với `packages/collab/src/protocol.ts` |
| Codec công thức CRDT neo trục (`\x1fRSF1:`) | `crates/rspreadsheet-calc/src/formula_codec.rs` | Nguồn duy nhất sau feature `collab`, dùng chung cho `rspreadsheet-server` và `rspreadsheet-wasm` |
| Mã lỗi lõi WASM có cấu trúc (`[WASM_*]`) & trần đầu vào (`512 MiB` ZIP / `768 MiB` `RSWB\x01`) | `crates/rspreadsheet-wasm/src/error.rs` | Mọi lỗi WASM gắn mã `[WASM_*]` cố định để tầng UI dịch trực tiếp sang `vi-VN`/`en-US`/`zh-CN` |
| Mặt tiền Rust headless & CLI hàng loạt | `crates/rspreadsheet/src/`, `apps/cli/src/` | Facade cấp cao `#![forbid(unsafe_code)]` (địa chỉ A1, kiểu hóa, `SaveWarnings`) và `rspreadsheet-cli` (`inspect`, `eval`, `convert`, `recalc`) |
| Ràng buộc C-ABI, Python & .NET Headless | `bindings/ffi/` (`include/rspreadsheet.h`), `bindings/python/`, `bindings/dotnet-headless/` | Thư viện chia sẻ C-ABI chống panic (`bindings/ffi` tách khỏi `crates/` để giữ `#![forbid(unsafe_code)]` tuyệt đối trong `crates/`), SDK Python `ctypes` và .NET P/Invoke |
| Host Desktop: Hybrid I/O (`RSWB\x01` + `SharedBuffer`), Nhật ký khôi phục sự cố, Tệp mở gần đây, VietQR NAPAS 247 ngoại tuyến, Thu hồi RAM & Hộp thoại COM | `apps/desktop/src/{document_manager.rs, webview_host.rs, win_webview2.rs, ipc_router.rs, lan_server.rs}` | Parse/lưu `.xlsx` Native x64 nền (`/__ipc/stage-payload`, tự dọn payload mồ côi `STAGED_PAYLOAD_TTL = 60s`), nhật ký `.recovery.journal` + CRC-32, lưu bền vững 15 tệp gần đây `recent-files.json`, sinh SVG VietQR NAPAS 247 ngoại tuyến (`generate_author_vietqr_svg`, CRC-16/CCITT-FALSE `0x1021`), khởi động `0`-tab không cấp phát WASM sớm, `SharedBufferRegistry` TTL `30s`, `app.reclaimMemory`, `DialogLocaleStrings` |
| Phần riêng của macOS (bản beta): thanh menu, lệnh Thoát, hộp thoại tệp, in và xuất PDF, ngôn ngữ hệ thống | `apps/desktop/src/macos.rs`, `apps/desktop/installer/macos.sh` | Nhãn menu cho 32 ngôn ngữ nằm trong `menu_labels`. WKWebView không có bộ nhớ dùng chung: trang tải sổ tính qua `/__ipc/workbook`. Kiểm bằng `e2e/macos/`. |
| Biểu đồ: công thức, giá trị và lưu tệp | `crates/rspreadsheet-model/src/drawing.rs` (`DrawingChart`), `crates/rspreadsheet-xlsx/src/xlsx/chart.rs`, `crates/rspreadsheet-wasm/src/charts.rs`, `crates/rspreadsheet-viewer-wasm/src/charts.rs` | Tham chiếu dịch theo dòng cột và tên trang tính; `chart_json`, `chart_values`, `set_chart`; biểu đồ chưa sửa lưu nguyên từng byte |
| Duyệt và dựng lại cây công thức (`push_children`, `push_children_mut`, `rebuild_ast`, `clone_leaf`) | `crates/rspreadsheet-calc/src/ast.rs` | Mọi phép duyệt `ExprAst` dùng ngăn xếp qua các hàm này; không liệt kê lại từng nhánh con |
| Bỏ qua chuỗi, tên trang tính có nháy và tham chiếu có cấu trúc khi quét công thức dạng chữ (`skip_quoted`, `opaque_part_end`) | `crates/rspreadsheet-model/src/{formula_refs.rs, xlfn.rs}` | Dùng chung cho `calc`, `xlsx`, `io-xls`, máy chủ |
| Tên trang tính không trùng (`Workbook::unique_sheet_name`) | `crates/rspreadsheet-model/src/workbook.rs` | Dùng chung cho `xlsx`, `io-xls`, `collab`; cắt theo 31 đơn vị UTF-16 như Excel |
| Đọc một phần trong tệp `.xlsx` (`read_cached_part`, `require_xlsx`), thêm mục vào danh sách có `count` (`append_to_counted_list`), sửa siêu dữ liệu giữ nguyên khi lưu (`edit_roundtrip_sidecar`) | `crates/rspreadsheet-xlsx/src/xlsx/{reader.rs, rich_data.rs, writer.rs}` | Lỗi `quick_xml` và `std::io` tự đổi sang `IoError` bằng `?` |
| Dòng và cột trong bản sao cộng tác (`ReplicaAxis`) | `crates/rspreadsheet-collab/src/replica.rs` | Một bản cài đặt cho cả hai chiều; quy tắc riêng của một chiều nằm trong `impl ReplicaAxis` |
| Lưu `.xlsx` của phòng (`XlsxSaveJob`) | `crates/rspreadsheet-server/src/room.rs` | Dùng cho lưu định kỳ và lưu trước khi đóng phòng không còn người dùng |
| Dọn thư mục tạm trong kiểm thử máy chủ | `crates/rspreadsheet-server/tests/common/mod.rs` (`TempDirGuard`) | Đảm bảo 0 thư mục tạm sót lại trong `%TEMP%` sau mọi ca kiểm thử |

### 1.2 TypeScript / Web / Build Scripts / .NET

| Nhóm đối tượng | Đường dẫn gốc trong repo | Ghi chú sử dụng |
|---|---|---|
| Bộ cấp phát bộ nhớ của các tệp WASM | `bindings/wasm-heap/src/lib.rs` | `#[global_allocator]` của `rspreadsheet-wasm`, `rspreadsheet-viewer-wasm`, `rspreadsheet-xls-wasm`; nằm ngoài `crates/` vì cần `unsafe` |
| Hình học & hit-test rãnh thanh cuộn neo cố định `14 CSS px` | `packages/core/src/scrollbar.ts` | Nguồn duy nhất cho `SCROLLBAR_GUTTER_PX = 14`, con trượt viên thuốc (`8 px -> 10 px`, tối thiểu `40 px` dọc / `48 px` ngang), ánh xạ kéo tuyến tính và cuộn nhảy trang |
| Bộ vẽ Canvas đơn lớp đục (`alpha: false` ClearType) & chuẩn hóa font hiển thị | `packages/core/src/canvas-renderer.ts`, `packages/viewer/src/renderer-lite.ts` | Vẽ nền/lưới/chữ lên 1 `baseLayerCanvas` đục cho ClearType RGB Subpixel AA; hòa trộn `multiply` cho vùng chọn Light Mode; lọc font bitmap CJK cũ (`宋体`/`SimSun*`/`PMingLiU*`/`FangSong`/`KaiTi`) chỉ ở tầng hiển thị, giữ nguyên `CellStyle.font_name` trong dữ liệu gốc |
| Rãnh nút nhóm dòng/cột cạnh lưới | `packages/core/src/outline-gutter.ts` (tải khi cần qua `extras.ts`), `packages/core/src/outline.ts` | Rãnh lấy chỗ bằng `margin` của `.rs-canvas-stage`, nên mọi toạ độ trong canvas giữ nguyên; chỉ dựng phần đang hiện trên màn hình |
| Giao diện Desktop: phần điều phối tab, tải và lưu | `apps/desktop/ui/desktop-bridge.js` | Chuỗi hiển thị ở `messages.js` + `locales/`, văn bản cố định của trang ở `static-texts.js`, lời gọi máy chủ và lõi WASM ở `host.js`, câu lỗi ở `errors.js`, hộp in ở `print-dialog.js`, câu hỏi khi lưu/đóng ở `save-dialogs.js`, banner khôi phục ở `recovery-banners.js`, tệp gần đây và mẫu ở `start-screen.js` |
| Quản lý Đa Tab tức thì Desktop (`tabSessions`, `captureViewState`, `attachBackend`) | `apps/desktop/ui/desktop-bridge.js`, `packages/core/src/element.ts` | Hoán đổi `WasmBackendAdapter` sống `< 5 ms` (`0` tải lại từ đĩa), thu hồi `WorkbookEngine` qua `attachElementToBackend` khi đóng tab |
| Token màu, chuẩn hóa font CJK & làm tròn điểm ảnh (`normalizeDisplayFontFamily`, `LEGACY_CJK_BITMAP_FONT_RE`, `snapTextCoord`, `crispLine`), Lucide SVG & logo | `packages/theme/src/{palette.ts, icons.ts, tokens.css}` | Nguồn duy nhất cho Light (`#FFFFFF`/`#F4F7F9`/`#1A2026`/`#DCE0E4`/`#107EB7`), Dark (`#1A1F23`/`#22282D`/`#EEF0F3`/`#2D3339`/`#44A2D9`), chuẩn hóa font cho cả `@rspreadsheet/core` & `@rspreadsheet/viewer`, và `BRAND_LOGO_SVG` |
| Nạp ứng dụng khách cộng tác LAN khi cần (`setCollabLoader`, `loadCollab`) | `packages/core/src/lazy-extras.ts` | Gói nhúng lấy `LanCollabClient` từ tệp extras tải lười để giữ ngân sách khởi động; không đưa vào `extras.ts` của core vì nơi nhúng dùng import map có thể thiếu `@rspreadsheet/collab` |
| Tiện ích nạp WASM / `.wasm.gz` / `DecompressionStream` / trap | `packages/viewer/src/wasm-utils.ts` (`@rspreadsheet/viewer/wasm-utils`) | Nguồn dùng chung cho `@rspreadsheet/viewer` và `@rspreadsheet/embed` |
| Nhận diện định dạng magic bytes (`.xls` OLE2 / `.xlsx` ZIP / `.csv` / `RSWB\x01`) | `packages/core/src/backend.ts` (`isOle2MagicBytes`, `isZipMagicBytes`, `detectSpreadsheetFormat`) | Dùng chung trong `@rspreadsheet/core` và `@rspreadsheet/embed` |
| Backend giữ chỗ siêu nhẹ trước khi nạp WASM | `packages/core/src/empty-placeholder-backend.ts` | Lưới ảo mặc định `1,000 × 26` (`A..Z`) khớp `WasmBackendAdapter` & `ViewerEngine`; dùng cho trạng thái `0`-tab trên Màn hình Bắt đầu (`0` WASM instance) và loại `StandaloneLightBackend` khỏi bundle sản xuất |
| Kiến trúc Header 4 Tầng & Grouped Ribbon Cards (`60px` Golden Symmetry) | `packages/core/src/{ribbon-dom.ts, ribbon-builder.ts, ribbon-tabs.ts, element.ts}`, `apps/desktop/ui/{index.html, desktop.css, desktop-bridge.js}` | Tầng 1 Topbar `40px` + Tầng 2 `.rs-ribbon-bar` `36px` (Quick Access, 6 `<div role="radio">` trong `role="radiogroup"` danh mục, CTA `Chia sẻ LAN` chỉ hiện khi nơi nhúng khai báo `is-share-lan` / `isShareLan` / `IsShareLan`; Desktop khai báo sẵn) + Tầng 3 `.rs-ribbon-card` `78px` (chỉ mount tab đang chọn; hỗ trợ `compact-toolbar` 1 dòng `40px`) + Tầng 4 `.rs-formula-capsule` `36px` thẳng trục `12px`; ủy quyền lệnh Desktop qua `host-actions` / `rs-host-action` / `setHostLanState` / `hostFileMenuItems` (`#rs-donate-dialog` chỉ nằm trong `apps/desktop/ui/`) |
| Kho 8 Mẫu Bảng tính đa ngôn ngữ (`WORKBOOK_TEMPLATES`, `applyWorkbookTemplate`) | `packages/core/src/{templates.ts, template-shared.ts, template-blueprints-finance.ts, template-blueprints-ops.ts}` | Nguồn duy nhất cho 8 mẫu thực chiến (`blank`, `billing-statement`, `expense-report`, `loan-amortization`, `monthly-budget`, `sales-report`, `time-card`, `order-inventory`) đủ `vi-VN`/`en-US`/`zh-CN`, công thức sống, `AutoFilter`, `Freeze Panes`, `Conditional Formatting` và mô hình preview lưới `16:10` |
| Chuẩn hóa lỗi lõi WASM 3 ngôn ngữ (`[WASM_*]`) | `packages/core/src/engine-errors.ts` | Bảng ánh xạ tĩnh/động theo mã lỗi cho `vi-VN` / `en-US` / `zh-CN` (không dùng regex vá ngược) |
| Bảng tổng hợp: công thức `GROUPBY`/`PIVOTBY` là nơi duy nhất lưu thiết lập | `packages/core/src/features/pivot-formula.ts` (ghi và đọc lại công thức), `packages/core/src/features/pivot.ts` (hộp thoại, định dạng kết quả) | `writePivot`, `readPivot`, `localize`, `canonical`; công thức nào ghi lại không trùng nguyên văn thì không được sửa |
| Hỏi lõi mà không ghi gì (`evaluate`, `tables`, `formula_area`, `format_number`) | `crates/rspreadsheet-wasm/src/ask.rs` | Dùng cho xem trước và danh sách giá trị trong hộp thoại |
| Chuyển động của giao diện quanh lưới (vệt chọn trượt, popup mờ dần khi đóng, vùng vừa điền) | `packages/core/src/motion.ts` | `glideIndicator`, `indicatorBox`, `slideInFrom`, `settleTabs`, `flashBlock`, `bindOverlayMotion`; luật chuyển động ở `docs/DESIGN.md` §5 |
| Vẽ và sửa biểu đồ | `packages/core/src/charts/` | `spec.ts` đọc XML, `scale.ts` thang trục, `paint.ts` + `pen.ts` vẽ lên canvas hoặc SVG, `edit.ts` sửa XML, `ranges.ts` vùng dữ liệu ↔ chuỗi, `dialog.ts` hộp thoại; bundle chính chỉ có `pictures.ts` và `print.ts`. Trình xem dùng lại qua `packages/viewer/src/charts-loader.ts` |
| Chuỗi giao diện 32 ngôn ngữ, nguồn chân lý ngôn ngữ, bộ nạp gói dịch lười & bộ chọn ngôn ngữ | `packages/core/src/locales/{registry.ts, loader.ts, picker.ts, packs/*.ts, functions/*.ts}`, `packages/core/src/chrome.ts`, `apps/desktop/ui/locales/*.js`, `packages/viewer/src/i18n.ts` | `SUPPORTED_LOCALES` (32 ngôn ngữ toàn cầu gồm `vi-VN`), `resolveInitialLocale` / `detectBrowserLocale` (truyền tường minh → dò trình duyệt/HĐH → mặc định `en-US`), `loadLocalePack` / `setLocaleLoader` (29 gói dịch lazy giữ ngân sách Embed `<= 2.2 MiB`), `createLocalePickerPopover`, `localize` (câu `{ vi, en, zh }`, tra gói dịch theo bản tiếng Anh; số liệu chen vào viết `{0}` kèm `values`), `functions/*.ts` (mô tả hàm và đối số), `scripts/lint-i18n.mjs` báo lỗi khi một gói thiếu câu, `VI_VN_MESSAGES`, `EN_US_MESSAGES`, `ZH_CN_MESSAGES`, `formatUnsupportedContentItems`, `formatCollabProtocolMismatchError`, `formatCollabRejectedOpError` |
| Thoát ký tự HTML dùng cho Clipboard & In ấn | `packages/core/src/html-escape.ts` | Dùng chung bởi `clipboard.ts` và `print.ts` |
| Hợp đồng mở rộng Plugin SDK | `packages/plugin-sdk/src/types.ts` | Hợp đồng chuẩn 0 phụ thuộc ngoài |
| SDK JS/TS không giao diện (headless) | `packages/sdk/src/` (`@rspreadsheet/sdk`) | Bọc `@rspreadsheet/wasm` cho Node.js/Edge/Web Worker (0 phụ thuộc DOM, hỗ trợ `fromRows`/`toObjects` và `Symbol.dispose`) |
| Kiểm tra đối xứng khóa i18n & văn phong tiếng Việt | `scripts/lint-i18n.mjs`, `scripts/test-lint-i18n.mjs` | Kiểm đối xứng khóa `vi-VN`/`en-US`/`zh-CN` và chuẩn từ vựng ("dòng", "Xóa", không khẩu ngữ) |
| Hạ tầng script build WASM / Viewer / Embed | `scripts/lib/build-common.mjs` | Dùng chung bởi `build-wasm.mjs`, `build-viewer.mjs`, `build-embed.mjs` (đồng bộ cờ `wasm-opt`, `--remap-path-prefix`, trap reset patch) |
| Cầu nối WinForms WebView2, ghi tệp nguyên tử & bản địa hóa `.NET` | `dotnet/RSpreadsheet.WinForms/{RSpreadsheetControl.cs, AtomicFileWriter.cs, RSpreadsheetLocalizedStrings.cs, wwwroot/host-bridge.js}` | Ghi tệp tạm cùng thư mục + flush + thay thế nguyên tử; truyền dữ liệu lớn qua `SharedBufferTransfer`; bản địa hóa `vi-VN`/`en-US`/`zh-CN` |

---

## 2. Thư viện và chính sách đóng gói đã chốt (*Approved Stack*)

| Nhóm chức năng | Công nghệ đang dùng | Ràng buộc bắt buộc |
|---|---|---|
| Nén / Giải nén OPC ZIP | `miniz_oxide` + `crc32fast` | Không kéo thêm thư viện ZIP thứ hai vào `rspreadsheet-xlsx` |
| Giải mã `.xls` cổ điển | `rspreadsheet-io-xls` (`calamine` `default-features = false`) | **Cấm** đưa vào đồ thị phụ thuộc của `rspreadsheet-wasm` và `rspreadsheet-viewer-wasm` (luôn tải lười qua `@rspreadsheet/wasm-xls`) |
| Đóng gói IIFE trình duyệt | `esbuild` qua `scripts/lib/build-common.mjs` | Không phát sinh tệp `.map` trong `dist/` và `artifacts/`; không để lọt `StandaloneLightBackend` vào `rspreadsheet-editor.iife.js`; giữ ngân sách khởi động Editor `<= 2.2 MiB` gzip-9 |
| An toàn bộ nhớ Rust | `#![forbid(unsafe_code)]` ở toàn bộ 12 crate trong `crates/` và `apps/cli` | Chỉ `apps/desktop/src/win_webview2.rs` (Windows COM), `apps/desktop/src/macos.rs` (AppKit) `bindings/ffi` (ràng buộc C-ABI độc lập ngoài `crates/`) và `bindings/wasm-heap` (bộ cấp phát WASM) dùng `unsafe` có phạm vi kiểm soát |
| Không panic ở mã nguồn sản xuất | `#![cfg_attr(not(test), deny(clippy::unwrap_used, clippy::expect_used))]` ở `rspreadsheet-server`, `rspreadsheet-wasm`, `rspreadsheet-viewer-wasm`, `rspreadsheet-xls-wasm` | Lỗi đầu vào/mạng/file luôn trả về `Result` có mã lỗi cấu trúc |

---

## 3. Ranh giới kiến trúc (ai được gọi ai)

- **5 crate lõi MSRV `1.75`** (`rspreadsheet-model`, `rspreadsheet-locale`, `rspreadsheet-calc`, `rspreadsheet-layout`, `rspreadsheet-collab`): thuần `std`, không phụ thuộc `wasm-bindgen`, `tokio`, `quick-xml`, hay API hệ điều hành.
- **4 gói NPM không phụ thuộc runtime ngoài (zero-dep có chủ đích):** `@rspreadsheet/theme`, `@rspreadsheet/plugin-sdk`, `@rspreadsheet/collab`, `@rspreadsheet/viewer`. Việc khai báo lại tối thiểu các kiểu cấu trúc tương thích giữa `@rspreadsheet/collab` ↔ `@rspreadsheet/plugin-sdk` hoặc `@rspreadsheet/viewer` ↔ `@rspreadsheet/core` là có chủ đích để giữ từng gói cài đặt độc lập 0 dependency; mọi thay đổi trường dữ liệu trên kiểu chung phải cập nhật đồng thời và có test kiểm chứng tương thích cấu trúc.
- **`@rspreadsheet/embed` → `@rspreadsheet/core` & `@rspreadsheet/viewer`:** gọi API công khai (`RSpreadsheetElement.resizeViewport()`, `isZipMagicBytes`, `@rspreadsheet/viewer/wasm-utils`), không chọc trường riêng tư bằng ép kiểu `as unknown as`.
- **Tầng hiển thị (`CellInkMap` Dark Mode, chuẩn hóa font `normalizeDisplayFontFamily`, `LocalFilterView`, chế độ `readOnly`):** tuyệt đối không ghi ngược màu đảo sáng/tối, tên font hiển thị thay thế hay trạng thái xem cục bộ vào dữ liệu `.xlsx` lưu ra hoặc luồng đồng bộ CRDT.

---

## 4. Từ điển thuật ngữ nghiệp vụ (*Domain Glossary — `vi-VN` / `en-US` / `zh-CN`*)

Một đối tượng nghiệp vụ dùng **đúng một tên nhất quán** trên toàn bộ giao diện, hộp thoại, tài liệu và thông báo lỗi. Giọng văn chuẩn công nghiệp: trung tính, ngắn gọn, hướng thao tác, không dùng emoji, không từ đệm khẩu ngữ (`vui lòng`, `hãy `, `nhé`, `nha`), không dấu chấm than thừa (`!`), không sáo ngữ quảng bá (`seamlessly`, `magic`).

| Tiếng Việt (`vi-VN`) | Tiếng Anh (`en-US`) | Tiếng Trung (`zh-CN`) | Ký hiệu mã nguồn | Cấm dùng thay thế |
|---|---|---|---|---|
| Bảng tính *(tệp `.xlsx`/`.xls`)* | Workbook | 工作簿 | `Workbook` | Sổ tính *(chỉ chấp nhận thống nhất 1 thuật ngữ — dự án chốt `Bảng tính` cho UI & hộp thoại)* |
| Trang tính | Worksheet / Sheet | 工作表 | `Sheet` / `Worksheet` | Trang bảng, Tab dữ liệu |
| Dòng | Row | 行 | `row` / `RowId` | Hàng *(trừ cụm danh từ nghiệp vụ ngoài lưới như "đơn hàng", "kho hàng", "khách hàng")* |
| Cột | Column | 列 | `col` / `ColId` | — |
| Xóa | Delete / Clear | 删除 / 清除 | `delete` / `clear` | Xoá *(chính tả dấu cũ)* |
| Điền nhanh | Flash Fill | 快速填充 | `flash_fill` / `RecentFlashSeeds` | Tự điền thông minh |
| Lọc tự động | AutoFilter | 自动筛选 | `AutoFilterState` / `set_auto_filter` | Bộ lọc nhanh |
| Nhóm / Bỏ nhóm | Group / Ungroup | 组合 / 取消组合 | `outline` / `OutlineGroup` | Gộp dòng *(dễ nhầm với gộp ô)* |
| Hiện chi tiết / Ẩn chi tiết | Show Detail / Hide Detail | 显示明细数据 / 隐藏明细数据 | `editOutline` | Mở rộng, Thu gọn |
| Định dạng có điều kiện | Conditional formatting | 条件格式 | `ConditionalFormatRule` | Tô màu tự động |
| Xác thực dữ liệu | Data validation | 数据验证 | `DataValidationRule` | Kiểm tra nhập liệu |
| Cố định vùng hiển thị | Freeze panes | 冻结窗格 | `FreezePanes` / `set_freeze` | Khóa cuộn |
| Gộp ô | Merge cells | 合并单元格 | `MergedRegion` / `merge` | Trộn ô |
| Bảo vệ trang tính | Sheet protection | 工作表保护 | `sheetProtection` | Khóa bảng |
| Công thức tệp ngoài | External workbook formula | 外部工作簿公式 | `externalFormula` | Công thức liên kết ngoài |
| Giá trị cũ | Outdated / Stale value | 过时值 | `staleExternalFormula` / `stale_cached_value` | Giá trị hết hạn |
| Tham chiếu bảng có cấu trúc | Structured table reference | 结构化表引用 | `TableDef` / `StructuredRef` | — |
| Biểu đồ | Chart | 图表 | `DrawingChart` / `setChart` | Đồ thị |
| Chuỗi dữ liệu *(của biểu đồ)* | Series | 数据系列 | `SeriesForm` | Dãy số liệu |
| Chú giải *(của biểu đồ)* | Legend | 图例 | `legend` | Ghi chú |
| Phòng cộng tác | Collaboration room | 协作房间 | `room` / `roomId` | Nhóm chat |
| Người tham gia | Participant / Collaborator | 协作成员 | `peer` / `SyncPeerPresence` | Bạn bè |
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
