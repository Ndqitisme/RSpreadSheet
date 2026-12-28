# Vanilla HTML + WebAssembly Example (`examples/vanilla-html`)

Ví dụ nhúng trực tiếp Web Component `<r-spreadsheet>` (`@rspreadsheet/core`) kết hợp lõi tính toán `@rspreadsheet/wasm` (506 hàm Excel & Google Sheets) và chunk giải mã `.xls` tải lười `@rspreadsheet/wasm-xls` chỉ bằng HTML/ESM chuẩn (không cần bundler).

## Tính năng minh họa

- Nhúng `<r-spreadsheet theme="light" locale="vi-VN" mode="sheet">` với `importmap` trỏ thẳng tới `../../packages/*/dist/index.js`.
- Dữ liệu mẫu tiếng Việt (`vi-VN`) chạy thật các hàm Excel 365 mảng động: `XLOOKUP`, `FILTER`, `GROUPBY`, `LET` + `LAMBDA`.
- Tải lười `@rspreadsheet/wasm-xls` (`convertXlsToXlsx`) chỉ khi người dùng mở tệp `.xls` cổ điển (nhận diện bằng magic bytes OLE2 `D0 CF 11 E0 A1 B1 1A E1`).
- Chuyển đổi tức thì Light / Dark Mode (kèm `CellInkMap` WCAG), nhập `.csv`/`.xls`/`.xlsx`, xuất `.xlsx`/`.csv` (UTF-8 BOM) và xem trước in ấn nền giấy trắng vector (`openPrintPreview()`).

## Cách chạy

> **Lưu ý:** Các gói `@rspreadsheet/*` hiện **chưa được phát hành lên npm**; ví dụ này nạp trực tiếp bản build cục bộ từ `../../packages/*/dist/`.

1. Cài phụ thuộc và biên dịch các gói WASM + JS/TS từ thư mục gốc monorepo (yêu cầu `rustup target add wasm32-unknown-unknown` và `wasm-pack`):

```bash
pnpm install
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
pnpm build
```

2. Chạy một máy chủ HTTP tĩnh từ **thư mục gốc repo** (`RSpreadsheet/`), ví dụ:

```bash
# Dùng Python 3
python -m http.server 8080

# Hoặc Node.js
npx --yes serve -l 8080 .
```

3. Mở trình duyệt tại:

```text
http://localhost:8080/examples/vanilla-html/
```

> **Lưu ý:** Trình duyệt chặn `fetch()` tệp `.wasm` qua giao thức `file://`, nên luôn mở ví dụ này qua HTTP server cục bộ.
