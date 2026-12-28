# React + Vite + TypeScript Example (`examples/react-vite`)

Ứng dụng mẫu React 18 TypeScript tích hợp `<RSpreadsheet />`, `useRSpreadsheet()`, `useSheetSelection()` từ `@rspreadsheet/react` cùng lõi `@rspreadsheet/wasm` (313 hàm Excel & Google Sheets) và chunk tải lười `@rspreadsheet/wasm-xls`.

## Tính năng minh họa

- Khởi tạo `new WasmBackendAdapter({ localeId })` (tự nạp `@rspreadsheet/wasm`, không cần truyền `wasmModule`) và `xlsLazyLoader` gọi `import('@rspreadsheet/wasm-xls')` chỉ khi người dùng mở `.xls`.
- Dùng `useRSpreadsheet()` để gọi `loadBytes`, `saveXlsx`, `saveCsv`, `undo`, `redo`, `openPrintPreview` an toàn với React StrictMode.
- Dùng `useSheetSelection(ref)` để hiển thị ô/vùng chọn trực tiếp trên thanh tiêu đề React mà không tạo vòng lặp render dư.
- Chuyển đổi trực tiếp `theme` (`light` / `dark` / `auto`) và `locale` (`vi-VN` / `en-US` / `zh-CN`).
- Cấu hình `vite.config.ts` với `optimizeDeps.exclude: ['@rspreadsheet/wasm', '@rspreadsheet/wasm-xls']` để Vite giữ nguyên `new URL('./pkg/*.wasm', import.meta.url)`.

## Cách chạy

### Trong monorepo RSpreadsheet

Yêu cầu đã cài `rustup target add wasm32-unknown-unknown` và `wasm-pack` (xem mục *Building from source* ở [`README.md`](../../README.md)).

```bash
# Từ thư mục gốc RSpreadsheet:
pnpm install
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
pnpm build
pnpm --filter rspreadsheet-example-react-vite dev
```

Hoặc build bản tĩnh:

```bash
pnpm --filter rspreadsheet-example-react-vite run bundle
```

### Dùng độc lập ngoài monorepo

> **Lưu ý:** Các gói `@rspreadsheet/*` hiện **chưa được phát hành lên npm**. Để dùng ở dự án ngoài monorepo, hãy build tại thư mục gốc theo các bước trên, tạo gói `.tgz` bằng `pnpm pack` trong từng thư mục `packages/*`, rồi thay các mục `"workspace:*"` trong `package.json` bằng đường dẫn tới các tệp `.tgz` cục bộ đó (khi gói được phát hành lên npm sẽ dùng phiên bản `"^0.1.0"`). Sau đó chạy:

```bash
npm install
npm run dev
```
