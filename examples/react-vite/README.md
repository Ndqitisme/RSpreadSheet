# React + Vite + TypeScript Example (`examples/react-vite`)

Ứng dụng mẫu React 18 TypeScript tích hợp `<RSpreadsheet />`, `useRSpreadsheet()`, `useSheetSelection()` từ `@rspreadsheet/react` cùng lõi `@rspreadsheet/wasm` (303 hàm Excel 365) và chunk tải lười `@rspreadsheet/wasm-xls`.

## Tính năng minh họa

- Khởi tạo `new WasmBackendAdapter({ localeId })` (tự nạp `@rspreadsheet/wasm`, không cần truyền `wasmModule`) và `xlsLazyLoader` gọi `import('@rspreadsheet/wasm-xls')` chỉ khi người dùng mở `.xls`.
- Dùng `useRSpreadsheet()` để gọi `loadBytes`, `saveXlsx`, `saveCsv`, `undo`, `redo`, `openPrintPreview` an toàn với React StrictMode.
- Dùng `useSheetSelection(ref)` để hiển thị ô/vùng chọn trực tiếp trên thanh tiêu đề React mà không tạo vòng lặp render dư.
- Chuyển đổi trực tiếp `theme` (`light` / `dark` / `auto`) và `locale` (`vi-VN` / `en-US`).
- Cấu hình `vite.config.ts` với `optimizeDeps.exclude: ['@rspreadsheet/wasm', '@rspreadsheet/wasm-xls']` để Vite giữ nguyên `new URL('./pkg/*.wasm', import.meta.url)`.

## Cách chạy

### Trong monorepo RSpreadsheet

```bash
# Từ thư mục gốc RSpreadsheet:
pnpm build
pnpm install
pnpm --filter rspreadsheet-example-react-vite dev
```

Hoặc build bản tĩnh:

```bash
pnpm --filter rspreadsheet-example-react-vite run bundle
```

### Dùng độc lập ngoài monorepo

Thay các giá trị `"workspace:*"` trong `package.json` bằng phiên bản đã phát hành (ví dụ `"^0.1.0"`), sau đó chạy:

```bash
npm install
npm run dev
```
