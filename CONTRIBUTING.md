# Hướng dẫn Đóng góp cho RSpreadsheet

Cảm ơn bạn đã quan tâm và đóng góp cho RSpreadsheet. Tài liệu này mô tả môi trường biên dịch, lệnh kiểm chứng bắt buộc và các chuẩn kỹ thuật của kho mã.

---

## 1. Công cụ yêu cầu

- **Rust** với target `wasm32-unknown-unknown`:
  - MSRV **`1.75`** cho 5 crate lõi thuần `std`: `rspreadsheet-model`, `rspreadsheet-locale`, `rspreadsheet-calc`, `rspreadsheet-layout`, `rspreadsheet-collab`.
  - MSRV **`1.89`** cho 6 crate I/O, máy chủ và WASM: `rspreadsheet-xlsx`, `rspreadsheet-io-xls`, `rspreadsheet-server`, `rspreadsheet-wasm`, `rspreadsheet-xls-wasm`, `rspreadsheet-viewer-wasm`.
  - MSRV **`1.92`** cho ứng dụng Desktop `rspreadsheet-desktop` (do `wry 0.58` và `tao 0.38` yêu cầu).
  - Đã đo bằng `cargo +<phiên bản> check`: 5 crate lõi đạt trên 1.75; 6 crate I/O và WASM đạt trên 1.89; Desktop đạt trên 1.92. Dưới 1.85 Cargo không đọc được phụ thuộc (`edition2024`) nên không thể hạ thêm cho nhóm I/O.
  - Cài target WebAssembly:
    ```bash
    rustup target add wasm32-unknown-unknown
    ```
- **`wasm-pack`** (`>= 0.13`, khuyến nghị `0.15+`) kèm `wasm-opt` (Binaryen) khi sửa `crates/rspreadsheet-wasm` hoặc `crates/rspreadsheet-xls-wasm`.
- **Node.js `>= 20`** và **`pnpm >= 9`** (`packageManager: pnpm@12.29.0`).
- **.NET SDK `10.0`** (tùy chọn — bắt buộc khi sửa `dotnet/` hoặc `examples/winforms-net10/`).
- **Linux (khi build workspace có `apps/desktop`):** cài `pkg-config`, `libgtk-3-dev`, `libwebkit2gtk-4.1-dev`.

---

## 2. Lệnh Build, Test & Kiểm tĩnh chuẩn

### Rust Workspace (12 crates)

```bash
# Kiểm tĩnh Clippy nghiêm ngặt (0 warnings)
cargo clippy --workspace --all-targets -- -D warnings

# Kiểm tra MSRV & đích wasm32
cargo check -p rspreadsheet-wasm -p rspreadsheet-xls-wasm -p rspreadsheet-viewer-wasm --target wasm32-unknown-unknown

# Chạy toàn bộ unit & integration tests (12 crates) và kiểm nhánh tắt collab
cargo test --workspace
cargo test -p rspreadsheet-wasm --no-default-features

# Kiểm tra rustdoc không cảnh báo
RUSTDOCFLAGS="-D warnings" cargo doc --workspace --no-deps
```

Cargo không tự xóa bản build debug cũ. Script build WASM tự chạy `cargo clean --profile dev` khi `target/debug` vượt 10 GB; chạy tay bằng `pnpm run clean:target`. Khi build vào thư mục khác (`CARGO_TARGET_DIR`, bản sao trong thư mục tạm), xóa thư mục đó sau khi dùng xong.

### WebAssembly (`wasm-pack`)

> **Lưu ý quan trọng về `wasm-opt`:** `Cargo.toml` gốc sử dụng `strip = "debuginfo"` (không dùng `strip = true`) để giữ custom section `target_features` cho `wasm-bindgen`/`wasm-opt`. Cả `crates/rspreadsheet-wasm/Cargo.toml` và `crates/rspreadsheet-xls-wasm/Cargo.toml` đã khóa sẵn 6 cờ `wasm-opt` (`-Oz`, `--enable-bulk-memory`, `--enable-nontrapping-float-to-int`, `--enable-sign-ext`, `--enable-mutable-globals`, `--enable-reference-types`).

```bash
# Biên dịch 3 gói WASM (bắt buộc trên bản clone mới hoặc khi có thay đổi ở crates Rust;
# scripts/build-wasm.mjs & build-viewer.mjs tự động thiết lập --remap-path-prefix và kiểm tra 0 dev paths)
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
pnpm --filter @rspreadsheet/viewer run build:all
```

### TypeScript / NPM Workspace (12 packages)

```bash
pnpm install
# Trên bản clone sạch chưa có dist/pkg/*.wasm, chạy build:wasm và viewer build:all trước:
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
pnpm --filter @rspreadsheet/viewer run build:all

pnpm -r run typecheck
pnpm -r run build
pnpm run build:embed
pnpm -r run test

# Xác nhận gói publish sạch (không lọt .map, không thiếu LICENSE-MIT/LICENSE-APACHE)
for pkg in theme plugin-sdk collab core react wasm wasm-xls viewer embed server sdk rspreadsheet; do
  (cd "packages/$pkg" && npm pack --dry-run)
done
```

### Kiểm thử đầu cuối (`e2e/`)

Chạy trên gói đã build, bằng Chrome hoặc Edge có sẵn trong máy.

```bash
cargo build --release -p rspreadsheet-server  # build lại sau mỗi lần sửa crates/: test chạy target/release
pnpm --filter rspreadsheet-e2e run e2e        # giao diện và cộng tác nhiều người
pnpm --filter rspreadsheet-e2e run consumer   # cài vào dự án trống: Vite, webpack, SSR (cần mạng)
pnpm --filter rspreadsheet-e2e run windows    # điều khiển WinForms và ứng dụng desktop (chỉ Windows)
```

### .NET WinForms & Ví dụ

```bash
# Build trước các asset web bắt buộc cho ValidateRSpreadsheetWebAssets
pnpm -r run build

# Build, test và đóng gói NuGet
dotnet build dotnet/RSpreadsheet.sln -c Release
dotnet test dotnet/RSpreadsheet.sln -c Release --no-build
dotnet pack dotnet/RSpreadsheet.WinForms/RSpreadsheet.WinForms.csproj -c Release --no-build

# Kiểm biên dịch ứng dụng mẫu WinForms
dotnet build examples/winforms-net10/RSpreadsheetSample.csproj -c Release
```

---

## 3. Chuẩn Mã nguồn Mở Bắt buộc

1. **An toàn bộ nhớ tuyệt đối (`#![forbid(unsafe_code)]`):**
   - Toàn bộ 11 crate trong `crates/` đều phải giữ `#![forbid(unsafe_code)]` (chỉ ngoại lệ Win32/WebView2 COM trong `apps/desktop/src/win_webview2.rs` và AppKit trong `apps/desktop/src/macos.rs` khi gọi FFI hệ điều hành).
2. **Không panic trên dữ liệu người dùng / mạng (`0` `.unwrap()` / `.expect()`):**
   - Các crate lõi, máy chủ và WASM cấm sử dụng `.unwrap()`, `.expect()`, `panic!()`, `todo!()`, `unimplemented!()` trong `src/` (đã khóa `#![deny(clippy::unwrap_used, clippy::expect_used)]` ở server/WASM). Mọi lỗi đầu vào phải trả về `Result` kèm mã lỗi tường minh.
3. **Không phát tán bí mật xác thực:**
   - Mọi struct chứa PIN, Bearer token hoặc HMAC secret phải tự cài `fmt::Debug` ẩn giá trị (`<REDACTED>`).
   - CLI wrapper không bao giờ truyền secret qua `argv` tới tiến trình con mà chuyển qua biến môi trường `RSPREADSHEET_*`.
4. **Giữ tách bạch chunk `.xls` tải lười:**
   - Tuyệt đối không kéo `calamine`, `encoding_rs` hoặc `rspreadsheet-io-xls` vào đồ thị phụ thuộc của `crates/rspreadsheet-wasm` để bảo vệ dung lượng tải ban đầu của `@rspreadsheet/wasm`.
5. **Tương thích Excel `.xlsx` hai chiều:**
   - Bảo toàn nguyên vẹn *Unknown Parts* (`vbaProject.bin`, Chart, PivotTable, Drawing, Slicer) và `<extLst>`.
   - Mọi hàm mới Excel 365 đều phải có ánh xạ `_xlfn.`/`_xlpm.`/`_xlws.` và metadata mảng động `xl/metadata.xml` (`XLDAPR`) khi xuất `.xlsx`.
   - Bổ sung bài kiểm thử round-trip OpenXML chuẩn (golden compatibility) trong `crates/rspreadsheet-xlsx/tests/` cho mọi bản vá tương thích công thức / OpenXML.
6. **Không để tệp `.map` trong bản đóng gói phát hành** (`packages/*/dist/` phải sạch `.map`).
7. **2 tệp giấy phép kép bắt buộc:**
   - Mọi gói NPM được xuất bản (`packages/*`), gói NuGet (`RSpreadsheet.WinForms`), đều phải đính kèm đầy đủ cả hai tệp `LICENSE-MIT` và `LICENSE-APACHE` khớp với thư mục gốc.
   - Bản Desktop Portable là một tệp `RSpreadsheet.exe` duy nhất, nên hai giấy phép nằm trong tệp: `RSpreadsheet.exe --licenses`.
8. **Changesets cho gói NPM:**
   - Với thay đổi ảnh hưởng API hoặc bản phát hành `@rspreadsheet/*`, tạo changeset qua `pnpm changeset`.

---

## 4. Giấy phép Đóng góp

Trừ khi bạn tuyên bố khác một cách tường minh, mọi đóng góp gửi lên RSpreadsheet đều được cấp phép kép theo **MIT OR Apache-2.0**, không kèm bất kỳ điều khoản hay hạn chế bổ sung nào.
