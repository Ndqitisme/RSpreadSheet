# C# WinForms Sample (`examples/winforms-net10`)

Ứng dụng Windows Forms (.NET 8 / .NET 10) nhúng trực tiếp `RSpreadsheetControl` từ `RSpreadsheet.WinForms` (đã tích hợp sẵn cả 2 chunk WASM `@rspreadsheet/wasm` 506 hàm Excel & Google Sheets và `@rspreadsheet/wasm-xls` tải lười `.xls` BIFF8/BIFF5).

## Tính năng minh họa

- Nhúng `RSpreadsheetControl` (`Dock = DockStyle.Fill`) với `Culture = "vi-VN"`, hỗ trợ chuyển đổi nóng `RSpreadsheetTheme.Light` / `RSpreadsheetTheme.Dark`.
- Nạp dữ liệu mẫu & công thức Excel 365 (`SUM`, `XLOOKUP`) thông qua `SetCellInputAsync`.
- Mở tệp `.xlsx`/`.xls`/`.csv` không sao chép thừa qua WebView2 `CoreWebView2SharedBuffer` (`LoadFileAsync`).
- Lưu `.xlsx` (`ExportXlsxBytesAsync`), xuất `.csv` UTF-8 BOM (`ExportCsvAsync`), xuất PDF Vector nền giấy trắng (`PrintToPdfAsync`), mở hộp thoại in Windows (`ShowPrintDialogAsync`).
- Kết nối cộng tác mạng LAN `RSWS v2` bằng mã PIN 6 số (`ConnectCollabAsync` / `DisconnectCollabAsync`).

## Biên dịch & chạy

Từ thư mục gốc repo `RSpreadsheet`, trước tiên cài phụ thuộc và build các gói WASM + web asset vào `packages/*/dist` (yêu cầu `rustup target add wasm32-unknown-unknown` và `wasm-pack`):

```bash
pnpm install
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
pnpm build
```

Sau đó biên dịch và chạy ứng dụng WinForms:

```bash
# Biên dịch kiểm chứng Release (net10.0-windows)
dotnet build examples/winforms-net10/RSpreadsheetSample.csproj -c Release

# Chạy trên Windows
dotnet run --project examples/winforms-net10/RSpreadsheetSample.csproj
```

> **Lưu ý khi dùng ngoài monorepo:** Gói NuGet `RSpreadsheet.WinForms` hiện **chưa được phát hành lên NuGet.org**. Hãy đóng gói cục bộ từ thư mục gốc bằng:
>
> ```bash
> dotnet pack dotnet/RSpreadsheet.WinForms/RSpreadsheet.WinForms.csproj -c Release -o artifacts/nuget
> ```
>
> rồi thêm thư mục `artifacts/nuget` làm nguồn NuGet cục bộ (ví dụ `dotnet nuget add source <đường-dẫn>/artifacts/nuget`) trước khi thay `<ProjectReference>` trong `RSpreadsheetSample.csproj` bằng:

```xml
<PackageReference Include="RSpreadsheet.WinForms" Version="0.1.0" />
```
