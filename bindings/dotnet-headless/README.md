# RSpreadsheet.Headless (.NET Headless P/Invoke SDK)

Cross-platform headless .NET 10 SDK wrapping `rspreadsheet_ffi` via P/Invoke and `SafeHandle` without WinForms or WebView2 dependencies. Suitable for ASP.NET Core services, worker daemons, batch ETL jobs, and ERP report generators.

## Prerequisites

Build the native `rspreadsheet_ffi` shared library first:

```bash
cargo build --release --manifest-path bindings/ffi/Cargo.toml
```

At runtime, `RSpreadsheet.Headless` resolves the shared library in order:

1. `RSPREADSHEET_FFI_PATH` environment variable
2. `rspreadsheet_ffi.dll` / `librspreadsheet_ffi.so` / `librspreadsheet_ffi.dylib` in `AppContext.BaseDirectory`
3. Repository build output under `bindings/ffi/target/release/` or `bindings/ffi/target/debug/`

## Quick Start

```csharp
using RSpreadsheet.Headless;

using var wb = HeadlessWorkbook.Create("vi-VN");
wb.SetNumber("Sheet1!A1", 1_500_000);
wb.SetNumber("Sheet1!A2", 2_500_000);
wb.SetFormula("Sheet1!A3", "=SUM(A1:A2)");
wb.SetRangeStyle("Sheet1!A1:A3", new StylePatch { Bold = true, NumberFormatPreset = "currency" });
wb.SetRangeBorder("Sheet1!A1:A3", BorderArea.Outer, BorderLineStyle.Thin, "#1F4E79");

string display = wb.GetFormatted("Sheet1!A3"); // "4.000.000 ₫"
wb.SaveXlsx("report.xlsx");
```

## Run Tests

```bash
dotnet test bindings/dotnet-headless/RSpreadsheet.Headless.Tests/RSpreadsheet.Headless.Tests.csproj -c Release
```
