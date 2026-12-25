# RSpreadsheet

Công cụ bảng tính mã nguồn mở đa nền tảng viết bằng **Rust**, **WebAssembly**, và **HTML5 Canvas** — tương thích `.xlsx` hai chiều (bảo toàn *Unknown Parts*, `_xlfn.`, `XLDAPR`), hỗ trợ **303 hàm Excel & Excel 365** (`XLOOKUP`, `FILTER`, `SORT`, `UNIQUE`, `GROUPBY`, `PIVOTBY`, `LET`, `LAMBDA`, `MAP`/`REDUCE`/`SCAN`, `REGEX*`), giao diện Web Component `<r-spreadsheet>` tự đóng gói 60 FPS, cộng tác trực tiếp qua mạng LAN (2D CRDT `RSWS v1` + IndexedDB offline-first), nhúng C# WinForms (`.NET 8` / `.NET 10`) và ứng dụng Desktop độc lập siêu nhẹ.

---

## Số đo Dung lượng & Hiệu năng Thực tế

Toàn bộ số liệu dưới đây được đo trực tiếp trên bản build phát hành của kho mã này (không dùng số ước lượng):

| Thành phần / Chỉ số | Số đo thực tế | Ghi chú kỹ thuật |
|---|---:|---|
| **`@rspreadsheet/wasm`** (`rspreadsheet_wasm_bg.wasm`) | **`501.37 KiB` brotli** · **`657.19 KiB` gzip-9** (`1,851,627 B` raw) | 303 hàm Excel & Excel 365, Incremental DAG, `RSF1` zero-copy, `.xlsx`/`.csv` 2 chiều, 2D CRDT |
| **`@rspreadsheet/wasm-xls`** (`rspreadsheet_xls_bg.wasm`) | **`311.55 KiB` brotli** · **`377.18 KiB` gzip-9** (`749,319 B` raw) | **Tải lười (`dynamic import`)** — `0 KiB` khi chỉ dùng `.xlsx`/`.csv`; nạp khi phát hiện magic bytes OLE2 `.xls` |
| **Tính lại `=SUM(A:A)` trên 1.000.000 hàng** | **`0.26–0.32 ms`** | Lưới thưa theo khối + nhánh mảng phẳng `f64` + Incremental DAG |
| **`rspreadsheet-server.exe`** (LAN / On-Premise) | **`2.63 MiB`** (`2,761,728 B`) | Binary Rust độc lập, `0` MinGW DLL, WAL `.rswal` + lưu `.xlsx` nguyên tử |
| **Desktop Standalone Portable** (`apps/desktop`) | **`2.95 MiB` `.zip`** (`3,088,553 B`) · **`6.89 MiB` unpacked** (`7,223,821 B`) | 35 tệp (`rspreadsheet.exe` `3.42 MiB` + `WebView2Loader.dll` `157.11 KiB` + `ui/` đủ cả 2 chunk WASM), `0` MinGW DLL |
| **`RSpreadsheet.WinForms.0.1.0.nupkg`** | **`1.35 MiB`** (`1,414,455 B`, 43 entries) | Nhúng sẵn `@rspreadsheet/{core,theme,collab,plugin-sdk,wasm,wasm-xls}`, đa mục tiêu `net8.0-windows` & `net10.0-windows` |
| **Bộ kiểm thử tự động** | **`213/213` Rust** · **`116/116` Node (8 NPM)** · **`60/60` .NET** | `cargo clippy --workspace --all-targets -- -D warnings`: `0` warnings; `0` `.map` trong `dist/` |

---

## Tích hợp Nhanh (Quick Start)

### 1. HTML thuần (`<r-spreadsheet>` + WASM + Lazy `.xls`)

Xem ví dụ chạy trực tiếp tại [`examples/vanilla-html/`](examples/vanilla-html/README.md).

```html
<link rel="stylesheet" href="@rspreadsheet/theme/tokens.css" />
<r-spreadsheet id="sheet" theme="light" locale="vi-VN" mode="sheet"></r-spreadsheet>

<script type="module">
  import { WasmBackendAdapter, defineSpreadsheetElement } from '@rspreadsheet/core';
  import { loadWasmModule } from '@rspreadsheet/wasm';

  defineSpreadsheetElement('r-spreadsheet');

  const backend = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: () => loadWasmModule(),
    xlsLazyLoader: async (ole2Bytes) => {
      const { convertXlsToXlsx } = await import('@rspreadsheet/wasm-xls');
      return { kind: 'xlsx-bytes', bytes: await convertXlsToXlsx(ole2Bytes) };
    },
  });
  await backend.init();

  const el = document.getElementById('sheet');
  el.backend = backend;
  backend.setCellInput(0, 0, 0, 'Doanh thu', Date.now());
  backend.setCellInput(0, 0, 1, '=SUM(B2:B10)', Date.now());
</script>
```

### 2. React 18 / 19 (`@rspreadsheet/react`)

Xem ví dụ đầy đủ tại [`examples/react-vite/`](examples/react-vite/README.md).

```tsx
import { useEffect, useState } from 'react';
import { WasmBackendAdapter } from '@rspreadsheet/core';
import { RSpreadsheet, useRSpreadsheet, useSheetSelection } from '@rspreadsheet/react';
import { loadWasmModule } from '@rspreadsheet/wasm';
import '@rspreadsheet/theme/tokens.css';

export function SheetView() {
  const { ref, api } = useRSpreadsheet();
  const selection = useSheetSelection(ref);
  const [backend, setBackend] = useState<WasmBackendAdapter>();

  useEffect(() => {
    const adapter = new WasmBackendAdapter({
      localeId: 'vi-VN',
      wasmModule: () => loadWasmModule(),
      xlsLazyLoader: async (ole2Bytes) => {
        const { convertXlsToXlsx } = await import('@rspreadsheet/wasm-xls');
        return { kind: 'xlsx-bytes', bytes: await convertXlsToXlsx(ole2Bytes) };
      },
    });
    void adapter.init().then(() => setBackend(adapter));
    return () => adapter.dispose();
  }, []);

  return (
    <div style={{ width: '100%', height: '100vh', display: 'flex', flexDirection: 'column' }}>
      <div>
        Ô đang chọn: {selection.addressLabel}
        <button onClick={() => void api.saveXlsx()}>Xuất .xlsx</button>
      </div>
      <RSpreadsheet ref={ref} backend={backend} locale="vi-VN" theme="light" />
    </div>
  );
}
```

### 3. Máy chủ Cộng tác LAN / On-Premise (`@rspreadsheet/server`)

Xem chi tiết triển khai, bảo mật và Docker tại [`docs/SELF_HOSTING.md`](docs/SELF_HOSTING.md) và ví dụ 2 tab tại [`examples/collab-lan/`](examples/collab-lan/README.md).

```bash
# Khởi động máy chủ LAN với mã PIN 6 số tự sinh (hoặc truyền RSPREADSHEET_PIN)
npx @rspreadsheet/server --bind 0.0.0.0 --port 8787 --room ke-toan-q4 --data-dir ./rspreadsheet-data

# Hoặc chia sẻ trực tiếp một tệp .xlsx hiện có (lưu nguyên tử kèm bản sao lưu .xlsx.bak)
rspreadsheet-server --xlsx ./bao-cao.xlsx --port 8787
```

### 4. C# WinForms (`.NET 8` / `.NET 10`)

Xem ứng dụng mẫu biên dịch trực tiếp tại [`examples/winforms-net10/`](examples/winforms-net10/README.md).

```csharp
using RSpreadsheet.WinForms;

var sheet = new RSpreadsheetControl
{
    Dock = DockStyle.Fill,
    Theme = RSpreadsheetTheme.Light,
    Culture = "vi-VN",
};
Controls.Add(sheet);

await sheet.EnsureInitializedAsync();
await sheet.LoadFileAsync("bao-cao.xlsx");
await sheet.PrintToPdfAsync("bao-cao.pdf", new RSpreadsheetPrintOptions
{
    PaperSize = RSpreadsheetPaperSize.A4,
    Orientation = RSpreadsheetPrintOrientation.Landscape,
    FitMode = RSpreadsheetPrintFitMode.FitColumns,
    ForceLightTheme = true,
});
```

### 5. Ứng dụng Desktop Độc lập & Build từ Source (`apps/desktop`)

```bash
# Trên bản clone sạch, cài phụ thuộc và biên dịch 2 gói WASM trước khi build workspace:
pnpm install
pnpm --filter @rspreadsheet/wasm run build:wasm
pnpm --filter @rspreadsheet/wasm-xls run build:wasm
pnpm build

# Biên dịch ứng dụng Desktop gốc & máy chủ LAN (wry + tao + WebView2, 0 cần Electron/.NET)
node scripts/build-wasm.mjs --cargo-release -p rspreadsheet-server -p rspreadsheet-desktop

# Đóng gói bản Portable (RSpreadsheet-Portable.zip ~2.95 MiB trên Windows)
pwsh -File apps/desktop/installer/portable-zip.ps1
```

---

## Phạm vi Tính năng & Non-Goals

### Đã hoàn thiện trong phiên bản hiện tại

- **303 hàm Excel & Excel 365:** đầy đủ mảng động (`XLOOKUP`, `XMATCH`, `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `VSTACK`/`HSTACK`, `TOCOL`/`TOROW`, `TEXTSPLIT`, `GROUPBY`, `PIVOTBY`, `LET`, `LAMBDA`, `MAP`/`REDUCE`/`SCAN`/`BYROW`/`BYCOL`/`MAKEARRAY`, `REGEXMATCH`/`REGEXEXTRACT`/`REGEXREPLACE`, `TRIMRANGE`), tính lại tăng dần theo Incremental DAG, phát hiện chu trình `#CALC!` và tràn mảng `#SPILL!`.
- **Tương thích định dạng `.xlsx` / `.csv` / `.xls`:**
  - `.xlsx` hai chiều bằng OPC ZIP thuần Rust (`miniz_oxide` + `crc32fast`) + `quick-xml`, bảo toàn *Unknown Parts* (Chart, PivotTable, Drawing, Slicer, `extLst`, `vbaProject.bin`), tự sinh tiền tố `_xlfn.`/`_xlpm.`/`_xlws.` và `xl/metadata.xml` (`XLDAPR`).
  - `.csv` / `.tsv` streaming RFC 4180 dùng `memchr` SIMD, tự nhận diện dấu phân cách `,`/`;`/`\t`, UTF-8 BOM, giữ số `0` đầu chuỗi cho mã số thuế / SĐT.
  - `.xls` (BIFF8/BIFF5 OLE2, gồm codepage Windows-1258) chạy native trong `rspreadsheet-io-xls` hoặc tải lười qua `@rspreadsheet/wasm-xls` trên Web.
- **Hiển thị 60 FPS & In ấn:** Giao thức nhị phân `RSF1` zero-copy trên WASM linear memory, 4-pane Frozen Rows/Cols, `CellInkMap` tự nâng tương phản WCAG 2.1 ở Dark Mode (chỉ ở tầng hiển thị, không làm đổi dữ liệu lưu/in ấn), xuất PDF/In ấn vector luôn dùng nền giấy trắng.
- **Cộng tác LAN Cục bộ (Offline-First):** 2D CRDT (HLC + `FracKey` rebalance + Tombstones + Per-Peer Undo + Time-Travel `checkout`), giao thức nhị phân `RSWS v1`, hàng đợi IndexedDB, máy chủ `rspreadsheet-server` với WAL `.rswal` CRC-32, 3 chế độ xác thực (PIN 6 số, Bearer RW/RO, HMAC-SHA256 `rsws1.*`).
- **Hệ thống Plugin SemVer 2.0.0:** 5 điểm mở rộng cách ly lỗi tại `@rspreadsheet/plugin-sdk`.

### Non-Goals (Chủ đích không triển khai trong lõi)

- **Không thực thi Macro VBA:** RSpreadsheet **bảo toàn nguyên vẹn `xl/vbaProject.bin`** khi đọc/ghi round-trip `.xlsx` để không phá tệp của người dùng Excel, nhưng không chạy mã VBA để đảm bảo an toàn sandbox và dung lượng nhỏ.
- **Không hỗ trợ Power Query (M), Power Pivot / DAX, và Python-in-Excel.**
- **Không chạy nền tảng đám mây bắt buộc:** Toàn bộ tính toán, lưu trữ và cộng tác LAN hoạt động cục bộ 100% offline-first.

---

## Kiến trúc Monorepo

Xem sơ đồ kiến trúc chi tiết, định dạng nhị phân `RSF1`/`RSOP`/`RSWS v1`, và thiết kế từng crate tại [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md).

```text
RSpreadsheet/
├── crates/                     # 10 Rust workspace crates (#![forbid(unsafe_code)])
│   ├── rspreadsheet-model      # Stable RowId/ColId, Sparse Grid, Style/String Interner, UnknownParts
│   ├── rspreadsheet-locale     # NumberCulture (vi-VN/en-US), SSF format, 1900/1904 dates
│   ├── rspreadsheet-calc       # Parser, Stable AST, Incremental DAG, Spill, 303 Excel 365 functions
│   ├── rspreadsheet-layout     # Fenwick spatial index, 4-pane viewport, CellInkMap WCAG, RSF1 encoder
│   ├── rspreadsheet-xlsx       # Lossless .xlsx OPC (miniz_oxide + quick-xml) + RFC 4180 SIMD .csv
│   ├── rspreadsheet-io-xls     # Legacy .xls BIFF8/BIFF5 reader (calamine::Xls)
│   ├── rspreadsheet-collab     # 2D CRDT (HLC, FracKey, RSOP/RSSN, PeerUndo) + RSWS v1 codec
│   ├── rspreadsheet-server     # Embeddable & CLI LAN server (Axum + WAL .rswal + Atomic .xlsx)
│   ├── rspreadsheet-wasm       # Core WASM WorkbookEngine (#[wasm_bindgen])
│   └── rspreadsheet-xls-wasm   # Lazy-loaded .xls WASM decoder chunk
├── apps/
│   └── desktop/                # Standalone native Desktop app (wry + tao + WebView2, Crate #11)
├── packages/                   # 8 NPM packages (@rspreadsheet/*)
│   ├── theme/                  # Warm Stone Light/Dark tokens, WCAG contrast helpers, Lucide SVG icons
│   ├── plugin-sdk/             # 5 extension points, SemVer 2.0.0, error-isolated PluginRegistry
│   ├── collab/                 # RSWS v1 client, LanCollabClient, IndexedDbOpStore / MemoryOpStore
│   ├── core/                   # RSF1 decoder, 4-pane Canvas renderer, IME, clipboard, print, <r-spreadsheet>
│   ├── react/                  # <RSpreadsheet /> + useRSpreadsheet / useSheetSelection / useSheetCollabStatus
│   ├── wasm/                   # @rspreadsheet/wasm JS/TS facade + rspreadsheet_wasm_bg.wasm
│   ├── wasm-xls/               # @rspreadsheet/wasm-xls lazy loader + rspreadsheet_xls_bg.wasm
│   └── server/                 # @rspreadsheet/server CLI wrapper, Node API, Dockerfile & compose
├── dotnet/                     # RSpreadsheet.WinForms (net8.0-windows & net10.0-windows) + xUnit tests
├── examples/                   # 4 runnable examples (vanilla-html, react-vite, collab-lan, winforms-net10)
├── scripts/                    # Cross-platform path-remapped WASM & release binary build tooling
└── docs/                       # ARCHITECTURE.md, PLUGIN_GUIDE.md, SELF_HOSTING.md, DESIGN.md
```

---

## Tài liệu Chuyên sâu

- [Kiến trúc kỹ thuật (`docs/ARCHITECTURE.md`)](docs/ARCHITECTURE.md)
- [Hướng dẫn viết Plugin (`docs/PLUGIN_GUIDE.md`)](docs/PLUGIN_GUIDE.md)
- [Hướng dẫn tự triển khai máy chủ LAN / On-Premise (`docs/SELF_HOSTING.md`)](docs/SELF_HOSTING.md)
- [Hướng dẫn đóng góp (`CONTRIBUTING.md`)](CONTRIBUTING.md)

---

## Giấy phép

Phát hành theo giấy phép kép (**dual-licensed**), người dùng có quyền chọn một trong hai:

- [MIT License](LICENSE-MIT)
- [Apache License, Version 2.0](LICENSE-APACHE)
