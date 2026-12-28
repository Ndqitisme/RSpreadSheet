# @rspreadsheet/sdk

High-level headless TypeScript/JavaScript spreadsheet SDK wrapping `@rspreadsheet/wasm` for Node.js, Edge runtimes, and browser Web Workers without any DOM dependency.

## Features

- A1 cell and range addressing (`"A1"`, `"Sheet1!B2"`, `"'Kho hàng'!A1:D10"`).
- Native JS typed values (`number | string | boolean | null | { error: string }`).
- 506 Excel & Excel 365 formulas (`XLOOKUP`, `FILTER`, `SORT`, `GROUPBY`, `LET`, `LAMBDA`, `SEQUENCE`, statistics, bonds, engineering, database, matrix).
- Locale-aware formatting (`vi-VN`, `en-US`, `zh-CN`), cell styles, and 10-mode range borders.
- Tabular helpers `fromRows()` and `toObjects()` for server ETL and reporting pipelines.
- Atomic `batch(fn)` edit grouping and deterministic resource cleanup via `dispose()` / `Symbol.dispose`.

## Quick Start (Node.js)

```ts
import { Spreadsheet } from '@rspreadsheet/sdk';

using sheet = await Spreadsheet.create({ locale: 'vi-VN', sheetName: 'Doanh thu' });

sheet.fromRows('Doanh thu', [
  ['Mã hàng', 'Số lượng', 'Đơn giá', 'Thành tiền'],
  ['SP-01', 10, 125000, '=B2*C2'],
  ['SP-02', 4, 350000, '=B3*C3'],
]);

sheet.setStyle('Doanh thu!C2:D3', { numberFormat: 'currency' });
sheet.setBorders('Doanh thu!A1:D3', 'outer', 'thin', '#1F4E79');

const rows = sheet.toObjects('Doanh thu');
await sheet.saveFile('bao-cao.xlsx');
```

## License

Dual-licensed under `MIT OR Apache-2.0`.
