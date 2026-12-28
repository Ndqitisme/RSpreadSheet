import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';

import {
  Spreadsheet,
  isCellError,
  parseCellAddress,
  parseRangeAddress,
} from '../dist/index.js';
import { openSpreadsheetFile, saveSpreadsheetFile } from '../dist/node.js';

test('1. A1 address parsing handles Vietnamese sheet names and reversed ranges', () => {
  const c = parseCellAddress("'Kho hàng'!$B$12"); // hygiene-ignore: HYG-COPY-EXCLAMATION -- Excel A1 sheet separator syntax in test input
  assert.equal(c.sheet, 'Kho hàng');
  assert.equal(c.row, 11);
  assert.equal(c.col, 1);

  const r = parseRangeAddress('Sheet1!D5:B2');
  assert.equal(r.sheet, 'Sheet1');
  assert.deepEqual(r.rect, { topRow: 1, leftCol: 1, bottomRow: 4, rightCol: 3 });
});

test('2. Typed values, vi-VN decimal safety, formulas, styles, borders, and Symbol.dispose', async () => {
  const sheet = await Spreadsheet.create({ locale: 'vi-VN', sheetName: 'Doanh thu' });
  try {
    sheet.set('A1', 1.234);
    sheet.set('A2', 2.766);
    sheet.setFormula('A3', 'SUM(A1:A2)');
    sheet.setText('B1', '0518431563');
    sheet.set('B2', true);
    sheet.setFormula('B3', '=1/0');

    assert.equal(sheet.getValue('A1'), 1.234);
    assert.equal(sheet.getValue('A3'), 4);
    assert.equal(sheet.getFormatted('A1'), '1,234');
    assert.equal(sheet.getFormula('A3'), '=SUM(A1:A2)');
    assert.equal(sheet.getValue('B1'), '0518431563');
    assert.equal(sheet.getValue('B2'), true);

    const errVal = sheet.getValue('B3');
    assert.equal(isCellError(errVal), true);
    assert.deepEqual(errVal, { error: '#DIV/0!' });

    sheet.setStyle('A1:A3', { bold: true, bgColor: '#1F4E79', fgColor: '#FFFFFF', numberFormat: '#,##0.00' });
    sheet.setBorders('A1:B3', 'outer', 'thin', '#1F4E79');

    const snap = sheet.get('A3');
    assert.equal(snap.formatted, '4,00');
    assert.equal(snap.style.bold, true);
    assert.equal(snap.style.borders?.bottom?.style, 'thin');
  } finally {
    sheet[Symbol.dispose]();
    sheet[Symbol.dispose]();
  }

  assert.throws(() => sheet.sheetCount, /disposed/);
});

test('3. batch(), fromRows(), toObjects(), and Node.js openFile/saveFile round-trip', async () => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'rspreadsheet-sdk-'));
  const filePath = path.join(tmpDir, 'report.xlsx');
  try {
    {
      using sheet = await Spreadsheet.create({ locale: 'en-US', sheetName: 'Sales' });
      sheet.batch(() => {
        sheet.fromRows('Sales', [
          ['SKU', 'Qty', 'Price', 'Total'],
          ['SP-01', 10, 12.5, '=B2*C2'],
          ['SP-02', 4, 25, '=B3*C3'],
          ['SP-03', 2, 50, '=B4*C4'],
        ]);
      });

      const records = sheet.toObjects('Sales');
      assert.equal(records.length, 3);
      assert.deepEqual(records[0], { SKU: 'SP-01', Qty: 10, Price: 12.5, Total: 125 });
      assert.deepEqual(records[1], { SKU: 'SP-02', Qty: 4, Price: 25, Total: 100 });
      assert.deepEqual(records[2], { SKU: 'SP-03', Qty: 2, Price: 50, Total: 100 });

      await saveSpreadsheetFile(sheet, filePath);
    }

    {
      using reloaded = await openSpreadsheetFile(filePath, { locale: 'en-US', recalculate: true });
      assert.deepEqual(reloaded.sheetNames, ['Sales']);
      assert.equal(reloaded.getValue('Sales!D2'), 125);
      assert.equal(reloaded.saveWarnings().hasWarnings, false);

      const csvBytes = reloaded.toCsvBytes('Sales', { delimiter: ',', utf8Bom: true });
      const csvText = new TextDecoder().decode(csvBytes);
      assert.match(csvText, /SP-01,10,12\.5,125/);
    }
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});

test('4. Spreadsheet.fromXlsx works directly on in-memory Uint8Array bytes', async () => {
  let bytes;
  {
    using wb = await Spreadsheet.create({ locale: 'en-US' });
    wb.addSheet('Summary');
    wb.set('Summary!A1', 42);
    wb.setFormula('Summary!A2', '=A1*2');
    bytes = wb.toXlsxBytes();
  }

  {
    using wb2 = await Spreadsheet.fromXlsx(bytes, { locale: 'en-US' });
    assert.equal(wb2.getValue('Summary!A2'), 84);
  }

  const bogus = new TextEncoder().encode('this is not an xlsx file');
  await assert.rejects(() => Spreadsheet.fromXlsx(bogus), /Invalid \.xlsx buffer/);

  const csvBytes = new TextEncoder().encode('ColA,ColB\nhello,99\n');
  {
    using csvWb = await Spreadsheet.fromBytes(csvBytes, { locale: 'en-US' });
    assert.equal(csvWb.getValue('B2'), 99);
  }
});
