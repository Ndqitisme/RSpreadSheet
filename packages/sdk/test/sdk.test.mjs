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

/** Same as `using`, which Node.js 20 and 22 cannot parse. */
function disposeAfter(t, spreadsheet) {
  t.after(() => spreadsheet[Symbol.dispose]());
  return spreadsheet;
}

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

test('3. batch(), fromRows(), toObjects(), and Node.js openFile/saveFile round-trip', async (t) => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'rspreadsheet-sdk-'));
  const filePath = path.join(tmpDir, 'report.xlsx');
  try {
    {
      const sheet = disposeAfter(t, await Spreadsheet.create({ locale: 'en-US', sheetName: 'Sales' }));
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
      const reloaded = disposeAfter(t, await openSpreadsheetFile(filePath, { locale: 'en-US', recalculate: true }));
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

test('4. Spreadsheet.fromXlsx works directly on in-memory Uint8Array bytes', async (t) => {
  let bytes;
  {
    const wb = disposeAfter(t, await Spreadsheet.create({ locale: 'en-US' }));
    wb.addSheet('Summary');
    wb.set('Summary!A1', 42);
    wb.setFormula('Summary!A2', '=A1*2');
    bytes = wb.toXlsxBytes();
  }

  {
    const wb2 = disposeAfter(t, await Spreadsheet.fromXlsx(bytes, { locale: 'en-US' }));
    assert.equal(wb2.getValue('Summary!A2'), 84);
  }

  const bogus = new TextEncoder().encode('this is not an xlsx file');
  await assert.rejects(() => Spreadsheet.fromXlsx(bogus), /Invalid \.xlsx buffer/);

  const csvBytes = new TextEncoder().encode('ColA,ColB\nhello,99\n');
  {
    const csvWb = disposeAfter(t, await Spreadsheet.fromBytes(csvBytes, { locale: 'en-US' }));
    assert.equal(csvWb.getValue('B2'), 99);
  }
});

test('5. B10: saveFile writes atomically via fsynced sibling temp file, supports hidden/long names, and cleans temp on failure', async (t) => {
  const { execFileSync } = await import('node:child_process');
  const rawFs = await import('node:fs');
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'rspreadsheet-sdk-atomic-'));
  try {
    const wb1 = disposeAfter(t, await Spreadsheet.create({ locale: 'en-US', sheetName: 'Data' }));
    wb1.set('A1', 'ORIGINAL-SAFE');
    const originalBytes = wb1.toXlsxBytes();

    const wb2 = disposeAfter(t, await Spreadsheet.create({ locale: 'en-US', sheetName: 'Data' }));
    wb2.set('A1', 'UPDATED-ATOMIC');

    // 1. Nested directory auto-creation + long filename near 255-char NTFS limit
    const longTarget = path.join(tmpDir, 'nested', `${'x'.repeat(190)}_book.xlsx`);
    await saveSpreadsheetFile(wb1, longTarget);
    await saveSpreadsheetFile(wb2, longTarget);
    {
      const reloaded = disposeAfter(t, await openSpreadsheetFile(longTarget, { locale: 'en-US' }));
      assert.equal(reloaded.getValue('Data!A1'), 'UPDATED-ATOMIC');
    }

    // 2. Hidden target file + hard-link inode observer proving atomic sibling write + rename (never in-place O_TRUNC)
    const hiddenTarget = path.join(tmpDir, 'hidden-report.xlsx');
    const inodeObserver = path.join(tmpDir, 'inode-observer.xlsx');
    await fs.writeFile(hiddenTarget, originalBytes);
    await fs.link(hiddenTarget, inodeObserver);
    if (process.platform === 'win32') {
      execFileSync('attrib', ['+H', hiddenTarget]);
    }
    await saveSpreadsheetFile(wb2, hiddenTarget);
    {
      const reloadedHidden = disposeAfter(t, await openSpreadsheetFile(hiddenTarget, { locale: 'en-US' }));
      assert.equal(reloadedHidden.getValue('Data!A1'), 'UPDATED-ATOMIC');
      const observerBytes = new Uint8Array(await fs.readFile(inodeObserver));
      assert.deepEqual(
        observerBytes,
        originalBytes,
        'saveFile must replace via atomic rename instead of truncating existing inode in-place',
      );
    }

    // 3. Read-only target file: atomic save rejects without corrupting original bytes and leaves 0 temp files
    const roDir = path.join(tmpDir, 'readonly');
    await fs.mkdir(roDir, { recursive: true });
    const roTarget = path.join(roDir, 'protected.xlsx');
    await fs.writeFile(roTarget, originalBytes);
    await fs.chmod(roTarget, 0o444);
    try {
      await assert.rejects(() => saveSpreadsheetFile(wb2, roTarget));
      const afterBytes = new Uint8Array(rawFs.readFileSync(roTarget));
      assert.deepEqual(afterBytes, originalBytes);
      const remaining = await fs.readdir(roDir);
      assert.deepEqual(remaining, ['protected.xlsx']);
    } finally {
      await fs.chmod(roTarget, 0o666).catch(() => {});
    }
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});
