/**
 * The desktop application: unsaved changes and crash recovery.
 *
 * Runs the debug binary (`target/debug/rspreadsheet.exe`); build with
 * `cargo build -p rspreadsheet-desktop` before running.
 * Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { dataDir, startApp } from './app.mjs';

const exe = fileURLToPath(new URL('../../target/debug/rspreadsheet.exe', import.meta.url));

test('an edit marks the workbook as unsaved and survives a crash', async (t) => {
  assert.ok(existsSync(exe), 'run `cargo build -p rspreadsheet-desktop` first (expects target/debug/rspreadsheet.exe)');
  const data = dataDir('desktop');
  const s = await startApp(t, `"${exe}"`, data);
  await s.page.waitForTimeout(500);
  await s.click(0, 0);
  assert.equal(await s.page.locator('.rs-tab-dirty').count(), 0);
  await s.type('chưa lưu', '=6*7');
  assert.equal(await s.show(1, 0), '42');
  assert.equal(await s.page.locator('.rs-tab-dirty').count(), 1, 'the tab shows unsaved changes');
  await s.page.waitForTimeout(3500);
  await s.stop();

  const again = await startApp(t, `"${exe}"`, data);
  await again.page.waitForTimeout(1500);
  await again.page.locator('#btn-recovery-restore').click();
  await again.page.waitForFunction(
    () => document.querySelector('r-spreadsheet').backend.getCellSnapshot(0, 0, 0).displayText === 'chưa lưu',
  );
  assert.equal(await again.show(1, 0), '42');
});
