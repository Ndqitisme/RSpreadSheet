/** A read-only grid must not change, whatever the user does. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const state = (s) =>
  s.host.evaluate((el) => {
    const b = el.backend;
    return JSON.stringify(
      b.listSheets().map((sheet) => ({
        name: sheet.name,
        merged: b.listMergedRegions(sheet.index),
        filter: b.getAutoFilterRange(sheet.index),
        metrics: b.getSheetMetrics(sheet.index),
        cols: [0, 1, 2, 3].map((c) => b.getColWidthPx(sheet.index, c)),
        rows: [0, 1, 2, 3].map((r) => [b.getRowHeightPx(sheet.index, r), b.isRowHidden(sheet.index, r)]),
        cells: Array.from({ length: 48 }, (_, i) => b.getCellSnapshot(sheet.index, i >> 2, i & 3)),
      })),
    );
  });

async function readonlyGrid(t) {
  const s = await open(t);
  await s.fill([['Tên', 'SL'], ['Cam', '3'], ['Ổi', '1'], ['', '=SUM(B2:B3)']]);
  await s.call('addSheet');
  await s.host.evaluate((el) => {
    el.backend.setActiveSheetIndex(0);
    el.setAttribute('readonly', '');
  });
  await s.click(1, 1);
  return s;
}

test('every enabled toolbar control leaves a read-only workbook unchanged', async (t) => {
  const s = await readonlyGrid(t);
  s.page.on('dialog', (d) => d.accept());
  const before = await state(s);
  const buttons = s.host.locator('.rs-toolbar button, .rs-tabs-strip button');
  const count = await buttons.count();
  let used = 0;
  for (let i = 0; i < count; i++) {
    const button = buttons.nth(i);
    if (!(await button.isEnabled()) || /tệp/i.test((await button.getAttribute('title')) ?? '')) continue;
    used += 1;
    await button.click();
    const items = s.host.locator('[role=menuitem]:not(:disabled)');
    if (await items.count()) await items.first().click();
    await s.keys.press('Escape');
  }
  assert.ok(used >= 5, `${used} controls stay usable`);
  await s.host.evaluate((el) => el.backend.setActiveSheetIndex(0));
  assert.equal(await state(s), before);
});

test('random keys and mouse actions leave a read-only workbook unchanged', async (t) => {
  const s = await readonlyGrid(t);
  s.page.on('dialog', (d) => d.accept());
  const before = await state(s);
  let seed = 20261226;
  const random = (n) => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n;
  const keys = [
    'a', '=', '5', 'Enter', 'Tab', 'Delete', 'Backspace', 'F2', 'F4', ' ', 'Escape', 'Alt+ArrowDown',
    ...['b', 'i', 'u', 'x', 'v', 'c', 'z', 'y', 'd', 'r', 'h', ';', 'Enter', 'Delete', 'Shift+=', '-', 'Shift+l', 'Shift+v'].map((k) => `Control+${k}`),
  ];
  for (let i = 0; i < 250; i++) {
    const act = random(10);
    const [r, c] = [random(4), random(4)];
    if (act < 6) await s.keys.press(keys[random(keys.length)]);
    else if (act === 6) await s.click(r, c, { clickCount: 1 + random(2) });
    else if (act === 7) await s.select(r, c, random(4), random(4));
    else if (act === 8) {
      await s.click(r, c, { button: 'right' });
      const items = s.host.locator('[role=menuitem]');
      const n = await items.count();
      if (n) await items.nth(random(n)).click();
    } else {
      const b = await s.box(0, c);
      await s.drag({ x: b.x + b.width - 1, y: b.y - 12 }, { x: b.x + b.width + 30, y: b.y - 12 });
    }
  }
  await s.keys.press('Escape');
  await s.host.evaluate((el) => el.backend.setActiveSheetIndex(0));
  assert.equal(await state(s), before);
});

test('a read-only grid still selects, copies and becomes editable again', async (t) => {
  const s = await readonlyGrid(t);
  await s.select(1, 0, 1, 1);
  await s.keys.press('Control+c');
  assert.equal(await s.page.evaluate(() => navigator.clipboard.readText()), 'Cam\t3');
  assert.equal(await s.tool('In đậm').isDisabled(), true);
  await s.host.evaluate((el) => el.removeAttribute('readonly'));
  assert.equal(await s.tool('In đậm').isDisabled(), false);
  await s.click(1, 1);
  await s.type('9');
  assert.equal(await s.show(3, 1), '10');
});
