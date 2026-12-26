/** The React component in StrictMode, in a real browser. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

async function react(t) {
  const s = await open(t, { path: '/react.html', grid: null });
  await s.page.waitForFunction(() => window.api?.getElement()?.backend?.kind === 'wasm' && window.book);
  await s.settle();
  return s;
}

test('one edit reports one event', async (t) => {
  const s = await react(t);
  await s.click(0, 0);
  await s.type('12');
  await s.call('addSheet');
  await s.settle();
  assert.deepEqual(await s.page.evaluate(() => window.events), [
    ['cell', 'cell-input', '12'],
    ['sheet', 'add'],
    ['cell', 'sheet', undefined],
  ]);
});

test('props change the running grid without losing data', async (t) => {
  const s = await react(t);
  await s.fill([['giữ']]);
  await s.page.evaluate(() => window.render({ readOnly: true, theme: 'dark', locale: 'en-US' }));
  await s.settle();
  assert.equal(await s.tool('Bold').isDisabled(), true);
  assert.equal(await s.show(0, 0), 'giữ');
  await s.page.evaluate(() => window.render({ readOnly: false }));
  await s.click(1, 0);
  await s.type('sửa');
  assert.equal(await s.show(1, 0), 'sửa');
});

test('the imperative handle saves and loads', async (t) => {
  const s = await react(t);
  const text = await s.page.evaluate(async () => {
    window.api.setCellInput(0, 0, 0, '=2*21');
    const bytes = await window.api.saveXlsx();
    window.api.setCellInput(0, 0, 0, 'khác');
    await window.api.loadBytes(bytes);
    return window.book.getCellSnapshot(0, 0, 0).formula;
  });
  assert.equal(text, '=2*21');
  assert.equal(await s.show(0, 0), '42');
});

test('mounting and unmounting repeatedly', async (t) => {
  const s = await react(t);
  for (let i = 0; i < 8; i++) {
    await s.page.evaluate(() => window.render(null));
    await s.page.evaluate(() => window.render({}));
  }
  await s.page.waitForFunction(() => document.querySelector('r-spreadsheet')?.backend?.engine !== null && window.book);
  await s.page.waitForTimeout(400);
  await s.click(0, 0);
  await s.type('sống');
  assert.equal(await s.show(0, 0), 'sống');
});
