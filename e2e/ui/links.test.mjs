/** Links and defined names, from their dialogs to following them. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const snap = (s, name) =>
  process.env.SHOTS ? s.page.screenshot({ path: `${process.env.SHOTS}/${name}.png` }) : undefined;

/** Records the addresses the grid opens instead of opening them. */
const watchOpened = (s) =>
  s.page.evaluate(() => {
    globalThis.opened = [];
    window.open = (address) => void globalThis.opened.push(address);
  });
const opened = (s) => s.page.evaluate(() => globalThis.opened.splice(0));

test('a link is inserted with Ctrl+K, followed, edited and removed', async (t) => {
  const s = await open(t);
  await watchOpened(s);
  await s.click(1, 1);
  await s.keys.press('Control+k');
  const dialog = s.host.getByRole('dialog');
  await dialog.getByLabel('Địa chỉ').fill('javascript:alert(1)');
  await s.keys.press('Enter');
  assert.match(await dialog.getByRole('alert').innerText(), /https:/);
  await dialog.getByLabel('Địa chỉ').fill('vidu.vn/bang-gia');
  await dialog.getByLabel('Nội dung hiển thị').fill('Bảng giá');
  await snap(s, 'link-dialog');
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  assert.equal(await s.show(1, 1), 'Bảng giá');
  assert.equal((await s.cell(1, 1)).style.underline, true);

  // A plain click selects, Ctrl+click opens.
  await s.click(4, 4);
  await s.click(1, 1);
  assert.deepEqual(await opened(s), []);
  await s.keys.down('Control');
  await s.click(1, 1);
  await s.keys.up('Control');
  assert.deepEqual(await opened(s), ['https://vidu.vn/bang-gia']);
  const note = s.host.locator('.rs-note');
  assert.match(await note.innerText(), /vidu\.vn[^]*Ctrl \+ bấm/);
  await snap(s, 'link-hover');

  await s.click(1, 1);
  await s.keys.press('Control+k');
  assert.equal(await dialog.getByLabel('Địa chỉ').inputValue(), 'https://vidu.vn/bang-gia');
  await dialog.getByLabel('Địa chỉ').fill('lienhe@vidu.vn');
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  await s.click(1, 1, { button: 'right' });
  await snap(s, 'link-menu');
  await s.menu('Mở liên kết').click();
  assert.deepEqual(await opened(s), ['mailto:lienhe@vidu.vn']);
  await s.click(1, 1, { button: 'right' });
  await s.menu('Gỡ liên kết').click();
  assert.equal(await s.call('getHyperlink', 0, 1, 1), null);
  assert.equal(await s.show(1, 1), 'Bảng giá');
  await s.keys.press('Control+z');
  assert.equal((await s.call('getHyperlink', 0, 1, 1)).target, 'mailto:lienhe@vidu.vn');
});

test('a link leads to a place in the workbook, and the page can take over', async (t) => {
  const s = await open(t);
  await watchOpened(s);
  await s.call('addSheet', "Kho 'A' 2");
  await s.call('setActiveSheetIndex', 0);
  await s.click(0, 0);
  await s.keys.press('Control+k');
  const dialog = s.host.getByRole('dialog');
  await dialog.getByLabel('Vị trí trong bảng tính này').check();
  await dialog.getByLabel('Ô, vùng hoặc tên').fill('Không có!A1');
  await s.keys.press('Enter');
  assert.match(await dialog.getByRole('alert').innerText(), /địa chỉ ô/);
  await dialog.getByLabel('Ô, vùng hoặc tên').fill("'Kho ''A'' 2'!C5:D6");
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });

  await s.host.evaluate((el) =>
    el.addEventListener('rs-hyperlink-open', (e) => { globalThis.asked = e.detail; e.preventDefault(); }, { once: true }),
  );
  await s.click(0, 0, { button: 'right' });
  await s.menu('Mở liên kết').click();
  assert.equal(await s.page.evaluate(() => globalThis.asked.location), "'Kho ''A'' 2'!C5:D6");
  assert.equal(await s.call('getActiveSheetIndex'), 0);

  // Read-only: a plain click is enough.
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  await s.click(0, 0);
  assert.equal(await s.call('getActiveSheetIndex'), 1);
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'C5:D6');
  assert.deepEqual(await opened(s), []);
});

test('names are added, used in formulas, reached from the name box, changed and deleted', async (t) => {
  const s = await open(t);
  await s.fill([['10'], ['20'], ['30'], ['40']]);
  await s.select(0, 0, 2, 0);
  await s.keys.press('Control+F3');
  const dialog = s.host.getByRole('dialog');
  assert.match(await dialog.getByLabel('Tham chiếu tới').inputValue(), /!\$A\$1:\$A\$3$/);
  await dialog.getByLabel('Tên', { exact: true }).fill('Doanh thu');
  await s.keys.press('Enter');
  assert.match(await dialog.getByRole('alert').innerText(), /Doanh thu/);
  await dialog.getByLabel('Tên', { exact: true }).fill('Doanh_thu');
  await snap(s, 'names-dialog');
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  await s.call('setCellInput', 0, 0, 3, '=SUM(Doanh_thu)');
  assert.equal(await s.show(0, 3), '60');

  await s.click(6, 6);
  const nameBox = s.host.locator('.rs-name-box');
  await nameBox.fill('doanh_thu');
  await s.keys.press('Enter');
  assert.equal(await nameBox.inputValue(), 'A1:A3');

  await s.keys.press('Control+F3');
  await dialog.getByLabel('Tên trong bảng tính').selectOption({ index: 1 });
  const target = dialog.getByLabel('Tham chiếu tới');
  await target.fill((await target.inputValue()).replace('$A$3', '$A$4'));
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  assert.equal(await s.show(0, 3), '100');

  await s.keys.press('Control+F3');
  await dialog.getByLabel('Tên trong bảng tính').selectOption({ index: 1 });
  await dialog.getByRole('button', { name: 'Xóa tên này' }).click();
  assert.equal(await dialog.getByLabel('Tên trong bảng tính').locator('option').count(), 1);
  await s.keys.press('Escape');
  assert.equal(await s.show(0, 3), '#NAME?');
  await s.keys.press('Control+z');
  assert.equal(await s.show(0, 3), '100');
});
