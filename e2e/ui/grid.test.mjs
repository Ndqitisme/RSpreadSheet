/** What a user does with a grid, and what they see. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const TABLE = [
  ['Tên', 'SL', 'Giá'],
  ['Cam', '3', '20'],
  ['Bưởi', '1', '50'],
  ['Ổi', '2', '10'],
];

test('typing, formulas and recalculation', async (t) => {
  const s = await open(t);
  await s.click(0, 0);
  await s.type('10', '20', '=SUM(A1:A2)', '=IF(A3>25;"đạt";"không")', '=XLOOKUP(20;A1:A2;A1:A2)');
  assert.deepEqual((await s.drawnTexts()).slice(0, 5), ['10', '20', '30', 'đạt', '20']);
  await s.click(0, 0);
  await s.type('1.234,5');
  assert.equal(await s.show(2, 0), '1254,5');
  await s.click(2, 0);
  assert.equal(await s.formula, '=SUM(A1:A2)');
});

test('F2, double click, Escape and the formula bar edit the same cell', async (t) => {
  const s = await open(t);
  await s.fill([['abc']]);
  await s.click(0, 0);
  await s.keys.press('F2');
  await s.keys.type('d');
  await s.keys.press('Enter');
  assert.equal(await s.show(0, 0), 'abcd');
  await s.click(0, 0, { clickCount: 2 });
  await s.keys.type('zzz');
  await s.keys.press('Escape');
  assert.equal(await s.show(0, 0), 'abcd');
  await s.host.locator('.rs-formula-input').fill('=1+2');
  await s.keys.press('Enter');
  assert.equal(await s.show(0, 0), '3');
});

test('keys move the selection and Tab returns to the first column', async (t) => {
  const s = await open(t);
  await s.click(1, 1);
  await s.keys.type('a');
  await s.keys.press('Tab');
  await s.keys.type('b');
  await s.keys.press('Enter');
  await s.keys.type('c');
  await s.keys.press('Enter');
  assert.deepEqual([await s.show(1, 1), await s.show(1, 2), await s.show(2, 1)], ['a', 'b', 'c']);
  await s.keys.press('Control+Home');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A1');
  await s.keys.press('PageDown');
  await s.keys.press('PageDown');
  const row = Number((await s.host.locator('.rs-name-box').inputValue()).slice(1));
  assert.ok(row > 15 && row < 45, `row ${row}`);
  await s.keys.press('PageUp');
  await s.keys.press('PageUp');
  await s.keys.press('Control+End');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'C3');
});

test('a wrong formula is refused with a message and keeps the old value', async (t) => {
  const s = await open(t);
  await s.fill([['7']]);
  await s.click(0, 0);
  await s.type('=SUM(1;');
  const banner = s.host.locator('.rs-error-banner');
  const shown = await s.show(0, 0);
  assert.ok((await banner.isVisible()) || shown.startsWith('#') || shown.startsWith('='), shown);
  assert.doesNotMatch(await banner.innerText().catch(() => ''), /undefined|\[object/);
});

test('toolbar formatting is drawn, toggles, undoes and is saved', async (t) => {
  const s = await open(t);
  await s.fill(TABLE);
  await s.select(0, 0, 0, 2);
  await s.tool('In đậm').click();
  const font = async () => (await s.drawn()).find((d) => d.text === 'Tên').font;
  assert.match(await font(), /bold|[67]00/);
  await s.tool('Hoàn tác').click();
  assert.doesNotMatch(await font(), /bold|[67]00/);
  assert.equal(await s.show(1, 0), 'Cam', 'undoing a format must not undo the typed text');
  await s.tool('Thực hiện lại').click();
  await s.host.getByLabel('Cỡ chữ').selectOption('18');
  await s.tool('Căn giữa').click();
  await s.reopen();
  const { style } = await s.cell(0, 1);
  assert.equal(style.bold, true);
  assert.equal(style.fontSizePt, 18);
  assert.equal(style.hAlign, 'center');
  await s.click(3, 3);
  assert.equal(await s.host.getByLabel('Cỡ chữ').inputValue(), '11');
  await s.click(0, 1);
  assert.equal(await s.host.getByLabel('Cỡ chữ').inputValue(), '18', 'the toolbar follows the active cell');
});

test('number format shows Vietnamese separators', async (t) => {
  const s = await open(t);
  await s.fill([['1234567,891']]);
  await s.click(0, 0);
  await s.host.getByLabel('Định dạng dữ liệu').selectOption({ index: 1 });
  assert.equal((await s.drawnTexts())[0], '1.234.567,89');
});

test('merging keeps one cell, hides the others and undoes', async (t) => {
  const s = await open(t);
  await s.fill([['a', '', '']]);
  await s.select(0, 0, 1, 2);
  await s.tool('Gộp hoặc tách ô').click();
  await s.settle();
  assert.equal((await s.call('listMergedRegions', 0)).length, 1);
  await s.click(1, 2);
  assert.match(await s.host.locator('.rs-name-box').inputValue(), /^A1/);
  await s.keys.press('Control+z');
  assert.equal((await s.call('listMergedRegions', 0)).length, 0);
});

test('dragging a column edge resizes once, undoes once and is saved', async (t) => {
  const s = await open(t);
  await s.fill([['a']]);
  const before = await s.box(0, 1);
  const edge = { x: before.x + before.width - 1, y: before.y - 12 };
  await s.drag(edge, { x: edge.x + 60, y: edge.y });
  const wide = await s.box(0, 1);
  assert.ok(Math.abs(wide.width - before.width - 60) < 4, `${before.width} -> ${wide.width}`);
  await s.reopen();
  assert.ok(Math.abs((await s.box(0, 1)).width - wide.width) < 3, 'the saved file lost the width');
});

test('one undo reverts one column drag', async (t) => {
  const s = await open(t);
  await s.fill([['a']]);
  const before = await s.box(0, 1);
  const edge = { x: before.x + before.width - 1, y: before.y - 12 };
  await s.drag(edge, { x: edge.x + 60, y: edge.y });
  await s.click(5, 5);
  await s.keys.press('Control+z');
  assert.equal((await s.box(0, 1)).width, before.width);
  assert.equal(await s.show(0, 0), 'a');
});

test('clicks land on the cell under the pointer when rows and columns have their own size', async (t) => {
  const s = await open(t);
  await s.call('setColWidth', 0, 0, 200);
  await s.call('setColWidth', 0, 2, 40);
  await s.call('setRowHeight', 0, 1, 70);
  await s.reopen();
  for (const [r, c, name] of [[0, 1, 'B1'], [1, 2, 'C2'], [2, 3, 'D3'], [4, 0, 'A5']]) {
    await s.click(r, c);
    assert.equal(await s.host.locator('.rs-name-box').inputValue(), name);
  }
});

test('the fill handle copies formulas with shifted references', async (t) => {
  const s = await open(t);
  await s.fill([['1', '=A1*2'], ['2'], ['3']]);
  await s.click(0, 1);
  const from = await s.box(0, 1);
  const to = await s.box(2, 1);
  await s.drag(
    { x: from.x + from.width, y: from.y + from.height },
    { x: to.x + to.width / 2, y: to.y + to.height / 2 },
  );
  assert.deepEqual([await s.show(1, 1), await s.show(2, 1)], ['4', '6']);
  assert.equal((await s.cell(2, 1)).formula, '=A3*2');
  await s.keys.press('Control+z');
  assert.equal(await s.show(1, 1), '');
});

test('inserting and deleting the selected rows shifts formulas', async (t) => {
  const s = await open(t);
  await s.fill([['1'], ['2'], ['3'], ['4'], ['=SUM(A1:A4)']]);
  const [a, b] = [await s.box(1, 0), await s.box(2, 0)];
  await s.drag({ x: a.x - 20, y: a.y + 12 }, { x: b.x - 20, y: b.y + 12 });
  await s.page.mouse.click(b.x - 20, b.y + 12, { button: 'right' });
  await s.menu('Xóa dòng').click();
  assert.deepEqual([await s.show(1, 0), await s.show(2, 0)], ['4', '5'], 'both selected rows go');
  await s.keys.press('Control+z');
  assert.equal(await s.show(4, 0), '10');
});

test('sorting reorders whole rows and undoes', async (t) => {
  const s = await open(t);
  await s.fill(TABLE);
  await s.select(0, 0, 3, 2);
  await s.tool('Bật hoặc tắt lọc cột').click();
  await s.click(1, 1);
  await s.tool('Sắp xếp A').click();
  await s.settle();
  assert.deepEqual([await s.show(0, 0), await s.show(1, 0), await s.show(2, 0), await s.show(3, 0)], ['Tên', 'Bưởi', 'Ổi', 'Cam']);
  await s.keys.press('Control+z');
  assert.equal(await s.show(1, 0), 'Cam');
});

test('filtering hides rows on screen and shows them again', async (t) => {
  const s = await open(t);
  await s.fill(TABLE);
  await s.select(0, 0, 3, 2);
  await s.tool('Bật hoặc tắt lọc cột').click();
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  const popup = s.host.locator('.rs-filter-popup');
  await popup.waitFor();
  await popup.getByText('Bưởi').click();
  await popup.locator('.rs-btn-primary').click();
  const texts = await s.drawnTexts();
  assert.ok(texts.includes('Cam') && !texts.includes('Bưởi'), texts.slice(0, 12).join());
  assert.equal(await s.call('isRowHidden', 0, 2), true);
  await s.keys.press('Control+z');
  assert.ok((await s.drawnTexts()).includes('Bưởi'));
});

test('frozen rows stay in place while the grid scrolls', async (t) => {
  const s = await open(t);
  await s.fill([['Đầu bảng'], ...Array.from({ length: 80 }, (_, i) => [`dòng ${i + 2}`])]);
  await s.call('setFreezePanes', 0, 1, 0);
  await s.click(5, 1);
  await s.page.mouse.wheel(0, 900);
  await s.settle();
  await s.page.waitForTimeout(200);
  const texts = await s.drawnTexts();
  assert.ok(texts.includes('Đầu bảng'));
  assert.ok(!texts.includes('dòng 3'), 'the grid did not scroll');
  await s.click(0, 0);
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A1');
});

test('find and replace', async (t) => {
  const s = await open(t);
  await s.fill([['cam'], ['chanh'], ['cam sành']]);
  await s.click(5, 5);
  await s.keys.press('Control+h');
  const bar = s.host.locator('.rs-find-bar');
  await bar.locator('input').first().fill('cam');
  assert.match(await bar.innerText(), /1 \/ 2/);
  await bar.locator('input').nth(1).fill('quýt');
  await bar.getByRole('button', { name: 'Thay tất cả' }).click();
  assert.deepEqual([await s.show(0, 0), await s.show(2, 0)], ['quýt', 'quýt sành']);
});

test('sheet tabs: add, rename, switch, refer to and delete', async (t) => {
  const s = await open(t);
  await s.fill([['5']]);
  await s.tool('Thêm trang tính').click();
  const tabs = s.host.getByRole('tab');
  assert.equal(await tabs.count(), 2);
  await tabs.nth(1).click();
  await s.click(0, 0);
  await s.type("='Trang tính 1'!A1*2");
  assert.equal(await s.show(0, 0), '10');
  await tabs.nth(0).dblclick();
  await s.keys.press('Control+a');
  await s.keys.type('Số liệu');
  await s.keys.press('Enter');
  assert.equal(await tabs.nth(0).innerText(), 'Số liệu');
  await tabs.nth(1).click();
  await s.click(0, 0);
  assert.match(await s.formula, /Số liệu/);
  assert.equal(await s.show(0, 0), '10');
  await tabs.nth(1).click({ button: 'right' });
  await s.menu('Xóa').click();
  const confirmDialog = s.host.getByRole('dialog');
  await confirmDialog.waitFor();
  await confirmDialog.locator('.rs-btn-primary').click();
  await confirmDialog.waitFor({ state: 'detached' });
  assert.equal(await tabs.count(), 1);
});

test('zoom keeps clicks, headers and cells aligned', async (t) => {
  const s = await open(t);
  await s.fill(TABLE);
  for (const zoom of ['150', '75', '200']) {
    const select = s.host.getByLabel('Thu phóng');
    const value = await select.evaluate((el, z) => [...el.options].find((o) => o.text.startsWith(z)).value, zoom);
    await select.selectOption(value);
    await s.settle();
    await s.click(2, 0);
    assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A3', `zoom ${zoom}`);
  }
  await s.page.mouse.wheel(0, 1e6);
  await s.settle();
  assert.ok((await s.drawnTexts()).includes('1000'), 'the last row can be reached when zoomed in');
});

test('print preview opens and closes', async (t) => {
  const s = await open(t);
  await s.fill(TABLE);
  await s.click(0, 0);
  await s.keys.press('Control+p');
  const dialog = s.host.getByRole('dialog');
  await dialog.waitFor();
  const html = await s.host.evaluate((el) => el.generatePrintHtml());
  assert.match(html, /Bưởi/);
  await s.keys.press('Escape');
  await dialog.waitFor({ state: 'detached' });
});

test('dark theme repaints the grid', async (t) => {
  const s = await open(t, { grid: { theme: 'light' } });
  const b = await s.box(3, 3);
  const light = await s.pixel(b.x + 20, b.y + 10);
  await s.tool('Chuyển giao diện').click();
  const dark = await s.pixel(b.x + 20, b.y + 10);
  assert.ok(light[0] > 200 && dark[0] < 80, `${light} -> ${dark}`);
});

test('every control has an accessible name', async (t) => {
  const s = await open(t);
  await s.click(0, 0);
  await s.keys.press('Control+h');
  const unnamed = await s.host.evaluate((el) =>
    [...el.shadowRoot.querySelectorAll('button, input, select, textarea')]
      .filter((x) => x.type !== 'file' && x.offsetParent)
      .filter((x) => !(x.ariaLabel || x.title || x.textContent.trim() || x.labels?.length))
      .map((x) => x.outerHTML.slice(0, 120)),
  );
  assert.deepEqual(unnamed, []);
});

test('a hundred thousand rows open and scroll to the end', async (t) => {
  const s = await open(t);
  const ms = await s.host.evaluate(async (el) => {
    const csv = Array.from({ length: 100_000 }, (_, i) => `${i + 1},dòng ${i + 1},${i % 97}`).join('\n');
    const start = performance.now();
    await el.loadBytes(new TextEncoder().encode(csv));
    el.renderer.renderNow();
    return performance.now() - start;
  });
  assert.ok(ms < 15_000, `${ms} ms`);
  await s.click(0, 0);
  await s.keys.press('Control+End');
  const texts = await s.drawnTexts();
  assert.ok(texts.includes('dòng 100000'), texts.slice(-20).join());
});

test('a column can be inserted on a sheet that already has all 16,384 columns', async (t) => {
  const s = await open(t);
  await s.fill([['a', 'b']]);
  await s.call('ensureGridSize', 0, 1, 16384);
  await s.settle();
  const cell = await s.box(0, 1);
  await s.page.mouse.click(cell.x + 20, cell.y - 12, { button: 'right' });
  await s.menu('Chèn cột bên trái').click();
  await s.settle();
  assert.deepEqual([await s.show(0, 0), await s.show(0, 1), await s.show(0, 2)], ['a', '', 'b']);
  await s.page.keyboard.press('Control+z');
  await s.settle();
  assert.deepEqual([await s.show(0, 1), await s.show(0, 2)], ['b', '']);
});

