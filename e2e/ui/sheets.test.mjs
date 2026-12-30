/** Copying, moving, hiding and colouring sheets from their tabs. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const undo = (s) => s.keys.press('Control+z').then(() => s.settle());
const tab = (s, name) => s.host.getByRole('tab', { name, exact: true });
const tabs = (s) => s.host.getByRole('tab').allInnerTexts();
const active = (s) => s.host.locator('[role=tab][aria-selected=true]').innerText();

async function tabMenu(s, name, item) {
  await tab(s, name).click({ button: 'right' });
  await s.menu(item).click();
  await s.settle();
}

/** Three sheets, the first two with a value, the last one adding them up. */
async function threeSheets(t) {
  const s = await open(t);
  await s.fill([['1', '=A1*10']]);
  await s.host.evaluate((el) => {
    const b = el.backend;
    b.renameSheet(0, 'Một');
    b.addSheet('Hai');
    b.addSheet('Ba');
    b.setCellInput(1, 0, 0, '2');
    b.setCellInput(2, 0, 0, '=Một!A1+Hai!A1');
    b.setActiveSheetIndex(0);
  });
  await s.settle();
  return s;
}

test('a duplicated sheet is a full copy whose formulas use its own cells', async (t) => {
  const s = await threeSheets(t);
  await s.call('setRangeStyle', 0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { bold: true });
  await s.call('setColWidth', 0, 1, 210);
  await tabMenu(s, 'Một', 'Nhân bản trang tính');
  assert.deepEqual(await tabs(s), ['Một', 'Một (2)', 'Hai', 'Ba']);
  assert.equal(await active(s), 'Một (2)');
  await s.click(0, 0);
  await s.type('4');
  assert.equal(await s.show(0, 1), '40');
  assert.equal((await s.cell(0, 1, 0)).displayText, '10', 'the original is untouched');
  assert.deepEqual([(await s.cell(0, 0)).style.bold, await s.call('getColWidthPx', 1, 1)], [true, 210]);
  await undo(s);
  await undo(s);
  assert.deepEqual(await tabs(s), ['Một', 'Hai', 'Ba']);
});

test('sheets move by dragging and by menu, and formulas and the active sheet follow', async (t) => {
  const s = await threeSheets(t);
  await tab(s, 'Ba').click();
  const from = await tab(s, 'Một').boundingBox();
  const to = await tab(s, 'Ba').boundingBox();
  const y = from.y + from.height / 2;
  await s.drag({ x: from.x + 15, y }, { x: to.x + to.width - 4, y });
  assert.deepEqual([await tabs(s), await active(s)], [['Hai', 'Ba', 'Một'], 'Một']);
  assert.equal((await s.cell(0, 0, 1)).displayText, '3');
  await undo(s);
  assert.deepEqual(await tabs(s), ['Một', 'Hai', 'Ba']);
  await tabMenu(s, 'Ba', 'Chuyển sang trái');
  assert.deepEqual([await tabs(s), await active(s)], [['Một', 'Ba', 'Hai'], 'Ba']);
  await s.reopen();
  assert.deepEqual(await tabs(s), ['Một', 'Ba', 'Hai']);
  assert.equal((await s.cell(0, 0, 1)).displayText, '3');
  await tab(s, 'Một').click({ button: 'right' });
  assert.ok(await s.menu('Chuyển sang trái').isDisabled());
});

test('hidden sheets leave the tabs, stay in the file and come back from the list', async (t) => {
  const s = await threeSheets(t);
  await tabMenu(s, 'Hai', 'Ẩn trang tính');
  assert.deepEqual(await tabs(s), ['Một', 'Ba']);
  await tabMenu(s, 'Một', 'Ẩn trang tính');
  assert.deepEqual([await tabs(s), await active(s), await s.show(0, 0)], [['Ba'], 'Ba', '3']);
  await tab(s, 'Ba').click({ button: 'right' });
  assert.ok(await s.menu('Ẩn trang tính').isDisabled(), 'one sheet stays visible');
  assert.ok((await s.menu('Xóa trang tính').count()) === 0 || (await s.menu('Xóa trang tính').isDisabled()));
  await s.keys.press('Escape');
  await s.reopen();
  assert.deepEqual(await tabs(s), ['Ba']);
  await tabMenu(s, 'Ba', /^Hiện trang tính ẩn/);
  await s.host.getByRole('dialog').getByLabel('Hai').check();
  await s.keys.press('Enter');
  await s.settle();
  assert.deepEqual([await tabs(s), await active(s)], [['Hai', 'Ba'], 'Hai']);
  await undo(s);
  assert.deepEqual(await tabs(s), ['Ba']);
});

test('tab colours are drawn, undone and read from a file', async (t) => {
  const s = await threeSheets(t);
  const drawn = (name) =>
    tab(s, name).evaluate((el) => {
      const { content, backgroundColor } = getComputedStyle(el, '::before');
      return content === 'none' ? 'none' : backgroundColor;
    });
  await tab(s, 'Hai').click({ button: 'right' });
  await s.menu(/^Màu thẻ/).click();
  await s.host.getByRole('dialog').getByLabel('Màu').fill('#c0392b');
  await s.host.getByRole('dialog').getByRole('button', { name: 'OK' }).click();
  await s.settle();
  assert.match(await drawn('Hai'), /rgb\(192, 57, 43\)/);
  await undo(s);
  assert.equal(await drawn('Hai'), 'none');
  await s.keys.press('Control+y');
  await s.reopen();
  assert.match(await drawn('Hai'), /rgb\(192, 57, 43\)/);
  await tabMenu(s, 'Hai', /^Màu thẻ/);
  await s.host.getByRole('button', { name: 'Không màu' }).click();
  await s.settle();
  assert.equal(await drawn('Hai'), 'none');
});

test('read-only tabs neither move nor offer changes', async (t) => {
  const s = await threeSheets(t);
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  const from = await tab(s, 'Một').boundingBox();
  const to = await tab(s, 'Ba').boundingBox();
  await s.drag({ x: from.x + 15, y: from.y + 10 }, { x: to.x + to.width - 4, y: to.y + 10 });
  assert.deepEqual(await tabs(s), ['Một', 'Hai', 'Ba']);
  await tab(s, 'Hai').click({ button: 'right' });
  assert.equal(await s.host.locator('[role=menuitem]:not(:disabled)').count(), 0);
});
