/** Paste Special, filling, format painter, hidden and sized lines, notes. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const undo = (s) => s.keys.press('Control+z').then(() => s.settle());
const column = (s, col, from, to) =>
  Promise.all(Array.from({ length: to - from + 1 }, (_, i) => s.show(from + i, col)));
const row = (s, r, from, to) => Promise.all(Array.from({ length: to - from + 1 }, (_, i) => s.show(r, from + i)));

/** The fill handle of a selection ending at a cell. */
async function handle(s, r, c) {
  const b = await s.box(r, c);
  return { x: b.x + b.width, y: b.y + b.height };
}

async function dragHandle(s, [r1, c1, r2, c2], [toRow, toCol], key) {
  await s.select(r1, c1, r2, c2);
  const to = await s.box(toRow, toCol);
  if (key) await s.keys.down(key);
  await s.drag(await handle(s, r2, c2), { x: to.x + to.width / 2, y: to.y + to.height / 2 });
  if (key) await s.keys.up(key);
}

async function choose(s, ...labels) {
  const dialog = s.host.getByRole('dialog');
  for (const label of labels) await dialog.getByLabel(label, { exact: true }).check();
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  await s.settle();
}

async function header(s, axis, index) {
  const b = await s.box(axis === 'row' ? index : 0, axis === 'row' ? 0 : index);
  return axis === 'row' ? { x: b.x - 15, y: b.y + b.height / 2 } : { x: b.x + b.width / 2, y: b.y - 10 };
}

async function headerMenu(s, axis, index, item) {
  const at = await header(s, axis, index);
  await s.page.mouse.click(at.x, at.y, { button: 'right' });
  await s.menu(item).click();
  await s.settle();
}

test.describe('editing tools', { concurrency: false }, () => {
  test('Paste Special: values, operations, blanks, transposing and one undo', async (t) => {
    const s = await open(t);
    await s.fill([['1', '=A1*2', '5'], ['3', '', '7'], [], ['100', '200', '300'], ['400', '500', '600']]);
    await s.select(0, 0, 1, 2);
    await s.keys.press('Control+c');
    await s.click(3, 0);
    await s.keys.press('Control+Alt+v');
    await choose(s, 'Cộng', 'Bỏ qua ô trống', 'Giá trị');
    assert.deepEqual(await row(s, 3, 0, 2), ['101', '202', '305']);
    assert.deepEqual(await row(s, 4, 0, 2), ['403', '500', '607']);
    await undo(s);
    assert.deepEqual([...(await row(s, 3, 0, 2)), await s.show(4, 0)], ['100', '200', '300', '400']);

    await s.click(6, 0, { button: 'right' });
    await s.menu(/^Dán đặc biệt/).click();
    await choose(s, 'Chuyển dòng thành cột');
    assert.deepEqual([await row(s, 6, 0, 1), await row(s, 7, 0, 1), await row(s, 8, 0, 1)], [['1', '3'], ['2', ''], ['5', '7']]);
    assert.equal((await s.cell(7, 0)).formula, '=A7*2', 'the reference turns with the block');
  });

  test('Ctrl+Shift+V pastes values, and a block repeats over a multiple of its size', async (t) => {
    const s = await open(t);
    await s.fill([['007', '=1+1']]);
    await s.click(0, 1);
    await s.keys.press('Control+b');
    await s.select(0, 0, 0, 1);
    await s.keys.press('Control+c');
    await s.select(2, 0, 3, 3);
    await s.keys.press('Control+Shift+v');
    await s.settle();
    const cell = await s.cell(3, 3);
    assert.deepEqual([cell.displayText, cell.formula, cell.style.bold ?? false], ['2', undefined, false]);
    assert.deepEqual(await row(s, 2, 0, 3), [await s.show(0, 0), '2', await s.show(0, 0), '2']);
    await undo(s);
    assert.deepEqual(await row(s, 3, 0, 3), ['', '', '', '']);
    await s.click(0, 1);
    await s.keys.press('Control+c');
    await s.select(5, 0, 7, 1);
    await s.keys.press('Control+v');
    await s.settle();
    assert.deepEqual([(await s.cell(7, 0)).formula, (await s.cell(5, 1)).style.bold], ['=1+1', true]);
  });

  test('content from another program takes the same options', async (t) => {
    const s = await open(t);
    await s.fill([['10'], ['20']]);
    await s.page.evaluate(() => navigator.clipboard.writeText('2\t3'));
    await s.click(0, 0);
    await s.keys.press('Control+Alt+v');
    await choose(s, 'Nhân', 'Chuyển dòng thành cột');
    assert.deepEqual(await column(s, 0, 0, 1), ['20', '60']);
  });

  test('references follow cells that are cut and pasted', async (t) => {
    const s = await open(t);
    await s.fill([['5', '=A1+1', '=SUM(A1:A2)'], ['6']]);
    await s.select(0, 0, 1, 0);
    await s.keys.press('Control+x');
    await s.click(4, 3);
    await s.keys.press('Control+v');
    await s.settle();
    assert.deepEqual([(await s.cell(0, 1)).formula, (await s.cell(0, 2)).formula], ['=D5+1', '=SUM(D5:D6)']);
    assert.deepEqual(await row(s, 0, 0, 2), ['', '6', '11']);
    await undo(s);
    assert.deepEqual([await s.show(0, 0), (await s.cell(0, 1)).formula, await s.show(4, 3)], ['5', '=A1+1', '']);
  });

  test('the fill handle continues series in all directions', async (t) => {
    const s = await open(t);
    await s.fill([
      [], [],
      ['', '', '10', 'Mã 008', '31/01/2024', 'Thứ Hai', '7'],
      ['', '', '15', '', '', '', ''],
    ]);
    await dragHandle(s, [2, 2, 3, 2], [5, 2]);
    assert.deepEqual(await column(s, 2, 2, 5), ['10', '15', '20', '25']);
    await dragHandle(s, [2, 2, 3, 2], [0, 2]);
    assert.deepEqual(await column(s, 2, 0, 3), ['0', '5', '10', '15']);
    await dragHandle(s, [2, 2, 3, 2], [2, 0]);
    assert.deepEqual([await row(s, 2, 0, 2), await row(s, 3, 0, 2)], [['10', '10', '10'], ['15', '15', '15']]);
    await dragHandle(s, [2, 3, 2, 3], [4, 3]);
    assert.deepEqual(await column(s, 3, 2, 4), ['Mã 008', 'Mã 009', 'Mã 010']);
    await dragHandle(s, [2, 4, 2, 4], [4, 4]);
    assert.deepEqual(await column(s, 4, 2, 4), ['31/01/2024', '01/02/2024', '02/02/2024']);
    await dragHandle(s, [2, 5, 2, 5], [4, 5]);
    assert.deepEqual(await column(s, 5, 2, 4), ['Thứ Hai', 'Thứ Ba', 'Thứ Tư']);
    await dragHandle(s, [2, 6, 2, 6], [4, 6]);
    assert.deepEqual(await column(s, 6, 2, 4), ['7', '7', '7']);
    await dragHandle(s, [2, 6, 2, 6], [4, 6], 'Control');
    assert.deepEqual(await column(s, 6, 2, 4), ['7', '8', '9']);
    await undo(s);
    assert.deepEqual(await column(s, 6, 2, 4), ['7', '7', '7'], 'one drag is one undo step');
  });

  test('double-clicking the handle fills beside the data, and the options change the fill', async (t) => {
    const s = await open(t);
    await s.fill([['a', '1'], ['b'], ['c'], ['d'], [], ['e']]);
    await s.click(0, 1);
    await s.keys.press('Control+b');
    const at = await handle(s, 0, 1);
    await s.page.mouse.dblclick(at.x, at.y);
    await s.settle();
    assert.deepEqual(await column(s, 1, 0, 5), ['1', '1', '1', '1', '', '']);
    const options = s.host.getByRole('button', { name: 'Tùy chọn điền' });
    await options.click();
    await s.menu('Điền chuỗi').click();
    await s.settle();
    assert.deepEqual(await column(s, 1, 0, 3), ['1', '2', '3', '4']);
    await options.click();
    await s.menu('Chỉ điền định dạng').click();
    await s.settle();
    assert.deepEqual([await s.show(3, 1), (await s.cell(3, 1)).style.bold], ['', true]);
    await options.click();
    await s.menu('Điền không kèm định dạng').click();
    await s.settle();
    assert.deepEqual([await s.show(3, 1), (await s.cell(3, 1)).style.bold ?? false], ['1', false]);
    await s.click(8, 0);
    assert.equal(await options.count(), 0);
    await undo(s);
    assert.deepEqual(await column(s, 1, 0, 3), ['1', '', '', '']);
  });

  test('Ctrl+D, Ctrl+R and the series dialog', async (t) => {
    const s = await open(t);
    await s.fill([['1', '=A1*2'], ['2'], ['3']]);
    await s.select(0, 1, 2, 1);
    await s.keys.press('Control+d');
    await s.settle();
    assert.deepEqual(await column(s, 1, 0, 2), ['2', '4', '6']);
    await s.select(0, 1, 0, 2);
    await s.keys.press('Control+r');
    await s.settle();
    assert.equal((await s.cell(0, 2)).formula, '=B1*2');
    await s.call('setCellInput', 0, 0, 4, '1');
    await s.click(0, 4);
    await s.host.locator('[data-cmd=insert-menu]').click();
    await s.menu(/^Điền chuỗi/).click();
    const dialog = s.host.getByRole('dialog');
    await dialog.getByLabel('Nhân dần').check();
    await dialog.getByLabel('Bước nhảy').fill('3');
    await dialog.getByLabel('Giá trị dừng').fill('100');
    await s.keys.press('Enter');
    await s.settle();
    assert.deepEqual(await column(s, 4, 0, 5), ['1', '3', '9', '27', '81', '']);
    await undo(s);
    assert.deepEqual(await column(s, 4, 0, 1), ['1', '']);
  });

  test('the format painter works once, or until Escape after a double-click', async (t) => {
    const s = await open(t);
    await s.fill([['a', 'b', 'c', 'd']]);
    await s.click(0, 0);
    await s.keys.press('Control+b');
    const painter = s.host.locator('[data-cmd=format-painter]');
    const bold = async (c) => (await s.cell(0, c)).style?.bold ?? false;
    const cursor = () => s.host.evaluate((el) => el.canvasElement.style.cursor);
    await painter.click();
    assert.equal(await painter.getAttribute('aria-pressed'), 'true');
    await s.click(0, 1);
    await s.settle();
    assert.deepEqual([await bold(1), await s.show(0, 1), await painter.getAttribute('aria-pressed')], [true, 'b', 'false']);
    await s.click(0, 2);
    assert.equal(await bold(2), false);
    await undo(s);
    assert.equal(await bold(1), false);
    await s.click(0, 0);
    const idle = await cursor();
    await painter.dblclick();
    await s.click(0, 1);
    assert.notEqual(await cursor(), idle);
    await s.click(0, 2);
    await s.keys.press('Escape');
    await s.click(0, 3);
    assert.deepEqual([await bold(1), await bold(2), await bold(3)], [true, true, false]);
  });

  test('hidden rows and columns: menus, keys, undo and saving', async (t) => {
    const s = await open(t);
    await s.fill([['r1', 'cột B', 'cột C'], ['r2'], ['r3'], ['r4']]);
    await headerMenu(s, 'row', 1, 'Ẩn dòng');
    assert.ok(!(await s.drawnTexts()).includes('r2'));
    await undo(s);
    assert.ok((await s.drawnTexts()).includes('r2'));
    await s.click(2, 1);
    await s.keys.press('Control+9');
    await s.keys.press('Control+0');
    await s.settle();
    const texts = await s.drawnTexts();
    assert.ok(!texts.includes('r3') && !texts.includes('cột B'), texts.join());
    await s.reopen();
    assert.ok(!(await s.drawnTexts()).includes('r3'), 'a hidden row stays hidden in the file');
    await s.select(1, 0, 3, 2);
    await s.keys.press('Control+Shift+9');
    await s.keys.press('Control+Shift+0');
    const shown = await s.drawnTexts();
    assert.ok(shown.includes('r3') && shown.includes('cột B'), shown.join());
  });

  test('clearing a filter keeps rows hidden by hand', async (t) => {
    const s = await open(t);
    await s.fill([['Tên'], ['Cam'], ['Bưởi'], ['Ổi']]);
    await headerMenu(s, 'row', 1, 'Ẩn dòng');
    await s.select(0, 0, 3, 0);
    await s.tool('Bật hoặc tắt lọc cột').click();
    await s.click(0, 0);
    await s.keys.press('Alt+ArrowDown');
    const popup = s.host.locator('.rs-filter-popup');
    await popup.getByText('Bưởi').click();
    await popup.locator('.rs-btn-primary').click();
    await s.settle();
    const hidden = async () => Promise.all([1, 2, 3].map((r) => s.call('isRowHidden', 0, r)));
    assert.deepEqual(await hidden(), [true, true, false]);
    await s.tool('Bật hoặc tắt lọc cột').click();
    await s.settle();
    assert.deepEqual(await hidden(), [true, false, false]);
  });

  test('exact and fitted sizes', async (t) => {
    const s = await open(t);
    await s.fill([['Một dòng chữ dài hơn độ rộng của cột', 'x']]);
    await headerMenu(s, 'row', 0, /^Chiều cao dòng/);
    const dialog = s.host.getByRole('dialog');
    await dialog.getByRole('textbox').fill('500');
    await s.keys.press('Enter');
    assert.ok(await dialog.isVisible(), 'a height above the limit is refused');
    await dialog.getByRole('textbox').fill('30');
    await s.keys.press('Enter');
    await s.settle();
    assert.equal(await s.call('getRowHeightPx', 0, 0), 40);
    const before = await s.call('getColWidthPx', 0, 0);
    const b = await s.box(0, 0);
    await s.page.mouse.dblclick(b.x + b.width - 1, b.y - 10);
    await s.settle();
    const fitted = await s.call('getColWidthPx', 0, 0);
    assert.ok(fitted > before + 40, `${before} → ${fitted}`);
    await undo(s);
    assert.equal(await s.call('getColWidthPx', 0, 0), before);
    await headerMenu(s, 'col', 0, 'Tự khớp độ rộng cột');
    assert.equal(await s.call('getColWidthPx', 0, 0), fitted);
    await headerMenu(s, 'row', 0, 'Tự khớp chiều cao dòng');
    assert.ok((await s.call('getRowHeightPx', 0, 0)) < 40);
  });

  test('notes are added, shown, edited, saved and deleted', async (t) => {
    const s = await open(t);
    await s.call('setCellComment', 0, 0, 0, 'Đã đối chiếu', 'Trần An');
    await s.click(2, 1);
    await s.keys.press('Shift+F2');
    const text = s.host.getByRole('dialog').getByLabel('Nội dung');
    await text.fill('Chờ kho');
    await s.host.getByRole('dialog').getByRole('button', { name: 'OK' }).click();
    await s.settle();
    const note = s.host.getByRole('note');
    assert.equal(await note.innerText(), 'Chờ kho', 'the note of the active cell');
    const a1 = await s.box(0, 0);
    await s.page.mouse.move(a1.x + 20, a1.y + 10);
    await s.settle();
    assert.match(await note.innerText(), /Trần An\s+Đã đối chiếu/);
    await s.click(0, 0);
    await s.keys.press('Shift+F2');
    await text.fill('Đã đối chiếu lần 2');
    await s.host.getByRole('dialog').getByRole('button', { name: 'OK' }).click();
    await s.reopen();
    const cell = await s.cell(0, 0);
    assert.deepEqual([cell.comment, cell.commentAuthor], ['Đã đối chiếu lần 2', 'Trần An']);
    await s.click(0, 0, { button: 'right' });
    await s.menu('Xóa ghi chú').click();
    await s.settle();
    assert.equal((await s.cell(0, 0)).comment, undefined);
    await undo(s);
    assert.equal((await s.cell(0, 0)).comment, 'Đã đối chiếu lần 2');
  });

  test('a read-only grid offers none of it', async (t) => {
    const s = await open(t);
    await s.fill([['1', '2'], ['3', '4']]);
    await s.call('setCellComment', 0, 1, 1, 'Ghi chú', 'An');
    await s.host.evaluate((el) => el.setAttribute('readonly', ''));
    await s.select(0, 0, 0, 1);
    await s.keys.press('Control+c');
    for (const key of ['Control+d', 'Control+r', 'Control+9', 'Control+0', 'Control+Alt+v', 'Shift+F2', 'Control+Shift+v']) {
      await s.keys.press(key);
    }
    await dragHandle(s, [0, 0, 0, 1], [3, 1]);
    assert.equal(await s.host.getByRole('dialog').count(), 0);
    assert.ok(await s.host.locator('[data-cmd=format-painter]').isDisabled());
    assert.deepEqual([await row(s, 1, 0, 1), await row(s, 2, 0, 1)], [['3', '4'], ['', '']]);
    assert.equal(await s.call('isRowHidden', 0, 0), false);
    await s.click(1, 1, { button: 'right' });
    assert.equal(await s.host.getByRole('menuitem', { name: /ghi chú|đặc biệt/ }).count(), 0);
    await s.keys.press('Escape');
    await s.settle();
    assert.equal(await s.host.getByRole('note').count(), 1, 'notes can still be read');
  });

  test('fifty thousand rows are filled and pasted in about a second', async (t) => {
    const s = await open(t);
    const took = await s.host.evaluate((el) => {
      const b = el.backend;
      const at = (startCol, endRow, endCol = startCol) => ({ startRow: 0, startCol, endRow, endCol });
      b.setCellInput(0, 0, 0, '1');
      const time = (run) => {
        const start = performance.now();
        run();
        return performance.now() - start;
      };
      const all = { what: 'all', operation: 'none', skipBlanks: false, transpose: false };
      return [
        time(() => b.fillRange(0, at(0, 0), at(0, 49_999), Date.now(), 'series')),
        time(() => {
          b.copyRange(0, at(0, 49_999), false);
          b.paste(0, at(1, 0), null, all);
        }),
        time(() => b.undo(Date.now())),
      ];
    });
    t.diagnostic(`fill, paste, undo: ${took.map(Math.round).join(', ')} ms`);
    assert.equal(await s.show(49_999, 0), '50000');
    assert.ok(Math.max(...took) < 4000, took.join());
  });
});
