/** Data validation as a user sets it up and runs into it. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const dialog = (s) => s.host.getByRole('dialog');
/** By its caption: the label of a select also holds the texts of its options. */
const field = (s, caption) =>
  dialog(s)
    .locator('label', { has: s.page.getByText(caption, { exact: true }) })
    .locator('input, select, textarea');
const press = (s, name) => dialog(s).getByRole('button', { name, exact: true }).last().click();
const arrow = (s) => s.host.locator('.rs-list-arrow');
const list = (s) => s.host.locator('.rs-list-popup');

async function openDialog(s) {
  await s.tool('Dữ liệu').click();
  await s.menu('Xác thực dữ liệu').click();
}

/** Fills in the dialog for the selected cells and presses OK. */
async function restrict(s, kind, values = {}) {
  await openDialog(s);
  await field(s, 'Cho phép').selectOption(kind);
  for (const [label, value] of Object.entries(values)) {
    const control = field(s, label);
    if (label === 'Điều kiện' || label === 'Kiểu') await control.selectOption(value);
    else await control.fill(value);
  }
  await press(s, 'OK');
  assert.equal(await dialog(s).count(), 0, 'the rule was accepted');
}

/** Types into the active cell and tells whether the entry was refused. */
async function refused(s, text) {
  await s.keys.type(text);
  await s.keys.press('Enter');
  await s.settle();
  const asked = (await dialog(s).count()) > 0;
  if (asked) await press(s, 'Hủy');
  return asked;
}

test('a list: pick with the mouse and the keyboard, other entries are refused, saved and undone', async (t) => {
  const s = await open(t);
  await s.select(1, 1, 3, 1);
  await restrict(s, 'list', { Nguồn: 'Giỏi; Khá; 1,5' });

  await s.click(1, 1);
  await arrow(s).click();
  await list(s).getByText('Khá').click();
  assert.equal(await s.show(1, 1), 'Khá');
  await arrow(s).click();
  await arrow(s).click();
  assert.equal(await list(s).count(), 0, 'the arrow closes its list');

  await s.keys.press('Alt+ArrowDown');
  assert.equal(await list(s).evaluate((el) => el.selectedOptions[0].textContent), 'Khá');
  await s.keys.press('ArrowDown');
  await s.keys.press('Enter');
  assert.equal((await s.cell(1, 1)).rawValue, 1.5, 'a number stays a number');
  await s.keys.press('Alt+ArrowDown');
  await s.keys.press('Escape');
  await s.keys.press('ArrowDown');
  assert.equal(await s.host.evaluate((el) => el.inputController.currentActiveCell.row), 2, 'keys are back in the grid');

  await s.keys.type('Tệ');
  await s.keys.press('Enter');
  await press(s, 'Thử lại');
  await s.keys.type('Giỏi');
  await s.keys.press('Enter');
  assert.equal(await s.show(2, 1), 'Giỏi', 'the refused text was selected for retyping');
  assert.equal(await refused(s, 'Tệ'), true);
  assert.equal(await s.show(3, 1), '');

  await s.reopen();
  await s.click(3, 1);
  await arrow(s).click();
  assert.deepEqual(await list(s).locator('[role="option"]').allTextContents(), ['Giỏi', 'Khá', '1,5']);
  await s.keys.press('Escape');
  await s.click(4, 1);
  assert.equal(await arrow(s).isVisible(), false);

  await restrict(s, 'list', { Nguồn: 'X' });
  assert.equal(await arrow(s).isVisible(), true);
  await s.keys.press('Control+z');
  await s.settle();
  assert.equal(await arrow(s).isVisible(), false);
  await s.keys.press('Control+y');
  await s.settle();
  assert.equal(await arrow(s).isVisible(), true);
});

test('a list from a range follows its cells and inserted rows', async (t) => {
  const s = await open(t);
  await s.fill([['Hà Nội'], ['Huế'], ['Đà Nẵng']]);
  await s.click(0, 2);
  await restrict(s, 'list', { Nguồn: '=$A$1:$A$3' });
  await s.call('setCellInput', 0, 1, 0, 'Vinh');
  await s.call('insertRows', 0, 1, 1);
  await s.call('setCellInput', 0, 1, 0, 'Sa Pa');
  await s.click(0, 2);
  await s.keys.press('Alt+ArrowDown');
  assert.deepEqual(await list(s).locator('[role="option"]').allTextContents(), ['Hà Nội', 'Sa Pa', 'Vinh', 'Đà Nẵng']);
  await s.keys.press('Escape');
  await openDialog(s);
  assert.equal(await field(s, 'Nguồn').inputValue(), '=$A$1:$A$4');
});

test('every kind of rule accepts and refuses what Excel does', async (t) => {
  const s = await open(t);
  await s.fill([['', '', '', '', '', '', 7]]);
  const cases = [
    ['whole', { 'Điều kiện': 'between', 'Tối thiểu': '1', 'Tối đa': '10' }, ['5', '10', '=G1'], ['0', '2,5', 'abc', '=G1*2']],
    ['decimal', { 'Điều kiện': 'lessThan', 'Giá trị': '2,5' }, ['2,4', '-1'], ['2,5', 'x']],
    ['date', { 'Điều kiện': 'greaterThanOrEqual', 'Giá trị': '15/08/2026' }, ['15/08/2026', '01/01/2027'], ['14/08/2026']],
    ['textLength', { 'Điều kiện': 'lessThanOrEqual', 'Giá trị': '3' }, ['Huế', '123'], ['Vinh', '1234']],
    ['custom', { 'Công thức': '=ISNUMBER(E1)' }, ['4'], ['bốn']],
  ];
  for (const [col, [kind, values, good, bad]] of cases.entries()) {
    await s.click(0, col);
    await restrict(s, kind, values);
    for (const text of good) {
      await s.click(0, col);
      assert.equal(await refused(s, text), false, `${kind} accepts ${text}`);
    }
    const kept = await s.show(0, col);
    for (const text of bad) {
      await s.click(0, col);
      assert.equal(await refused(s, text), true, `${kind} refuses ${text}`);
      assert.equal(await s.show(0, col), kept);
    }
  }
});

test('a warning and an information let the entry through when the user says so', async (t) => {
  const s = await open(t);
  await s.select(0, 0, 2, 0);
  await restrict(s, 'whole', { 'Tối thiểu': '1', 'Tối đa': '9' });
  await s.click(0, 0);
  await openDialog(s);
  await dialog(s).getByText('Áp dụng cho tất cả ô khác').click();
  await dialog(s).getByText('Cảnh báo khi nhập sai').click();
  await field(s, 'Kiểu').selectOption('warning');
  await field(s, 'Tiêu đề').last().fill('Điểm');
  await field(s, 'Nội dung').last().fill('Điểm từ 1 đến 9.');
  await press(s, 'OK');

  await s.click(1, 0);
  await s.keys.type('10');
  await s.click(4, 2);
  assert.match(await dialog(s).textContent(), /Điểm từ 1 đến 9\./);
  await press(s, 'Không');
  assert.equal(await s.host.evaluate((el) => el.inputController.isEditing), true);
  await s.click(4, 2);
  await press(s, 'Có');
  await s.settle();
  assert.equal(await s.show(1, 0), '10');
  assert.deepEqual(
    await s.host.evaluate((el) => el.inputController.currentActiveCell),
    { row: 4, col: 2 },
    'the click that ended the edit still selects its cell',
  );

  await s.click(2, 0);
  await openDialog(s);
  await field(s, 'Kiểu').selectOption('information');
  await press(s, 'OK');
  await s.keys.type('11');
  await s.keys.press('Tab');
  await press(s, 'OK');
  assert.equal(await s.show(2, 0), '11');
  assert.equal((await s.host.evaluate((el) => el.inputController.currentActiveCell)).col, 1);
});

test('the input message, changing part of a range, and clearing', async (t) => {
  const s = await open(t);
  const message = s.host.locator('.rs-cell-message');
  await s.select(0, 0, 4, 0);
  await openDialog(s);
  await field(s, 'Cho phép').selectOption('decimal');
  await field(s, 'Điều kiện').selectOption('greaterThan');
  await press(s, 'OK');
  assert.match(await dialog(s).getByRole('alert').textContent(), /Nhập đủ giá trị/);
  await field(s, 'Giá trị').fill('0');
  await dialog(s).getByText('Thông báo khi chọn ô').click();
  await field(s, 'Tiêu đề').first().fill('Đơn giá');
  await field(s, 'Nội dung').first().fill('Nhập số dương.');
  await press(s, 'OK');
  assert.equal(await message.textContent(), 'Đơn giáNhập số dương.');

  await s.click(2, 0);
  await restrict(s, 'whole', { 'Giá trị': '5' });
  await s.click(1, 0);
  await openDialog(s);
  assert.equal(await field(s, 'Cho phép').inputValue(), 'decimal');
  assert.equal(await field(s, 'Giá trị').inputValue(), '0');
  await press(s, 'Hủy');
  await s.click(2, 0);
  await openDialog(s);
  assert.equal(await field(s, 'Cho phép').inputValue(), 'whole');
  await press(s, 'Hủy');

  await s.select(0, 0, 4, 0);
  await openDialog(s);
  assert.match(await dialog(s).textContent(), /Vùng chọn có nhiều quy tắc/);
  await press(s, 'Xóa tất cả');
  await s.settle();
  assert.equal(await message.isVisible(), false);
  assert.deepEqual(await s.call('listDataValidations', 0, { row: 0, col: 0 }), []);
  await s.keys.press('Control+z');
  await s.settle();
  assert.equal((await s.call('listDataValidations', 0, { row: 0, col: 0 })).length, 2, 'one step back');
});

test('a whole column stays restricted below the grid; pasting is not blocked', async (t) => {
  const s = await open(t);
  const header = await s.box(0, 1);
  await s.page.mouse.click(header.x + 20, header.y - 10);
  await restrict(s, 'whole', { 'Tối thiểu': '1', 'Tối đa': '9' });
  const [rule] = await s.call('listDataValidations', 0, { row: 0, col: 1 });
  assert.deepEqual(rule.ranges, [{ startRow: 0, startCol: 1, endRow: 1048575, endCol: 1 }]);
  await s.call('setCellInput', 0, 5000, 0, 'x');
  assert.ok(await s.call('validateInput', 0, 5000, 1, '99'), 'rows added later are restricted too');

  await s.click(0, 1);
  await s.page.evaluate(() => navigator.clipboard.writeText('99\nabc'));
  await s.keys.press('Control+v');
  await s.settle();
  assert.deepEqual([await s.show(0, 1), await s.show(1, 1)], ['99', 'abc']);
  assert.equal(await dialog(s).count(), 0);
});

test('an entry typed in the formula bar or left for another sheet is checked too', async (t) => {
  const s = await open(t);
  await s.call('addSheet');
  await s.host.evaluate((el) => el.backend.setActiveSheetIndex(0));
  await s.click(0, 0);
  await restrict(s, 'whole', { 'Tối thiểu': '1', 'Tối đa': '9' });
  await s.host.locator('.rs-formula-input').fill('50');
  await s.keys.press('Enter');
  await press(s, 'Hủy');
  assert.equal(await s.show(0, 0), '');
  await s.keys.type('50');
  await s.host.locator('.rs-sheet-tab').nth(1).click();
  assert.equal(await s.call('getActiveSheetIndex'), 0, 'stays until the entry is settled');
  await press(s, 'Hủy');
  await s.host.locator('.rs-sheet-tab').nth(1).click();
  assert.equal(await s.call('getActiveSheetIndex'), 1);
});

test('read-only: no command, no arrow, no list', async (t) => {
  const s = await open(t);
  await s.click(0, 0);
  await restrict(s, 'list', { Nguồn: 'A; B' });
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  await s.click(1, 1);
  await s.click(0, 0);
  assert.equal(await arrow(s).isVisible(), false);
  await s.keys.press('Alt+ArrowDown');
  assert.equal(await list(s).count(), 0);
  await s.tool('Dữ liệu').click();
  assert.equal(await s.host.getByRole('menuitem', { name: /Xác thực dữ liệu/ }).count(), 0);
  await s.keys.press('Escape');
});
