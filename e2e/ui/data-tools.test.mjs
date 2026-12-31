/** The Data menu, driven the way a user does. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const ORDERS = [
  ['Mã', 'Khách', 'Kho', 'SL', 'Ngày'],
  ['001', 'Đông', 'B', '5', '03/02/2026'],
  ['002', 'Dung', 'A', '12', '01/12/2025'],
  ['003', 'An', 'B', '7', '15/01/2026'],
  ['004', 'dung', 'A', '3', '20/02/2026'],
  ['005', 'Ánh', 'A', '9', '10/01/2026'],
];

const dialogOf = (s) => s.host.locator('.rs-dialog');
const column = async (s, col, from, to) => {
  const texts = [];
  for (let row = from; row <= to; row++) texts.push(await s.show(row, col));
  return texts;
};
async function openData(s, item) {
  await s.tool('Dữ liệu').click();
  await s.menu(item).click();
}
async function ok(s) {
  await dialogOf(s).locator('.rs-btn-primary').click();
  await dialogOf(s).waitFor({ state: 'detached' });
}
async function orders(t, ...at) {
  const s = await open(t);
  await s.fill(ORDERS);
  await s.click(...(at.length ? at : [2, 1]));
  return s;
}
const hidden = (s, from, to) =>
  s.host.evaluate((el, [a, b]) => {
    const rows = [];
    for (let r = a; r <= b; r++) if (el.backend.isRowHidden(0, r)) rows.push(r);
    return rows;
  }, [from, to]);
async function conditionDialog(s, col) {
  await s.click(0, col);
  await s.keys.press('Alt+ArrowDown');
  await s.host.locator('.rs-filter-popup').getByRole('button', { name: /^Bộ lọc/ }).click();
  await dialogOf(s).waitFor();
}

test('Ctrl+Shift+* selects the block around the active cell', async (t) => {
  const s = await orders(t);
  await s.keys.press('Control+Shift+Digit8');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A1:E6');
});

test('Enter and Escape work in a dialog after a click beside its fields', async (t) => {
  const s = await orders(t);
  const title = dialogOf(s).locator('.rs-dialog-head span');
  await openData(s, /^Sắp xếp tùy chỉnh/);
  await title.click();
  await s.keys.press('Escape');
  await dialogOf(s).waitFor({ state: 'detached' });
  await openData(s, /^Sắp xếp tùy chỉnh/);
  await title.click();
  await s.keys.press('Enter');
  await dialogOf(s).waitFor({ state: 'detached' });
  assert.deepEqual(await column(s, 0, 1, 5), ['003', '005', '002', '004', '001']);
});

test('one selected cell is enough for the filter and the sort buttons', async (t) => {
  const s = await orders(t);
  await s.tool('Sắp xếp A').click();
  assert.deepEqual(await column(s, 1, 0, 5), ['Khách', 'An', 'Ánh', 'Dung', 'dung', 'Đông']);
  assert.deepEqual(await column(s, 0, 1, 5), ['003', '005', '002', '004', '001'], 'whole rows move');
  await s.keys.press('Control+z');
  assert.deepEqual(await column(s, 0, 1, 5), ['001', '002', '003', '004', '005']);
  await s.tool('Bật hoặc tắt lọc cột').click();
  assert.deepEqual(await s.call('getAutoFilterRange', 0), { startRow: 0, startCol: 0, endRow: 5, endCol: 4 });
});

test('custom sort orders by several levels and can treat the first row as data', async (t) => {
  const s = await orders(t);
  await openData(s, /Sắp xếp tùy chỉnh/);
  const dialog = dialogOf(s);
  assert.equal(await dialog.getByLabel('Dữ liệu có dòng tiêu đề').isChecked(), true);
  await dialog.getByLabel('Sắp xếp theo').selectOption({ label: 'Kho' });
  await dialog.getByRole('button', { name: 'Thêm mức' }).click();
  await dialog.getByLabel('Sau đó theo').selectOption({ label: 'SL' });
  await dialog.getByLabel('Thứ tự').nth(1).selectOption({ label: 'Lớn đến nhỏ' });
  await ok(s);
  assert.deepEqual(await column(s, 3, 0, 5), ['SL', '12', '9', '3', '7', '5']);
  await s.keys.press('Control+z');
  assert.deepEqual(await column(s, 3, 0, 5), ['SL', '5', '12', '7', '3', '9'], 'one undo step');

  await openData(s, /Sắp xếp tùy chỉnh/);
  await dialog.getByLabel('Dữ liệu có dòng tiêu đề').uncheck();
  await dialog.getByLabel('Sắp xếp theo').selectOption({ label: 'Cột D' });
  await ok(s);
  assert.deepEqual(await column(s, 3, 0, 5), ['3', '5', '7', '9', '12', 'SL'], 'numbers come before text');
});

test('sorting by cell colour brings the coloured rows to the top', async (t) => {
  const s = await orders(t);
  await s.host.evaluate((el) => el.backend.setRangeStyle(0, { startRow: 3, startCol: 1, endRow: 3, endCol: 1 }, { bgColor: '#FFEB9C' }));
  await openData(s, /Sắp xếp tùy chỉnh/);
  await dialogOf(s).getByLabel(/^Theo/).selectOption({ label: 'Màu ô' });
  await ok(s);
  assert.deepEqual(await column(s, 0, 1, 5), ['003', '001', '002', '004', '005']);
});

test('sorting refuses cells merged to different sizes and says why in the dialog', async (t) => {
  const s = await orders(t);
  await s.call('mergeRange', 0, { startRow: 1, startCol: 2, endRow: 2, endCol: 2 });
  await s.click(3, 1);
  await openData(s, /Sắp xếp tùy chỉnh/);
  await dialogOf(s).locator('.rs-btn-primary').click();
  const error = dialogOf(s).locator('.rs-dialog-error');
  await error.waitFor();
  assert.match(await error.textContent(), /gộp/);
  assert.deepEqual(await column(s, 0, 1, 5), ['001', '002', '003', '004', '005']);
});

test('text to columns keeps leading zeros, reads dates and warns before replacing cells', async (t) => {
  const s = await open(t);
  await s.fill([['0012;"Cam; loại 1";02/03/2026', '', 'giữ'], ['0345;Ổi;15/12/2025']]);
  await s.select(0, 0, 1, 0);
  await openData(s, /Tách văn bản/);
  const dialog = dialogOf(s);
  assert.equal(await dialog.getByLabel('Dấu chấm phẩy').isChecked(), true, 'the delimiter is recognised');
  const preview = dialog.locator('tbody tr').first().locator('td');
  assert.deepEqual(await preview.allTextContents(), ['0012', 'Cam; loại 1', '02/03/2026']);
  const warning = dialog.locator('.rs-dialog-warning');
  assert.match(await warning.textContent(), /^1 ô/);
  await dialog.getByLabel('Ô đích').fill('A4');
  assert.equal(await warning.isVisible(), false);
  await dialog.getByLabel('Định dạng cột 1').selectOption('text');
  await dialog.getByLabel('Định dạng cột 3').selectOption('mdy');
  await ok(s);
  assert.deepEqual([await s.show(3, 0), await s.show(3, 1), await s.show(3, 2)], ['0012', 'Cam; loại 1', '03/02/2026']);
  assert.equal(await s.show(4, 2), '15/12/2025', 'an impossible date stays as it was');
  assert.equal(await s.show(0, 2), 'giữ');
  await s.keys.press('Control+z');
  assert.deepEqual([await s.show(3, 0), await s.show(3, 2)], ['', '']);
});

test('text to columns splits at positions picked in the data', async (t) => {
  const s = await open(t);
  await s.fill([['HN001Bút'], ['SG002Vở']]);
  await s.select(0, 0, 1, 0);
  await openData(s, /Tách văn bản/);
  const dialog = dialogOf(s);
  await dialog.getByLabel('Theo độ rộng cố định').check();
  await dialog.getByLabel(/Vị trí cắt/).fill('2');
  const ruler = dialog.locator('.rs-split-ruler pre');
  const at = await ruler.evaluate((el) => {
    const range = document.createRange();
    range.setStart(el.firstChild, 5);
    range.setEnd(el.firstChild, 6);
    return range.getBoundingClientRect().left - el.getBoundingClientRect().left;
  });
  await ruler.click({ position: { x: at + 1, y: 8 } });
  assert.equal(await dialog.getByLabel(/Vị trí cắt/).inputValue(), '2, 5');
  await dialog.getByLabel('Định dạng cột 2').selectOption('skip');
  await ok(s);
  assert.deepEqual([await s.show(1, 0), await s.show(1, 1), await s.show(1, 2)], ['SG', 'Vở', '']);
});

test('remove duplicates keeps the first row, reports the count and undoes in one step', async (t) => {
  const s = await open(t);
  await s.fill([['Tên', 'SL', '', 'ngoài'], ['Cam', '1', '', 'x'], ['CAM', '1', '', 'y'], ['Cam', '2', '', 'z'], ['Ổi', '=B4*2', '', 't']]);
  await s.click(1, 0);
  await openData(s, /Xóa dòng trùng/);
  await ok(s);
  assert.match(await s.host.locator('.rs-notice').textContent(), /Đã xóa 1 dòng trùng lặp, còn lại 3 dòng/);
  assert.deepEqual(await column(s, 0, 0, 4), ['Tên', 'Cam', 'Cam', 'Ổi', '']);
  assert.equal((await s.cell(3, 1)).displayText, '4', 'the formula follows its row');
  assert.deepEqual(await column(s, 3, 0, 4), ['ngoài', 'x', 'y', 'z', 't'], 'cells outside the range stay');
  await s.keys.press('Control+z');
  assert.deepEqual(await column(s, 0, 0, 4), ['Tên', 'Cam', 'CAM', 'Cam', 'Ổi']);

  await openData(s, /Xóa dòng trùng/);
  await dialogOf(s).getByRole('button', { name: 'Bỏ chọn tất cả' }).click();
  await dialogOf(s).locator('.rs-btn-primary').click();
  assert.match(await dialogOf(s).locator('.rs-dialog-error').textContent(), /ít nhất một cột/);
  await dialogOf(s).getByLabel('Tên').check();
  await ok(s);
  assert.deepEqual(await column(s, 0, 0, 3), ['Tên', 'Cam', 'Ổi', '']);
});

test('a partial selection is widened to the whole rows unless the user declines', async (t) => {
  const s = await orders(t);
  await s.select(1, 2, 5, 2);
  await openData(s, /Xóa dòng trùng/);
  assert.equal(await dialogOf(s).getByLabel(/Mở rộng vùng chọn/).isChecked(), true);
  await dialogOf(s).getByLabel(/Giữ vùng đang chọn/).check();
  await ok(s);
  assert.deepEqual(await column(s, 2, 0, 3), ['Kho', 'B', 'A', '']);
  assert.equal(await s.show(5, 0), '005');
});

test('filter conditions: number, date, text and rankings', async (t) => {
  const s = await orders(t);
  await s.tool('Bật hoặc tắt lọc cột').click();
  const dialog = dialogOf(s);
  const test = dialog.getByLabel('Hiện các dòng có giá trị');
  const value = dialog.getByLabel('Giá trị', { exact: true }).first();

  await conditionDialog(s, 3);
  await test.selectOption({ label: 'nằm trong khoảng' });
  await value.fill('5');
  await dialog.getByLabel('Đến').fill('9');
  await ok(s);
  assert.deepEqual(await hidden(s, 1, 5), [2, 4]);

  await conditionDialog(s, 3);
  assert.equal(await test.inputValue(), 'between', 'the dialog shows the condition in force');
  await test.selectOption({ label: 'N giá trị lớn nhất' });
  await value.fill('2');
  await ok(s);
  assert.deepEqual(await hidden(s, 1, 5), [1, 3, 4]);

  await openData(s, 'Xóa tất cả bộ lọc');
  assert.deepEqual(await hidden(s, 1, 5), []);
  assert.ok(await s.call('getAutoFilterRange', 0));

  await conditionDialog(s, 4);
  await test.selectOption({ label: 'sau ngày' });
  await value.fill('hôm qua');
  await dialog.locator('.rs-btn-primary').click();
  await dialog.locator('.rs-dialog-error').waitFor();
  await value.fill('10/01/2026');
  await ok(s);
  assert.deepEqual(await hidden(s, 1, 5), [2, 5]);
  await openData(s, 'Xóa tất cả bộ lọc');

  await conditionDialog(s, 4);
  await test.selectOption({ label: 'Tháng 2 (mọi năm)' });
  assert.equal(await value.isVisible(), false, 'a period needs no value');
  assert.equal(await dialog.getByLabel('Điều kiện thứ hai').isVisible(), false);
  await ok(s);
  assert.deepEqual(await hidden(s, 1, 5), [2, 3, 5]);
  await openData(s, 'Xóa tất cả bộ lọc');

  await conditionDialog(s, 1);
  await value.fill('ung');
  await dialog.getByRole('radio', { name: 'Hoặc' }).check();
  await dialog.getByLabel('Điều kiện thứ hai').selectOption({ label: 'bắt đầu bằng' });
  await dialog.getByLabel('Giá trị', { exact: true }).nth(1).fill('Đ');
  await ok(s);
  assert.deepEqual(await hidden(s, 1, 5), [3, 5]);
  await s.keys.press('Control+z');
  assert.deepEqual(await hidden(s, 1, 5), []);
});

test('a condition survives saving, is shown in the popup and can be reapplied', async (t) => {
  const s = await orders(t);
  await s.tool('Bật hoặc tắt lọc cột').click();
  await conditionDialog(s, 3);
  await dialogOf(s).getByLabel('Hiện các dòng có giá trị').selectOption({ label: 'lớn hơn' });
  await dialogOf(s).getByLabel('Giá trị', { exact: true }).first().fill('5');
  await ok(s);
  await s.reopen();
  assert.deepEqual(await hidden(s, 1, 5), [1, 4]);

  await s.click(0, 3);
  await s.keys.press('Alt+ArrowDown');
  const popup = s.host.locator('.rs-filter-popup');
  assert.equal(await popup.locator('.rs-filter-current').textContent(), 'lớn hơn 5');
  await popup.locator('.rs-btn-primary').click();
  assert.equal((await s.call('getFilterCondition', 0, 3)).rules[0].op, 'greaterThan', 'an untouched list keeps the condition');

  await s.call('setCellInput', 0, 2, 3, '1');
  assert.deepEqual(await hidden(s, 1, 5), [1, 4]);
  await openData(s, 'Áp dụng lại bộ lọc');
  assert.deepEqual(await hidden(s, 1, 5), [1, 2, 4]);
});

test('subtotals total each group, are replaced and removed', async (t) => {
  const s = await orders(t, 1, 2);
  await s.tool('Sắp xếp A').click();
  await openData(s, 'Tổng phụ…');
  const dialog = dialogOf(s);
  await dialog.getByLabel('Mỗi khi đổi giá trị ở cột').selectOption({ label: 'Kho' });
  await ok(s);
  assert.deepEqual(await column(s, 2, 0, 8), ['Kho', 'A', 'A', 'A', 'Tổng A', 'B', 'B', 'Tổng B', 'Tổng cộng']);
  assert.deepEqual([await s.show(4, 3), await s.show(7, 3), await s.show(8, 3)], ['24', '12', '36']);
  await s.click(2, 2);
  await openData(s, 'Tổng phụ…');
  await dialog.getByLabel('Mỗi khi đổi giá trị ở cột').selectOption({ label: 'Kho' });
  await dialog.getByLabel('Dùng hàm').selectOption({ label: 'Lớn nhất' });
  await ok(s);
  assert.deepEqual([await s.show(4, 3), await s.show(8, 3), await s.show(9, 3)], ['12', '12', '']);
  await openData(s, 'Tổng phụ…');
  await dialog.getByRole('button', { name: 'Xóa tất cả tổng phụ' }).click();
  assert.deepEqual(await column(s, 2, 0, 6), ['Kho', 'A', 'A', 'A', 'B', 'B', '']);
  await s.keys.press('Control+z');
  assert.equal(await s.show(8, 3), '12');
});

test('a read-only grid offers only local read-only data tools and no mutating data command', async (t) => {
  const s = await orders(t);
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  assert.equal(await s.tool('Dữ liệu').isEnabled(), true);
  await s.tool('Dữ liệu').click();
  const items = (await s.host.getByRole('menuitem').allTextContents()).map((x) => x.trim());
  assert.deepEqual(items, ['Chế độ xem bộ lọc…', 'Thống kê cột…']);
  await s.keys.press('Escape');
  assert.equal(await s.tool('Sắp xếp A').isEnabled(), false);
  await s.keys.press('Control+Shift+Digit8');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A1:E6', 'selecting still works');
});

test('50 000 rows', async (t) => {
  const s = await open(t);
  await s.host.evaluate(async (el) => {
    let csv = 'Mã,Tên,SL,Giá,Gộp\n';
    for (let i = 0; i < 50000; i++) csv += `M${(i * 7919) % 25000},Tên ${i % 97},${(i * 31) % 1000},${i % 50}.5,a;${i}\n`;
    await el.loadBytes(new TextEncoder().encode(csv));
  });
  await s.click(1, 0);
  const slow = [];
  const timed = async (name, run) => {
    const from = performance.now();
    await run();
    await s.settle();
    const ms = Math.round(performance.now() - from);
    t.diagnostic(`${name}: ${ms} ms`);
    // Far above the target of one second: the machine runs other work too.
    if (ms > 5000) slow.push(`${name}: ${ms} ms`);
  };
  await openData(s, /Sắp xếp tùy chỉnh/);
  await timed('sort', () => ok(s));
  await timed('undo sort', () => s.keys.press('Control+z'));
  await openData(s, /Xóa dòng trùng/);
  await dialogOf(s).getByRole('button', { name: 'Bỏ chọn tất cả' }).click();
  await dialogOf(s).getByLabel('Mã').check();
  await timed('remove duplicates', () => ok(s));
  assert.equal((await s.call('getLastUsedCell', 0)).row, 25000);
  await timed('undo remove duplicates', () => s.keys.press('Control+z'));
  assert.equal((await s.call('getLastUsedCell', 0)).row, 50000);
  await s.click(1, 1);
  await openData(s, 'Tổng phụ…');
  await dialogOf(s).getByLabel('Mỗi khi đổi giá trị ở cột').selectOption({ label: 'Tên' });
  await dialogOf(s).locator('.rs-btn-primary').click();
  await dialogOf(s).locator('.rs-dialog-error').waitFor();
  assert.match(await dialogOf(s).locator('.rs-dialog-error').textContent(), /Sắp xếp dữ liệu theo cột này/);
  await s.keys.press('Escape');
  await s.click(1, 1);
  await timed('quick sort', () => s.tool('Sắp xếp A').click());
  await openData(s, 'Tổng phụ…');
  await dialogOf(s).getByLabel('Mỗi khi đổi giá trị ở cột').selectOption({ label: 'Tên' });
  await timed('subtotals', () => ok(s));
  await timed('undo subtotals', () => s.keys.press('Control+z'));
  await s.click(1, 4);
  await timed('open text to columns', () => openData(s, /Tách văn bản/));
  await timed('text to columns', () => ok(s));
  await timed('undo text to columns', () => s.keys.press('Control+z'));
  await s.tool('Bật hoặc tắt lọc cột').click();
  await conditionDialog(s, 2);
  await timed('filter', async () => {
    await dialogOf(s).getByLabel('Hiện các dòng có giá trị').selectOption({ label: 'trên trung bình' });
    await ok(s);
  });
  assert.deepEqual(slow, []);
});
