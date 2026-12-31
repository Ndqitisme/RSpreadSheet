/** Goal Seek and pivot tables, used through their dialogs. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const snap = (s, name) =>
  process.env.SHOTS ? s.page.screenshot({ path: `${process.env.SHOTS}/${name}.png` }) : undefined;

async function command(s, menu, item) {
  await s.host.getByRole('button', { name: menu, exact: true }).click();
  await s.menu(item).click();
}

test('Goal Seek finds the input, says when there is none, and undoes in one step', async (t) => {
  const s = await open(t);
  await s.fill([
    ['Vay', '200000'],
    ['Lãi', '3%'],
    ['Kỳ', '360'],
    ['Trả', '=-PMT(B2/12;B3;B1)'],
    ['Chữ', 'abc'],
  ]);
  await s.click(3, 1);
  await command(s, 'Dữ liệu', 'Tìm mục tiêu…');
  const dialog = s.host.getByRole('dialog');
  assert.equal(await dialog.getByLabel('Ô công thức').inputValue(), 'B4');
  await dialog.getByLabel('Kết quả cần đạt').fill('1.073,64');
  await dialog.getByLabel('Bằng cách thay đổi ô').fill('B4');
  await s.keys.press('Enter');
  assert.match(await dialog.getByRole('alert').innerText(), /ô chứa số/);
  await dialog.getByLabel('Bằng cách thay đổi ô').fill('b2');
  await snap(s, 'goal-seek');
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  assert.ok(Math.abs((await s.cell(1, 1)).rawValue - 0.05) < 1e-5);
  assert.ok(Math.abs((await s.cell(3, 1)).rawValue - 1073.64) < 0.001);
  assert.match(await s.host.locator('.rs-notice').innerText(), /^Đã đổi B2 thành 5/);
  await s.keys.press('Control+z');
  assert.equal(await s.show(1, 1), '3%');

  await s.click(3, 1);
  await command(s, 'Dữ liệu', 'Tìm mục tiêu…');
  await dialog.getByLabel('Kết quả cần đạt').fill('5');
  await dialog.getByLabel('Bằng cách thay đổi ô').fill('B5');
  await s.keys.press('Enter');
  assert.match(await dialog.getByRole('alert').innerText(), /^Không tìm được/);
  await s.keys.press('Escape');
  assert.equal(await s.show(4, 1), 'abc');
});

const SALES = [
  ['Kho', 'Hàng', 'Tháng', 'Tiền'],
  ['Bắc', 'Đinh', 'T1', '1.000,5'],
  ['Nam', 'Đinh', 'T2', '2.000,0'],
  ['Bắc', 'Ốc', 'T2', '300,0'],
  ['Nam', 'Ốc', 'T1', '400,0'],
  ['', 'Vít', 'T1', '70,0'],
];
const table = async (s, rows, cols) =>
  Promise.all(Array.from({ length: rows }, (_, r) => Promise.all(Array.from({ length: cols }, (_, c) => s.show(r, c)))));

test('a pivot table groups the data, and follows it', async (t) => {
  const s = await open(t);
  await s.fill(SALES);
  await s.call('setRangeStyle', 0, { startRow: 1, startCol: 3, endRow: 5, endCol: 3 }, { numberFormat: 'number' });
  await s.click(2, 1);
  await command(s, 'Chèn', 'Bảng tổng hợp…');
  const dialog = s.host.getByRole('dialog');
  await dialog.getByRole('combobox', { name: 'Cột', exact: true }).selectOption('Kho');
  await s.keys.press('Enter');
  assert.match(await dialog.getByRole('alert').innerText(), /một lần/);
  await dialog.getByRole('combobox', { name: 'Cột', exact: true }).selectOption('Tháng');
  await dialog.getByRole('cell', { name: 'Tổng: Tiền' }).waitFor();
  await dialog.getByRole('cell', { name: '2.300,00' }).waitFor();
  await snap(s, 'pivot-dialog');
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  assert.deepEqual(await table(s, 6, 4), [
    ['Tổng: Tiền', 'Tháng', '', ''],
    ['Kho', 'T1', 'T2', 'Tổng'],
    ['(trống)', '70,00', '', '70,00'],
    ['Bắc', '1.000,50', '300,00', '1.300,50'],
    ['Nam', '400,00', '2.000,00', '2.400,00'],
    ['Tổng', '1.470,50', '2.300,00', '3.770,50'],
  ]);
  await snap(s, 'pivot-result');
  await s.call('setCellInput', 0, 5, 0, 'Bắc');
  assert.deepEqual((await table(s, 3, 2))[2], ['Bắc', '1.070,50']);
  await s.reopen();
  assert.equal(await s.show(2, 1), '1.070,50');
});

test('a pivot table is changed from any of its cells, in one Undo step', async (t) => {
  const s = await open(t);
  await s.fill(SALES);
  await s.click(2, 1);
  await command(s, 'Chèn', 'Bảng tổng hợp…');
  const dialog = s.host.getByRole('dialog');
  await dialog.waitFor();
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  const before = await table(s, 5, 2);
  await s.click(3, 1);
  await command(s, 'Chèn', 'Sửa bảng tổng hợp…');
  await dialog.getByRole('button', { name: 'Thêm giá trị' }).click();
  await dialog.getByText('Bộ lọc', { exact: true }).click();
  await dialog.getByRole('button', { name: 'Thêm bộ lọc' }).click();
  await dialog.getByLabel('Lọc theo').selectOption('Hàng');
  await dialog.getByLabel('Tìm giá trị').fill('vít');
  await dialog.getByLabel('Vít', { exact: true }).uncheck();
  await dialog.getByText(/^Giữ 2 trong 3 giá trị/).waitFor();
  await snap(s, 'pivot-edit');
  await dialog.getByRole('button', { name: 'Áp dụng' }).click();
  await dialog.waitFor({ state: 'detached' });
  assert.deepEqual(await table(s, 4, 3), [
    ['Kho', 'Tổng: Tiền', 'Đếm: Tiền'],
    ['Bắc', '1300,5', '2'],
    ['Nam', '2400', '2'],
    ['Tổng', '3700,5', '4'],
  ]);
  assert.equal((await s.call('listSheets')).length, 2);
  await s.keys.press('Control+z');
  assert.deepEqual(await table(s, 5, 2), before);
});

test('a pivot table with two levels of rows shows a total for each group', async (t) => {
  const s = await open(t);
  await s.fill(SALES.slice(0, 5));
  await s.click(0, 0);
  await command(s, 'Chèn', 'Bảng tổng hợp…');
  const dialog = s.host.getByRole('dialog');
  await dialog.getByLabel('Dòng, cấp thứ hai').selectOption('Hàng');
  await dialog.getByLabel('Cách tính').selectOption('Đếm');
  await s.keys.press('Enter');
  await dialog.waitFor({ state: 'detached' });
  // Excel marks the total of a group with its key and an empty second column.
  assert.deepEqual(await table(s, 8, 3), [
    ['Kho', 'Hàng', 'Đếm: Tiền'],
    ['Bắc', 'Đinh', '1'],
    ['Bắc', 'Ốc', '1'],
    ['Bắc', '', '2'],
    ['Nam', 'Đinh', '1'],
    ['Nam', 'Ốc', '1'],
    ['Nam', '', '2'],
    ['Tổng Cuối', '', '4'],
  ]);
  await s.keys.press('Control+z');
  assert.equal((await s.call('listSheets')).length, 1);
});
