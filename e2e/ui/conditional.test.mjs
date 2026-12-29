/** Conditional formatting as a user creates, sees and manages it. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';
import { unzip } from './zip.mjs';

const RED = [255, 199, 206];
const YELLOW = [255, 235, 156];
const dialog = (s) => s.host.getByRole('dialog');
/** By its caption: the label of a select also holds the texts of its options. */
const field = (s, caption) =>
  dialog(s)
    .locator('label', { has: s.page.locator('span').getByText(caption, { exact: true }) })
    .locator('input, select, textarea');
const press = (s, name) => dialog(s).getByRole('button', { name, exact: true }).last().click();
const row = (s, text) => dialog(s).locator('.rs-rule-row', { hasText: text });

async function command(s, name) {
  await s.host.getByRole('button', { name: 'Định dạng', exact: true }).click();
  await s.menu(name).click();
}

async function addRule(s, kind, values = {}) {
  await command(s, 'Định dạng có điều kiện');
  await field(s, 'Loại quy tắc').selectOption(kind);
  for (const [label, value] of Object.entries(values)) {
    const control = field(s, label);
    const tag = await control.evaluate((el) => (el.type === 'checkbox' ? 'check' : el.tagName));
    if (tag === 'check') await control.setChecked(value);
    else if (tag === 'SELECT') await control.selectOption(value);
    else await control.fill(value);
  }
  await press(s, 'OK');
  assert.equal(await dialog(s).count(), 0, 'the rule was accepted');
}

/** Rows of a column whose cells have the given fill. */
async function filled(s, col, rows, color = RED) {
  await s.call('setSelectionState', { activeCell: null, primaryRange: null, extraRanges: [], copyRange: null, isCut: false });
  await s.host.evaluate((el) => el.renderer.renderNow());
  const out = [];
  for (let r = 0; r < rows; r++) {
    const b = await s.box(r, col);
    const at = await s.pixel(b.x + b.width / 2, b.y + 4);
    if (at.every((v, i) => Math.abs(v - color[i]) <= 2)) out.push(r);
  }
  return out;
}

test('every kind of highlight picks the cells Excel picks', async (t) => {
  const s = await open(t);
  const today = await s.host.evaluate(() => new Date().toLocaleDateString('en-GB'));
  const cases = [
    ['cellValue', { 'Điều kiện': 'greaterThan', 'Giá trị': '2,5' }, [1, 2, 3, 'abc', ''], [2, 3]],
    ['cellValue', { 'Điều kiện': 'between', 'Tối thiểu': '2', 'Tối đa': '3' }, [1, 2, 3, 4], [1, 2]],
    ['cellValue', { 'Điều kiện': 'equal', 'Giá trị': 'cam' }, ['Cam', 'Bưởi'], [0]],
    ['text', { 'Điều kiện': 'contains', 'Văn bản': 'nội' }, ['Hà Nội', 'Huế', 'NỘI BÀI'], [0, 2]],
    ['duplicates', {}, ['a', 'b', 'A', 1, 2, 1, ''], [0, 2, 3, 5]],
    ['unique', {}, ['a', 'b', 'A'], [1]],
    ['blanks', {}, ['a', '', 0], [1]],
    ['errors', {}, ['=1/0', 1], [0]],
    ['top', { 'Số lượng': '2' }, [5, 9, 1, 9, 7], [1, 3]],
    ['top', { 'Xếp hạng': 'true', 'Số lượng': '40', 'Tính theo % của vùng áp dụng': true }, [5, 9, 1, 9, 7], [0, 2]],
    ['average', {}, [1, 2, 9], [2]],
    ['timePeriod', { 'Khoảng thời gian': 'today' }, [today, '01/02/2020'], [0]],
  ];
  for (const [kind, values, column, expected] of cases) {
    await s.call('clearConditionalFormats', 0, [{ startRow: 0, startCol: 0, endRow: 20, endCol: 5 }]);
    await s.call('clearRangeContents', 0, { startRow: 0, startCol: 0, endRow: 20, endCol: 0 });
    await s.fill(column.map((v) => [v]));
    await s.select(0, 0, column.length - 1, 0);
    await addRule(s, kind, values);
    assert.deepEqual(await filled(s, 0, column.length), expected, `${kind} ${JSON.stringify(values)}`);
  }
});

test('a formula written for the active cell colors whole rows and follows inserted rows', async (t) => {
  const s = await open(t);
  await s.fill([['Tên', 'Nợ'], ['An', 0], ['Bình', 150], ['Chi', 200]]);
  await s.select(1, 0, 3, 1);
  await addRule(s, 'formula', { 'Công thức': '=$B2>100' });
  assert.deepEqual(await filled(s, 0, 5), [2, 3]);
  await s.call('insertRows', 0, 2, 1);
  assert.deepEqual(await filled(s, 0, 5), [3, 4]);
  await s.call('setCellInput', 0, 2, 1, '101');
  assert.deepEqual(await filled(s, 1, 5), [2, 3, 4], 'a row inserted inside the range is covered');
  await s.keys.press('Control+z');
});

test('the manager: order, stop if true, edit, delete, each one Undo step', async (t) => {
  const s = await open(t);
  await s.fill([[1], [5], [9]]);
  await s.select(0, 0, 2, 0);
  await addRule(s, 'cellValue', { 'Điều kiện': 'greaterThan', 'Giá trị': '3' });
  await s.select(0, 0, 2, 0);
  await addRule(s, 'cellValue', { 'Điều kiện': 'greaterThan', 'Giá trị': '7', 'Định dạng': '1' });
  assert.deepEqual(await filled(s, 0, 3), [1]);
  assert.deepEqual(await filled(s, 0, 3, YELLOW), [2], 'the newest rule wins');

  await command(s, 'Quản lý quy tắc');
  assert.deepEqual(await dialog(s).locator('.rs-rule-text strong').allTextContents(), [
    'Giá trị ô lớn hơn 7',
    'Giá trị ô lớn hơn 3',
  ]);
  await row(s, 'lớn hơn 3').getByRole('button', { name: 'Chuyển lên' }).click();
  assert.deepEqual(await dialog(s).locator('.rs-rule-text strong').allTextContents(), [
    'Giá trị ô lớn hơn 3',
    'Giá trị ô lớn hơn 7',
  ]);
  await row(s, 'lớn hơn 7').getByRole('button', { name: 'Sửa' }).click();
  assert.equal(await field(s, 'Giá trị').inputValue(), '7');
  assert.equal(await field(s, 'Định dạng').inputValue(), '1');
  await field(s, 'Giá trị').fill('0');
  await field(s, 'Định dạng').selectOption('-1');
  await dialog(s).getByText('Đậm', { exact: true }).click();
  await press(s, 'OK');
  await press(s, 'Đóng');
  assert.deepEqual(await filled(s, 0, 3), [1, 2]);
  assert.deepEqual(await filled(s, 0, 3, YELLOW), [0]);
  const bold = async () => (await s.drawn()).filter((d) => d.x > 60 && d.y > 28 && /^600 /.test(d.font)).map((d) => d.text);
  assert.ok((await bold()).includes('5'), 'the lower rule adds what the upper one leaves open');

  await command(s, 'Quản lý quy tắc');
  await row(s, 'lớn hơn 3').getByLabel('Dừng nếu đúng').click();
  await press(s, 'Đóng');
  assert.equal((await bold()).includes('5'), false, 'stop if true');

  await command(s, 'Quản lý quy tắc');
  await row(s, 'lớn hơn 3').getByRole('button', { name: 'Xóa' }).click();
  assert.equal(await dialog(s).locator('.rs-rule-row').count(), 1);
  await s.keys.press('Escape');
  assert.deepEqual(await filled(s, 0, 3), []);
  await s.click(5, 3);
  await s.keys.press('Control+z');
  assert.deepEqual(await filled(s, 0, 3), [1, 2], 'Undo brings the deleted rule back');
});

test('bars, scales, icons and highlights come back from the saved file', async (t) => {
  const s = await open(t);
  await s.fill([[10, 10, 10, 10], [20, 20, 20, 20], [30, 30, 30, 30]]);
  for (const [col, kind, values] of [
    [0, 'dataBar', { 'Màu thanh': '#ff0000' }],
    [1, 'colorScale', {}],
    [2, 'iconSet', { 'Kiểu biểu tượng': '3TrafficLights1', 'Chỉ hiện biểu tượng': true }],
    [3, 'top', { 'Số lượng': '1' }],
  ]) {
    await s.select(0, col, 2, col);
    await addRule(s, kind, values);
  }
  const look = async () => {
    const colors = [];
    for (let r = 0; r < 3; r++) {
      const [bar, scale, icon, top] = [await s.box(r, 0), await s.box(r, 1), await s.box(r, 2), await s.box(r, 3)];
      colors.push(
        await s.pixel(bar.x + bar.width * 0.6, bar.y + bar.height / 2),
        await s.pixel(scale.x + 20, scale.y + 6),
        await s.pixel(icon.x + 11, icon.y + icon.height / 2),
        await s.pixel(top.x + 20, top.y + 6),
      );
    }
    return colors;
  };
  await s.click(6, 6);
  const before = await look();
  const near = (a, b) => a.every((v, i) => Math.abs(v - b[i]) <= 2);
  assert.ok(!near(before[0], before[8]), 'the bar of 30 is longer than the bar of 10');
  assert.ok(near(before[1], [248, 105, 107]) && near(before[5], [255, 235, 132]) && near(before[9], [99, 190, 123]));
  assert.ok(near(before[2], [217, 56, 44]) && near(before[6], [229, 168, 0]) && near(before[10], [46, 158, 79]));
  assert.ok(!near(before[3], RED) && near(before[11], RED));
  const rules = await s.call('listConditionalFormats', 0, { row: 0, col: 0 });
  await s.reopen();
  await s.click(6, 6);
  assert.deepEqual(await look(), before);
  const again = await s.call('listConditionalFormats', 0, { row: 0, col: 0 });
  assert.deepEqual(again.map(({ id, ...rule }) => rule), rules.map(({ id, ...rule }) => rule));

  const bytes = await s.host.evaluate(async (el) => [...(await el.saveXlsx())]);
  const xml = Object.entries(unzip(Buffer.from(bytes))).find(([name]) => /sheet1\.xml$/.test(name))[1].toString();
  for (const part of ['type="dataBar"', 'type="colorScale"', 'iconSet="3TrafficLights1"', 'type="top10"', 'rank="1"']) {
    assert.ok(xml.includes(part), part);
  }
});

test('clearing part of a range, whole columns and an invalid range', async (t) => {
  const s = await open(t);
  await s.fill([[5], [5], [5]]);
  const header = await s.box(0, 0);
  await s.page.mouse.click(header.x + 20, header.y - 10);
  await command(s, 'Định dạng có điều kiện');
  assert.equal(await field(s, 'Áp dụng cho').inputValue(), '=$A:$A');
  await field(s, 'Giá trị').fill('1');
  await field(s, 'Áp dụng cho').fill('A1:Z');
  await press(s, 'OK');
  assert.match(await dialog(s).getByRole('alert').textContent(), /Vùng áp dụng không hợp lệ/);
  await field(s, 'Áp dụng cho').fill('=A:A; C1');
  await press(s, 'OK');
  assert.deepEqual(await filled(s, 0, 4), [0, 1, 2]);
  await s.click(1, 0);
  await command(s, 'Xóa định dạng có điều kiện');
  assert.deepEqual(await filled(s, 0, 4), [0, 2]);
  await command(s, 'Quản lý quy tắc');
  assert.equal(await dialog(s).locator('.rs-rule-text span').textContent(), '=$A$1; $A$3:$A$1048576; $C$1');
  await press(s, 'Đóng');
});

test('read-only shows the formats and offers no command', async (t) => {
  const s = await open(t);
  await s.fill([[5]]);
  await s.click(0, 0);
  await addRule(s, 'cellValue', { 'Giá trị': '1' });
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  assert.deepEqual(await filled(s, 0, 1), [0]);
  assert.equal(await s.host.locator('[data-cmd="format-menu"]').isEnabled(), false);
});

test('rules over 50,000 rows stay quick', async (t) => {
  const s = await open(t);
  const times = await s.host.evaluate(async (el) => {
    const csv = Array.from({ length: 50000 }, (_, i) => `${(i * 7919) % 50000},${i % 100}`).join('\n');
    await el.loadBytes(new TextEncoder().encode(csv));
    const b = el.backend;
    const at = { row: 0, col: 0 };
    const over = (col) => [{ startRow: 0, startCol: col, endRow: 49999, endCol: col }];
    const style = { bgColor: '#FFC7CE' };
    const timed = (run) => {
      const start = performance.now();
      run();
      el.renderer.renderNow();
      return performance.now() - start;
    };
    return {
      duplicates: timed(() => b.setConditionalFormat(0, null, over(1), { kind: 'duplicates', stopIfTrue: false, style }, at)),
      top: timed(() => b.setConditionalFormat(0, null, over(0), { kind: 'top', rank: 10, percent: true, bottom: false, stopIfTrue: false, style }, at)),
      formula: timed(() => b.setConditionalFormat(0, null, over(0), { kind: 'formula', formula1: '=$A1>$B1', stopIfTrue: false, style }, at)),
      typing: timed(() => b.setCellInput(0, 5, 0, '7')),
    };
  });
  t.diagnostic(JSON.stringify(times));
  for (const [step, ms] of Object.entries(times)) assert.ok(ms < 1000, `${step} took ${ms} ms`);
});
