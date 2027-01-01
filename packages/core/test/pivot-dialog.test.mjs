/** The pivot table dialog on the real engine: create, preview, change in place, undo, share. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import { WasmBackendAdapter } from '../dist/index.js';
import { localize } from '../dist/locales/loader.js';
import { DialogForm } from '../dist/features/dialog.js';
import { openPivot, openPivotEdit } from '../dist/features/pivot.js';
import { MiniEl, MiniEvent, installMiniDom } from './_mini-dom.mjs';
import { tableXlsx } from './_table-xlsx.mjs';

MiniEl.prototype.replaceChildren = function (...nodes) {
  for (const child of this.children) child.parentElement = null;
  this.children = [];
  this.selectedIndex = -1;
  this.append(...nodes);
};

const dom = installMiniDom();
const opened = [];
test.afterEach(() => opened.splice(0).forEach((spec) => spec.onDispose()));
test.after(() => dom.restore());

const binding = initWasm();
const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const DATA = [
  ['Kho', 'Hàng', 'Ngày', 'Tiền', 'SL'],
  ['Bắc', 'Đinh', '05/11/2024', '1000,5', '3'],
  ['Nam', 'Đinh', '07/02/2025', '2000', '4'],
  ['Bắc', 'Ốc', '09/01/2025', '300', ''],
  ['Nam', 'Ốc', '30/11/2025', '400', '6'],
  ['', 'Vít', '01/02/2025', '70', '1'],
];

async function open(locale = 'vi-VN', rows = DATA) {
  const backend = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: await binding });
  await backend.init();
  rows.forEach((row, r) => row.forEach((v, c) => v && backend.setCellInput(0, r, c, v)));
  backend.setRangeStyle(0, { startRow: 1, startCol: 3, endRow: rows.length - 1, endCol: 3 }, { numberFormatCode: '#,##0.00' });
  backend.setLocale(locale);
  return backend;
}

/** What the grid gives a command, with the dialog it opens. */
function hostOf(backend, row = 1, col = 0) {
  const host = {
    backend,
    get sheet() {
      return backend.getActiveSheetIndex();
    },
    activeCell: { row, col },
    get selection() {
      return { startRow: this.activeCell.row, startCol: this.activeCell.col, endRow: this.activeCell.row, endCol: this.activeCell.col };
    },
    get locale() {
      return backend.getLocale();
    },
    told: [],
    say: (text) => localize(text, backend.getLocale()),
    notify: (text) => host.told.push(text),
    select: (range) => (host.activeCell = { row: range.startRow, col: range.startCol }),
    edit(change) {
      let result;
      backend.batch(() => (result = change(backend)));
      return result;
    },
    openDialog(spec) {
      const body = new MiniEl('div');
      spec.build(new DialogForm(body));
      host.dialog = { spec, body };
      opened.push(spec);
    },
  };
  return host;
}

const captionOf = (el) => el.parentElement.children.find((c) => c.tagName === 'SPAN')?.textContent;
const shown = (el) => !el || (!el.hidden && shown(el.parentElement));
function fields({ dialog }, label) {
  return ['select', 'input'].flatMap((tag) => dialog.body.querySelectorAll(tag)).filter((el) => captionOf(el) === label && shown(el));
}
function set(host, label, text, index = 0) {
  const el = fields(host, label)[index];
  assert.ok(el, `no field ${label}`);
  if (el.tagName === 'SELECT') {
    const option = el.options.find((o) => o.textContent === text);
    assert.ok(option && !option.disabled, `no choice ${text} in ${label}: ${el.options.map((o) => o.textContent)}`);
    el.value = option.value;
  } else if (el.type === 'checkbox') el.checked = text;
  else el.value = text;
  el.dispatchEvent(new MiniEvent(el.type === 'text' ? 'input' : 'change'));
}
const press = ({ dialog }, label, index = 0) => {
  const button = dialog.body.querySelectorAll('button').filter((b) => b.textContent === label)[index];
  assert.ok(button, `no button ${label}`);
  button.click();
};
const ok = (host) => host.dialog.spec.submit();
const preview = ({ dialog }) =>
  dialog.body.querySelectorAll('tr').map((line) => line.children.map((cell) => cell.textContent));
const notes = ({ dialog }) => dialog.body.querySelectorAll('.rs-dialog-note').filter(shown).map((p) => p.textContent);

function grid(backend, sheet = backend.getActiveSheetIndex()) {
  const area = backend.getFormulaArea(sheet, 0, 0);
  return Array.from({ length: area.endRow + 1 }, (_, r) =>
    Array.from({ length: area.endCol + 1 }, (_, c) => backend.getCellSnapshot(sheet, r, c).displayText),
  );
}

test('the first answers are ready to accept, and one Undo takes the pivot back', async () => {
  const backend = await open();
  const host = hostOf(backend);
  openPivot(host);
  const table = [
    ['Kho', 'Tổng: Tiền'],
    ['(trống)', '70,00'],
    ['Bắc', '1.300,50'],
    ['Nam', '2.400,00'],
    ['Tổng', '3.770,50'],
  ];
  assert.deepEqual(fields(host, 'Giá trị').map((el) => el.options[el.selectedIndex].textContent), ['SL']);
  set(host, 'Giá trị', 'Tiền');
  await wait(200);
  assert.deepEqual(preview(host), table);
  assert.equal(notes(host).at(-1), 'Tính trên 5 dòng dữ liệu.');
  assert.equal(ok(host), undefined);
  assert.equal(backend.listSheets().length, 2);
  assert.equal(backend.listSheets()[1].name, 'Tổng hợp 1');
  assert.deepEqual(grid(backend), table);
  assert.equal(backend.getCellSnapshot(1, 0, 0).style.bold, true);
  // A new row makes a new group, which is formatted like the others.
  ['Tây', 'Ốc', '01/03/2026', '5', '1'].forEach((v, c) => backend.setCellInput(0, 6, c, v));
  assert.deepEqual(grid(backend).slice(-2), [['Tây', '5,00'], ['Tổng', '3.775,50']]);
  backend.undo();
  for (let i = 0; i < 4; i += 1) backend.undo();
  assert.deepEqual(grid(backend), table);
  backend.undo();
  assert.equal(backend.listSheets().length, 1);
  backend.redo();
  assert.deepEqual(grid(backend, 1), table);
  backend.dispose();
});

test('a pivot with everything is changed in place, in one Undo step', async () => {
  const backend = await open();
  let host = hostOf(backend);
  openPivot(host);
  set(host, 'Giá trị', 'Tiền');
  set(host, 'Cột', 'Ngày');
  assert.equal(fields(host, 'Nhóm theo').length, 1);
  set(host, 'Nhóm theo', 'Năm');
  ok(host);
  const first = [
    ['Tổng: Tiền', 'Ngày (năm)', '', ''],
    ['Kho', '2024', '2025', 'Tổng'],
    ['(trống)', '', '70,00', '70,00'],
    ['Bắc', '1.000,50', '300,00', '1.300,50'],
    ['Nam', '', '2.400,00', '2.400,00'],
    ['Tổng', '1.000,50', '2.770,00', '3.770,50'],
  ];
  assert.deepEqual(grid(backend), first);

  // From any cell of the result.
  host = hostOf(backend, 3, 2);
  openPivot(host);
  assert.equal(host.dialog.spec.title, 'Sửa bảng tổng hợp');
  assert.deepEqual(preview(host), first);
  assert.equal(fields(host, 'Cột')[0].value, '2');
  assert.equal(fields(host, 'Nhóm theo')[0].value, 'year');
  set(host, 'Dòng, cấp thứ hai', 'Hàng');
  assert.equal(fields(host, 'Dòng tổng')[0].value, '2');
  set(host, 'Nhóm theo', 'Tháng');
  press(host, 'Thêm giá trị');
  assert.equal(fields(host, 'Giá trị').length, 2);
  set(host, 'Cách tính', 'Đếm giá trị khác nhau', 1);
  assert.equal(fields(host, 'Hiện dưới dạng')[1].disabled, true);
  press(host, 'Thêm bộ lọc');
  set(host, 'Lọc theo', 'Kho');
  assert.ok(notes(host).some((n) => n.startsWith('Giữ 3 trong 3 giá trị.')));
  set(host, '(trống)', false);
  assert.ok(notes(host).includes('Giữ 2 trong 3 giá trị. Giá trị mới trong dữ liệu được tính.'));
  set(host, 'Sắp xếp dòng theo', 'Tổng: Tiền');
  assert.equal(fields(host, 'Thứ tự dòng')[0].value, 'desc');
  assert.equal(ok(host), undefined);
  assert.equal(backend.listSheets().length, 2);
  // The formats of the old result do not stay behind under the new one.
  assert.equal(backend.getCellSnapshot(1, 3, 3).style.numberFormatCode ?? 'General', 'General');
  const second = grid(backend);
  assert.deepEqual(second.slice(0, 5), [
    ['', '', 'Ngày (tháng)', '', '', '', '', '', '', '', '', ''],
    ['', '', '11/2024', '', '01/2025', '', '02/2025', '', '11/2025', '', 'Tổng', ''],
    ['Kho', 'Hàng', ...Array.from({ length: 5 }, () => ['Tổng: Tiền', 'Đếm giá trị khác nhau: SL']).flat()],
    ['Nam', 'Đinh', '', '', '', '', '2.000,00', '1', '', '', '2.000,00', '1'],
    ['Nam', 'Ốc', '', '', '', '', '', '', '400,00', '1', '400,00', '1'],
  ]);
  assert.deepEqual(second.at(-1).slice(-2), ['3.700,50', '3']);
  backend.undo();
  assert.deepEqual(grid(backend, 1), first);
  backend.redo();
  assert.deepEqual(grid(backend, 1), second);

  // The filter and the order are read back, also from a file, before anything is calculated.
  const again = new WasmBackendAdapter({ localeId: 'en-US', wasmModule: await binding });
  await again.init();
  await again.loadBytes(await backend.saveXlsx());
  again.setActiveSheetIndex(1);
  host = hostOf(again, 5, 4);
  openPivotEdit(host);
  assert.equal(host.dialog.spec.title, 'Edit pivot table');
  assert.ok(notes(host).includes('Keeping 2 of 3 values. New values in the data are included.'));
  assert.equal(fields(host, '(blank)')[0].checked, false);
  assert.equal(fields(host, 'Row order')[0].value, 'desc');
  assert.equal(ok(host), undefined);
  assert.equal(grid(again)[2][2], 'Sum: Tiền');
  assert.equal(grid(again).at(-1).at(-2), '3,700.50');
  again.dispose();
  backend.dispose();
});

test('the first groups only, parts of a total, and what cannot be combined', async () => {
  const backend = await open('en-US');
  const host = hostOf(backend);
  openPivot(host);
  set(host, 'Rows', 'Hàng');
  set(host, 'Values', 'Tiền');
  set(host, 'Groups of the first row level', 'Highest only');
  set(host, 'Number of groups', 'x');
  assert.match(ok(host), /whole number from 1/);
  set(host, 'Number of groups', '2');
  set(host, 'Show as', '% of grand total');
  await wait(200);
  assert.deepEqual(preview(host), [['Hàng', 'Sum (% of grand total): Tiền'], ['Đinh', '81.08%'], ['Ốc', '18.92%'], ['Total', '100.00%']]);
  const share = fields(host, 'Show as')[0];
  assert.deepEqual(share.options.filter((o) => o.disabled).map((o) => o.value), ['row', 'col']);
  press(host, 'Add value');
  set(host, 'Columns', 'Kho');
  set(host, 'Show as', '% of row total', 1);
  assert.match(ok(host), /must all use the same total/);
  set(host, 'Show as', '% of row total', 0);
  assert.equal(ok(host), undefined);
  set(host, 'Columns', 'Hàng');
  assert.match(ok(host), /once in Rows and Columns/);
  assert.equal(backend.listSheets().length, 2);
  assert.deepEqual(grid(backend)[3], ['Đinh', '33.34%', '42.86%', '66.66%', '57.14%', '100.00%', '100.00%']);
  backend.dispose();
});

test('a filter finds values by typing and says when nothing is left', async () => {
  const many = [DATA[0], ...Array.from({ length: 600 }, (_, i) => [`Kho ${i}`, 'Đinh', '01/02/2025', String(i), '1'])];
  const backend = await open('zh-CN', many);
  const host = hostOf(backend);
  openPivot(host);
  press(host, '添加筛选');
  set(host, '筛选字段', 'Kho');
  const listed = () => host.dialog.body.querySelectorAll('.rs-check-list')[0].children.length;
  assert.equal(listed(), 200);
  assert.ok(notes(host).some((n) => n.includes('还有 400 个值未显示')));
  set(host, '全选', false);
  assert.equal(ok(host), '请在筛选中至少选择一个值。');
  set(host, '搜索值', 'kho 59');
  assert.equal(listed(), 11);
  set(host, '全选', true);
  assert.equal(ok(host), undefined);
  assert.equal(grid(backend).length, 13);
  assert.match(backend.getCellSnapshot(1, 0, 0).formula, /ISNUMBER\(XMATCH/);
  backend.dispose();
});

test('nothing beside the pivot is overwritten, and other formulas are left alone', async () => {
  const backend = await open();
  let host = hostOf(backend);
  openPivot(host);
  ok(host);
  backend.setCellInput(1, 8, 0, 'Ghi chú');
  host = hostOf(backend, 0, 0);
  openPivotEdit(host);
  set(host, 'Dòng', 'Ngày');
  set(host, 'Nhóm theo', 'Ngày');
  const before = grid(backend);
  assert.equal(ok(host), undefined);
  assert.equal(grid(backend).length, 7);
  set(host, 'Dòng, cấp thứ hai', 'Hàng');
  assert.equal(ok(host), 'Kết quả cần vùng A1:C12, nơi đang có dữ liệu khác. Dời dữ liệu đó sang chỗ khác, sau đó thử lại.');
  assert.equal(grid(backend).length, 7);
  backend.undo();
  assert.deepEqual(grid(backend), before);

  // From a cell outside the result the pivot of the sheet is found; the data itself has none.
  host = hostOf(backend, 20, 9);
  openPivotEdit(host);
  assert.ok(host.dialog);
  backend.setCellInput(1, 0, 0, "=GROUPBY('Trang tính 1'!A2:A6;'Trang tính 1'!D2:D6;SUM)");
  for (const at of [[0, 0], [20, 9]]) {
    host = hostOf(backend, ...at);
    openPivotEdit(host);
    assert.equal(host.dialog, undefined);
    assert.match(host.told[0], /^Ô này không thuộc bảng tổng hợp/);
  }
  assert.match(backend.getCellSnapshot(1, 0, 0).formula, /^=GROUPBY/);
  backend.dispose();
});

test('says which rows it covers', async () => {
  const backend = await open('en-US');
  let host = hostOf(backend);
  openPivot(host);
  assert.equal(fields(host, 'Include rows added below')[0].checked, true);
  set(host, 'Include rows added below', false);
  ok(host);
  assert.doesNotMatch(backend.getCellSnapshot(1, 0, 0).formula, /TRIMRANGE/);
  backend.setActiveSheetIndex(0);
  backend.setCellInput(0, 9, 1, 'other data');
  host = hostOf(backend);
  openPivot(host);
  assert.equal(fields(host, 'Include rows added below').length, 0);
  assert.ok(notes(host).some((n) => n.startsWith('There is other data below')));

  const table = new WasmBackendAdapter({ localeId: 'en-US', wasmModule: await binding });
  await table.init();
  await table.loadBytes(tableXlsx([['Store', 'Amount'], ['N', 1], ['S', 2]], { name: 'Sales', totals: ['Total', 3] }));
  host = hostOf(table);
  openPivot(host);
  assert.match(notes(host)[0], /^Data: table Sales \(Data!A1:B3\)/);
  ok(host);
  assert.deepEqual(grid(table), [['Store', 'Sum: Amount'], ['N', '1'], ['S', '2'], ['Total', '3']]);
  assert.match(table.getCellSnapshot(1, 0, 0).formula, /Sales\[Store\]/);
  table.dispose();
  backend.dispose();
});

test('works in a shared workbook: others get the pivot and can change it', async () => {
  const backend = await open();
  backend.collabJoin(1, null);
  const host = hostOf(backend);
  openPivot(host);
  ok(host);
  const before = grid(backend, 1);

  const peer = new WasmBackendAdapter({ localeId: 'en-US', wasmModule: await binding });
  await peer.init();
  peer.collabJoin(2, backend.collabExportDelta(new Uint8Array()));
  peer.setActiveSheetIndex(1);
  const other = hostOf(peer, 2, 1);
  openPivotEdit(other);
  assert.ok(other.dialog, other.told[0]);
  set(other, 'Columns', 'Hàng');
  assert.equal(ok(other), undefined);
  backend.collabImportDelta(peer.collabExportDelta(backend.collabStateVector()));
  assert.equal(grid(backend, 1)[1][1], 'Đinh');
  peer.undo();
  backend.collabImportDelta(peer.collabExportDelta(backend.collabStateVector()));
  assert.deepEqual(grid(backend, 1), before);
  peer.dispose();
  backend.dispose();
});
