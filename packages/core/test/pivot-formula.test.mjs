/** Formulas of pivot tables, calculated by the real engine and compared with totals counted here. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { inflateRawSync } from 'node:zlib';
import { initWasm } from '@rspreadsheet/wasm';
import { WasmBackendAdapter } from '../dist/index.js';
import { isTooLong, listKeys, localize, readPivot, writePivot } from '../dist/features/pivot-formula.js';
import { tableXlsx } from './_table-xlsx.mjs';

const LOCALES = ['vi-VN', 'en-US', 'zh-CN'];
const WORDS = {
  'vi-VN': { blank: '(trống)', sum: 'Tổng: ', average: 'Trung bình: ', count: 'Đếm: ', total: 'Tổng', grand: 'Tổng Cuối', month: ' (tháng)' },
  'en-US': { blank: '(blank)', sum: 'Sum: ', average: 'Average: ', count: 'Count: ', total: 'Total', grand: 'Grand Total', month: ' (month)' },
  'zh-CN': { blank: '（空白）', sum: '求和: ', average: '平均值: ', count: '计数: ', total: 'Total', grand: 'Grand Total', month: ' (月)' },
};
const serial = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5);

const TITLES = ['Kho', 'Hàng', 'Ngày', 'Tiền', 'SL'];
const ROWS = [
  ['Bắc', 'Đinh', serial(2024, 11, 5), 1000.5, 3],
  ['Nam', 'Đinh', serial(2025, 2, 7), 2000, 4],
  ['Bắc', 'Ốc', serial(2025, 1, 9), 300, ''],
  ['Nam', 'Ốc', serial(2025, 11, 30), 400, 6],
  ['', 'Vít', serial(2025, 2, 1), 70, 1],
  ['Nam', 'Vít', '', 30, 2],
  ['Bắc', 'Đinh', serial(2024, 11, 28), 9.5, 3],
];
const [KHO, HANG, NGAY, TIEN, SL] = [0, 1, 2, 3, 4];

const binding = initWasm();
async function open(locale, sheetName = "Dữ 'liệu' gốc") {
  const b = new WasmBackendAdapter({ localeId: locale, wasmModule: await binding });
  await b.init();
  b.renameSheet(0, sheetName);
  [TITLES, ...ROWS].forEach((row, r) =>
    row.forEach((v, c) => v !== '' && b.setCellInput(0, r, c, locale === 'vi-VN' ? String(v).replace('.', ',') : String(v))),
  );
  return b;
}
const plain = (col, group = 'none') => ({ col, group });
const value = (col, fn = 'SUM', share = 'none') => ({ col, fn, share });
const settings = (b, changes = {}) => ({
  source: {
    sheet: b.listSheets()[0].name,
    range: { startRow: 0, startCol: 0, endRow: ROWS.length, endCol: TITLES.length - 1 },
    grows: false,
    ...changes.source,
  },
  rows: [plain(KHO)],
  cols: [],
  values: [value(TIEN)],
  filters: [],
  sortBy: -1,
  sortDescending: false,
  colsDescending: false,
  rowTotals: 1,
  colTotals: 1,
  ...Object.fromEntries(Object.entries(changes).filter(([key]) => key !== 'source')),
});
const workbookOf = (b) => ({
  sheets: b.listSheets().map((s) => s.name),
  tables: b.listTables(),
  dataAt: (sheet, row, startCol) => ({ ...b.getCurrentRegion(sheet, row, startCol), startRow: row }),
});
/** Values of the sheet around the formula at A1. */
function result(b, sheet) {
  const area = b.getFormulaArea(sheet, 0, 0);
  return Array.from({ length: area.endRow + 1 }, (_, r) =>
    Array.from({ length: area.endCol + 1 }, (_, c) => b.getCellSnapshot(sheet, r, c).rawValue),
  );
}
/** Puts the pivot on its own sheet, checks that its settings can be read back, and returns the values. */
function calculate(b, spec) {
  const locale = b.getLocale();
  const sheet = b.addSheet();
  b.setCellInput(sheet, 0, 0, `=${localize(writePivot(spec, locale), locale)}`);
  assert.deepEqual(readPivot(b.getCellSnapshot(sheet, 0, 0).formula, locale, workbookOf(b)), spec);
  return result(b, sheet);
}

/** `rows` in the order of the engine, which puts the full-width name of blanks last. */
const inOrder = (locale, rows) =>
  locale === 'zh-CN' ? [...rows.filter((r) => r[0] !== WORDS[locale].blank), ...rows.filter((r) => r[0] === WORDS[locale].blank)] : rows;

const close = (actual, expected) => {
  assert.equal(actual.length, expected.length, JSON.stringify(actual));
  expected.forEach((row, r) =>
    row.forEach((want, c) => {
      const got = actual[r][c];
      const same = typeof want === 'number' && typeof got === 'number' ? Math.abs(got - want) < 1e-9 : got === want;
      assert.ok(same, `row ${r}, column ${c}: ${JSON.stringify(got)} instead of ${JSON.stringify(want)}`);
    }),
  );
};

test('one value by one field, with blank keys, in all languages', async () => {
  for (const locale of LOCALES) {
    const w = WORDS[locale];
    const b = await open(locale);
    close(calculate(b, settings(b)), [
      ['Kho', `${w.sum}Tiền`],
      ...inOrder(locale, [[w.blank, 70], ['Bắc', 1310], ['Nam', 2430]]),
      [w.total, 3810],
    ]);
    b.dispose();
  }
});

test('several values with their own summaries, and subtotals', async () => {
  for (const locale of LOCALES) {
    const w = WORDS[locale];
    const b = await open(locale);
    const spec = settings(b, {
      rows: [plain(KHO), plain(HANG)],
      values: [value(TIEN), value(SL, 'AVERAGE'), value(TIEN, 'COUNTA')],
      rowTotals: 2,
    });
    const got = calculate(b, spec);
    close(got.slice(0, 1), [['Kho', 'Hàng', `${w.sum}Tiền`, `${w.average}SL`, `${w.count}Tiền`]]);
    close(got.slice(1, -1), inOrder(locale, [
      [w.blank, 'Vít', 70, 1, 1],
      [w.blank, '', 70, 1, 1],
      ['Bắc', 'Đinh', 1010, 3, 2],
      ['Bắc', 'Ốc', 300, '#DIV/0!', 1],
      ['Bắc', '', 1310, 3, 3],
      ['Nam', 'Vít', 30, 2, 1],
      ['Nam', 'Đinh', 2000, 4, 1],
      ['Nam', 'Ốc', 400, 6, 1],
      ['Nam', '', 2430, 4, 3],
    ]));
    close(got.slice(-1), [[w.grand, '', 3810, 19 / 6, 7]]);
    b.dispose();
  }
});

test('every summary gives what it says', async () => {
  const b = await open('vi-VN');
  const north = { TIEN: [1000.5, 300, 9.5], SL: [3, 3] };
  const expected = {
    SUM: 6, COUNTA: 2, COUNT: 2, AVERAGE: 3, MAX: 3, MIN: 3, PRODUCT: 9, MEDIAN: 3, DISTINCT: 1,
  };
  assert.equal(north.SL.length, expected.COUNT);
  const got = calculate(b, settings(b, { values: Object.keys(expected).map((fn) => value(SL, fn)) }));
  assert.deepEqual(got[2], ['Bắc', ...Object.values(expected)]);
  // The same summary for every value is written without a list of functions.
  close(calculate(b, settings(b, { values: [value(TIEN), value(SL)] })).slice(1, 3), [['(trống)', 70, 1], ['Bắc', 1310, 6]]);
  b.dispose();
});

test('dates group by length of time and stand in the order of time across years', async () => {
  for (const locale of LOCALES) {
    const b = await open(locale);
    const { blank, total } = WORDS[locale];
    const keys = (group) => calculate(b, settings(b, { rows: [plain(NGAY, group)] })).slice(1, -1).map(([key]) => key);
    assert.deepEqual(keys('year'), [2024, 2025, blank]);
    // Parentheses come before digits in a list of texts.
    assert.deepEqual(new Set(keys('quarter')), new Set(['2024-Q4', '2025-Q1', '2025-Q4', blank]));
    assert.deepEqual(keys('quarter').filter((k) => k !== blank), ['2024-Q4', '2025-Q1', '2025-Q4']);
    assert.deepEqual(keys('month'), [serial(2024, 11, 1), serial(2025, 1, 1), serial(2025, 2, 1), serial(2025, 11, 1), blank]);
    assert.equal(keys('day').length, 7);
    // Months under their years, and a time of day that does not split a day.
    b.setCellInput(0, 1, NGAY, locale === 'vi-VN' ? String(serial(2024, 11, 28) + 0.5).replace('.', ',') : String(serial(2024, 11, 28) + 0.5));
    assert.equal(keys('day').length, 6);
    const nested = calculate(b, settings(b, { rows: [plain(NGAY, 'year'), plain(NGAY, 'month')], rowTotals: 1 }));
    assert.deepEqual(nested.slice(1, 3), [[2024, serial(2024, 11, 1), 1010], [2025, serial(2025, 1, 1), 300]]);
    assert.equal(nested[0][1], `Ngày${WORDS[locale].month}`);
    assert.equal(nested.at(-1)[0], total);
    // A text among the dates stays a group of its own.
    b.setCellInput(0, 1, NGAY, 'chưa rõ');
    assert.ok(keys('month').includes('chưa rõ'));
    b.dispose();
  }
});

test('three row fields and two column fields add up to the data', async () => {
  const b = await open('vi-VN');
  const spec = settings(b, {
    rows: [plain(KHO), plain(HANG), plain(NGAY, 'year')],
    cols: [plain(NGAY, 'year'), plain(NGAY, 'quarter')],
    values: [value(TIEN), value(SL, 'COUNT')],
    rowTotals: 2,
    colTotals: 2,
  });
  const got = calculate(b, spec);
  assert.deepEqual(got[0].slice(0, 4), ['', '', '', 'Ngày (năm) / Ngày (quý)']);
  // A group is named over the first of its values.
  assert.deepEqual(got[1].slice(3, 7), [2024, '', 2024, '']);
  assert.deepEqual(got[2].slice(3, 7), ['2024-Q4', '', '', '']);
  assert.deepEqual(got[3].slice(0, 5), ['Kho', 'Hàng', 'Ngày (năm)', 'Tổng: Tiền', 'Đếm số: SL']);
  assert.deepEqual(got.at(-1).slice(-2), [3810, 6]);
  assert.equal(got.at(-1)[0], 'Tổng Cuối');
  const leaves = got.slice(4).filter((row) => row[1] !== '' && row[2] !== '');
  assert.ok(Math.abs(leaves.reduce((sum, row) => sum + row.at(-2), 0) - 3810) < 1e-9);
  b.dispose();
});

test('one value over columns names itself and its fields', async () => {
  const b = await open('en-US');
  close(calculate(b, settings(b, { cols: [plain(HANG)] })), [
    ['Sum: Tiền', 'Hàng', '', '', ''],
    ['Kho', 'Vít', 'Đinh', 'Ốc', 'Total'],
    ['(blank)', 70, '', '', 70],
    ['Bắc', '', 1010, 300, 1310],
    ['Nam', 30, 2000, 400, 2430],
    ['Total', 100, 3010, 700, 3810],
  ]);
  close(calculate(b, settings(b, { cols: [plain(HANG)], rowTotals: 0, colTotals: 0, colsDescending: true })), [
    ['Sum: Tiền', 'Hàng', '', ''],
    ['Kho', 'Ốc', 'Đinh', 'Vít'],
    ['(blank)', '', '', 70],
    ['Bắc', 300, 1010, ''],
    ['Nam', 400, 2000, 30],
  ]);
  b.dispose();
});

test('parts of the grand total, of the row and of the column', async () => {
  const b = await open('vi-VN');
  const at = (share, fn = 'SUM', cols = [plain(HANG)]) => calculate(b, settings(b, { cols, values: [value(TIEN, fn, share)] }));
  const north = (table) => table.find((row) => row[0] === 'Bắc').slice(1);
  close([north(at('grand'))], [['', 1010 / 3810, 300 / 3810, 1310 / 3810]]);
  close([north(at('row'))], [['', 1010 / 1310, 300 / 1310, 1]]);
  close([north(at('col'))], [['', 1010 / 3010, 300 / 700, 1310 / 3810]]);
  close([north(at('col', 'COUNTA'))], [['', 2 / 3, 1 / 2, 3 / 7]]);
  close([north(at('grand', 'SUM', []))], [[1310 / 3810]]);
  close([north(at('grand', 'COUNT', []))], [[3 / 7]]);
  const both = calculate(b, settings(b, { values: [value(TIEN), value(TIEN, 'SUM', 'grand')] }));
  assert.deepEqual(both[0], ['Kho', 'Tổng: Tiền', 'Tổng (% tổng cuối): Tiền']);
  close([both.at(-1)], [['Tổng', 3810, 1]]);
  b.dispose();
});

test('filters keep or leave out values, blanks and dates included', async () => {
  for (const locale of LOCALES) {
    const { blank, total } = WORDS[locale];
    const b = await open(locale);
    const run = (...filters) => calculate(b, settings(b, { filters })).slice(1).sort((x, y) => x[1] - y[1]);
    close(run({ field: plain(KHO), keep: true, values: ['Bắc', blank] }), [[blank, 70], ['Bắc', 1310], [total, 1380]]);
    close(run({ field: plain(KHO), keep: false, values: [blank] }), [['Bắc', 1310], ['Nam', 2430], [total, 3740]]);
    close(
      run({ field: plain(NGAY, 'year'), keep: true, values: [2025] }, { field: plain(TIEN), keep: false, values: [2000, 1000.5] }),
      [[blank, 70], ['Bắc', 300], ['Nam', 400], [total, 770]],
    );
    // Not a pattern: only a value with an asterisk is meant.
    b.setCellInput(0, 1, KHO, 'B*"c');
    close(run({ field: plain(KHO), keep: true, values: ['B*"c'] }), [['B*"c', 1000.5], [total, 1000.5]]);
    const nothing = calculate(b, settings(b, { filters: [{ field: plain(KHO), keep: true, values: ['Tây'] }] }));
    assert.equal(nothing[1][0], '#CALC!');
    b.dispose();
  }
});

test('sorts by a label or a value and keeps the first groups', async () => {
  const b = await open('vi-VN');
  const names = (changes) => calculate(b, settings(b, changes)).slice(1, -1).map(([key]) => key);
  assert.deepEqual(names({ sortDescending: true }), ['Nam', 'Bắc', '(trống)']);
  assert.deepEqual(names({ sortBy: 0 }), ['(trống)', 'Bắc', 'Nam']);
  assert.deepEqual(names({ sortBy: 1, sortDescending: true, values: [value(TIEN), value(SL, 'AVERAGE')] }), ['Nam', 'Bắc', '(trống)']);
  const two = [plain(KHO), plain(HANG)];
  const inside = calculate(b, settings(b, { rows: two, sortBy: 0, sortDescending: true })).slice(1, -1);
  assert.deepEqual(inside.map((row) => row[1]), ['Đinh', 'Ốc', 'Vít', 'Đinh', 'Ốc', 'Vít']);
  const reversed = calculate(b, settings(b, { rows: two, sortDescending: true })).slice(1, -1);
  assert.deepEqual(reversed.map((row) => row[0]), ['Nam', 'Nam', 'Nam', 'Bắc', 'Bắc', '(trống)']);

  const top = (count, lowest, extra = {}) => calculate(b, settings(b, { top: { count, by: 0, lowest }, sortBy: 0, sortDescending: true, ...extra })).slice(1);
  close(top(2, false), [['Nam', 2430], ['Bắc', 1310], ['Tổng', 3740]]);
  close(top(1, true), [['(trống)', 70], ['Tổng', 70]]);
  close(top(50, false), [['Nam', 2430], ['Bắc', 1310], ['(trống)', 70], ['Tổng', 3810]]);
  close(top(1, false, { filters: [{ field: plain(HANG), keep: true, values: ['Ốc', 'Vít'] }] }), [['Nam', 430], ['Tổng', 430]]);
  const pivoted = top(1, false, { cols: [plain(HANG)] });
  assert.deepEqual(pivoted.at(-1), ['Tổng', 30, 2000, 400, 2430]);
  b.dispose();
});

test('rows added below are counted when asked for', async () => {
  for (const locale of LOCALES) {
    const b = await open(locale);
    const spec = settings(b, { source: { grows: true }, cols: [plain(NGAY, 'month')] });
    calculate(b, spec);
    const sheet = b.listSheets().length - 1;
    const added = ['Tây', 'Ốc', serial(2026, 1, 2), 5, 1];
    added.forEach((v, c) => b.setCellInput(0, ROWS.length + 1, c, String(v)));
    let now = result(b, sheet);
    assert.deepEqual(now[1].slice(-3, -1), [serial(2026, 1, 1), WORDS[locale].blank]);
    assert.equal(now.at(-1).at(-1), 3815);
    // Its last row may be blank in some columns, and rows above the data move it down.
    b.setCellInput(0, ROWS.length + 2, TIEN, '1');
    b.insertRows(0, 0, 3);
    now = result(b, sheet);
    assert.equal(now.at(-1).at(-1), 3816);
    const again = readPivot(b.getCellSnapshot(sheet, 0, 0).formula, locale, workbookOf(b));
    assert.equal(again.source.range.startRow, 3);
    assert.equal(again.source.range.endRow, ROWS.length + 5);
    b.dispose();
  }
});

test('a range follows inserted columns, inserted rows and a renamed sheet', async () => {
  const b = await open('vi-VN');
  calculate(b, settings(b, { rows: [plain(KHO)], filters: [{ field: plain(HANG), keep: true, values: ['Đinh'] }] }));
  const before = result(b, 1);
  b.insertCols(0, 2, 1);
  b.insertRows(0, 3, 1);
  b.renameSheet(0, 'Bán.hàng-2025');
  b.setCellInput(0, 3, 0, 'Nam');
  b.setCellInput(0, 3, 1, 'Đinh');
  b.setCellInput(0, 3, 4, '100');
  const after = result(b, 1);
  assert.equal(after.at(-1)[1], before.at(-1)[1] + 100);
  const spec = readPivot(b.getCellSnapshot(1, 0, 0).formula, 'vi-VN', workbookOf(b));
  assert.equal(spec.source.sheet, 'Bán.hàng-2025');
  assert.deepEqual(spec.values, [value(4)]);
  b.dispose();
});

test('a table is referred to by name, whatever its columns are called', async () => {
  const titles = ['Kho #1', "Tiền [k]'s", 'Ngày, giờ'];
  const rows = [['Bắc', 5, 45000], ['Nam', 7.5, 45400], ['Bắc', 1, 45800]];
  for (const locale of LOCALES) {
    const b = new WasmBackendAdapter({ localeId: locale, wasmModule: await binding });
    await b.init();
    await b.loadBytes(tableXlsx([titles, ...rows], { totals: ['Sum', 13.5, ''] }));
    const [table] = b.listTables();
    assert.deepEqual(table, { name: 'Bang1', sheet: 0, range: { startRow: 0, startCol: 0, endRow: 3, endCol: 2 }, columns: titles });
    const source = { sheet: 'Data', range: table.range, grows: false, table: { name: table.name, columns: table.columns } };
    const { sum, total } = WORDS[locale];
    const spec = { ...settings(b), source, values: [value(1)] };
    const expected = [['Kho #1', `${sum}Tiền [k]'s`], ['Bắc', 6], ['Nam', 7.5], [total, 13.5]];
    close(calculate(b, spec), expected);
    calculate(b, { ...spec, rows: [plain(2, 'quarter')], cols: [plain(0)] });
    // Rows that join the table are counted.
    b.insertRows(0, 2, 1);
    ['Nam', '100', '45000'].forEach((text, c) => b.setCellInput(0, 2, c, text));
    assert.equal(result(b, 1).at(-1)[1], 113.5);
    assert.match(b.getCellSnapshot(1, 0, 0).formula, /Bang1\[Kho '#1\]/);
    b.dispose();
  }
});

function unzip(bytes, wanted) {
  const zip = Buffer.from(bytes);
  for (let at = zip.indexOf('PK\x01\x02', 0, 'latin1'); at >= 0; at = zip.indexOf('PK\x01\x02', at + 4, 'latin1')) {
    const nameLength = zip.readUInt16LE(at + 28);
    if (zip.toString('utf8', at + 46, at + 46 + nameLength) !== wanted) continue;
    const head = zip.readUInt32LE(at + 42);
    const start = head + 30 + zip.readUInt16LE(head + 26) + zip.readUInt16LE(head + 28);
    const data = zip.subarray(start, start + zip.readUInt32LE(at + 20));
    return (zip.readUInt16LE(at + 10) === 0 ? data : inflateRawSync(data)).toString('utf8');
  }
  throw new Error(`${wanted} is not in the file`);
}

const EVERYTHING = {
  rows: [plain(KHO), plain(HANG), plain(NGAY, 'month')],
  cols: [plain(NGAY, 'year'), plain(NGAY, 'quarter')],
  values: [value(TIEN), value(HANG, 'DISTINCT'), value(TIEN, 'COUNTA', 'row')],
  sortBy: 1,
  sortDescending: true,
  colsDescending: true,
  rowTotals: 2,
  colTotals: 2,
  top: { count: 2, by: 1, lowest: false },
};

test('survives .xlsx with the names Excel uses in files, and reads back in every language', async () => {
  for (const locale of LOCALES) {
    const b = await open(locale);
    const filters = [
      { field: plain(HANG), keep: false, values: ['x & "y"', WORDS[locale].blank] },
      { field: plain(TIEN), keep: false, values: [-1.5, true] },
    ];
    const specs = [
      settings(b, { ...EVERYTHING, filters, source: { grows: true } }),
      settings(b, { rows: [plain(KHO), plain(HANG)], values: [value(TIEN), value(SL, 'MEDIAN'), value(TIEN, 'SUM', 'grand')], rowTotals: 2 }),
    ];
    const values = specs.map((spec) => calculate(b, spec));
    const file = await b.saveXlsx();
    const xml = unzip(file, 'xl/worksheets/sheet2.xml');
    for (const name of ['_xlfn.LET(_xlpm.n,', '_xlfn.TRIMRANGE(', '_xlfn.PIVOTBY(', '_xlfn.VSTACK(_xlfn.HSTACK(_xleta.SUM,_xlfn.LAMBDA(_xlpm.x,', '_xlfn.UNIQUE(_xlpm.x)', '_xlfn.TAKE(', '_xlfn.XMATCH(', '_xlfn.EXPAND(', '_xlfn.CHOOSEROWS(_xlpm.p,']) {
      assert.ok(xml.includes(name), `${name} in ${/<f[^>]*>([^<]*)/.exec(xml)?.[1]}`);
    }
    assert.ok(unzip(file, 'xl/worksheets/sheet3.xml').includes('_xlfn.HSTACK(_xleta.SUM,_xleta.MEDIAN,_xleta.PERCENTOF)'));
    for (const reader of LOCALES) {
      const again = new WasmBackendAdapter({ localeId: reader, wasmModule: await binding });
      await again.init();
      await again.loadBytes(file.slice());
      specs.forEach((spec, i) => {
        assert.deepEqual(readPivot(again.getCellSnapshot(i + 1, 0, 0).formula, reader, workbookOf(again)), spec);
        close(result(again, i + 1), values[i]);
      });
      again.dispose();
    }
    b.dispose();
  }
});

test('reads the pivot tables of the first version of the command', async () => {
  const b = await open('vi-VN');
  const at = (col) => `'Dữ ''liệu'' gốc'!$${'ABCDE'[col]}$1:$${'ABCDE'[col]}$8`;
  const key = (col) => `IF(${at(col)}="";"(trống)";${at(col)})`;
  const sheet = b.addSheet();
  const read = (formula) => {
    b.setCellInput(sheet, 0, 0, formula);
    return readPivot(b.getCellSnapshot(sheet, 0, 0).formula, 'vi-VN', workbookOf(b));
  };
  assert.deepEqual(read(`=GROUPBY(HSTACK(${key(KHO)};${key(HANG)});${at(TIEN)};AVERAGE;3;2)`), settings(b, { rows: [plain(KHO), plain(HANG)], values: [value(TIEN, 'AVERAGE')], rowTotals: 2 }));
  assert.deepEqual(read(`=PIVOTBY(${key(KHO)};${key(HANG)};${at(SL)};SUM;3;1)`), settings(b, { cols: [plain(HANG)], values: [value(SL)] }));
  b.dispose();
});

test('does not take a formula of someone else for its own', async () => {
  const b = await open('en-US', 'Data');
  const sheet = b.addSheet();
  const own = writePivot(settings(b, { filters: [{ field: plain(HANG), keep: true, values: ['Ốc'] }] }), 'en-US');
  const others = [
    'GROUPBY(Data!$A$2:$A$8,Data!$D$2:$D$8,SUM)',
    'GROUPBY(IF(Data!$A$2:$A$8="","-",Data!$A$2:$A$8),Data!$D$2:$D$8,SUM,0,1)',
    'PIVOTBY(Data!$A$2:$A$8,Data!$B$2:$B$8,Data!$D$2:$D$8,SUM,0,1)',
    'LET(p,GROUPBY(Data!$A$2:$A$8,Data!$D$2:$D$8,LAMBDA(v,SUM(v))),p)',
    'SUM(Data!$D$2:$D$8)',
    own.replace('D$8,SUM', 'D$8,STDEV.S'),
    own.replace('{', 'HSTACK(').replace('}', ')'),
    own.replace(/0,1,,/, '0,1,,1*'),
    `${own}&""`,
    `SORT(${own})`,
    own.replaceAll('$A$2:$A$8', '$A$3:$A$8'),
    own.replaceAll("'Data'!$B", "'Other'!$B"),
  ];
  b.addSheet('Other');
  for (const formula of others) {
    b.setCellInput(sheet, 0, 0, `=${formula}`);
    const shown = b.getCellSnapshot(sheet, 0, 0).formula;
    assert.ok(shown, formula);
    assert.equal(readPivot(shown, 'en-US', workbookOf(b)), null, formula);
  }
  b.dispose();
});

test('knows when a formula is too long for Excel', async () => {
  const b = await open('en-US');
  const words = (count) => Array.from({ length: count }, (_, i) => `value number ${i}`);
  const filtered = (count) => writePivot(settings(b, { filters: [{ field: plain(HANG), keep: true, values: words(count) }] }), 'en-US');
  assert.equal(isTooLong(filtered(100)), false);
  assert.equal(isTooLong(filtered(600)), true);
  assert.deepEqual(
    b.evaluate(0, listKeys(settings(b).source, plain(KHO), 'en-US'), 10),
    [['(blank)'], ['Bắc'], ['Nam']],
  );
  b.dispose();
});
