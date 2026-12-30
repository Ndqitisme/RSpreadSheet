/**
 * `WasmBackendAdapter` on the real engine. Each edit is checked where a user would notice it:
 * in the cell, in the drawn frame, and in the `.xlsx` after saving and opening it again.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import {
  OLE2_XLS_MAGIC,
  Rsf1OverlayKind,
  WasmBackendAdapter,
  decodeRsf1Frame,
  parseClipboardData,
  serializeClipboardData,
} from '../../core/dist/index.js';
import { PluginRegistry } from '../../plugin-sdk/dist/index.js';
import { loadWasmModule } from '../dist/index.js';

const range = (startRow, startCol, endRow = startRow, endCol = startCol) => ({
  startRow,
  startCol,
  endRow,
  endCol,
});

async function open(options = {}) {
  const book = new WasmBackendAdapter({ wasmModule: loadWasmModule, ...options });
  await book.init();
  return book;
}

function fill(book, rows, sheet = 0) {
  rows.forEach((row, r) => row.forEach((v, c) => v !== '' && book.setCellInput(sheet, r, c, v)));
}

async function reopen(book) {
  const again = await open({ localeId: book.getLocale() });
  await again.loadBytes(await book.saveXlsx());
  return again;
}

const show = (book, row, col, sheet = 0) => book.getCellSnapshot(sheet, row, col).displayText;
const column = (book, col, rows, sheet = 0) =>
  Array.from({ length: rows }, (_, r) => show(book, r, col, sheet));

function draw(book, { x = 0, y = 0, w = 1200, h = 600, sheet = 0 } = {}) {
  // Copied: the frame lives in WASM memory and later calls overwrite it.
  const frame = decodeRsf1Frame(book.renderViewportFrame(sheet, x, y, w, h, 1).slice(), {
    strictFlags: true,
    eagerValidate: true,
  });
  const cells = Array.from({ length: frame.header.cellCount }, (_, i) => frame.getCell(i));
  const overlays = Array.from({ length: frame.header.overlayCount }, (_, i) => frame.getOverlay(i));
  return {
    frame,
    cells,
    overlays,
    texts: cells.map((c) => c.text).filter(Boolean),
    find: (text) => cells.find((c) => c.text === text),
  };
}

test('formatting is drawn, survives saving, and is undone in one step', async () => {
  const book = await open();
  fill(book, [['Tiêu đề', '1234,5']]);
  book.setRangeStyle(0, range(0, 0, 0, 1), {
    bold: true,
    italic: true,
    bgColor: '#FFE699',
    fgColor: '#C00000',
    hAlign: 'center',
    fontFamily: 'Times New Roman',
    fontSizePt: 18,
    wrap: true,
    borders: { bottom: { style: 'medium', color: '#0000FF' } },
  });
  book.setRangeStyle(0, range(0, 1), { numberFormat: 'number' });

  const again = await reopen(book);
  for (const b of [book, again]) {
    const { style } = b.getCellSnapshot(0, 0, 0);
    assert.equal(style.bold, true);
    assert.equal(style.italic, true);
    assert.equal(style.wrap, true);
    assert.equal(style.bgColor.toUpperCase(), '#FFE699');
    assert.equal(style.fgColor.toUpperCase(), '#C00000');
    assert.equal(style.hAlign, 'center');
    assert.equal(style.fontFamily, 'Times New Roman');
    assert.equal(style.fontSizePt, 18);
    assert.equal(style.borders.bottom.style, 'medium');
    assert.equal(show(b, 0, 1), '1.234,50');

    const { find, overlays } = draw(b);
    const cell = find('Tiêu đề');
    assert.equal(cell.bgArgb >>> 0, 0xffffe699);
    assert.equal(cell.fgArgb >>> 0, 0xffc00000);
    const font = overlays.find((o) => o.kind === Rsf1OverlayKind.CellFont);
    assert.equal(font.colorArgb, 1800, 'the size must reach the renderer');
    assert.ok(b.getRowHeightPx(0, 0) > b.getSheetMetrics(0).defaultRowHeightPx);
  }

  book.undo();
  assert.equal(show(book, 0, 1), '1234,5');
  book.undo();
  assert.deepEqual(book.getCellSnapshot(0, 0, 0).style, {});
  assert.equal(show(book, 0, 0), 'Tiêu đề');
});

test('merge, freeze, sizes and notes are drawn and survive saving', async () => {
  const book = await open();
  fill(book, [['Gộp', '', 'C'], ['a', 'b', 'c']]);
  assert.equal(book.mergeRange(0, range(0, 0, 0, 1)), true);
  assert.equal(book.mergeRange(0, range(0, 1, 1, 1)), false, 'overlaps the first merge');
  book.setFreezePanes(0, 1, 1);
  book.setColWidth(0, 2, 260);
  book.setRowHeight(0, 1, 64);
  book.setCellComment(0, 1, 2, 'Kiểm lại');

  for (const b of [book, await reopen(book)]) {
    assert.deepEqual(b.listMergedRegions(0), [range(0, 0, 0, 1)]);
    assert.deepEqual(b.getMergedRegionAt(0, 0, 1), range(0, 0, 0, 1));
    const m = b.getSheetMetrics(0);
    assert.deepEqual([m.frozenRows, m.frozenCols], [1, 1]);
    assert.equal(b.getColWidthPx(0, 2), 260);
    assert.equal(b.getRowHeightPx(0, 1), 64);
    assert.equal(b.getCellSnapshot(0, 1, 2).comment, 'Kiểm lại');

    // Hit testing and drawing must agree, or clicks land on the wrong cell.
    const { find } = draw(b);
    const c = find('c');
    assert.equal(c.xPx, m.rowHeaderWidthPx + b.getColOffsetPx(0, 2));
    assert.equal(c.yPx, m.colHeaderHeightPx + b.getRowOffsetPx(0, 1));
    assert.equal(b.colAtContentX(0, b.getColOffsetPx(0, 2) + 5).col, 2);
    assert.equal(b.rowAtContentY(0, b.getRowOffsetPx(0, 1) + 5).row, 1);
  }
  assert.equal(book.unmergeRange(0, range(0, 0)), true);
  assert.deepEqual(book.listMergedRegions(0), []);
});

test('a resize drag records one undo step', async () => {
  const book = await open();
  const before = book.getColWidthPx(0, 1);
  for (let w = 130; w <= 300; w += 10) book.previewColWidth(0, 1, w);
  assert.equal(book.getColWidthPx(0, 1), 300);
  book.setColWidth(0, 1, 300);
  assert.equal(book.undo(), true);
  assert.equal(book.getColWidthPx(0, 1), before);
  assert.equal(book.undo(), false);
});

test('sort follows the locale, keeps blanks last, carries styles and formulas, and is undoable', async () => {
  const book = await open();
  fill(book, [
    ['Tên', 'SL', 'x2'],
    ['Ổi', '10', '=B2*2'],
    ['Ấm', '9', '=B3*2'],
    ['', '100', '=B4*2'],
    ['An', '-5', '=B5*2'],
  ]);
  book.setRangeStyle(0, range(1, 0), { bold: true });
  book.setAutoFilterRange(0, range(0, 0, 4, 2));

  book.sortColumn(0, 0, 'asc');
  assert.deepEqual(column(book, 0, 5), ['Tên', 'An', 'Ấm', 'Ổi', '']);
  assert.deepEqual(column(book, 2, 5), ['x2', '-10', '18', '20', '200']);
  assert.equal(book.getCellSnapshot(0, 3, 0).style.bold, true, 'the style follows its row');
  assert.equal(book.getColumnSortOrder(0, 0), 'asc');
  book.sortColumn(0, 1, 'desc');
  assert.deepEqual(column(book, 1, 5), ['SL', '100', '10', '9', '-5']);
  assert.deepEqual(column(await reopen(book), 1, 5), ['SL', '100', '10', '9', '-5']);

  book.undo();
  book.undo();
  assert.deepEqual(column(book, 0, 5), ['Tên', 'Ổi', 'Ấm', '', 'An']);
});

test('sorting across merged cells is refused and changes nothing', async () => {
  const book = await open();
  fill(book, [['H'], ['2'], ['1'], ['0']]);
  book.mergeRange(0, range(1, 0, 2, 0));
  assert.deepEqual(column(book, 0, 4), ['H', '2', '', '0']);
  assert.throws(() => book.sortColumn(0, 0, 'asc'), { code: 'WASM_SORT_MERGED_CELLS' });
  assert.deepEqual(column(book, 0, 4), ['H', '2', '', '0']);
});

test('filter hides rows on screen, in the layout and in the saved file', async () => {
  const book = await open();
  fill(book, [['Kho'], ['A'], ['B'], ['A'], ['C']]);
  book.setAutoFilterRange(0, range(0, 0, 4, 0));
  assert.deepEqual(
    book.getColumnDistinctValues(0, 0).map((v) => [v.displayText, v.count, v.selected]),
    [['A', 2, true], ['B', 1, true], ['C', 1, true]],
  );
  book.applyColumnFilter(0, 0, new Set(['A']));
  for (const b of [book, await reopen(book)]) {
    assert.deepEqual([1, 2, 3, 4].map((r) => b.isRowHidden(0, r)), [false, true, false, true]);
    assert.equal(b.isColumnFiltered(0, 0), true);
    const { texts } = draw(b);
    assert.ok(!texts.includes('B') || texts.filter((t) => t === 'B').length === 1, 'only the header B');
  }
  assert.deepEqual(book.findMatches(0, 'B'), [], 'search skips hidden rows');
  book.applyColumnFilter(0, 0, null);
  assert.equal(book.isRowHidden(0, 2), false);
});

test('find and replace leaves formulas alone and undoes as one step', async () => {
  const book = await open();
  fill(book, [['Bút bi', 'BÚT chì'], ['=A1&"!"', 'giấy']]);
  assert.equal(book.findMatches(0, 'bút').length, 3);
  assert.equal(book.findMatches(0, 'BÚT', true).length, 1);
  assert.equal(book.replaceMatches(0, 'bút', 'Mực', true), 2);
  assert.deepEqual([show(book, 0, 0), show(book, 0, 1), show(book, 1, 0)], ['Mực bi', 'Mực chì', 'Mực bi!']);
  assert.ok(draw(book).find('Mực chì'));
  book.undo();
  assert.equal(show(book, 0, 1), 'BÚT chì');
});

test('fill and paste shift relative references; cut keeps them', async () => {
  const book = await open();
  fill(book, [['1', '10', '=A1+$B$1'], ['2'], ['3']]);
  book.setRangeStyle(0, range(0, 2), { numberFormat: 'currency' });
  book.fillRange(0, range(0, 2), range(0, 2, 2, 2));
  assert.deepEqual([1, 2].map((r) => book.getCellSnapshot(0, r, 2).formula), ['=A2+$B$1', '=A3+$B$1']);
  assert.match(show(book, 2, 2), /13.*₫/);

  const copied = serializeClipboardData(book.getClipboardBlock(0, range(0, 2, 1, 2)), {
    sheetLocale: 'vi-VN',
  });
  const parsed = parseClipboardData(copied);
  assert.deepEqual(parsed.sourceOrigin, { row: 0, col: 2 });
  book.applyParsedClipboard(0, 4, 3, parsed);
  assert.equal(book.getCellSnapshot(0, 4, 3).formula, '=B5+$B$1');
  assert.match(show(book, 5, 3), /₫/, 'the number format is pasted too');
  const { sourceOrigin: _dropped, ...moved } = parsed;
  book.applyParsedClipboard(0, 8, 3, moved);
  assert.equal(book.getCellSnapshot(0, 8, 3).formula, '=A1+$B$1');
  book.undo();
  assert.equal(show(book, 8, 3), '', 'one undo removes the whole paste');
});

test('pasted merges and text codes keep their shape', async () => {
  const book = await open();
  fill(book, [['x', 'y'], ['z', 't']]);
  book.mergeRange(0, range(0, 0, 0, 1));
  const parsed = parseClipboardData({
    html:
      '<table><tr><td rowspan="2">Nhóm</td><td style="mso-number-format:\'\\@\'">001</td></tr>' +
      '<tr><td>012345678901234567</td></tr></table>',
  });
  book.applyParsedClipboard(0, 0, 0, parsed);
  assert.deepEqual(book.listMergedRegions(0), [range(0, 0, 1, 0)]);
  assert.equal(show(book, 0, 1), '001');
  assert.equal(show(book, 1, 1), '012345678901234567');
});

test('copying whole columns stops at the last used row', async () => {
  const book = await open();
  fill(book, [['1'], ['2'], ['3']]);
  const { rowCount } = book.getSheetMetrics(0);
  assert.equal(book.getClipboardBlock(0, range(0, 0, rowCount - 1, 0)).rowCount, 3);
});

test('worksheets: names, order, undo and the active tab', async () => {
  const book = await open();
  const events = [];
  book.subscribeSheetChanges((e) => events.push(e.kind));
  const first = book.listSheets()[0].name;
  assert.equal(book.addSheet(), 1);
  assert.equal(book.addSheet(first), 2);
  assert.equal(new Set(book.listSheets().map((s) => s.name)).size, 3, 'names stay unique');
  assert.equal(book.getActiveSheetIndex(), 2);
  fill(book, [['5']], 1);
  book.setCellInput(0, 0, 0, `='${book.listSheets()[1].name}'!A1*2`);
  assert.equal(show(book, 0, 0), '10');
  book.renameSheet(1, 'Dữ liệu');
  assert.equal(book.getCellSnapshot(0, 0, 0).formula, "='Dữ liệu'!A1*2");
  assert.throws(() => book.renameSheet(1, 'a/b'));
  assert.throws(() => book.renameSheet(1, first));
  assert.equal(book.listSheets()[1].name, 'Dữ liệu');

  assert.equal(book.deleteSheet(0), true);
  assert.equal(book.listSheets()[book.getActiveSheetIndex()].name, `${first} (2)`);
  book.deleteSheet(0);
  assert.equal(book.deleteSheet(0), false, 'the last sheet stays');
  book.undo();
  assert.equal(book.listSheets().length, 2, 'undo brings the tab back');
  assert.ok(events.includes('add') && events.includes('rename') && events.includes('delete'));
  assert.equal(events.at(-1), 'load');
});

test('loading replaces everything, keeps the theme, and cannot be undone', async () => {
  const source = await open();
  source.renameSheet(0, 'Báo cáo');
  source.addSheet('Phụ lục');
  fill(source, [['Kho', 'SL'], ['K1', '50']], 1);
  const bytes = await source.saveXlsx();

  const book = await open();
  book.setThemeTokens(true, 0xff2b2724, 0xffede9e4, 0xff3b362f);
  book.addSheet();
  book.addSheet();
  book.setCellInput(2, 5, 5, 'cũ');
  await book.loadBytes(bytes);
  assert.deepEqual(book.listSheets().map((s) => s.name), ['Báo cáo', 'Phụ lục']);
  assert.equal(show(book, 1, 1, 1), '50');
  assert.equal(book.getActiveSheetIndex(), source.getActiveSheetIndex(), 'opens on the sheet the file was saved on');
  assert.equal(draw(book).cells[0].bgArgb >>> 0, 0xff2b2724, 'still dark');
  assert.equal(book.undo(), false);
  await assert.rejects(book.loadBytes(new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3])));
  assert.equal(show(book, 1, 1, 1), '50', 'a broken file leaves the workbook open');
});

test('.xls converted to text loads every sheet, keeps codes, and cannot be undone', async () => {
  const book = await open({
    xlsLazyLoader: async () => ({
      kind: 'sheets-tsv',
      sheets: [
        { name: 'Tổng hợp', tsv: 'A\tB\n1\t2' },
        { name: 'Chi tiết kho', tsv: 'Mã\tTồn\n0908123456\t99' },
        { name: 'Công nợ', tsv: 'KH\tDư\nKH02\t500' },
      ],
    }),
  });
  await book.loadBytes(new Uint8Array([...OLE2_XLS_MAGIC, 0xaa]));
  assert.deepEqual(book.listSheets().map((s) => s.name), ['Tổng hợp', 'Chi tiết kho', 'Công nợ']);
  assert.equal(show(book, 1, 0, 1), '0908123456');
  assert.equal(show(book, 1, 0, 2), 'KH02');
  assert.equal(book.undo(), false);
});

test('plugin functions calculate, recalculate, spill, and fail safely', async () => {
  const book = await open();
  const registry = new PluginRegistry();
  book.attachPluginRegistry(registry);
  fill(book, [['4', '=GIAVON(A1)'], ['', '=LOI()'], ['', '=BANG(2)']]);
  assert.equal(show(book, 0, 1), '#NAME?');
  let seen;
  registry.register({
    id: 'test.fn',
    name: 'Test',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      { name: 'GIAVON', summary: '', syntax: 'GIAVON(x)', parameters: [], evaluate: ([x], ctx) => ((seen = ctx), x * 3) },
      { name: 'LOI', summary: '', syntax: 'LOI()', parameters: [], evaluate: () => { throw new Error('hỏng'); } },
      { name: 'BANG', summary: '', syntax: 'BANG(n)', parameters: [], evaluate: ([n]) => Array.from({ length: n }, (_, i) => [i + 1, 'd']) },
    ],
  });
  book.attachPluginRegistry(registry);
  assert.equal(show(book, 0, 1), '12');
  assert.deepEqual([seen.row, seen.col, seen.localeId], [0, 1, 'vi-VN']);
  book.setCellInput(0, 0, 0, '5');
  assert.equal(show(book, 0, 1), '15');
  assert.equal(show(book, 1, 1), '#VALUE!');
  assert.deepEqual([show(book, 3, 1), show(book, 3, 2)], ['2', 'd']);
  registry.unregister('test.fn');
  book.attachPluginRegistry(registry);
  assert.equal(show(book, 0, 1), '#NAME?');
});

test('two users converge, see each other’s formatting, sheets and filters, and undo only their own edits', async () => {
  const [a, b] = [await open(), await open()];
  const sync = () => {
    const [toB, toA] = [a.collabExportDelta(b.collabStateVector()), b.collabExportDelta(a.collabStateVector())];
    b.collabImportDelta(toB);
    a.collabImportDelta(toA);
  };
  const tabs = [];
  b.subscribeSheetChanges((e) => tabs.push(e.sheets.map((s) => s.name)));
  fill(a, [['Tên', 'SL'], ['x', '1'], ['y', '2']]);
  sync();
  a.setRangeStyle(0, range(0, 0), { bold: true });
  a.addSheet('Chung');
  a.setAutoFilterRange(0, range(0, 0, 2, 1));
  b.setCellInput(0, 1, 1, '7');
  sync();
  for (const book of [a, b]) {
    assert.equal(show(book, 1, 1), '7');
    assert.equal(book.getCellSnapshot(0, 0, 0).style.bold, true);
    assert.deepEqual(book.getAutoFilterRange(0), range(0, 0, 2, 1));
    assert.equal(book.listSheets().at(-1).name, 'Chung');
  }
  assert.equal(b.getActiveSheetIndex(), 0, 'another user’s new sheet must not move the view');
  assert.ok(tabs.at(-1).includes('Chung'), 'the tab bar is told');
  assert.deepEqual(a.listSheets().map((s) => s.id), b.listSheets().map((s) => s.id));
  a.undo();
  sync();
  assert.equal(show(b, 1, 1), '7', 'undo by A must not remove B’s edit');
});

test('the grid keeps growing past the data and scrolls to it', async () => {
  const book = await open();
  assert.deepEqual(
    [book.getSheetMetrics(0).rowCount, book.getSheetMetrics(0).colCount],
    [1000, 26],
  );
  book.setCellInput(0, 4999, 120, 'xa');
  const m = book.getSheetMetrics(0);
  assert.ok(m.rowCount > 5000 && m.colCount > 121);
  const y = book.getRowOffsetPx(0, 4999);
  const x = book.getColOffsetPx(0, 120);
  assert.ok(draw(book, { x: x - 100, y: y - 100 }).texts.includes('xa'));
  assert.ok((await reopen(book)).getSheetMetrics(0).rowCount > 5000);
});

test('selection, peers and search results are drawn', async () => {
  const book = await open();
  fill(book, [['a', 'ba']]);
  book.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: range(0, 0, 2, 1),
    extraRanges: [range(4, 0)],
    copyRange: range(0, 0),
    isCut: false,
  });
  book.setPeerPresences([
    { peerId: 9, displayName: 'Lan', colorSlot: 3, activeSheetId: book.listSheets()[0].id, cursor: { row: 1, col: 1 } },
    { peerId: 10, displayName: 'Vắng', colorSlot: 4, activeSheetId: book.listSheets()[0].id },
  ]);
  book.setFindHighlights({ matches: book.findMatches(0, 'a'), currentIndex: 1 });
  const { overlays } = draw(book);
  const kinds = new Set(overlays.map((o) => o.kind));
  for (const kind of ['Selection', 'MarchingAnts', 'PeerPresence', 'FindMatch']) {
    const value = Rsf1OverlayKind[kind];
    if (value !== undefined) assert.ok(kinds.has(value), `${kind} overlay`);
  }
  assert.ok(overlays.some((o) => o.label === 'Lan'));
});

test('English workbooks read and show numbers and dates the English way', async () => {
  const book = await open({ localeId: 'en-US' });
  fill(book, [['1,234.5', '12/25/2026', '=A1*2']]);
  assert.equal(book.getCellSnapshot(0, 0, 0).rawValue, 1234.5);
  assert.equal(show(book, 0, 2), '2469');
  assert.match(show(book, 0, 1), /^12\/25\/2026$/);
  const again = await reopen(book);
  assert.equal(again.getCellSnapshot(0, 0, 0).editText, '1234.5');
  assert.match(show(again, 0, 1), /^12\/25\/2026$/);
});

test('print data matches the grid, including after 100 rows', async () => {
  const book = await open();
  book.setCellInput(0, 149, 2, 'cuối');
  book.setRangeStyle(0, range(149, 2), { bold: true });
  const page = book.getPrintSheetSnapshot(0, 'Sổ');
  assert.deepEqual([page.usedEndRow, page.usedEndCol], [149, 2]);
  assert.equal(page.rowHeightsPx.length, 150);
  const cell = page.getCell(149, 2);
  assert.deepEqual([cell.displayText, cell.style.bold], ['cuối', true]);
  assert.equal(page.getCell(0, 0).valueKind, 'empty');
});
