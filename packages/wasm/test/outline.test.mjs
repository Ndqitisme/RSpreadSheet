/** Row and column groups from the engine to the buttons beside the grid. Licensed under MIT OR Apache-2.0. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { installMiniDom, MiniEvent } from '../../core/test/_mini-dom.mjs';
import { WasmBackendAdapter } from '../../core/dist/index.js';
import { loadWasmModule } from '../dist/index.js';

const settle = () => new Promise((resolve) => setTimeout(resolve, 5));

async function grid(prepare, { attributes = {}, locale = 'en-US' } = {}) {
  const dom = installMiniDom();
  const book = new WasmBackendAdapter({ wasmModule: loadWasmModule, localeId: locale });
  await book.init();
  prepare(book);
  const el = dom.makeEl(book);
  for (const [name, value] of Object.entries({ locale, ...attributes })) el.setAttribute(name, value);
  el.connectedCallback();
  await settle();
  const frame = async () => {
    el.renderer.renderNow();
    await settle();
  };
  await frame();
  const root = el.shadowRoot;
  const strip = (axis) => root.querySelectorAll('.rs-outline').find((s) => s.getAttribute('data-axis') === axis);
  const buttons = (axis) => (strip(axis) ? strip(axis).querySelectorAll('button') : []);
  const labelled = (axis, label) => buttons(axis).find((b) => b.getAttribute('aria-label') === label);
  return { dom, book, el, root, frame, strip, buttons, labelled, stage: root.querySelector('.rs-canvas-stage') };
}

const px = (value) => Number.parseFloat(value);

/** Rows 2-4 and 6-7 in level 2, 5 and 8 their totals. */
function nested(book) {
  book.editOutline(0, [[1, 7]], [], 'group');
  book.editOutline(0, [[1, 3], [5, 6]], [], 'group');
}

test('a sheet without groups has no strips and no room for them', async () => {
  const g = await grid((book) => book.setCellInput(0, 0, 0, '1'));
  assert.equal(g.strip('row'), undefined);
  assert.equal(g.stage.style.margin, undefined);
  g.dom.restore();
});

test('buttons stand at the summary lines and brackets run to them', async () => {
  const g = await grid(nested);
  assert.equal(g.stage.style.margin, '0px 0 0 65px');
  assert.deepEqual(g.buttons('row').map((b) => b.textContent || b.getAttribute('aria-label')), [
    '1',
    '2',
    '3',
    'Hide detail of rows 2–4, level 2',
    'Hide detail of rows 6–7, level 2',
    'Hide detail of rows 2–8, level 1',
  ]);
  const { colHeaderHeightPx } = g.book.getSheetMetrics(0);
  const [, scrolling] = g.strip('row').querySelectorAll('.rs-outline-pane');
  assert.equal(px(scrolling.style.top), colHeaderHeightPx);
  // Row 5 is 30px high and starts at 120px; the button is 15px.
  const button = g.labelled('row', 'Hide detail of rows 2–4, level 2');
  assert.ok(Math.abs(px(button.style.top) - (120 + 15 - 7.5)) <= 0.5);
  assert.equal(px(button.style.left), 3 + 20);
  const bracket = scrolling.querySelectorAll('i').find((i) => i.style.left === '30px');
  assert.equal(px(bracket.style.top), 34);
  assert.ok(px(bracket.style.top) + px(bracket.style.height) > px(button.style.top));
  assert.equal(g.strip('col').hidden, true);
  g.dom.restore();
});

test('clicks shut and open groups in one Undo step each, and focus stays', async () => {
  const g = await grid(nested);
  const inner = g.labelled('row', 'Hide detail of rows 2–4, level 2');
  assert.equal(inner.getAttribute('aria-expanded'), 'true');
  inner.focus();
  inner.click();
  await g.frame();
  assert.deepEqual([1, 2, 3, 4].map((r) => g.book.isRowHidden(0, r)), [true, true, true, false]);
  const opened = g.labelled('row', 'Show detail of rows 2–4, level 2');
  assert.equal(opened.getAttribute('aria-expanded'), 'false');
  assert.equal(g.dom.focusState.active, opened);
  assert.equal(opened.tabIndex, 0);
  g.labelled('row', 'Hide detail of rows 2–8, level 1').click();
  await g.frame();
  assert.equal(g.buttons('row').length, 4, 'nothing of what lies inside a shut group');
  assert.equal(g.stage.style.margin, '0px 0 0 65px', 'the strip keeps its width');
  g.labelled('row', 'Show detail of rows 2–8, level 1').click();
  await g.frame();
  assert.ok(g.labelled('row', 'Show detail of rows 2–4, level 2'));
  g.book.undo();
  g.book.undo();
  g.book.undo();
  assert.equal(g.book.isRowHidden(0, 1), false);
  g.buttons('row')[0].click();
  await g.frame();
  assert.deepEqual([1, 7, 8].map((r) => g.book.isRowHidden(0, r)), [true, true, false]);
  g.buttons('row')[1].click();
  await g.frame();
  assert.deepEqual([1, 4, 6, 7].map((r) => g.book.isRowHidden(0, r)), [true, false, true, false]);
  g.dom.restore();
});

test('columns, frozen panes, scrolling and zoom', async () => {
  const g = await grid((book) => {
    book.editOutline(0, [], [[1, 2]], 'group');
    book.editOutline(0, [[1, 40]], [], 'group');
    book.setFreezePanes(0, 3, 0);
  });
  assert.equal(g.stage.style.margin, '45px 0 0 45px');
  assert.equal(px(g.strip('row').style.width), 45);
  assert.ok(g.labelled('col', 'Hide detail of columns B–C, level 1'));
  const [frozen, scrolling] = g.strip('row').querySelectorAll('.rs-outline-pane');
  assert.equal(px(frozen.style.height), 90);
  assert.equal(frozen.querySelectorAll('i').length, 1);
  assert.equal(scrolling.querySelectorAll('i').length, 1);

  // The group ends at row 41; its button comes into view with row 42.
  assert.equal(g.labelled('row', 'Hide detail of rows 2–41, level 1'), undefined);
  g.el.renderer.setViewport({ scrollY: 900, zoom: 1.5 });
  await g.frame();
  const button = g.labelled('row', 'Hide detail of rows 2–41, level 1');
  const { colHeaderHeightPx: header, frozenHeightPx } = g.book.getSheetMetrics(0);
  assert.equal(px(button.style.width) % 2, 1);
  const top = px(scrolling.style.top) + px(button.style.top) + px(button.style.height) / 2;
  const barTop = px(g.stage.style.margin);
  assert.ok(Math.abs(top - (barTop + (header + g.book.getRowOffsetPx(0, 41) + 15 - 900) * 1.5)) <= 0.5);
  assert.equal(px(scrolling.style.top), barTop + (header + frozenHeightPx) * 1.5);
  g.dom.restore();
});

test('the strip is walked with the arrow keys and left with Escape', async () => {
  const g = await grid(nested);
  const strip = g.strip('row');
  const press = (key) => strip.dispatchEvent(new MiniEvent('keydown', { key, target: g.dom.focusState.active }));
  const buttons = g.buttons('row');
  assert.deepEqual(buttons.map((b) => b.tabIndex), [0, -1, -1, -1, -1, -1]);
  buttons[0].focus();
  press('ArrowDown');
  assert.equal(g.dom.focusState.active, buttons[1]);
  press('End');
  assert.equal(g.dom.focusState.active, buttons[5]);
  press('Escape');
  assert.equal(g.dom.focusState.active.className, 'rs-cell-mirror');
  g.dom.restore();
});

test('read-only: the groups are shown but not changed', async () => {
  const g = await grid(nested, { attributes: { readonly: '' } });
  assert.ok(g.buttons('row').every((b) => b.disabled));
  g.buttons('row')[0].click();
  assert.equal(g.book.isRowHidden(0, 1), false);
  g.dom.restore();
});

test('keys and menu commands; the strips go when the last group does', async () => {
  const g = await grid(() => {}, { locale: 'vi-VN' });
  g.el.inputController.selectRange({ startRow: 2, startCol: 1, endRow: 4, endCol: 1 });
  const key = (name) =>
    g.el.inputController.handleKeyDown({ key: name, altKey: true, shiftKey: true, preventDefault() {}, stopPropagation() {} });
  key('ArrowRight');
  await settle();
  await g.frame();
  assert.ok(g.labelled('row', 'Ẩn chi tiết dòng 3–5, cấp 1'));
  key('ArrowLeft');
  await settle();
  await g.frame();
  assert.equal(g.strip('row').hidden, true);
  assert.equal(g.stage.style.margin, '');

  g.el.inputController.selectWholeCols(1, 2, false);
  key('ArrowRight');
  await settle();
  await g.frame();
  assert.ok(g.labelled('col', 'Ẩn chi tiết cột B–C, cấp 1'));
  g.el.viewMode = 'page-layout';
  await g.frame();
  assert.equal(g.stage.style.margin, '', 'the page layout view covers the grid');
  g.dom.restore();
});

test('an edit of a cell does not ask the engine for the groups again', async () => {
  const g = await grid(nested);
  const before = g.book.getOutline(0);
  g.book.setCellInput(0, 0, 0, '5');
  assert.equal(g.book.getOutline(0), before);
  g.book.insertRows(0, 2, 1);
  assert.notEqual(g.book.getOutline(0), before);
  assert.equal(g.book.getOutline(0)[0].levels[2][0].last, 4);
  g.dom.restore();
});

test('100,000 grouped rows: only what is on screen is built', async () => {
  const g = await grid((book) => {
    book.setCellInput(0, 100_000, 0, 'end');
    book.editOutline(0, [[0, 99_999]], [], 'group');
    const inner = [];
    for (let row = 0; row < 100_000; row += 5) inner.push([row, row + 3]);
    book.editOutline(0, inner, [], 'group');
  });
  assert.equal(g.book.getOutline(0)[0].levels[2].length, 20_000);
  const gutter = g.el.outlineGutter;
  const started = performance.now();
  for (let i = 0; i < 100; i += 1) {
    g.el.renderer.setViewport({ scrollY: i * 29_000 });
    gutter.update();
  }
  const perFrame = (performance.now() - started) / 100;
  assert.ok(g.strip('row').querySelectorAll('i').length < 60);
  assert.ok(g.buttons('row').length < 60);
  assert.ok(perFrame < 8, `${perFrame} ms per frame`);
  console.log(`gutter: ${perFrame.toFixed(2)} ms per frame`);
  g.dom.restore();
});
