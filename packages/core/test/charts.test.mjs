/** Reading, drawing and changing charts, without an engine where none is needed. Licensed under MIT OR Apache-2.0. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import { WasmBackendAdapter } from '../dist/index.js';
import { blankChart, editChart, readForm } from '../dist/charts/edit.js';
import { chartSvg } from '../dist/charts/index.js';
import { inkOn, thin } from '../dist/charts/paint.js';
import { ChartPictures } from '../dist/charts/pictures.js';
import { blockText, guessSplit, joinSeries, parseBlock, splitBlock } from '../dist/charts/ranges.js';
import { along, axisScale } from '../dist/charts/scale.js';
import { readChart } from '../dist/charts/spec.js';
import { parseXml, writeXml } from '../dist/charts/xml.js';
import { installMiniDom } from './_mini-dom.mjs';

const THEME = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
const ref = (f, v, more = {}) => ({ f, v, rows: v.length, cols: 1, at: [0, 1, 0, v.length, 0], fmt: 'General', ...more });
const AXES =
  '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>';
const series = (i, look = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>S!$${'BCD'[i]}$1</c:f></c:strRef></c:tx>${look}<c:cat><c:strRef><c:f>S!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>S!$${'BCD'[i]}$2:$${'BCD'[i]}$4</c:f></c:numRef></c:val></c:ser>`;
const space = (plot, rest = '', axes = AXES) =>
  `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${rest}</c:chart></c:chartSpace>`;
const bars = (grouping, look = '') =>
  `<c:barChart><c:barDir val="col"/><c:grouping val="${grouping}"/>${series(0, look)}${series(1)}<c:axId val="1"/><c:axId val="2"/></c:barChart>`;
const line = '<c:lineChart><c:grouping val="standard"/>' + series(0) + '<c:axId val="1"/><c:axId val="2"/></c:lineChart>';

/** One for every formula of two series, as they stand in the file. */
const refs = (first = [10, 20, 30], second = [30, 20, 10], more = {}) => [
  ref('S!$B$1', ['Một'], more),
  ref('S!$A$2:$A$4', ['T1', 'T2', 'T3'], more),
  ref('S!$B$2:$B$4', first, more),
  ref('S!$C$1', ['Hai'], more),
  ref('S!$A$2:$A$4', ['T1', 'T2', 'T3'], more),
  ref('S!$C$2:$C$4', second, more),
];
const source = (xml, data = refs()) => ({ xml, theme: THEME, refs: data });
const svg = (xml, data) => chartSvg(JSON.stringify(source(xml, data)), 480, 288, (_, v) => v.map(String), 'c');

test('XML that is read and written again keeps every byte that means something', () => {
  const xml = '<a:x xmlns:a="u" b="1 &lt; 2"><!-- note --><a:y/><a:z> &amp; é 图 </a:z><m><![CDATA[<raw>]]></m></a:x>';
  const once = writeXml(parseXml(xml).root);
  assert.equal(writeXml(parseXml(once).root), once);
  assert.match(once, /b="1 &lt; 2"/);
  assert.match(once, /<a:z> &amp; é 图 <\/a:z>/);
  assert.equal(parseXml('<a><b></a>'), null);
  assert.equal(parseXml('not xml'), null);
});

test('an axis starts at 0, takes round steps and no more of them than fit', () => {
  assert.deepEqual(axisScale(12, 95, {}, 5).ticks, [0, 20, 40, 60, 80, 100]);
  assert.ok(axisScale(980, 1000, {}, 5).min > 0, 'close values do not start at 0');
  assert.deepEqual(axisScale(0, 0.4, {}, 5).ticks.map(String), ['0', '0.1', '0.2', '0.3', '0.4', '0.5']);
  const { min, max } = axisScale(-30, 70, { min: -50, max: 100 }, 6);
  assert.deepEqual([min, max], [-50, 100]);
  assert.deepEqual(axisScale(3, 900, { log: 10 }, 5).ticks, [1, 10, 100, 1000]);
  for (const [low, high] of [[-1, 1], [0, 0], [NaN, NaN], [-1e300, 1e300], [1e-12, 2e-12]]) {
    const scale = axisScale(low, high, {}, 1);
    assert.ok(scale.min < scale.max && scale.ticks.every(Number.isFinite), `${low}..${high}`);
  }
  assert.equal(along({ min: 1, max: 100, ticks: [], log: 10 }, 10), 0.5);
});

test('a long line keeps its peaks when it is thinned out', () => {
  const points = Array.from({ length: 100_000 }, (_, i) => [i / 200, i === 54_321 ? 999 : i % 7]);
  const few = thin(points);
  assert.ok(few.length <= 4 * 502);
  assert.ok(few.some(([, y]) => y === 999));
  assert.deepEqual(few[0], points[0]);
  assert.deepEqual(few.at(-1), points.at(-1));
});

test('gaps stay open, close or drop to 0 as the chart says', () => {
  const strokes = (blanks) => svg(space(line, `<c:plotVisOnly val="1"/><c:dispBlanksAs val="${blanks}"/>`), refs([10, null, 30]));
  assert.notEqual(strokes('gap'), strokes('span'));
  assert.notEqual(strokes('span'), strokes('zero'));
  for (const blanks of ['gap', 'span', 'zero']) assert.doesNotMatch(strokes(blanks), /NaN|undefined/);
});

test('hidden rows are left out unless the chart shows them', () => {
  const data = refs().map((r) => (r.rows === 3 ? { ...r, hidden: [1, 1] } : r));
  assert.doesNotMatch(svg(space(line, '<c:plotVisOnly val="1"/>'), data), />T2</);
  assert.match(svg(space(line, '<c:plotVisOnly val="0"/>'), data), />T2</);
});

test('stacked bars add up and percent bars end at 100%', () => {
  const top = (grouping) => [...svg(space(bars(grouping))).matchAll(/<text[^>]*>([^<]+)<\/text>/g)].map((m) => m[1]).filter((t) => /^[\d.]+%?$/.test(t)).map(parseFloat);
  assert.ok(Math.max(...top('clustered')) < 40);
  assert.ok(Math.max(...top('stacked')) >= 40);
  assert.equal(Math.max(...top('percentStacked')), 1);
});

test('series take the theme colours, or their own', () => {
  const own = '<c:spPr><a:solidFill><a:schemeClr val="accent6"/></a:solidFill></c:spPr>';
  assert.match(svg(space(bars('clustered'))), /#4472c4/i);
  const picture = svg(space(bars('clustered', own)));
  assert.match(picture, /#70ad47/i);
  assert.doesNotMatch(picture, /#4472c4/i);
});

test('a label on a slice or a bar can be read on its colour', () => {
  assert.equal(inkOn('#ffc000', '#595959'), '#595959');
  assert.equal(inkOn('#264478', '#595959'), '#ffffff');
  assert.equal(inkOn('#a5a5a5', '#a0a0a0'), '#222222');
  assert.equal(inkOn(null, '#595959'), '#595959');
  assert.equal(inkOn('rgba(1,2,3,0.5)', '#595959'), '#595959');
});

test('a formula that leads nowhere falls back to the values kept in the file', () => {
  const kept = line.replace('<c:f>S!$B$2:$B$4</c:f>', '<c:f>[1]S!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="2"><c:v>777</c:v></c:pt></c:numCache>');
  const data = refs().map((r) => (r.f === 'S!$B$2:$B$4' ? { f: '[1]S!$B$2:$B$4' } : r));
  assert.match(svg(space(kept), data), />800</);
});

test('kinds that are not drawn say so instead of showing something wrong', () => {
  for (const kind of ['radarChart', 'stockChart', 'surfaceChart', 'bubbleChart', 'ofPieChart']) {
    assert.equal(readChart(source(space(line.replaceAll('lineChart', kind)))), null, kind);
  }
  assert.equal(svg('<broken'), null);
});

test('changing one thing in the form leaves the rest of the XML alone', () => {
  const xml = space(bars('clustered'), '<c:plotVisOnly val="1"/><c:extLst><c:ext uri="{x}"><y/></c:ext></c:extLst>');
  const before = source(xml);
  const form = readForm(before);
  const valuesOf = (formulas) => formulas.map((f) => before.refs.find((r) => r.f === f) ?? { f });
  assert.equal(form.kind, 'column');
  const titled = editChart(before, { ...form, title: 'A < B' }, valuesOf);
  assert.match(titled, /A &lt; B/);
  assert.match(titled, /<c:ext uri="\{x\}"><y\/><\/c:ext>/);
  assert.equal(readForm(source(titled)).title, 'A < B');
  const barred = editChart(before, { ...form, kind: 'bar-percent' }, valuesOf);
  assert.match(barred, /<c:barDir val="bar"\/><c:grouping val="percentStacked"\/>/);
});

test('a data range is split into series and found again from them', () => {
  const block = parseBlock('=$A$1:$C$5', 'S');
  assert.equal(blockText(block), 'A1:C5');
  for (const byColumn of [true, false]) {
    const split = { byColumn, names: true, cats: true };
    const parts = splitBlock(block, split);
    assert.equal(parts.length, byColumn ? 2 : 4);
    assert.deepEqual(joinSeries(parts), { block, split });
  }
  const apart = parseBlock("'Số ''1'''!A1:A9,'Số ''1'''!C1:C9", 'S');
  assert.equal(apart.sheet, "'Số ''1'''");
  assert.equal(splitBlock(apart, { byColumn: true, names: true, cats: true })[0].vals, "'Số ''1'''!$C$2:$C$9");
  for (const bad of ['', 'xyz', 'A0', 'A1:B2,D4', 'X!A1,Y!A1', 'XFE1']) assert.equal(parseBlock(bad, 'S'), null, bad);
  assert.equal(joinSeries([{ name: 'S!A1', cats: '', vals: 'S!B7:B9' }]), null, 'taken from here and there');
});

test('titles and direction are guessed from what the cells hold', () => {
  const none = { column: false, row: false };
  const guess = (rows) => guessSplit({ v: rows.flat(), rows: rows.length, cols: rows[0].length }, none);
  assert.deepEqual(guess([['', 'a', 'b'], ['x', 1, 2], ['y', 3, 4], ['z', 5, 6]]), { byColumn: true, names: true, cats: true });
  assert.deepEqual(guess([['', 'a', 'b', 'c', 'd'], ['x', 1, 2, 3, 4]]), { byColumn: false, names: true, cats: true });
  assert.deepEqual(guess([[1, 2], [3, 4], [5, 6]]), { byColumn: true, names: false, cats: false });
  assert.deepEqual(guess([['Năm', 'SL'], [2024, 1], [2025, 2], [2026, 3]]), { byColumn: true, names: true, cats: true });
});

const settle = () => new Promise((resolve) => setImmediate(resolve));

function pictures(more = {}) {
  const made = { drawn: 0, changed: 0, json: source(space(line)) };
  const shown = new ChartPictures({
    read: () => JSON.stringify(made.json),
    format: (_, v) => v.map(String),
    createCanvas: (width, height) => ({ width, height, getContext: () => ({ scale() {} }) }),
    changed: () => (made.changed += 1),
    load: async () => ({
      drawChart: () => {
        made.drawn += 1;
        return true;
      },
    }),
    ...more,
  });
  return { made, shown };
}

test('a chart is drawn once and copied until its data, size or colours change', async (t) => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  let time = 0;
  t.mock.method(performance, 'now', () => (time += 100));
  const { made, shown } = pictures();
  const frame = (w = 480, dark = false) => {
    const canvas = shown.show(1, w, 288, 2, dark);
    shown.flush();
    return canvas;
  };
  assert.equal(frame(), undefined);
  await settle();
  frame();
  const { width, height } = frame();
  assert.deepEqual([width, height, made.drawn], [960, 576, 1]);
  time += 10_000;
  frame(500);
  time += 10_000;
  frame(500, true);
  assert.equal(made.drawn, 3);
  made.json = source(space(line), refs([1, 2, 3]));
  frame(500, true);
  assert.equal(made.drawn, 3, 'too soon after the last one');
  const { changed } = made;
  t.mock.timers.tick(5_000);
  assert.equal(made.changed, changed + 1, 'but it is caught up on');
  time += 10_000;
  frame(500, true);
  assert.equal(made.drawn, 4);
  shown.clear();
});

test('without the file that draws charts they stay placeholders, until the next workbook', async () => {
  let loads = 0;
  const { shown } = pictures({
    load: async () => {
      loads += 1;
      throw new TypeError('Failed to fetch');
    },
  });
  shown.show(1, 480, 288, 1, false);
  shown.flush();
  await settle();
  assert.equal(shown.show(1, 480, 288, 1, false), null);
  shown.flush();
  assert.equal(loads, 1);
  shown.clear();
  assert.equal(shown.show(1, 480, 288, 1, false), undefined);
  shown.flush();
  assert.equal(loads, 2);
  await settle();
});

test('Alt+F1, a double click and Enter reach the chart; a reader reaches none of them', async () => {
  const dom = installMiniDom();
  try {
    const backend = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: await initWasm() });
    await backend.init();
    const el = dom.makeEl(backend);
    el.connectedCallback();
    const input = el.inputController;
    const [ran, edited] = [[], []];
    input.callbacks = { ...input.callbacks, onRequestCommand: (id) => ran.push(id), onRequestChartEdit: (id) => edited.push(id) };
    const alt = { key: 'F1', altKey: true, preventDefault() {} };
    input.handleKeyDown(alt);

    const blank = blankChart(JSON.parse(backend.getChart(0, 0)).theme);
    const xml = editChart(blank, { kind: 'column', smooth: false, title: '', xTitle: '', yTitle: '', legend: 'b', labels: '', series: splitBlock(parseBlock('A1:B3', `'${backend.listSheets()[0].name}'`), { byColumn: true, names: true, cats: true }) }, (f) => JSON.parse(backend.chartValues(0, f)));
    const id = backend.setChart(0, 0, xml, { x: 160, y: 60, w: 300, h: 200 });
    const [item] = backend.getSheetDrawings(0);
    assert.equal(item.id, id);
    const press = (detail) => {
      input.handlePointerDown({ offsetX: 44 + item.xPx + 50, offsetY: 28 + item.yPx + 50, button: 0, detail, preventDefault() {} });
      input.handlePointerUp({ button: 0 });
    };
    press(1);
    assert.deepEqual(edited, []);
    input.handleKeyDown({ key: 'Enter', preventDefault() {} });
    assert.deepEqual(edited, [id]);
    press(1);
    press(2);
    assert.deepEqual(edited, [id, id]);
    assert.deepEqual(ran, ['quick-chart']);

    el.setAttribute('readonly', '');
    input.setReadOnly?.(true);
    press(1);
    press(2);
    assert.deepEqual(edited, [id, id]);
  } finally {
    dom.restore();
  }
});
