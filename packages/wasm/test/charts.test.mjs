/** Charts from the engine to the dialog and into a file. Licensed under MIT OR Apache-2.0. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { WasmBackendAdapter } from '../../core/dist/index.js';
import { chartSvg } from '../../core/dist/charts/index.js';
import { drawChart, insertChart, openChart, printCharts } from '../../core/dist/extras.js';
import { DialogForm } from '../../core/dist/features/dialog.js';
import { MiniEl, MiniEvent } from '../../core/test/_mini-dom.mjs';
import { loadWasmModule } from '../dist/index.js';

const ROWS = [
  ['Tháng', 'Doanh thu', 'Chi phí'],
  ['T1', 120, 90],
  ['T2', 93, 95],
  ['T3', 66, 100],
  ['T4', 159, 105],
];

class El extends MiniEl {
  replaceChildren(...nodes) {
    this.textContent = '';
    this.append(...nodes);
  }
  querySelectorAll(sel) {
    return sel === 'fieldset input' ? super.querySelectorAll('fieldset').flatMap((f) => f.querySelectorAll('input')) : super.querySelectorAll(sel);
  }
  closest() {
    return null;
  }
  getContext() {
    return new Proxy({ measureText: (t) => ({ width: t.length * 6 }) }, { get: (o, k) => o[k] ?? (() => undefined) });
  }
}

/** The host of a command over a real workbook, with a dialog that is filled in by its captions. */
async function workbook(rows = ROWS) {
  const backend = new WasmBackendAdapter({ loader: loadWasmModule });
  await backend.init?.();
  rows.forEach((row, r) => row.forEach((v, c) => v !== null && backend.setCellInput(0, r, c, String(v))));
  let shown = null;
  const host = {
    backend,
    sheet: 0,
    activeCell: { row: 0, col: 0 },
    selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    selections: [],
    locale: 'en-US',
    say: (text) => text.en,
    edit: (change) => change(backend),
    notify: assert.fail,
    openDialog(spec) {
      const body = new El('div');
      spec.build(new DialogForm(body));
      const all = (node) => [node, ...node.children.flatMap(all)];
      const own = (label) => label.children.find((c) => c.tagName === 'SPAN')?.textContent;
      const find = (caption, among = body) => {
        const label = all(among).find((el) => el.tagName === 'LABEL' && own(el) === caption);
        assert.ok(label, `no field ${caption}`);
        return all(label).find((el) => ['INPUT', 'SELECT'].includes(el.tagName));
      };
      shown = {
        title: spec.title,
        field: find,
        hidden: (caption) => all(body).find((el) => el.tagName === 'LABEL' && own(el) === caption).hidden,
        set(caption, value) {
          const input = find(caption);
          if (typeof value === 'boolean') input.checked = value;
          else input.value = value;
          for (const type of ['input', 'change']) input.dispatchEvent(new MiniEvent(type));
        },
        direction(value) {
          const radios = all(body).filter((el) => el.type === 'radio');
          for (const radio of radios) radio.checked = radio.value === value;
          all(body).find((el) => el.tagName === 'FIELDSET').dispatchEvent(new MiniEvent('change'));
        },
        kind: (kind) => all(body).find((el) => el.dataset.kind === kind).click(),
        submit: () => spec.submit(),
      };
    },
  };
  return {
    backend,
    host,
    dialog: () => shown,
    charts: (sheet = 0) => backend.getSheetDrawings(sheet).filter((d) => d.chart),
    chart: (id = backend.getSheetDrawings(0).find((d) => d.chart).id, sheet = 0) => JSON.parse(backend.getChart(sheet, id)),
    svg: (id, sheet = 0) => chartSvg(backend.getChart(sheet, id), 480, 288, (code, values) => backend.formatValues(code, values), 'c'),
  };
}

const saved = { document: globalThis.document, Option: globalThis.Option, raf: globalThis.requestAnimationFrame, caf: globalThis.cancelAnimationFrame };
test.before(() => {
  globalThis.document = { createElement: (tag) => new El(tag, {}) };
  globalThis.Option = function (text, value, _default, selected) {
    const option = new El('option', {});
    Object.assign(option, { textContent: text, value, selected });
    return option;
  };
  globalThis.requestAnimationFrame = (run) => {
    run();
    return 0;
  };
  globalThis.cancelAnimationFrame = () => undefined;
});
test.after(() => {
  globalThis.document = saved.document;
  globalThis.Option = saved.Option;
  globalThis.requestAnimationFrame = saved.raf;
  globalThis.cancelAnimationFrame = saved.caf;
});

const formulas = (chart) => chart.refs.map((ref) => ref.f.replace(/^.*!/, ''));

test('Alt+F1 puts a column chart of the data around the cell beside it, and undo takes it away', async () => {
  const { backend, host, charts, chart, svg } = await workbook();
  insertChart(host);
  const [drawing] = charts();
  assert.ok(drawing.xPx >= 3 * backend.getColWidthPx(0, 0), 'beside the data');
  assert.deepEqual([drawing.wPx, drawing.hPx], [480, 288]);
  assert.deepEqual(formulas(chart()), ['$B$1', '$A$2:$A$5', '$B$2:$B$5', '$C$1', '$A$2:$A$5', '$C$2:$C$5']);
  assert.match(svg(drawing.id), /Doanh thu/);

  const before = svg(drawing.id);
  backend.setCellInput(0, 1, 1, '1000');
  assert.notEqual(svg(drawing.id), before, 'the picture follows the cells');
  backend.undo();
  assert.equal(svg(drawing.id), before);
  backend.undo();
  assert.deepEqual(charts(), []);
  backend.redo();
  assert.equal(charts().length, 1);
});

test('the dialog guesses titles and direction, and what is typed there gets into the chart', async () => {
  const { host, dialog, chart, charts } = await workbook();
  openChart(host);
  const d = dialog();
  assert.equal(d.field('Data range').value, 'A1:C5');
  assert.equal(d.field('First row holds titles').checked, true);
  assert.equal(d.field('First column holds titles').checked, true);
  d.kind('line');
  d.set('Type', 'line-markers');
  d.set('Chart title', 'Kết quả & kế hoạch');
  d.set('Vertical axis title', 'Triệu đồng');
  d.set('Legend', 'r');
  d.set('Data labels', 'value');
  d.direction('row');
  assert.equal(d.submit(), undefined);
  const { xml, refs } = chart(charts()[0].id);
  assert.match(xml, /<c:lineChart>.*<c:symbol val="circle"\/>/s);
  assert.match(xml, /Kết quả &amp; kế hoạch.*Triệu đồng/s);
  assert.match(xml, /<c:legendPos val="r"\/>/);
  assert.deepEqual(refs.slice(0, 3).map((r) => r.f.replace(/^.*!/, '')), ['$A$2', '$B$1:$C$1', '$B$2:$C$2']);
});

test('a chart is changed without losing what the dialog does not show', async () => {
  const { backend, host, dialog, chart, charts } = await workbook();
  insertChart(host);
  const [{ id }] = charts();
  const marked = chart(id).xml.replace('<c:gapWidth val="80"/>', '<c:gapWidth val="33"/>').replace('<c:dispBlanksAs val="gap"/>', '<c:dispBlanksAs val="zero"/>');
  backend.setChart(0, id, marked);

  openChart(host, id);
  assert.equal(dialog().title, 'Edit Chart');
  assert.equal(dialog().submit(), undefined);
  assert.equal(chart(id).xml, marked, 'nothing changed, nothing written');

  openChart(host, id);
  dialog().set('Type', 'column-stacked');
  dialog().set('Data range', 'A1:B5');
  dialog().submit();
  const { xml, refs } = chart(id);
  assert.match(xml, /<c:grouping val="stacked"\/>/);
  assert.match(xml, /<c:gapWidth val="33"\/>.*<c:dispBlanksAs val="zero"\/>/s);
  assert.equal(refs.length, 3);
  assert.equal(charts().length, 1);
  backend.undo();
  assert.equal(chart(id).xml, marked);
});

test('a pie drops the axes and offers percentages, a combo asks for lines and the second axis', async () => {
  const { host, dialog, chart, charts } = await workbook();
  openChart(host);
  dialog().kind('pie');
  assert.equal(dialog().field('Data labels').value, 'percent');
  dialog().submit();
  const pie = chart(charts()[0].id).xml;
  assert.match(pie, /<c:pieChart>.*<c:showPercent val="1"\/>/s);
  assert.doesNotMatch(pie, /<c:(valAx|catAx|axId)/);

  openChart(host, charts()[0].id);
  dialog().kind('combo');
  assert.deepEqual([dialog().field('Doanh thu').value, dialog().field('Chi phí').value], ['column', 'line']);
  dialog().set('Secondary axis', true);
  dialog().set('Doanh thu', 'line');
  dialog().set('Chi phí', 'column');
  dialog().submit();
  const { xml } = chart(charts()[0].id);
  assert.match(xml, /<c:barChart>.*<c:lineChart>/s);
  assert.equal(xml.match(/<c:valAx>/g).length, 2);
  assert.match(xml, /<c:showVal val="1"\/>/, 'shares become values');
});

test('a range that is none is refused, one of several parts is taken', async () => {
  const { host, dialog, chart, charts } = await workbook();
  openChart(host);
  dialog().set('Data range', 'xyz');
  assert.match(dialog().submit(), /data range/);
  assert.deepEqual(charts(), []);
  dialog().set('Data range', 'A1:A5,C1:C5');
  assert.equal(dialog().submit(), undefined);
  assert.deepEqual(formulas(chart()), ['$C$1', '$A$2:$A$5', '$C$2:$C$5']);
});

test('dates and years become categories, plain numbers do not', async () => {
  const dates = await workbook([['Ngày', 'SL'], ['2026-01-05', 3], ['2026-01-06', 4], ['2026-01-07', 5]]);
  insertChart(dates.host);
  assert.deepEqual(formulas(dates.chart()), ['$B$1', '$A$2:$A$4', '$B$2:$B$4']);
  const years = await workbook([['Năm', 'SL'], [2023, 3], [2024, 4], [2025, 5]]);
  insertChart(years.host);
  assert.deepEqual(formulas(years.chart()), ['$B$1', '$A$2:$A$4', '$B$2:$B$4']);
  const numbers = await workbook([['X', 'Y'], [3, 3], [9, 4], [1, 5]]);
  insertChart(numbers.host);
  assert.deepEqual(formulas(numbers.chart()), ['$A$1', '$A$2:$A$4', '$B$1', '$B$2:$B$4']);
});

test('a new chart is in the saved file and still follows its cells when it is opened again', async () => {
  const { backend, host, charts } = await workbook();
  insertChart(host);
  backend.insertRows(0, 2, 1);
  backend.renameSheet(0, 'Số liệu 2026');
  const again = await workbook([]);
  await again.backend.loadBytes(await backend.saveXlsx());
  const [drawing] = again.charts();
  assert.equal(charts().length, 1);
  assert.deepEqual(again.chart(drawing.id).refs.map((r) => r.f).slice(0, 3), ["'Số liệu 2026'!$B$1", "'Số liệu 2026'!$A$2:$A$6", "'Số liệu 2026'!$B$2:$B$6"]);
  const before = again.svg(drawing.id);
  again.backend.setCellInput(0, 2, 1, '5000');
  assert.notEqual(again.svg(drawing.id), before);
  again.backend.duplicateSheet?.(0);
  assert.equal(again.charts(1).length, 1);
  assert.match(again.svg(again.charts(1)[0].id, 1), /5000|6000/);
});

test('a chart that is drawn on a canvas gets the same calls as the picture for printing', async () => {
  const { backend, host, charts } = await workbook();
  insertChart(host);
  const texts = [];
  const pen = new Proxy({ measureText: (t) => ({ width: t.length * 6 }), fillText: (t) => texts.push(t) }, { get: (o, k) => o[k] ?? (() => undefined) });
  assert.equal(drawChart(pen, backend.getChart(0, charts()[0].id), 480, 288, (c, v) => backend.formatValues(c, v), { dark: true }), true);
  assert.ok(texts.includes('T3') && texts.includes('Chi phí'));
});

test('printed pages show the chart, a kind that is not drawn keeps its frame', async () => {
  const { backend, host, charts, chart } = await workbook();
  insertChart(host);
  const page = () => backend.renderPrintPagesHtml(0, 1, 0, 'T', { locale: 'vi-VN' });
  const drawn = printCharts(page(), backend);
  assert.match(page(), /data-drawing-kind="chart-/);
  assert.match(drawn, /<svg [^>]*width="100%" height="100%" viewBox="0 0 480 288">.*Doanh thu/s);
  assert.doesNotMatch(drawn, /rs-print-badge/);
  const [{ id }] = charts();
  backend.setChart(0, id, chart(id).xml.replaceAll('barChart>', 'radarChart>'));
  assert.equal(printCharts(page(), backend), page());
});
