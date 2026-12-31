/** Filters by period and by icon in the popup, the condition dialog and the filter views. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import { RSpreadsheetElement, WasmBackendAdapter } from '../dist/index.js';
import { loadExtras } from '../dist/lazy-extras.js';
import { FILTER_PERIODS } from '../dist/features/period-names.js';
import { MiniEvent, installMiniDom } from './_mini-dom.mjs';

const wasmModule = initWasm();

/** Runs `use` with an element whose first sheet holds the rows of `cells`, filtered by row 1. */
async function withSheet(localeId, cells, use) {
  await loadExtras();
  const dom = installMiniDom();
  const backend = new WasmBackendAdapter({ localeId, wasmModule: await wasmModule });
  await backend.init();
  const el = dom.makeEl(backend);
  el.setAttribute('locale', localeId);
  try {
    el.connectedCallback();
    cells.forEach((row, r) => row.forEach((text, c) => backend.setCellInput(0, r, c, text)));
    backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: cells.length - 1, endCol: cells[0].length - 1 });
    await use({ el, backend, root: el.shadowRoot });
  } finally {
    el.disconnectedCallback();
    backend.dispose();
    dom.restore();
  }
}

const shown = (backend, rows) => Array.from({ length: rows }, (_, i) => i + 1).filter((r) => !backend.isRowHidden(0, r));
const change = (input, value) => {
  input.value = value;
  input.dispatchEvent(new MiniEvent('change', { target: input }));
};
const popupOf = ({ el, root }, col = 0) => {
  el.showFilterPopup(col, 40, 60);
  return root.querySelector('.rs-filter-popup');
};
const typed = (date) => `${date.getDate()}/${date.getMonth() + 1}/${date.getFullYear()}`;

test('a date column offers every period, without a value or a second condition', async () => {
  const now = new Date();
  const other = new Date(now.getFullYear() - 3, now.getMonth(), 15);
  await withSheet('vi-VN', [['Ngày'], [typed(now)], [typed(other)]], async (sheet) => {
    const { el, backend, root } = sheet;
    const open = () => {
      const item = [...popupOf(sheet).querySelectorAll('.rs-menu-item')].find((b) => b.innerHTML.includes('Bộ lọc ngày'));
      item.click();
      const dialog = root.querySelector('.rs-dialog');
      const [first, second] = dialog.querySelectorAll('select');
      return { dialog, first, second, value: dialog.querySelectorAll('input')[0] };
    };
    let { dialog, first, second, value } = open();
    const ids = first.options.map((o) => o.value);
    assert.equal(FILTER_PERIODS.length, 32);
    for (const [period] of FILTER_PERIODS) assert.ok(ids.includes(period), period);
    assert.ok(!second.options.some((o) => o.value === 'today'), 'a period is not combined');

    assert.equal(value.parentElement.hidden, false);
    change(first, 'thisMonth');
    assert.equal(value.parentElement.hidden, true);
    dialog.querySelector('.rs-btn-primary').click();
    assert.deepEqual(backend.getFilterCondition(0, 0), { any: false, rules: [{ op: 'thisMonth', value: '' }] });
    assert.deepEqual(shown(backend, 2), [1]);

    assert.equal(popupOf(sheet).querySelector('.rs-filter-current').textContent, 'Tháng này');
    el.closeFloatingMenus(false);
    ({ first, value } = open());
    assert.equal(first.value, 'thisMonth');
    assert.equal(value.parentElement.hidden, true);
  });
});

test('every period has a name in each language', () => {
  for (const language of ['vi', 'en', 'zh']) {
    const names = FILTER_PERIODS.map(([, name]) => name[language]);
    assert.equal(new Set(names).size, 32, language);
    assert.ok(names.every(Boolean));
  }
  assert.deepEqual(FILTER_PERIODS.at(-1), ['M12', { vi: 'Tháng 12 (mọi năm)', en: 'December (any year)', zh: '12 月（任何年份）' }]);
});

test('the popup filters by the icons of a column', async () => {
  await withSheet('en-US', [['N', 'M'], ['1', '1'], ['2', '2'], ['3', '3'], ['word', '4']], async (sheet) => {
    const { backend } = sheet;
    assert.equal(popupOf(sheet).querySelector('[data-filter-icon]'), null);
    backend.setConditionalFormat(0, null, [{ startRow: 1, startCol: 0, endRow: 4, endCol: 0 }], {
      kind: 'iconSet',
      icons: '3Arrows',
      reverse: false,
      showValue: true,
      points: [0, 33, 67].map((value) => ({ type: 'percent', value: String(value), orEqual: true })),
      stopIfTrue: false,
    }, { row: 1, col: 0 });
    const buttons = () => [...popupOf(sheet).querySelectorAll('button')].filter((b) => b.dataset.filterIcon);
    assert.deepEqual(buttons().map((b) => b.dataset.filterIcon), ['3Arrows:0', '3Arrows:1', '3Arrows:2', '3Arrows:']);
    buttons()[2].click();
    assert.deepEqual(shown(backend, 4), [3]);
    assert.deepEqual(backend.getColumnIcons(0, 0).active, { set: '3Arrows', icon: 2 });
    assert.deepEqual(buttons().map((b) => b.getAttribute('aria-pressed')), ['false', 'false', 'true', 'false']);
    buttons()[3].click();
    assert.deepEqual(shown(backend, 4), [4]);
    backend.undo();
    assert.deepEqual(shown(backend, 4), [3]);
    // The icon in force stays on offer when another column leaves no row with it.
    backend.applyColumnFilter(0, 1, new Set(['1']));
    assert.deepEqual(buttons().map((b) => b.dataset.filterIcon), ['3Arrows:0', '3Arrows:2']);
  });
});

test('a filter view offers the periods for a column of dates only', async () => {
  const now = new Date();
  const other = new Date(now.getFullYear() - 3, now.getMonth(), 15);
  await withSheet('vi-VN', [['Kho', 'Ngày'], ['A', typed(now)], ['B', typed(other)]], async ({ el, backend, root }) => {
    el.inputController.selectCell(0, 0);
    (await loadExtras()).openFilterViewsDialog(el.featureHost());
    const [column, condition] = root.querySelectorAll('select').slice(-2);
    const today = condition.options.find((o) => o.value === 'today');
    assert.equal(today.disabled, true);
    change(column, '1');
    assert.equal(today.disabled, false);
    change(condition, 'thisYear');
    const save = [...root.querySelectorAll('button')].find((b) => b.textContent === 'Lưu và áp dụng');
    save.click();
    const [view] = backend.listFilterViews(0);
    assert.deepEqual([view.active, view.criteriaCount, view.hiddenCount], [true, 1, 1]);
    change(column, '0');
    assert.equal(condition.value, 'contains');
  });
});
