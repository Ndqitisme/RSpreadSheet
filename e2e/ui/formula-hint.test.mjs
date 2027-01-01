/** The function list and the argument hint while a formula is typed. Licensed under MIT OR Apache-2.0. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { open, snap } from './harness.mjs';

const FULL = { style: 'display:block;width:100%;height:100vh' };

/** Boxes on screen, and how much each of them covers of the text being typed. */
const layout = (s) =>
  s.host.evaluate((el) => {
    const root = el.shadowRoot;
    const input = root.activeElement;
    const style = getComputedStyle(input);
    const pen = document.createElement('canvas').getContext('2d');
    pen.font = style.font;
    const typed = input.getBoundingClientRect().toJSON();
    if (input.matches('.rs-formula-input')) {
      typed.right = Math.min(typed.right, typed.left + parseFloat(style.paddingLeft) + pen.measureText(input.value).width);
    }
    // Typed in the formula bar, the formula also stands in its cell.
    const texts = [typed, el.cellMirrorElement.getBoundingClientRect()];
    const frame = root.querySelector('.rs-root').getBoundingClientRect();
    const boxes = {};
    for (const name of ['rs-autocomplete', 'rs-param-hint', 'rs-formula-refs-bar']) {
      const node = root.querySelector(`.${name}`);
      if (!node.getClientRects().length || getComputedStyle(node).visibility === 'hidden') continue;
      const b = node.getBoundingClientRect();
      const over = (text) =>
        Math.min(b.right, text.right) - Math.max(b.left, text.left) > 0.5 &&
        Math.min(b.bottom, text.bottom) - Math.max(b.top, text.top) > 0.5;
      boxes[name] = {
        covers: texts.some(over),
        inside: b.left >= frame.left && b.top >= frame.top && b.right <= frame.right + 0.5 && b.bottom <= frame.bottom + 0.5,
      };
    }
    return boxes;
  });

const hint = (s) =>
  s.host.evaluate((el) => {
    const box = el.shadowRoot.querySelector('.rs-param-hint');
    const text = (q) => box.querySelector(q)?.textContent ?? '';
    return {
      syntax: text('.rs-param-sig'),
      summary: text('.rs-param-desc'),
      names: [...box.querySelectorAll('dt')].map((n) => n.textContent),
      active: text('dt[data-active]'),
      says: text('dd[data-active]'),
      shown: [...box.querySelectorAll('dt')].filter((n) => n.getClientRects().length).length,
    };
  });

const LONG = '=SUMIFS(A1:A10,B1:B10,"x",C1:C10,"y",D1:D10,"z")+SUMIFS(A1:A10,B1:B10,"x",C1:C10,';

for (const [width, height] of [[1100, 640], [420, 640], [900, 420]]) {
  test(`at ${width}x${height} the hints neither cover the formula nor leave the grid`, async (t) => {
    const s = await open(t, { context: { viewport: { width, height }, locale: 'en-US' }, grid: { locale: 'en-US', ...FULL } });
    const rows = Math.floor(((await s.host.locator('.rs-canvas').boundingBox()).height - 60) / 30) - 1;
    const col = width < 500 ? 1 : 6;
    for (const [row, where] of [[1, 'cell'], [rows, 'cell'], [1, 'bar']]) {
      for (const formula of ['=VL', '=VLOOKUP(', '=IF(SUM(A1:A3)>10,VL', LONG]) {
        await s.click(row, col);
        if (where === 'bar') await s.host.locator('.rs-formula-input').click();
        await s.keys.type(formula);
        await s.page.waitForTimeout(60);
        await s.settle();
        const boxes = await layout(s);
        assert.ok(boxes['rs-autocomplete'] || boxes['rs-param-hint'], `${formula} in the ${where} has no hint`);
        for (const [name, box] of Object.entries(boxes)) {
          assert.deepEqual(box, { covers: false, inside: true }, `${name} for ${formula} in the ${where} at row ${row}`);
        }
        await s.keys.press('Escape');
        await s.keys.press('Escape');
      }
    }
  });
}

test('the hint has a line for each argument and marks the one being typed', async (t) => {
  const s = await open(t, { grid: { locale: 'en-US' } });
  await s.click(1, 1);
  await s.keys.type('=VLOOKUP(');
  await s.host.locator('.rs-param-hint dt').first().waitFor();
  await snap(s, 'formula-hint');
  const first = await hint(s);
  assert.equal(first.syntax, 'VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])');
  assert.deepEqual(first.names, ['lookup_value', 'table_array', 'col_index_num', 'range_lookup']);
  assert.deepEqual([first.active, first.says], ['lookup_value', 'Value to search for']);

  await s.keys.type('A1,B1:C9,2,');
  const last = await hint(s);
  assert.equal(last.active, 'range_lookup');
  assert.match(last.says, /^FALSE: exact match; TRUE: approximate match \(default\)\s+Optional$/);

  await s.host.locator('.rs-param-fold').click();
  assert.equal((await hint(s)).shown, 1, 'folded, it keeps the argument being typed');
  assert.equal(await s.host.evaluate((el) => el.inputController.isEditing), true);
  await s.keys.type('FALSE)');
  await s.keys.press('Escape');
});

for (const { locale, syntax, says, direction } of [
  { locale: 'de-DE', syntax: '(lookup_value; table_array; ', says: /^Gesuchter Wert$/, direction: 'ltr' },
  { locale: 'ar-SA', syntax: '(lookup_value, table_array, ', says: /البحث عنها/, direction: 'rtl' },
]) {
  test(`the hint in ${locale} is translated, with the separator and the direction of the language`, async (t) => {
    const s = await open(t, { grid: { locale } });
    await s.click(1, 1);
    await s.keys.type('=VLOOKUP(');
    await s.page.waitForFunction(() => {
      const box = document.querySelector('r-spreadsheet').shadowRoot.querySelector('.rs-param-hint');
      return box?.querySelector('dd') && !box.textContent.includes('Value to search for');
    });
    const shown = await hint(s);
    assert.ok(shown.syntax.startsWith(`VLOOKUP${syntax}`), shown.syntax);
    assert.match(shown.says, says);
    assert.equal(await s.host.locator('.rs-param-hint dd').first().evaluate((el) => getComputedStyle(el).direction), direction);
  });
}

test('repeated arguments go round: the fourth of SUMIFS is a range again, the fifth its criteria', async (t) => {
  const s = await open(t, { grid: { locale: 'en-US' } });
  await s.click(1, 1);
  await s.keys.type('=SUMIFS(A1:A9,B1:B9,"x"');
  await s.host.locator('.rs-param-hint dt').first().waitFor();
  assert.equal((await hint(s)).syntax, 'SUMIFS(sum_range, criteria_range1, criteria1, …)');
  assert.equal((await hint(s)).active, 'criteria1');
  await s.keys.type(',C1:C9');
  assert.equal((await hint(s)).active, 'criteria_range2');
  await s.keys.type(',"y"');
  assert.deepEqual(await hint(s).then((h) => [h.active, h.syntax]), ['criteria2', 'SUMIFS(sum_range, criteria_range2, criteria2, …)']);
});

test('a long formula in the last row shows whole: its box grows upwards', async (t) => {
  const s = await open(t, { context: { viewport: { width: 420, height: 640 } }, grid: { locale: 'en-US', ...FULL } });
  await s.click(Math.floor((await s.host.locator('.rs-canvas').boundingBox()).height / 30) - 3, 1);
  await s.keys.type(LONG);
  await s.settle();
  const box = await s.host.evaluate(({ cellMirrorElement: m }) => ({ shown: m.clientHeight, text: m.scrollHeight }));
  assert.ok(box.text > 50 && box.shown >= box.text, JSON.stringify(box));
});

test('the function list shows a name, its kind and one line of summary, all of one height', async (t) => {
  const s = await open(t, { grid: { locale: 'vi-VN' } });
  await s.click(1, 1);
  await s.keys.type('=SUM');
  const rows = await s.host.locator('.rs-ac-item').evaluateAll((items) =>
    items.map((i) => ({ name: i.querySelector('.rs-ac-name').textContent, height: Math.round(i.getBoundingClientRect().height) })),
  );
  assert.ok(rows.length > 3);
  assert.equal(rows[0].name, 'SUM');
  assert.equal(new Set(rows.map((r) => r.height)).size, 1, JSON.stringify(rows));
});
