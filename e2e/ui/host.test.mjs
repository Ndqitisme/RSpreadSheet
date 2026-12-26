/** The grid inside pages that are not made for it. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open, serve } from './harness.mjs';

test('two grids on a page do not share input, selection or undo', async (t) => {
  const s = await open(t);
  await s.page.evaluate(() => window.rs.add({ locale: 'en-US' }).then(() => {}));
  await s.page.setViewportSize({ width: 1100, height: 1250 });
  const two = new s.constructor(s.page, s.page.locator('r-spreadsheet').nth(1));
  await s.click(0, 0);
  await s.type('một');
  await two.click(0, 0);
  await two.type('two');
  assert.deepEqual([await s.show(0, 0), await two.show(0, 0)], ['một', 'two']);
  await two.click(1, 1);
  await two.keys.press('Control+z');
  assert.deepEqual([await s.show(0, 0), await two.show(0, 0)], ['một', '']);
  await s.host.evaluate((el) => el.remove());
  // Only one grid is left, so `s` now finds it.
  await s.click(0, 0);
  await s.type('still here');
  assert.equal(await s.show(0, 0), 'still here');
});

test('input methods compose Vietnamese and Japanese without losing the first letter', async (t) => {
  const s = await open(t);
  await s.click(0, 0);
  const cdp = await s.page.context().newCDPSession(s.page);
  for (const text of ['t', 'ti', 'tiế', 'tiếng']) {
    await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  }
  await cdp.send('Input.insertText', { text: 'tiếng' });
  await s.keys.press('Enter');
  await cdp.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 });
  await cdp.send('Input.insertText', { text: '日本' });
  await s.keys.press('Enter');
  assert.deepEqual([await s.show(0, 0), await s.show(1, 0)], ['tiếng', '日本']);
});

test("a strict content security policy with only 'wasm-unsafe-eval'", async (t) => {
  const url = await serve(undefined, {
    'content-security-policy':
      "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self'; connect-src 'self'; img-src 'self' data:",
  });
  const s = await open(t, { url, grid: null });
  // Style properties set from script are allowed; a style attribute or <style> element is not.
  await s.page.evaluate(() => window.rs.add().then(() => {}));
  await s.click(0, 0);
  await s.type('=1+1');
  assert.equal(await s.show(0, 0), '2');
  assert.equal(await s.host.evaluate((el) => getComputedStyle(el.shadowRoot.querySelector('.rs-toolbar')).display), 'flex');
});

test('host page styles stay out, and the grid adds none', async (t) => {
  const s = await open(t);
  const look = await s.host.evaluate((el) => {
    const css = (q) => getComputedStyle(el.shadowRoot.querySelector(q));
    return {
      transform: css('.rs-sheet-tab').textTransform,
      spacing: css('.rs-sheet-tab').letterSpacing,
      border: css('canvas').borderTopWidth,
      color: css('.rs-sheet-tab').color,
      page: document.head.querySelectorAll('style').length,
    };
  });
  assert.equal(look.transform, 'none');
  assert.equal(look.border, '0px');
  assert.notEqual(look.color, 'rgb(255, 0, 0)');
  assert.equal(look.page, 0);
});

for (const [name, style] of [
  ['no height at all', 'display:block'],
  ['a flex column', 'flex:1;min-height:0'],
  ['a tiny box', 'display:block;width:320px;height:200px'],
  ['inline display', ''],
]) {
  test(`the grid is usable in ${name}`, async (t) => {
    const s = await open(t, { grid: null });
    await s.page.evaluate(async (css) => {
      const box = document.createElement('div');
      box.style.cssText = css.startsWith('flex') ? 'display:flex;flex-direction:column;height:500px' : '';
      document.body.append(box);
      await window.rs.add({ parent: box, style: css });
    }, style);
    await s.settle();
    const size = await s.host.evaluate((el) => {
      const r = el.canvasElement.getBoundingClientRect();
      return { w: r.width, h: r.height, page: document.documentElement.scrollHeight };
    });
    assert.ok(size.h >= 60 && size.h < 1200 && size.w >= 300, JSON.stringify(size));
    await s.click(0, 0);
    await s.type('ok');
    assert.equal(await s.show(0, 0), 'ok');
  });
}

test('a grid shown from a hidden tab draws itself', async (t) => {
  const s = await open(t, { grid: null });
  await s.page.evaluate(async () => {
    const box = document.createElement('div');
    box.id = 'box';
    box.style.display = 'none';
    document.body.append(box);
    await window.rs.add({ parent: box });
    window.book.setCellInput(0, 0, 0, 'hiện');
  });
  await s.page.evaluate(() => (document.getElementById('box').style.display = ''));
  await s.settle();
  await s.page.waitForTimeout(150);
  assert.ok((await s.host.evaluate((el) => (el.canvasElement.drawn ?? []).map((d) => d.text))).includes('hiện'));
  assert.ok((await s.host.evaluate((el) => el.canvasElement.getBoundingClientRect().height)) > 300);
});

for (const dpr of [0.9, 1.25, 1.5, 2]) {
  test(`the canvas is sharp at ${dpr * 100}% display scaling`, async (t) => {
    const s = await open(t, { context: { deviceScaleFactor: dpr } });
    await s.settle();
    const k = await s.host.evaluate((el) => el.canvasElement.width / el.canvasElement.getBoundingClientRect().width);
    assert.ok(Math.abs(k - dpr) < 0.02, `${k} canvas pixels per CSS pixel`);
    await s.click(3, 2);
    assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'C4');
  });
}

test('a grid inside another shadow root and inside an iframe', async (t) => {
  const s = await open(t, { grid: null });
  await s.page.evaluate(async () => {
    const outer = document.createElement('div');
    document.body.append(outer);
    const root = outer.attachShadow({ mode: 'open' });
    const inner = document.createElement('div');
    root.append(inner);
    await window.rs.add({ parent: inner });
  });
  await s.click(0, 0);
  await s.type('trong bóng');
  await s.click(0, 0);
  await s.keys.press('Control+c');
  await s.click(2, 0);
  await s.keys.press('Control+v');
  await s.settle();
  assert.equal(await s.show(2, 0), 'trong bóng');

  const url = s.page.url();
  await s.page.evaluate((src) => {
    document.body.innerHTML = `<iframe src="${src}"></iframe>`;
    const f = document.querySelector('iframe');
    f.width = 1000;
    f.height = 600;
  }, url);
  const frame = await (await s.page.waitForSelector('iframe')).contentFrame();
  await frame.waitForFunction(() => window.ready);
  await frame.evaluate(() => window.rs.add().then(() => {}));
  const box = await frame.locator('canvas').first().boundingBox();
  await s.page.mouse.click(box.x + 100, box.y + 50);
  await s.keys.type('khung');
  await s.keys.press('Enter');
  assert.equal(await frame.evaluate(() => window.book.getCellSnapshot(0, 0, 0).displayText), 'khung');
});

test('mounting and removing a grid many times leaks nothing and logs nothing', async (t) => {
  const s = await open(t, { grid: null });
  const cdp = await s.page.context().newCDPSession(s.page);
  const cycle = (n) =>
    s.page.evaluate(async (times) => {
      for (let i = 0; i < times; i++) {
        const el = await window.rs.add();
        el.backend.setCellInput(0, 0, 0, 'x');
        el.remove();
        el.backend.dispose();
      }
      window.el = window.book = undefined;
      await new Promise((r) => setTimeout(r, 300));
    }, n);
  const measure = async () => {
    await cdp.send('HeapProfiler.collectGarbage');
    const { jsEventListeners, nodes } = await cdp.send('Memory.getDOMCounters');
    return { jsEventListeners, nodes };
  };
  await cycle(10);
  const first = await measure();
  await cycle(40);
  const last = await measure();
  assert.ok(last.jsEventListeners - first.jsEventListeners < 100, JSON.stringify([first, last]));
  assert.ok(last.nodes - first.nodes < 400, JSON.stringify([first, last]));
});

test('removing a grid in the middle of an edit or a drag', async (t) => {
  const s = await open(t);
  await s.click(0, 0);
  await s.keys.type('dang');
  await s.host.evaluate((el) => el.remove());
  await s.page.evaluate(() => window.rs.add().then(() => {}));
  const b = await s.box(1, 1);
  await s.page.mouse.move(b.x + 5, b.y + 5);
  await s.page.mouse.down();
  await s.page.mouse.move(b.x + 200, b.y + 100);
  await s.host.evaluate((el) => {
    const { backend } = el;
    el.remove();
    backend.dispose();
  });
  await s.page.mouse.move(b.x + 220, b.y + 120);
  await s.page.mouse.up();
  await s.page.waitForTimeout(300);
});

test('moving the element in the page keeps the workbook', async (t) => {
  const s = await open(t);
  await s.fill([['giữ']]);
  await s.host.evaluate((el) => {
    const box = document.createElement('section');
    document.body.append(box);
    box.append(el);
  });
  await s.click(1, 0);
  await s.type('tiếp');
  assert.deepEqual([await s.show(0, 0), await s.show(1, 0)], ['giữ', 'tiếp']);
});

test('edits made by script are drawn and reported', async (t) => {
  const s = await open(t);
  await s.host.evaluate((el) => {
    window.changes = [];
    el.addEventListener('rs-cell-change', (e) => window.changes.push(e.detail.kind));
    el.backend.setCellInput(0, 1, 1, 'mã');
  });
  await s.settle();
  assert.ok((await s.host.evaluate((el) => el.canvasElement.drawn.map((d) => d.text))).includes('mã'));
  assert.deepEqual(await s.page.evaluate(() => window.changes), ['cell-input']);
});


test('the page hears about each change of the selection once', async (t) => {
  const s = await open(t);
  await s.host.evaluate((el) => {
    window.selections = [];
    el.addEventListener('rs-selection-change', (e) => window.selections.push(`${e.detail.sheetName}!${e.detail.addressLabel}`));
  });
  const name = await s.host.evaluate((el) => el.backend.listSheets()[0].name);
  await s.click(1, 1);
  await s.keys.press('Shift+ArrowDown');
  await s.settle();
  assert.deepEqual(await s.page.evaluate(() => window.selections), [`${name}!B2`, `${name}!B2:B3`]);
});

test('a backend given after the grid is on the page still gets every menu', async (t) => {
  const s = await open(t, { grid: null });
  await s.page.evaluate(async () => {
    window.rs.core.defineSpreadsheetElement();
    const el = document.createElement('r-spreadsheet');
    el.setAttribute('locale', 'en-US');
    el.style.cssText = 'display:block;width:1000px;height:560px';
    document.body.append(el);
    const backend = new window.rs.core.WasmBackendAdapter({ localeId: 'en-US' });
    await backend.init();
    el.backend = backend;
  });
  const grid = s.page.locator('r-spreadsheet').last();
  for (const name of ['Insert', 'Format', 'Data']) {
    assert.equal(await grid.getByRole('button', { name, exact: true }).count(), 1, `the ${name} menu is there`);
  }
});