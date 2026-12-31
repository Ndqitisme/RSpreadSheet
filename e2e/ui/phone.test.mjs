/** The grid embedded in a page that a phone opens. Licensed under MIT OR Apache-2.0. */

import assert from 'node:assert/strict';
import test from 'node:test';
import { open, snap } from './harness.mjs';

const phone = (width, height) => ({ viewport: { width, height }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
const FULL = 'display:block;width:100%;height:100vh';

/** Fingers, as the browser gets them: Playwright itself only taps. */
async function fingersOf(s) {
  const cdp = await s.page.context().newCDPSession(s.page);
  const send = (type, points) =>
    cdp.send('Input.dispatchTouchEvent', { type, touchPoints: points.map((p, id) => ({ ...p, id })) });
  return {
    async move(from, to, { hold = 0 } = {}) {
      const [starts, ends] = [from, to].map((p) => (Array.isArray(p) ? p : [p]));
      await send('touchStart', starts);
      for (let i = 1; i <= 8; i++) {
        await send('touchMove', starts.map((p, k) => ({ x: p.x + ((ends[k].x - p.x) * i) / 8, y: p.y + ((ends[k].y - p.y) * i) / 8 })));
        await s.settle();
      }
      if (hold) await s.page.waitForTimeout(hold);
      await send('touchEnd', []);
      await s.settle();
    },
    async hold(at) {
      await send('touchStart', [at]);
      await s.host.locator('.rs-context-menu').waitFor();
      await send('touchEnd', []);
      await s.settle();
    },
  };
}

const openPhone = async (t, width, height, grid = {}) => {
  const s = await open(t, { context: phone(width, height), grid: null });
  await s.page.evaluate(
    ([g, style]) => {
      document.head.insertAdjacentHTML('beforeend', '<meta name="viewport" content="width=device-width, initial-scale=1">');
      return window.rs.add({ style, ...g }).then(() => {});
    },
    [grid, FULL],
  );
  await s.settle();
  return s;
};

const view = (s) =>
  s.host.evaluate((el) => {
    const { scrollX, scrollY, zoom = 1 } = el.renderer.viewport;
    return { x: scrollX, y: scrollY, zoom, address: el.shadowRoot.querySelector('.rs-name-box').value };
  });

const centre = async (s, row, col) => {
  const b = await s.box(row, col);
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 };
};

/** What sticks out of the grid, is cut off, or is too small for a finger. */
const misfits = (s) =>
  s.host.evaluate((el) => {
    const root = el.shadowRoot.querySelector('.rs-root').getBoundingClientRect();
    const swiped = (node) => {
      for (let p = node.parentElement; p; p = p.parentElement) {
        if (p.scrollWidth > p.clientWidth && /auto|scroll/.test(getComputedStyle(p).overflowX)) return true;
      }
      return false;
    };
    const out = [];
    for (const node of el.shadowRoot.querySelectorAll('button, select, input, .rs-btn, .rs-formula-input, .rs-sheet-tab')) {
      if (!node.getClientRects().length || getComputedStyle(node).visibility === 'hidden') continue;
      const b = node.getBoundingClientRect();
      const name = node.dataset.cmd ?? node.getAttribute('aria-label') ?? node.className;
      if (!swiped(node) && (b.left < root.left - 1 || b.right > root.right + 1)) out.push(`${name} sticks out`);
      if (b.width < 36 || b.height < 36) out.push(`${name} is ${Math.round(b.width)}x${Math.round(b.height)}`);
      const row = node.closest('.rs-ribbon-card, .rs-ribbon-bar, .rs-footer')?.getBoundingClientRect();
      if (row && (b.top < row.top - 1 || b.bottom > row.bottom + 1)) out.push(`${name} is cut off`);
    }
    return out;
  });

for (const [width, height] of [[320, 568], [360, 640], [412, 915]]) {
  test(`on a ${width}x${height} phone the sheet gets the room and the ribbon opens on demand`, async (t) => {
    const s = await openPhone(t, width, height);
    const heights = () =>
      s.host.evaluate((el) => {
        const h = (q) => el.shadowRoot.querySelector(q)?.getBoundingClientRect().height ?? 0;
        return { bar: h('.rs-ribbon-bar'), card: h('.rs-ribbon-card'), sheet: h('.rs-canvas'), all: h('.rs-root') };
      });
    const closed = await heights();
    assert.ok(closed.bar <= 50, `the buttons at the top are one row, not ${closed.bar}px`);
    assert.equal(closed.card, 0, 'the ribbon starts closed');
    assert.ok(closed.sheet / closed.all > 0.7, `the sheet has ${Math.round((100 * closed.sheet) / closed.all)}% of the height`);
    assert.deepEqual(await misfits(s), []);

    await s.host.locator('[data-cmd="toggle-ribbon-collapse"]').tap();
    await s.settle();
    assert.ok((await heights()).card > 80, 'the format button opens the ribbon');
    for (const tab of ['home', 'insert', 'page-layout', 'formulas', 'data', 'view']) {
      await s.host.locator(`[data-ribbon-tab="${tab}"]`).tap();
      await s.settle();
      assert.deepEqual(await misfits(s), [], `tab ${tab}`);
    }
    await snap(s, `phone-${width}`);
    await s.host.locator('[data-cmd="toggle-ribbon-collapse"]').tap();
    await s.settle();
    assert.equal((await heights()).card, 0);
  });
}

test('a phone on its side starts with the ribbon closed too, and turning it back keeps what the user chose', async (t) => {
  const s = await openPhone(t, 844, 390);
  const card = s.host.locator('.rs-ribbon-card');
  assert.equal(await card.count(), 0);
  await s.host.locator('[data-cmd="toggle-ribbon-collapse"]').tap();
  await s.page.setViewportSize({ width: 390, height: 844 });
  await s.settle();
  assert.equal(await card.count(), 1);
});

test('a narrow place in a wide page gets the same layout, with a mouse', async (t) => {
  const s = await open(t, { grid: { style: 'display:block;width:380px;height:560px' } });
  await s.settle();
  assert.equal(await s.host.locator('.rs-ribbon-card').count(), 0);
  assert.deepEqual(await misfits(s), []);
});

test('one finger scrolls, two zoom, and neither changes the selection', async (t) => {
  const s = await openPhone(t, 390, 780);
  const fingers = await fingersOf(s);
  const from = { x: 200, y: 500 };
  // Held at the end, so that the sheet does not glide on.
  await fingers.move(from, { x: 200, y: 340 }, { hold: 150 });
  const scrolled = await view(s);
  assert.ok(Math.abs(scrolled.y - 160) <= 1, `scrolled by ${scrolled.y}`);
  assert.equal(scrolled.address, 'A1');

  await fingers.move(from, { x: 200, y: 400 });
  await s.page.waitForTimeout(400);
  const flicked = (await view(s)).y;
  assert.ok(flicked > 270, `a flick glides on, not only to ${flicked}`);

  const heldRow = async () => {
    const { y, zoom } = await view(s);
    return y + 300 / zoom;
  };
  const held = await heldRow();
  const box = await s.host.locator('.rs-canvas').boundingBox();
  const at = (x) => ({ x: box.x + x, y: box.y + 300 });
  await fingers.move([at(170), at(230)], [at(140), at(260)]);
  const zoomed = await view(s);
  assert.equal(zoomed.zoom, 2);
  assert.equal(zoomed.address, 'A1');
  assert.ok(Math.abs((await heldRow()) - held) < 4, 'the cell between the fingers stays there');
});

test('a tap selects without the keyboard, a second one types, the corner extends the selection', async (t) => {
  const s = await openPhone(t, 390, 780);
  const fingers = await fingersOf(s);
  await s.fill([['a', '1'], ['b', '2'], ['c', '3']]);
  const mode = () => s.host.evaluate((el) => [el.inputController.isEditing, el.cellMirrorElement.inputMode]);
  const tap = async (row, col) => {
    const p = await centre(s, row, col);
    await s.page.touchscreen.tap(p.x, p.y);
    await s.settle();
  };

  // The sheet no longer glides after a flick: the next tap selects.
  await fingers.move({ x: 200, y: 600 }, { x: 200, y: 560 });
  await fingers.move({ x: 200, y: 300 }, { x: 200, y: 700 });
  await s.page.waitForTimeout(1200);
  await tap(1, 0);
  assert.equal((await view(s)).address, 'A2');
  await tap(0, 0);
  assert.deepEqual(await mode(), [false, 'none']);

  const corner = await s.box(0, 0);
  const to = await centre(s, 2, 1);
  await fingers.move({ x: corner.x + corner.width + 6, y: corner.y + corner.height + 6 }, to);
  assert.equal((await view(s)).address, 'A1:B3');
  assert.deepEqual([await s.show(0, 1), await s.show(2, 0)], ['1', 'c'], 'selecting writes nothing');

  await tap(4, 1);
  await tap(4, 1);
  assert.deepEqual(await mode(), [true, 'text']);
  await s.keys.type('=SUM(');
  await fingers.move(await centre(s, 0, 1), await centre(s, 2, 1));
  await s.keys.type(')');
  await s.keys.press('Enter');
  assert.equal(await s.show(4, 1), '6', 'a finger picks the range of a formula');
  await tap(0, 0);
  assert.deepEqual(await mode(), [false, 'none']);
});

test('a held finger opens the menu of the selection, and lifting it presses nothing', async (t) => {
  const s = await openPhone(t, 390, 780);
  const fingers = await fingersOf(s);
  await s.fill([['a', '1'], ['b', '2']]);
  await fingers.hold(await centre(s, 1, 0));
  await s.page.waitForTimeout(300);
  assert.equal((await view(s)).address, 'A2');
  assert.equal(await s.host.locator('.rs-context-menu').count(), 1);
  assert.deepEqual([await s.show(0, 0), await s.show(1, 0)], ['a', 'b']);
});
