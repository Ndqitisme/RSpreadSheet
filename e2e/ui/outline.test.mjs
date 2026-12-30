/** Row and column groups: the buttons beside the grid, and the grid once it has moved over for them. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const strip = (s, axis) => s.host.locator(`.rs-outline[data-axis="${axis}"]`);
const button = (s, name) => s.host.getByRole('button', { name, exact: true });
const hidden = (s, last) =>
  s.host.evaluate(
    (el, n) => Array.from({ length: n + 1 }, (_, r) => r).filter((r) => el.backend.isRowHidden(0, r)),
    last,
  );

async function grouped(t) {
  const s = await open(t);
  await s.fill([['a'], ['b'], ['c'], ['d'], ['e']]);
  await s.call('editOutline', 0, [[1, 3]], [], 'group');
  await strip(s, 'row').waitFor();
  await s.settle();
  return s;
}

test('Shift+Alt+Right groups the selected rows and the button hides them', async (t) => {
  const s = await open(t);
  await s.fill([['a'], ['b'], ['c'], ['d']]);
  await s.click(1, 0);
  await s.keys.press('Shift+ArrowDown');
  await s.keys.press('Shift+Alt+ArrowRight');
  const hide = button(s, 'Ẩn chi tiết dòng 2–3, cấp 1');
  await hide.waitFor();
  await s.settle();
  const [at, row] = [await hide.boundingBox(), await s.box(3, 0)];
  assert.ok(Math.abs(at.y + at.height / 2 - (row.y + row.height / 2)) <= 1, 'level with the summary row');
  assert.ok(at.x + at.width < row.x);
  await hide.click();
  await button(s, 'Hiện chi tiết dòng 2–3, cấp 1').waitFor();
  assert.deepEqual(await hidden(s, 5), [1, 2]);
  await s.keys.press('Control+z');
  await hide.waitFor();
  assert.deepEqual(await hidden(s, 5), []);
  await s.keys.press('Shift+Alt+ArrowLeft');
  await strip(s, 'row').waitFor({ state: 'hidden' });
});

test('clicks and resize handles hit what is drawn beside the strip', async (t) => {
  const s = await grouped(t);
  await s.call('editOutline', 0, [], [[1, 2]], 'group');
  await strip(s, 'col').waitFor();
  await s.settle();
  await s.click(3, 2);
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'C4');
  const cell = await s.box(3, 2);
  const before = await s.call('getColWidthPx', 0, 2);
  const header = cell.y - (await s.call('getRowOffsetPx', 0, 3)) - 10;
  await s.page.mouse.move(cell.x + cell.width, header);
  await s.page.mouse.down();
  await s.page.mouse.move(cell.x + cell.width + 40, header, { steps: 4 });
  await s.page.mouse.up();
  assert.equal(await s.call('getColWidthPx', 0, 2), before + 40);
});

test('the level buttons show and hide every group, also with the keyboard', async (t) => {
  const s = await grouped(t);
  await button(s, 'Hiện dòng đến cấp 1').click();
  await s.settle();
  assert.deepEqual(await hidden(s, 5), [1, 2, 3]);
  await button(s, 'Hiện dòng đến cấp 1').focus();
  await s.keys.press('ArrowDown');
  await s.keys.press('Enter');
  await s.settle();
  assert.deepEqual(await hidden(s, 5), []);
});

test('the strip and the canvas fit the workspace at every zoom', async (t) => {
  const s = await grouped(t);
  for (const zoom of [0.5, 1.25, 2]) {
    await s.host.evaluate((el, z) => el.renderer.setViewport({ zoom: z }), zoom);
    await s.settle();
    await s.settle();
    const [left, canvas, summary, toggle] = [
      await strip(s, 'row').boundingBox(),
      await s.host.locator('.rs-canvas').boundingBox(),
      await s.box(4, 0),
      await button(s, 'Ẩn chi tiết dòng 2–4, cấp 1').boundingBox(),
    ];
    assert.ok(Math.abs(left.x + left.width - canvas.x) <= 0.5);
    assert.ok(Math.abs(toggle.y + toggle.height / 2 - (summary.y + summary.height / 2)) <= 1);
  }
});
