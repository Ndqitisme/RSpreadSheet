/** Page break preview driven with the mouse, as in Excel. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

/** 120 rows of 3 columns in the page break preview; a tall bottom margin keeps the first breaks on screen. */
async function preview(t, setup = {}) {
  const s = await open(t);
  await s.host.evaluate((el, patch) => {
    el.backend.batch(() => {
      for (let r = 0; r < 120; r++) for (let c = 0; c < 3; c++) el.backend.setCellInput(0, r, c, `${r + 1}`);
    });
    el.backend.setSheetPageSetup(0, patch);
    el.setZoomPercent(50);
    el.setViewMode('page-break');
  }, { marginsMm: { bottom: 150 }, ...setup });
  await s.settle();
  return s;
}

const plan = (s) => s.host.evaluate((el) => el.computePrintPlan());
const setup = (s) => s.host.evaluate((el) => el.backend.getSheetPageSetup(0));

/** Drags the line above row `from` to the top of row `to`. */
async function dragRowLine(s, from, to) {
  const [a, b] = [await s.box(from, 1), await s.box(to, 1)];
  await s.drag({ x: a.x + 12, y: a.y }, { x: b.x + 12, y: b.y });
}

test('dragging an automatic break up makes it a manual one, saved in the file and undone in one step', async (t) => {
  const s = await preview(t);
  const [first] = (await plan(s)).rowBreaks;
  const before = await plan(s);
  await dragRowLine(s, first, 10);
  let now = await plan(s);
  assert.deepEqual([now.rowBreaks[0], now.manualRowBreaks], [10, [10]]);
  assert.equal(now.scale, 1);

  await s.host.evaluate((el) => el.backend.undo());
  assert.deepEqual(await plan(s), before);
  await s.host.evaluate((el) => el.backend.redo());
  await s.reopen();
  now = await plan(s);
  assert.deepEqual([now.rowBreaks[0], now.manualRowBreaks], [10, [10]]);
});

test('dragging a break down past what the page holds prints the sheet smaller, no more than needed', async (t) => {
  const s = await preview(t);
  const [first] = (await plan(s)).rowBreaks;
  const target = first + 5;
  await dragRowLine(s, first, target);
  const { rowBreaks, manualRowBreaks } = await plan(s);
  assert.deepEqual([rowBreaks[0], manualRowBreaks], [target, [target]]);
  const { fitMode, scalePercent } = await setup(s);
  assert.equal(fitMode, 'actual');
  assert.ok(scalePercent < 100);
  const larger = await s.host.evaluate((el, pct) => el.computePrintPlan({ scalePercent: pct }), scalePercent + 1);
  assert.ok(larger.rowBreaks[0] < target);
  assert.match(await s.host.locator('.rs-notice').textContent(), new RegExp(`${scalePercent}%`));
});

test('a break moves both ways across the merged title of a table', async (t) => {
  const s = await preview(t);
  await s.host.evaluate((el) => {
    el.backend.batch(() => {
      for (let c = 0; c < 9; c++) {
        el.backend.setCellInput(0, 1, c, `${c}`);
        el.backend.setColWidth(0, c, 130);
      }
    });
    el.backend.mergeRange(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 8 });
    el.backend.mergeRange(0, { startRow: 5, startCol: 0, endRow: 24, endCol: 0 });
  });
  await s.settle();
  const [first] = (await plan(s)).colBreaks;
  const dragCol = async (from, to) => {
    const [a, b] = [await s.box(4, from), await s.box(4, to)];
    await s.drag({ x: a.x, y: a.y + 5 }, { x: b.x, y: b.y + 5 });
    const { colBreaks, manualColBreaks } = await plan(s);
    assert.deepEqual([colBreaks[0], manualColBreaks], [to, [to]]);
  };
  await dragCol(first, first + 1);
  await dragCol(first + 1, first);
  await dragCol(first, first - 2);

  await dragRowLine(s, (await plan(s)).rowBreaks[0], 10);
  assert.deepEqual((await plan(s)).manualRowBreaks, [10]);
  assert.equal((await plan(s)).rowBreaks[0], 10);
});

test('a break dropped off the printed area, or dragged and cancelled, leaves what was there', async (t) => {
  const s = await preview(t, { manualRowBreaks: [20, 40] });
  const a = await s.box(20, 1);
  await s.page.mouse.move(a.x + 12, a.y);
  assert.equal(await s.host.evaluate((el) => el.canvasElement.style.cursor), 'row-resize');
  await s.page.mouse.down();
  await s.page.mouse.move(a.x + 12, a.y - 60, { steps: 4 });
  await s.keys.press('Escape');
  await s.page.mouse.up();
  await s.settle();
  assert.deepEqual((await setup(s)).manualRowBreaks, [20, 40]);
  assert.equal(await s.host.evaluate((el) => el.renderer.pageBreaks.dragged), undefined);

  const head = await s.box(0, 1);
  await s.drag({ x: a.x + 12, y: a.y }, { x: a.x + 12, y: head.y - 6 });
  assert.deepEqual((await setup(s)).manualRowBreaks, [40]);
});

test('"fit all columns" is kept while a row break moves, and given up only for a column break', async (t) => {
  const s = await preview(t, { fitMode: 'fit-columns' });
  await dragRowLine(s, (await plan(s)).rowBreaks[0], 10);
  assert.equal((await setup(s)).fitMode, 'fit-columns');
  assert.equal((await plan(s)).rowBreaks[0], 10);

  await s.click(18, 1);
  await s.host.locator('.rs-ribbon-tab', { hasText: 'Bố cục trang' }).click();
  const breaks = s.host.locator('[data-cmd="toggle-page-breaks"]');
  await breaks.click();
  await s.menu('Chèn ngắt trang').click();
  assert.deepEqual((await setup(s)).manualRowBreaks, [10, 18]);
  assert.deepEqual((await setup(s)).manualColBreaks, []);

  await s.host.evaluate((el) => el.inputController.selectWholeCols(2, 2, false));
  await breaks.click();
  await s.menu('Chèn ngắt trang').click();
  assert.deepEqual((await plan(s)).colBreaks, [2]);
  assert.equal((await setup(s)).fitMode, 'actual');

  await s.click(18, 1);
  await breaks.click();
  await s.menu('Xóa ngắt trang').click();
  assert.deepEqual((await setup(s)).manualRowBreaks, [10]);
  await s.click(5, 1, { button: 'right' });
  await s.menu('Đặt lại tất cả ngắt trang').click();
  const { manualRowBreaks, manualColBreaks } = await setup(s);
  assert.deepEqual([manualRowBreaks, manualColBreaks], [[], []]);
});

test('dragging an edge of the printed area sets the print area', async (t) => {
  const s = await preview(t);
  const [right, inner] = [await s.box(5, 3), await s.box(5, 2)];
  await s.drag({ x: right.x, y: right.y + 5 }, { x: inner.x, y: inner.y + 5 });
  assert.deepEqual((await setup(s)).printArea, { startRow: 0, startCol: 0, endRow: 119, endCol: 1 });
  const top = await s.box(0, 0);
  const below = await s.box(4, 0);
  await s.drag({ x: top.x + 12, y: top.y + 1 }, { x: top.x + 12, y: below.y });
  assert.deepEqual((await setup(s)).printArea, { startRow: 4, startCol: 0, endRow: 119, endCol: 1 });
});

test('a break before filtered-out rows still breaks, and a read-only sheet has nothing to drag', async (t) => {
  const s = await preview(t, { manualRowBreaks: [20] });
  await s.host.evaluate((el) => el.backend.setHidden(0, 'row', [[20, 24]], true));
  assert.equal((await plan(s)).rowBreaks.includes(25), true);
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  await dragRowLine(s, 25, 10);
  assert.deepEqual((await setup(s)).manualRowBreaks, [20]);
});

test('the title rows of a table below a letterhead repeat on every page', async (t) => {
  const s = await preview(t);
  await s.select(4, 0, 5, 2);
  await s.host.locator('.rs-ribbon-tab', { hasText: 'Bố cục trang' }).click();
  const repeat = s.host.locator('[data-cmd="ribbon-repeat-rows"]');
  await repeat.selectOption('selection');
  assert.deepEqual((await setup(s)).titleRows, [4, 5]);
  assert.equal(await repeat.evaluate((el) => el.selectedOptions[0].textContent), 'Lặp dòng tiêu đề: 5–6');
  await s.keys.press('Control+p');
  const dialog = s.host.getByRole('dialog');
  await dialog.waitFor();
  assert.equal(await dialog.getByLabel('Lặp dòng tiêu đề').inputValue(), '2');
  assert.equal(await dialog.getByLabel('Bắt đầu từ dòng').inputValue(), '5');
});

test('A5 paper is kept in the file', async (t) => {
  const s = await preview(t, { paperSize: 'A5' });
  const { paperWidthMm } = await plan(s);
  await s.reopen();
  assert.equal((await setup(s)).paperSize, 'A5');
  assert.deepEqual([paperWidthMm, (await plan(s)).paperWidthMm], [148, 148]);
});
