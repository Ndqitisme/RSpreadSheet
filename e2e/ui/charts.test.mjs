/** Charts made, changed and moved on a sheet. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const ROWS = [
  ['Tháng', 'Doanh thu', 'Chi phí'],
  ['T1', '120', '90'],
  ['T2', '93', '95'],
  ['T3', '66', '100'],
];

const snap = (s, name) =>
  process.env.SHOTS ? s.page.screenshot({ path: `${process.env.SHOTS}/${name}.png` }) : undefined;

async function openWithData(t, options) {
  const s = await open(t, options);
  await s.fill(ROWS);
  await s.click(1, 1);
  const origin = await s.box(0, 0);
  const charts = () =>
    s.host.evaluate((el) =>
      el.backend
        .getSheetDrawings(0)
        .filter((d) => d.chart && !d.hidden)
        .map((d) => ({ id: d.id, x: d.xPx, y: d.yPx, w: d.wPx, h: d.hPx, xml: JSON.parse(el.backend.getChart(0, d.id)).xml })),
    );
  /** A point within the first chart, from its corner. */
  const inside = async (x, y) => {
    const [chart] = await charts();
    return { x: origin.x + chart.x + x, y: origin.y + chart.y + y };
  };
  const shows = async (text) => {
    for (let i = 0; i < 50; i++) {
      if ((await s.drawnTexts()).includes(text)) return;
      await s.page.waitForTimeout(100);
    }
    assert.fail(`the sheet never showed ${text}`);
  };
  return { s, charts, inside, shows };
}

test('Alt+F1 draws a chart that follows its cells, moves, and goes with undo', async (t) => {
  const { s, charts, inside, shows } = await openWithData(t);
  await s.keys.press('Alt+F1');
  await shows('Chi phí');
  await snap(s, 'chart');
  assert.equal((await charts()).length, 1);

  assert.equal((await s.drawnTexts()).includes('8000'), false);
  await s.call('setCellInput', 0, 1, 1, '7300');
  await shows('8000');

  const [before] = await charts();
  const from = await inside(200, 100);
  await s.drag(from, { x: from.x + 35, y: from.y + 61 });
  const [after] = await charts();
  assert.deepEqual([after.x - before.x, after.y - before.y, after.w], [35, 61, before.w]);
  await s.keys.press('Delete');
  await s.settle();
  assert.deepEqual(await charts(), []);
  for (let i = 0; i < 4; i++) await s.keys.press('Control+z');
  await s.settle();
  assert.deepEqual(await charts(), []);
  assert.equal(await s.show(1, 1), '120');
});

test('a chart is made in the dialog and changed after a double click, and both reach the file', async (t) => {
  const { s, charts, inside, shows } = await openWithData(t);
  await s.host.getByRole('button', { name: 'Chèn', exact: true }).click();
  await s.menu('Biểu đồ…').click();
  const dialog = s.host.getByRole('dialog');
  assert.equal(await dialog.getByLabel('Vùng dữ liệu').inputValue(), 'A1:C4');
  await dialog.getByRole('button', { name: 'Đường', exact: true }).click();
  await dialog.getByLabel('Tiêu đề biểu đồ').fill('Kết quả');
  await snap(s, 'chart-dialog');
  await dialog.getByLabel('Tiêu đề biểu đồ').press('Enter');
  await dialog.waitFor({ state: 'detached' });
  await shows('Kết quả');
  assert.match((await charts())[0].xml, /lineChart/);

  const at = await inside(200, 150);
  await s.page.mouse.dblclick(at.x, at.y);
  await dialog.waitFor();
  assert.equal(await dialog.getByLabel('Tiêu đề biểu đồ').inputValue(), 'Kết quả');
  await dialog.getByRole('button', { name: 'Tròn', exact: true }).click();
  await dialog.getByLabel('Chú giải').selectOption('r');
  await dialog.getByLabel('Tiêu đề biểu đồ').press('Enter');
  await dialog.waitFor({ state: 'detached' });
  assert.match((await charts())[0].xml, /pieChart.*<c:legendPos val="r"/s);

  await s.reopen();
  const [saved] = await charts();
  assert.match(saved.xml, /pieChart/);
  await shows('Kết quả');
});

test('the menu of a chart edits and deletes it', async (t) => {
  const { s, charts, inside, shows } = await openWithData(t);
  await s.keys.press('Alt+F1');
  await shows('Chi phí');
  const at = await inside(200, 100);
  await s.page.mouse.click(at.x, at.y, { button: 'right' });
  await s.menu('Sửa biểu đồ…').click();
  const dialog = s.host.getByRole('dialog');
  await dialog.waitFor();
  await s.keys.press('Escape');
  await dialog.waitFor({ state: 'detached' });
  await s.page.mouse.click(at.x, at.y, { button: 'right' });
  await s.menu('Xóa biểu đồ').click();
  await s.settle();
  assert.deepEqual(await charts(), []);
});

test('a reader sees the chart and cannot change it', async (t) => {
  const { s, charts, inside, shows } = await openWithData(t);
  await s.keys.press('Alt+F1');
  await shows('Chi phí');
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  const at = await inside(200, 100);
  await s.page.mouse.dblclick(at.x, at.y);
  await s.settle();
  assert.equal(await s.host.getByRole('dialog').count(), 0);
  await s.keys.press('Delete');
  await s.settle();
  assert.equal((await charts()).length, 1);
});
