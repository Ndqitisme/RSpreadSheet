/** Pictures on a sheet, handled with the mouse and the keyboard. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';
import { unzip, xlsx } from './zip.mjs';

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==',
  'base64',
);
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const point = (tag, col, row) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

/** One picture over `B2:C5`: 240 by 120 pixels at (120, 30). */
const withPicture = () =>
  xlsx('<sheetData><row r="3"><c r="B3"><v>7</v></c></row></sheetData><drawing r:id="rId1"/>', {
    'xl/drawings/drawing1.xml': {
      type: 'application/vnd.openxmlformats-officedocument.drawing+xml',
      text: `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><xdr:twoCellAnchor>${point('from', 1, 1)}${point('to', 3, 5)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    },
    'xl/drawings/_rels/drawing1.xml.rels': {
      text: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/image" Target="../media/image1.png"/></Relationships>`,
    },
    'xl/media/image1.png': { type: 'image/png', text: PNG },
  }, `<Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/>`);

async function openPicture(t, options) {
  const s = await open(t, options);
  await s.host.evaluate(
    (el, b64) => el.loadBytes(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))),
    withPicture().toString('base64'),
  );
  await s.settle();
  const origin = await s.box(0, 0);
  return {
    s,
    at: (x, y) => ({ x: origin.x + x, y: origin.y + y }),
    pictures: () =>
      s.host.evaluate((el) =>
        el.backend.getSheetDrawings(0).filter((d) => !d.hidden).map((d) => [d.xPx, d.yPx, d.wPx, d.hPx]),
      ),
    cursor: () => s.host.evaluate((el) => el.canvasElement.style.cursor),
  };
}

test('a picture is dragged, resized by its corner, and both are undone', async (t) => {
  const { s, at, pictures, cursor } = await openPicture(t);
  assert.deepEqual(await pictures(), [[120, 30, 240, 120]]);

  await s.drag(at(200, 80), at(235, 141));
  assert.deepEqual(await pictures(), [[155, 91, 240, 120]]);
  assert.equal(await cursor(), 'move');

  const corner = at(155 + 240, 91 + 120);
  await s.page.mouse.move(corner.x, corner.y);
  assert.equal(await cursor(), 'nwse-resize');
  await s.drag(corner, at(155 + 300, 91 + 125));
  assert.deepEqual(await pictures(), [[155, 91, 300, 150]], 'a corner keeps the proportions');
  await s.drag(at(155 + 300, 91 + 75), at(155 + 200, 91 + 75));
  assert.deepEqual(await pictures(), [[155, 91, 200, 150]], 'a side does not');

  for (let i = 0; i < 3; i++) await s.keys.press('Control+z');
  await s.settle();
  assert.deepEqual(await pictures(), [[120, 30, 240, 120]]);
  await s.keys.press('Control+y');
  await s.settle();
  assert.deepEqual(await pictures(), [[155, 91, 240, 120]]);
});

test('keys act on the selected picture, and on cells again once a cell is clicked', async (t) => {
  const { s, at, pictures } = await openPicture(t);
  const picture = at(200, 80);
  await s.page.mouse.click(picture.x, picture.y);
  await s.keys.press('ArrowRight');
  await s.keys.press('Control+ArrowDown');
  await s.settle();
  assert.deepEqual(await pictures(), [[125, 31, 240, 120]]);

  await s.keys.press('Escape');
  await s.click(2, 0);
  await s.keys.press('ArrowRight');
  await s.keys.press('Delete');
  await s.settle();
  assert.equal(await s.show(2, 1), '', 'the cell was cleared');
  assert.equal((await pictures()).length, 1);

  await s.page.mouse.click(picture.x, picture.y);
  await s.keys.press('Delete');
  await s.settle();
  assert.deepEqual(await pictures(), []);
  const parts = unzip(
    Buffer.from(
      await s.host.evaluate(async (el) => [...(await el.saveXlsx())].map((b) => String.fromCharCode(b)).join('')),
      'latin1',
    ),
  );
  assert.equal(parts['xl/media/image1.png'], undefined, 'the file does not keep the deleted picture');
  await s.keys.press('Control+z');
  await s.settle();
  assert.equal((await pictures()).length, 1);
});

test('a picture is deleted from its menu, and Escape during a drag puts it back', async (t) => {
  const { s, at, pictures } = await openPicture(t);
  const [from, to] = [at(200, 80), at(420, 200)];
  await s.page.mouse.move(from.x, from.y);
  await s.page.mouse.down();
  await s.page.mouse.move(to.x, to.y, { steps: 4 });
  await s.keys.press('Escape');
  await s.page.mouse.up();
  await s.settle();
  assert.deepEqual(await pictures(), [[120, 30, 240, 120]]);

  await s.page.mouse.click(from.x, from.y, { button: 'right' });
  await s.menu('Xóa hình').click();
  await s.settle();
  assert.deepEqual(await pictures(), []);
});

test('a reader cannot take hold of a picture', async (t) => {
  const { s, at, pictures, cursor } = await openPicture(t);
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  await s.drag(at(200, 80), at(300, 200));
  assert.deepEqual(await pictures(), [[120, 30, 240, 120]]);
  assert.notEqual(await cursor(), 'move');
});
