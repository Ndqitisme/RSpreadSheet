/** Files made by other programs. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';
import { unzip, xlsx } from './zip.mjs';

const load = (s, bytes) =>
  s.host.evaluate((el, b64) => el.loadBytes(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))), Buffer.from(bytes).toString('base64'));
const save = async (s) =>
  Buffer.from(
    await s.host.evaluate(async (el) => {
      const bytes = await el.saveXlsx();
      let text = '';
      for (const b of bytes) text += String.fromCharCode(b);
      return btoa(text);
    }),
    'base64',
  );

test('formulas saved without results, as openpyxl writes them, are calculated', async (t) => {
  const s = await open(t);
  await load(s, xlsx('<sheetData><row r="1"><c r="A1"><v>4</v></c><c r="B1"><f>A1*10</f></c><c r="C1"><f>B1+1</f><v></v></c></row></sheetData>'));
  assert.deepEqual((await s.drawnTexts()).slice(0, 3), ['4', '40', '41']);
  await s.click(0, 1);
  assert.equal(await s.formula, '=A1*10');
});

test('error values, booleans, inline strings and rich text', async (t) => {
  const s = await open(t);
  await load(s, xlsx(`<sheetData><row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c><c r="B1" t="b"><v>1</v></c>
    <c r="C1" t="inlineStr"><is><t xml:space="preserve"> đầu cuối </t></is></c>
    <c r="D1" t="inlineStr"><is><r><t>hai </t></r><r><rPr><b/></rPr><t>phần</t></r></is></c></row></sheetData>`));
  assert.deepEqual(
    [await s.show(0, 0), await s.show(0, 1), await s.show(0, 2), await s.show(0, 3)],
    ['#DIV/0!', 'TRUE', ' đầu cuối ', 'hai phần'],
  );
});

test('frozen panes, sizes and merged cells line up with what is clicked', async (t) => {
  const s = await open(t);
  await load(s, xlsx(`<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>
    <cols><col min="1" max="1" width="30" customWidth="1"/><col min="3" max="3" width="4" customWidth="1"/></cols>
    <sheetData><row r="1" ht="40" customHeight="1"><c r="A1"><v>1</v></c><c r="B1"><v>99</v></c></row>${Array.from({ length: 90 }, (_, i) => `<row r="${i + 2}"><c r="B${i + 2}"><v>${i + 2}</v></c></row>`).join('')}</sheetData>
    <mergeCells count="1"><mergeCell ref="D4:E6"/></mergeCells>`));
  const name = () => s.host.locator('.rs-name-box').inputValue();
  for (const [r, c, expected] of [[0, 0, /^A1$/], [1, 1, /^B2$/], [4, 4, /^D4/]]) {
    await s.click(r, c);
    assert.match(await name(), expected);
  }
  await s.page.mouse.wheel(0, 800);
  await s.settle();
  await s.click(34, 1);
  assert.equal(await name(), 'B35');
  await s.click(0, 0);
  assert.equal(await name(), 'A1');
});

test('charts and other parts the grid does not show survive an edit', async (t) => {
  const s = await open(t);
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const drawing = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>';
  await load(
    s,
    xlsx(
      `<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
       <conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>
       <dataValidations count="1"><dataValidation type="list" sqref="B1:B9"><formula1>"x,y"</formula1></dataValidation></dataValidations>
       <drawing r:id="rId1"/>`,
      { 'xl/drawings/drawing1.xml': { text: drawing, type: 'application/vnd.openxmlformats-officedocument.drawing+xml' } },
      `<Relationship Id="rId1" Type="${rel}/drawing" Target="../drawings/drawing1.xml"/>`,
    ),
  );
  await s.click(0, 0);
  await s.type('9');
  const parts = unzip(await save(s));
  assert.equal(parts['xl/drawings/drawing1.xml'], drawing);
  const sheet = parts['xl/worksheets/sheet1.xml'];
  assert.match(sheet, /<drawing /);
  assert.match(sheet, /<conditionalFormatting[\s\S]*greaterThan/);
  assert.match(sheet, /<dataValidation [\s\S]*x,y/);
  assert.match(sheet, /<v>9<\/v>/);
});

test('a damaged file is refused with a message and the open workbook stays', async (t) => {
  const s = await open(t, { allow: /./ });
  await s.fill([['giữ lại']]);
  const bytes = xlsx('<sheetData/>').subarray(0, 300);
  const message = await load(s, bytes).then(() => '', (e) => e.message);
  assert.ok(message.length > 10);
  assert.equal(await s.show(0, 0), 'giữ lại');
});

test('semicolon CSV from Vietnamese Excel and comma CSV from English Excel', async (t) => {
  const s = await open(t);
  await load(s, Buffer.from('\ufeffMã;Giá\r\n0123;1.234,5\r\n', 'utf8'));
  assert.deepEqual([await s.show(1, 0), (await s.cell(1, 1)).rawValue], ['0123', 1234.5]);
  const en = await open(t, { grid: { locale: 'en-US' } });
  await load(en, Buffer.from('Code,Price\r\n0123,"1,234.5"\r\n', 'utf8'));
  assert.deepEqual([await en.show(1, 0), (await en.cell(1, 1)).rawValue], ['0123', 1234.5]);
});
