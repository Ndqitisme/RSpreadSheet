/** Copy, cut and paste through the system clipboard. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const put = (s, plain, html) =>
  s.page.evaluate(
    ([p, h]) =>
      navigator.clipboard.write([
        new ClipboardItem({
          'text/plain': new Blob([p], { type: 'text/plain' }),
          ...(h ? { 'text/html': new Blob([h], { type: 'text/html' }) } : {}),
        }),
      ]),
    [plain, html],
  );

test.describe('clipboard', { concurrency: false }, () => {
  test('Ctrl+C and Ctrl+V shift formulas and keep formatting', async (t) => {
    const s = await open(t);
    await s.fill([['1', '=A1*2'], ['5']]);
    await s.call('setRangeStyle', 0, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }, { bold: true });
    await s.click(0, 1);
    await s.keys.press('Control+c');
    await s.click(1, 1);
    await s.keys.press('Control+v');
    await s.settle();
    const cell = await s.cell(1, 1);
    assert.deepEqual([cell.formula, cell.displayText, cell.style.bold], ['=A2*2', '10', true]);
    assert.equal(await s.page.evaluate(() => navigator.clipboard.readText()), '2');
  });

  test('cut moves the cells once and undoes in one step', async (t) => {
    const s = await open(t);
    await s.fill([['1', '=A1*2']]);
    await s.click(0, 1);
    await s.keys.press('Control+x');
    await s.click(3, 3);
    await s.keys.press('Control+v');
    await s.settle();
    assert.equal((await s.cell(3, 3)).formula, '=A1*2');
    assert.equal(await s.show(0, 1), '');
    await s.keys.press('Control+z');
    assert.deepEqual([await s.show(0, 1), await s.show(3, 3)], ['2', '']);
  });

  test('content copied from Excel', async (t) => {
    const s = await open(t);
    const html = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>
      .xl65 {mso-number-format:"\\@";} .xl66 {mso-number-format:"\\#\\,\\#\\#0\\.0";}</style></head><body><table>
      <tr><td style="font-weight:700">Mã</td><td></td><td>Tiền</td></tr>
      <tr><td class=xl65>123456789012345678</td><td></td><td class=xl66 align=right>1.234,5</td></tr></table></body></html>`;
    await s.click(1, 1);
    await put(s, 'Mã\t\tTiền\r\n123456789012345678\t\t1.234,5\r\n', html);
    await s.keys.press('Control+v');
    await s.settle();
    assert.deepEqual([await s.show(1, 1), await s.show(1, 2), await s.show(1, 3)], ['Mã', '', 'Tiền']);
    assert.equal((await s.cell(1, 1)).style.bold, true);
    assert.equal(await s.show(2, 1), '123456789012345678', 'an 18 digit code must keep every digit');
    await s.call('setCellInput', 0, 5, 0, '=D3*2');
    assert.equal(await s.show(5, 0), '2.469,0', 'the pasted number calculates, and its format comes along');
  });

  test('plain text and the context menu paste what another program copied', async (t) => {
    const s = await open(t);
    await s.fill([['cũ']]);
    await s.click(0, 0);
    await s.keys.press('Control+c');
    await put(s, 'mới\t2\nba\t4');
    await s.click(2, 0, { button: 'right' });
    await s.menu('Dán').click();
    await s.page.waitForFunction(() => window.book.getCellSnapshot(0, 2, 0).displayText !== '');
    assert.deepEqual([await s.show(2, 0), await s.show(3, 1)], ['mới', '4']);
  });

  test('copy and paste work on a page without HTTPS', async (t) => {
    const s = await open(t);
    await s.page.evaluate(() => Object.defineProperty(navigator, 'clipboard', { value: undefined }));
    await s.fill([['x', '=1+1']]);
    await s.select(0, 0, 0, 1);
    await s.keys.press('Control+c');
    await s.click(4, 0);
    await s.keys.press('Control+v');
    await s.settle();
    assert.deepEqual([await s.show(4, 0), await s.show(4, 1)], ['x', '2']);
  });

  test('copying text in the formula bar is left to the browser', async (t) => {
    const s = await open(t);
    await s.fill([['toàn bộ nội dung']]);
    await s.click(0, 0);
    await s.host.locator('.rs-formula-input').evaluate((el) => {
      el.focus();
      el.setSelectionRange(0, 4);
    });
    await s.keys.press('Control+c');
    assert.equal(await s.page.evaluate(() => navigator.clipboard.readText()), 'toàn');
  });

  test('real Excel Desktop CF_HTML keeps <style> classes, clean multiline text, and currency numbers', async (t) => {
    const s = await open(t, { grid: { locale: 'en-US' } });
    const cfHtml = [
      'Version:0.9',
      'StartHTML:0000000105',
      'EndHTML:0000002000',
      '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">',
      '<head><style>',
      '<!--table {mso-displayed-decimal-separator:"\\."; mso-displayed-thousand-separator:"\\,";}',
      '.xl65 {color:white; font-weight:700; background:#4472C4; mso-pattern:black none;}',
      '.xl66 {mso-number-format:"\\@";}',
      '.xl67 {mso-number-format:"\\0022$\\0022\\#\\,\\#\\#0\\.00";}',
      '.xl68 {white-space:normal;}',
      '.xl69 {mso-number-format:Percent;}',
      '.xl70 {font-style:italic; text-decoration:underline; text-underline-style:single;}',
      '.xl71 {text-align:center;}',
      '-->',
      '</style></head>',
      '<body><table><!--StartFragment-->',
      '<tr><td class=xl65>Header</td><td class=xl66>00123</td><td class=xl67 align=right>$1,250.50</td><td class=xl68>Dòng 1<br>\r\n    Dòng 2</td></tr>',
      '<tr><td class=xl69 align=right>12.5%</td><td class=xl70>Styled</td><td colspan=2 class=xl71>Merged</td></tr>',
      '<!--EndFragment--></table></body></html>',
    ].join('\r\n');
    const tsv = 'Header\t00123\t$1,250.50\t"Dòng 1\nDòng 2"\r\n12.5%\tStyled\tMerged\t\r\n';
    await s.click(0, 0);
    await put(s, tsv, cfHtml);
    await s.keys.press('Control+v');
    await s.settle();

    const header = await s.cell(0, 0);
    assert.equal(header.displayText, 'Header');
    assert.equal(header.style.bold, true);
    assert.equal(header.style.fgColor?.toUpperCase(), '#FFFFFF');
    assert.equal(header.style.bgColor?.toUpperCase(), '#4472C4');

    const code = await s.cell(0, 1);
    assert.equal(code.displayText, '00123');
    assert.equal(code.valueKind, 'text');

    const money = await s.cell(0, 2);
    assert.equal(money.valueKind, 'number');
    assert.equal(money.rawValue, 1250.5);
    await s.call('setCellInput', 0, 3, 2, '=C1*2');
    assert.equal(await s.show(3, 2), '$2,501.00');

    const multi = await s.cell(0, 3);
    assert.equal(multi.displayText, 'Dòng 1\nDòng 2');
    assert.equal(multi.style.wrap, true);

    const styled = await s.cell(1, 1);
    assert.equal(styled.style.italic, true);
    assert.equal(styled.style.underline, true);

    const merged = await s.cell(1, 2);
    assert.equal(merged.style.hAlign, 'center');
    assert.deepEqual(await s.call('listMergedRegions', 0), [{ startRow: 1, startCol: 2, endRow: 1, endCol: 3 }]);
  });
});
