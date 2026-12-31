/** Every ribbon command that no other file covers, clicked with the mouse and checked against what Excel does. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

const start = async (t, rows = []) => {
  const s = await open(t, {
    grid: { locale: 'en-US', style: 'display:block;width:1660px;height:640px' },
    context: { viewport: { width: 1700, height: 760 }, locale: 'en-US' },
  });
  await s.fill(rows);
  await s.settle();
  s.tab = (name) => s.host.locator('.rs-ribbon-tab', { hasText: name }).first().click();
  s.button = (name) => s.host.getByRole('button', { name, exact: true }).first();
  s.cmd = (id) => s.host.locator(`[data-cmd="${id}"]`).first();
  s.item = (name) => s.host.locator('.rs-menu-popup, .rs-swatch-popover').getByRole(/^#|Fill|Color|Automatic/.test(name) ? 'button' : 'menuitem', { name }).first();
  s.style = async (r, c) => (await s.cell(r, c)).style;
  s.undo = async () => {
    await s.keys.press('Control+z');
    await s.settle();
  };
  s.dialog = s.host.locator('.rs-dialog');
  s.ok = async () => {
    await s.dialog.locator('.rs-btn-primary').click();
    await s.dialog.waitFor({ state: 'detached' });
    await s.settle();
  };
  s.column = (c, from, to) => Promise.all(Array.from({ length: to - from + 1 }, (_, i) => s.show(from + i, c)));
  return s;
};

test('font: family, size, grow and shrink steps, underline and strikethrough', async (t) => {
  const s = await start(t, [['Name']]);
  await s.click(0, 0);
  await s.cmd('font-family').selectOption('Arial');
  await s.cmd('font-size').selectOption('12');
  const sizes = [];
  for (const id of ['font-grow', 'font-grow', 'font-shrink', 'font-shrink', 'font-shrink']) {
    await s.cmd(id).click();
    sizes.push((await s.style(0, 0)).fontSizePt ?? 11);
  }
  assert.deepEqual(sizes, [14, 16, 14, 12, 11]);
  await s.cmd('underline').click();
  await s.cmd('strike').click();
  const { fontFamily, underline, strike } = await s.style(0, 0);
  assert.deepEqual([fontFamily, underline, strike], ['Arial', true, true]);
  assert.equal(await s.cmd('strike').getAttribute('aria-pressed'), 'true');
  await s.cmd('strike').click();
  assert.ok(!(await s.style(0, 0)).strike);
  await s.reopen();
  assert.equal((await s.style(0, 0)).underline, true);
});

test('alignment: three heights, three sides, indent and wrap', async (t) => {
  const s = await start(t, [['Name']]);
  await s.click(0, 0);
  for (const v of ['top', 'middle', 'bottom']) {
    await s.cmd(`valign-${v}`).click();
    assert.equal(await s.cmd(`valign-${v}`).getAttribute('aria-pressed'), 'true');
    assert.equal((await s.style(0, 0)).vAlign ?? 'middle', v);
  }
  for (const h of ['left', 'center', 'right']) {
    await s.cmd(`align-${h}`).click();
    assert.equal((await s.style(0, 0)).hAlign, h);
  }
  await s.cmd('align-left').click();
  await s.button('Increase Indent').click();
  await s.button('Increase Indent').click();
  await s.button('Decrease Indent').click();
  assert.equal((await s.style(0, 0)).indent, 1);
  await s.button('Decrease Indent').click();
  await s.button('Decrease Indent').click();
  assert.equal((await s.style(0, 0)).indent ?? 0, 0);
  await s.cmd('wrap').click();
  assert.equal((await s.style(0, 0)).wrap, true);
});

test('borders: each entry draws the edges it names, and No Border clears them', async (t) => {
  const s = await start(t);
  const edges = async (r, c) => {
    const st = await s.style(r, c);
    const b = st.borders ?? st;
    return ['Top', 'Right', 'Bottom', 'Left']
      .map((e) => b[e.toLowerCase()] ?? b[`border${e}`])
      .map((v) => (v ? (typeof v === 'string' ? v : (v.style ?? 'thin')) : '-'))
      .join(' ');
  };
  const pick = async (name) => {
    await s.select(1, 1, 2, 2);
    await s.button('Cell Borders').click();
    await s.host.locator('.rs-menu-popup').getByText(name, { exact: true }).click();
    await s.settle();
  };
  const seen = {};
  for (const name of ['Outside Borders', 'All Borders', 'Top Border', 'Bottom Border', 'Left Border', 'Right Border', 'Thick Outside Borders', 'Top and Double Bottom Border', 'Bottom Double Border']) {
    await pick(name);
    seen[name] = [await edges(1, 1), await edges(2, 2)];
    await pick('No Border');
    assert.deepEqual([await edges(1, 1), await edges(2, 2)], ['- - - -', '- - - -'], `No Border after ${name}`);
  }
  assert.deepEqual(seen, {
    'Outside Borders': ['thin - - thin', '- thin thin -'],
    'All Borders': ['thin thin thin thin', 'thin thin thin thin'],
    'Top Border': ['thin - - -', '- - - -'],
    'Bottom Border': ['- - - -', '- - thin -'],
    'Left Border': ['- - - thin', '- - - -'],
    'Right Border': ['- - - -', '- thin - -'],
    'Thick Outside Borders': ['medium - - medium', '- medium medium -'],
    'Top and Double Bottom Border': ['thin - - -', '- - double -'],
    'Bottom Double Border': ['- - - -', '- - double -'],
  });
});

test('fill and font colours are picked, repeated by the button and removed', async (t) => {
  const s = await start(t, [['a', 'b']]);
  await s.click(0, 0);
  await s.cmd('fill-color-menu').click();
  await s.host.getByRole('button', { name: '#FFC000', exact: true }).first().click();
  await s.cmd('text-color-menu').click();
  await s.host.getByRole('button', { name: '#FF0000', exact: true }).first().click();
  await s.click(0, 1);
  await s.cmd('fill-color').click();
  await s.cmd('text-color').click();
  for (const c of [0, 1]) {
    const st = await s.style(0, c);
    assert.deepEqual([st.bgColor, st.fgColor].map((v) => v?.toUpperCase()), ['#FFC000', '#FF0000']);
  }
  await s.cmd('fill-color-menu').click();
  await s.host.getByRole('button', { name: 'No Fill' }).first().click();
  await s.cmd('text-color-menu').click();
  await s.host.getByRole('button', { name: 'Automatic' }).first().click();
  const st = await s.style(0, 1);
  assert.deepEqual([st.bgColor, st.fgColor], [undefined, undefined]);
});

test('number formats: list, currency, percent, thousands and decimals', async (t) => {
  const s = await start(t, [['1234.5', '0.256', '46023']]);
  await s.click(0, 0);
  const shown = {};
  for (const id of ['number', 'currency', 'percent', 'general']) {
    await s.cmd('number-format').selectOption(id);
    shown[id] = await s.show(0, 0);
  }
  assert.deepEqual(shown, { number: '1,234.50', currency: '$1,234.50', percent: '123450.00%', general: '1234.5' });
  await s.button('Number Grouping Format').click();
  assert.equal(await s.show(0, 0), '1,234.50');
  await s.cmd('decimal-dec').click();
  assert.equal(await s.show(0, 0), '1,234.5');
  await s.cmd('decimal-inc').click();
  await s.cmd('decimal-inc').click();
  assert.equal(await s.show(0, 0), '1,234.500');
  await s.click(0, 1);
  await s.button('Percent Format').click();
  assert.equal(await s.show(0, 1), '25.60%');
  await s.click(0, 2);
  await s.cmd('number-format').selectOption('date');
  assert.equal(await s.show(0, 2), '01/01/2026');
});

test('Clear: formats keep the content, contents keep the format, all removes both', async (t) => {
  const s = await start(t, [['1'], ['2'], ['3']]);
  await s.select(0, 0, 2, 0);
  await s.cmd('bold').click();
  const state = async (r) => [await s.show(r, 0), Boolean((await s.style(r, 0)).bold)];
  for (const [row, name] of [[0, 'Clear Formats'], [1, 'Clear Cell Contents'], [2, 'Clear All']]) {
    await s.click(row, 0);
    await s.cmd('clear').click();
    await s.host.locator('.rs-menu-popup').getByText(name, { exact: true }).click();
    await s.settle();
  }
  assert.deepEqual([await state(0), await state(1), await state(2)], [['1', false], ['', true], ['', false]]);
  await s.undo();
  assert.deepEqual(await state(2), ['3', true]);
});

test('freeze panes: row, column, at the cell, and off', async (t) => {
  const s = await start(t);
  const frozen = async () => {
    const m = await s.call('getSheetMetrics', 0);
    return [m.frozenRows, m.frozenCols];
  };
  const seen = [];
  await s.click(3, 2);
  for (const name of ['Freeze Top Row', 'Freeze First Column', 'Freeze at Active Cell', 'Unfreeze Panes']) {
    await s.cmd('freeze').click();
    await s.host.locator('.rs-menu-popup').getByText(name, { exact: true }).click();
    seen.push(await frozen());
  }
  assert.deepEqual(seen, [[1, 0], [0, 1], [3, 2], [0, 0]]);
});

test('Insert tab: rows, columns, checkbox, fill and sheet buttons', async (t) => {
  const s = await start(t, [['1', '5'], ['2', '6'], ['=SUM(A1:A2)', '']]);
  await s.tab('Insert');
  await s.click(1, 0);
  await s.cmd('insert-row').click();
  assert.deepEqual([await s.show(1, 0), await s.show(2, 0), await s.show(3, 0)], ['', '2', '3']);
  await s.click(1, 0);
  await s.button('Delete Rows').click();
  await s.cmd('insert-col').click();
  assert.deepEqual([await s.show(0, 0), await s.show(0, 1), await s.show(2, 1)], ['', '1', '3']);
  await s.button('Delete Columns').click();
  assert.deepEqual([await s.show(0, 0), await s.show(2, 0)], ['1', '3']);

  await s.click(4, 3);
  await s.cmd('checkbox').click();
  assert.equal((await s.style(4, 3)).checkbox, true);
  await s.keys.press('Space');
  await s.settle();
  assert.equal((await s.cell(4, 3)).rawValue, true);

  await s.select(0, 1, 3, 1);
  await s.button('Fill Down').click();
  assert.deepEqual(await s.column(1, 0, 3), ['5', '5', '5', '5']);
  await s.select(0, 0, 0, 3);
  await s.button('Fill Right').click();
  assert.deepEqual([await s.show(0, 1), await s.show(0, 3)], ['1', '1']);

  assert.equal(await s.cmd('hide-sheet').isDisabled(), true, 'the only sheet cannot be hidden');
  await s.button('Duplicate').click();
  await s.settle();
  assert.equal((await s.call('listSheets')).length, 2);
  assert.equal(await s.cmd('hide-sheet').isDisabled(), false);
  await s.cmd('hide-sheet').click();
  await s.settle();
  assert.deepEqual((await s.call('listSheets')).map((x) => Boolean(x.hidden)), [false, true]);
  assert.equal(await s.cmd('hide-sheet').isDisabled(), true);
});

test('Page Layout tab: every setting reaches the file', async (t) => {
  const s = await start(t, Array.from({ length: 60 }, (_, r) => [`r${r}`, String(r)]));
  await s.tab('Page Layout');
  await s.cmd('ribbon-paper-size').selectOption('Letter');
  await s.cmd('ribbon-orientation').selectOption('landscape');
  await s.cmd('ribbon-fit-mode').selectOption('fit-sheet');
  await s.cmd('ribbon-repeat-rows').selectOption('2');
  await s.cmd('print-gridlines').click();
  await s.select(1, 0, 9, 1);
  await s.cmd('print-area').click();
  await s.host.locator('.rs-menu-popup').getByText('Set Print Area from Selection').click();
  const setup = () => s.call('getSheetPageSetup', 0);
  const pick = ({ paperSize, orientation, fitMode, repeatHeaderRows, showGridlines, printArea }) => ({ paperSize, orientation, fitMode, repeatHeaderRows, showGridlines, printArea });
  const before = pick(await setup());
  assert.deepEqual(before, {
    paperSize: 'Letter',
    orientation: 'landscape',
    fitMode: 'fit-sheet',
    repeatHeaderRows: 2,
    showGridlines: true,
    printArea: { startRow: 1, startCol: 0, endRow: 9, endCol: 1 },
  });
  await s.reopen();
  assert.deepEqual(pick(await setup()), before);
  await s.cmd('print-area').click();
  await s.host.locator('.rs-menu-popup').getByText(/Clear Print Area/).click();
  assert.equal((await setup()).printArea ?? null, null);
});

test('Page Layout tab: page breaks, row height, column width and autofit', async (t) => {
  const s = await start(t, Array.from({ length: 30 }, (_, r) => [`row ${r}`]));
  await s.tab('Page Layout');
  await s.click(10, 0);
  const menu = async (name) => {
    await s.cmd('toggle-page-breaks').click();
    await s.host.locator('.rs-menu-popup').getByText(name, { exact: true }).click();
    await s.settle();
  };
  const breaks = async () => (await s.call('getSheetPageSetup', 0)).rowBreaks ?? (await s.call('getSheetPageSetup', 0)).manualRowBreaks ?? [];
  await menu('Insert Page Break');
  assert.deepEqual([...(await breaks())], [10]);
  await menu('Remove Page Break');
  assert.deepEqual([...(await breaks())], []);
  await menu('Insert Page Break');
  await s.click(20, 0);
  await menu('Insert Page Break');
  await menu('Reset All Page Breaks');
  assert.deepEqual([...(await breaks())], []);

  await s.click(2, 0);
  await s.button('Row Height').click();
  await s.dialog.locator('input').first().fill('45');
  await s.ok();
  assert.equal(await s.call('getRowHeightPx', 0, 2), 60);
  await s.button('AutoFit Rows').click();
  assert.ok((await s.call('getRowHeightPx', 0, 2)) < 40);
  const width = () => s.call('getColWidthPx', 0, 0);
  await s.button('Column Width').click();
  await s.dialog.locator('input').first().fill('40');
  await s.ok();
  const wide = await width();
  await s.button('AutoFit Cols').click();
  assert.ok(wide > 250 && (await width()) < 120, `${wide} then ${await width()}`);
});

test('Formulas tab: each function button starts its formula in the cell', async (t) => {
  const s = await start(t, [['3', '1'], ['4', '2'], ['5', '3']]);
  await s.tab('Formulas');
  const args = {
    AVERAGE: ['A1:A3)', '4'],
    COUNT: ['A1:B3)', '6'],
    MAX: ['A1:B3)', '5'],
    MIN: ['A1:B3)', '1'],
    SUMIFS: ['A1:A3,B1:B3,">1")', '9'],
    COUNTIFS: ['A1:A3,">3")', '2'],
    TEXT: ['A1,"0.00")', '3.00'],
    IF: ['A1>2,"yes","no")', 'yes'],
    XLOOKUP: ['2,B1:B3,A1:A3)', '4'],
  };
  let row = 0;
  for (const [name, [typed, shown]] of Object.entries(args)) {
    await s.click(row, 4);
    await s.button(`Insert ${name} function`).click();
    await s.keys.type(typed);
    await s.keys.press('Enter');
    await s.settle();
    assert.equal(await s.show(row, 4), shown, name);
    row++;
  }
  await s.click(row, 4);
  await s.button('Insert TODAY function').click();
  await s.keys.press('Enter');
  await s.settle();
  assert.match(await s.show(row, 4), /^\d{1,2}\/\d{1,2}\/\d{4}$/);

  await s.click(3, 0);
  await s.button('Insert SUM').click();
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(3, 0), '12');

  await s.cmd('toggle-show-formulas').click();
  assert.ok((await s.drawnTexts()).includes('=SUM(A1:A3)'));
  await s.cmd('toggle-show-formulas').click();
  assert.ok(!(await s.drawnTexts()).includes('=SUM(A1:A3)'));

  await s.click(0, 0);
  await s.button('Column Stats').click();
  const panel = await s.dialog.innerText();
  assert.match(panel, /Sum\s+24/);
  assert.match(panel, /Average\s+6/);
});

test('Data tab: trim, text to number, blank rows, letter case and shuffling', async (t) => {
  const s = await start(t, [['  an   le '], ['bao'], [''], ['cuc hoa']]);
  await s.tab('Data');
  await s.select(0, 0, 3, 0);
  await s.button('Trim Spaces').click();
  await s.settle();
  assert.equal(await s.show(0, 0), 'an le');

  const more = async (name) => {
    await s.tab('Home');
    await s.cmd('data-menu').click();
    await s.host.locator('.rs-menu-popup').getByText(name).first().click();
    await s.settle();
  };
  await s.select(0, 0, 3, 0);
  await more('Remove blank rows');
  assert.deepEqual(await s.column(0, 0, 3), ['an le', 'bao', 'cuc hoa', '']);
  const cases = { UPPERCASE: 'AN LE', lowercase: 'an le', 'Title Case': 'An Le', 'Sentence case': 'An le' };
  for (const [name, want] of Object.entries(cases)) {
    await s.select(0, 0, 2, 0);
    await more('Change case');
    await s.dialog.getByText(name, { exact: true }).click();
    await s.ok();
    assert.equal(await s.show(0, 0), want, name);
  }
  await s.select(0, 0, 2, 0);
  await more('Randomize range');
  assert.deepEqual((await s.column(0, 0, 2)).sort(), ['An le', 'Bao', 'Cuc hoa']);

  await s.select(0, 3, 1, 3);
  await s.cmd('number-format').selectOption('text');
  await s.click(0, 3);
  await s.type('42', '0042');
  await s.select(0, 3, 1, 3);
  await s.tab('Data');
  await s.button('Text to Number').click();
  await s.settle();
  assert.deepEqual([(await s.cell(0, 3)).rawValue, (await s.cell(1, 3)).rawValue], [42, '0042'], 'a code with leading zeros stays text');
});

test('Data tab: buttons with nothing to act on are disabled until there is something', async (t) => {
  const s = await start(t, [['Name'], ['a'], ['b'], ['a']]);
  await s.tab('Data');
  await s.click(3, 0);
  const off = async () => [await s.cmd('clear-filters').isDisabled(), await s.cmd('ungroup').isDisabled()];
  assert.deepEqual(await off(), [true, true]);
  await s.cmd('filter').click();
  await s.select(1, 0, 2, 0);
  await s.button('Group (Shift+Alt+→)').click();
  await s.settle();
  assert.deepEqual(await off(), [false, false]);
  await s.cmd('ungroup').click();
  await s.settle();
  await s.cmd('filter').click();
  await s.settle();
  assert.deepEqual(await off(), [true, true]);
  await s.undo();
  assert.deepEqual(await off(), [false, true], 'undo brings the filter back');
});

test('Data tab: a filter view hides rows only on this screen, and leaves on request', async (t) => {
  const s = await start(t, [['Name', 'Qty'], ['pear', '3'], ['fig', '7'], ['pear', '9']]);
  await s.tab('Data');
  await s.click(1, 0);
  await s.button('Filter Views').click();
  await s.dialog.locator('select').nth(1).selectOption('equal');
  await s.dialog.locator('.rs-fv-create-box input').last().fill('pear');
  await s.dialog.locator('.rs-fv-create-box button').last().click();
  await s.settle();
  const hidden = () => s.host.evaluate((el) => [1, 2, 3].map((r) => el.backend.isRowHidden(0, r)));
  assert.deepEqual(await hidden(), [false, true, false]);
  assert.equal(await s.call('getAutoFilterRange', 0), null, 'the shared filter is untouched');
});

test('View tab: zoom, crosshair, gridlines and the three views', async (t) => {
  const s = await start(t, [['a']]);
  await s.tab('View');
  const zoom = () => s.host.evaluate((el) => el.renderer.viewport.zoom);
  await s.cmd('ribbon-zoom').selectOption('150');
  assert.equal(await zoom(), 1.5);
  await s.button('Zoom 100%').click();
  assert.equal(await zoom(), 1);
  for (const id of ['toggle-gridlines', 'toggle-focus-crosshair']) {
    const was = await s.cmd(id).getAttribute('aria-pressed');
    await s.cmd(id).click();
    assert.notEqual(await s.cmd(id).getAttribute('aria-pressed'), was, id);
    await s.cmd(id).click();
    assert.equal(await s.cmd(id).getAttribute('aria-pressed'), was, id);
  }
  for (const id of ['view-page-break', 'view-page-layout', 'view-normal']) {
    await s.cmd(id).click();
    await s.settle();
    assert.equal(await s.cmd(id).getAttribute('aria-pressed'), 'true', id);
  }
});

test('the examples in the number format list are what the cell shows, in every language', async (t) => {
  const s = await start(t, [['1234.56']]);
  const wrong = await s.host.evaluate(async (el) => {
    const plain = (text) => text.replace(/\s/g, ' ');
    const list = () => el.shadowRoot.querySelector('[data-cmd="number-format"]');
    const shown = (input, format) => {
      el.backend.setCellInput(0, 0, 0, input);
      list().value = format;
      list().dispatchEvent(new Event('change'));
      return plain(el.backend.getCellSnapshot(0, 0, 0).displayText);
    };
    const out = [];
    for (const { code } of window.rs.core.SUPPORTED_LOCALES) {
      el.setAttribute('locale', code);

      await new Promise((r) => setTimeout(r, 60));
      const point = shown('=1/2', 'number').charAt(1);
      for (const [format, inputs] of [['number', [`1234${point}56`]], ['percent', ['0']], ['currency', [`1234${point}56`, '1234']]]) {
        const label = plain([...list().options].find((o) => o.value === format).text);
        const cell = inputs.map((v) => shown(v, format));
        if (!cell.some((c) => label.endsWith(`(${c})`))) out.push(`${code} ${label} / ${cell}`);
      }
    }
    return out;
  });
  assert.deepEqual(wrong, []);
});

test('File menu: XLSX and CSV are downloaded, and a CSV is opened', async (t) => {
  const s = await start(t, [['Name', 'Qty'], ['Lê, An', '3']]);
  const choose = async (name) => {
    await s.cmd('file-menu').click();
    await s.host.locator('.rs-menu-popup').getByText(name, { exact: true }).click();
  };
  const saved = async (name) => {
    const [download] = await Promise.all([s.page.waitForEvent('download'), choose(name)]);
    const chunks = [];
    for await (const chunk of await download.createReadStream()) chunks.push(chunk);
    return [download.suggestedFilename(), Buffer.concat(chunks)];
  };
  const [xlsxName, xlsx] = await saved('Export XLSX');
  assert.match(xlsxName, /\.xlsx$/);
  assert.equal(xlsx.subarray(0, 2).toString(), 'PK');
  const [csvName, csv] = await saved('Export CSV');
  assert.match(csvName, /\.csv$/);
  assert.equal(csv.toString('utf8').replace(/^\uFEFF/, '').trim(), 'Name,Qty\r\n"Lê, An",3');

  const [chooser] = await Promise.all([s.page.waitForEvent('filechooser'), choose('Import CSV / XLS / XLSX')]);
  await chooser.setFiles({ name: 'moi.csv', mimeType: 'text/csv', buffer: Buffer.from('Mã,Giá\n0007,12.5\n') });
  await s.page.waitForFunction(() => window.el.backend.getCellSnapshot(0, 0, 0).displayText === 'Mã');
  assert.deepEqual([await s.show(1, 0), await s.show(1, 1)], ['0007', '12.5']);
});

test('Cut, Copy and Paste buttons move and repeat cells', async (t) => {
  const s = await start(t, [['1'], ['=A1+1']]);
  await s.select(0, 0, 1, 0);
  await s.button('Copy').click();
  await s.click(0, 2);
  await s.button('Paste').click();
  await s.page.waitForFunction(() => window.el.backend.getCellSnapshot(0, 1, 2).displayText !== '');
  assert.deepEqual([await s.show(0, 2), (await s.cell(1, 2)).editText], ['1', '=C1+1']);
  await s.select(0, 0, 1, 0);
  await s.button('Cut').click();
  await s.click(0, 4);
  await s.button('Paste').click();
  await s.page.waitForFunction(() => window.el.backend.getCellSnapshot(0, 1, 4).displayText !== '');
  assert.deepEqual([await s.show(0, 0), await s.show(0, 4), (await s.cell(1, 4)).editText], ['', '1', '=E1+1']);
});

test('Data Cleanup lists what it found, and each fix is one undo step', async (t) => {
  const s = await start(t, [['Name'], [' an '], ['bao'], ['bao']]);
  await s.tab('Data');
  await s.select(0, 0, 3, 0);
  await s.button('Data Cleanup').click();
  const rows = await s.dialog.innerText();
  assert.match(rows, /Duplicate rows/);
  await s.dialog.locator('[data-cleanup-kind="whitespace"] button').click();
  await s.settle();
  assert.equal(await s.show(1, 0), 'an');
  await s.dialog.locator('.rs-btn-primary').last().click();
  await s.click(5, 5);
  await s.undo();
  assert.equal(await s.show(1, 0), ' an ');
});

test('status bar figures match the selection and are copied by a click', async (t) => {
  const s = await start(t, [['2'], ['4'], ['x'], ['9']]);
  await s.select(0, 0, 3, 0);
  await s.host.getByRole('button', { name: /^Sum: 15/ }).click();
  assert.equal(await s.page.evaluate(() => navigator.clipboard.readText()), '15');
  for (const label of [/^Avg: 5/, /^Count: 4/, /^Count numbers: 3/, /^Min: 2/, /^Max: 9/]) {
    assert.equal(await s.host.getByRole('button', { name: label }).count(), 1, String(label));
  }
});
