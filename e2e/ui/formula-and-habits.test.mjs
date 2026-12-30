/**
 * Real Headless Browser E2E Tests for Excel Formula Auto-Close, Syntax-Error Draft Preservation,
 * and Everyday Excel/Google Sheets Habits.
 * Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

test('auto-closes missing `)` on inline & formula bar, and preserves draft in Edit mode on syntax error until fixed or Escaped', async (t) => {
  const s = await open(t);
  await s.fill([['10'], ['20'], ['30']]);

  // 1. Missing `)` auto-completes on Enter (`=SUM(A1:A3` -> `=SUM(A1:A3)` = 60)
  await s.click(0, 1); // B1
  await s.keys.type('=SUM(A1:A3');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(0, 1), '60');
  assert.equal((await s.cell(0, 1)).formula, '=SUM(A1:A3)');

  // 2. Broken syntax `=SUM(A1+` + Enter shows error banner, keeps `=SUM(A1+` inside inline editor & formula bar,
  //    then typing `A2` + Enter auto-closes to `=SUM(A1+A2)` = 30 and dismisses error banner!
  await s.fill([['10', '60'], ['20', '999'], ['30', '']]);
  await s.click(1, 1); // B2 (currently 999)
  await s.keys.type('=SUM(A1+');
  await s.keys.press('Enter');
  await s.settle();

  const banner = s.host.locator('.rs-error-banner');
  assert.equal(await banner.isVisible(), true, 'syntax error banner must be visible');
  assert.equal(await s.show(1, 1), '999', 'old cell value in backend must remain 999 while draft is open');
  assert.equal(await s.formula, '=SUM(A1+', 'formula bar must preserve exact draft');
  assert.equal(
    await s.host.locator('.rs-cell-mirror').inputValue(),
    '=SUM(A1+',
    'inline cell editor must preserve exact draft',
  );

  // Accidental click on another non-Point-Mode cell when broken string draft `="unclosed` is open blocks cell jump;
  // here user continues typing `A2` right after `=SUM(A1+` and presses Enter -> `=SUM(A1+A2)` = 30!
  await s.keys.type('A2');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(1, 1), '30');
  assert.equal((await s.cell(1, 1)).formula, '=SUM(A1+A2)');
  assert.equal(await banner.isVisible(), false, 'banner must dismiss after valid commit');

  // 3. Broken string literal `="abc(` blocks accidental click onto D4 and cancels cleanly on Escape
  await s.fill([['10', '60'], ['20', '30'], ['30', '777']]);
  await s.click(2, 1); // B3 (active cell was moved to B3 by Enter above; single click selects B3 cleanly)
  await s.keys.type('="abc(');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await banner.isVisible(), true);

  await s.click(3, 3); // accidental click on D4
  await s.settle();
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'B3', 'click on D4 must not abandon broken draft on B3');
  assert.equal(await s.host.locator('.rs-cell-mirror').inputValue(), '="abc(');

  await s.keys.press('Escape');
  await s.settle();
  assert.equal(await s.show(2, 1), '777', 'Escape restores previous value 777');
  assert.equal(await banner.isVisible(), false, 'Escape dismisses syntax error banner');

  // 4. Formula Bar (`fx`) broken syntax switches to Edit mode so ArrowLeft moves caret to fix in-place,
  //    and Ctrl+Enter multi-cell fill auto-closes missing `)` with relative reference shifting!
  const fxInput = s.host.locator('.rs-formula-input');
  await fxInput.click();
  await fxInput.fill('=SUM(A1+*A2');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await banner.isVisible(), true, 'Formula Bar syntax error must display error banner');
  assert.equal(await fxInput.inputValue(), '=SUM(A1+*A2', 'Formula Bar must keep exact draft without appending `)`');

  // Press ArrowLeft twice + Backspace to delete `*` -> `=SUM(A1+A2`, then Enter -> auto-closes to `=SUM(A1+A2)` = 30!
  await s.keys.press('ArrowLeft');
  await s.keys.press('ArrowLeft');
  await s.keys.press('Backspace');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(2, 1), '30');
  assert.equal((await s.cell(2, 1)).formula, '=SUM(A1+A2)');
  assert.equal(await banner.isVisible(), false);

  // 5. Multi-cell `Ctrl+Enter` with missing `)`: select C1:C3, type `=SUM(A1:B1`, press `Control+Enter`
  await s.select(0, 2, 2, 2); // C1:C3
  await s.keys.type('=SUM(A1:B1');
  await s.keys.press('Control+Enter');
  await s.settle();
  assert.equal(await s.show(0, 2), '70'); // 10 + 60
  assert.equal(await s.show(1, 2), '50'); // 20 + 30
  assert.equal(await s.show(2, 2), '60'); // 30 + 30
  assert.equal((await s.cell(2, 2)).formula, '=SUM(A3:B3)');
});

test('vi-VN comma separator with decimal safety (`=SUM(10,5, 2` -> `12,5`), Alt+= AutoSum, Ctrl+C -> Enter paste, and Alt+Enter row auto-height', async (t) => {
  const s = await open(t);
  await s.fill([
    ['10', '', '100'],
    ['20', '', '200'],
    ['30', '', '300'],
  ]);

  // 1. `vi-VN` mixed comma decimal + comma argument separator + missing `)` auto-close!
  await s.click(0, 1); // B1
  await s.keys.type('=SUM(10,5, 2');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(0, 1), '12,5');

  // 2. `Alt+=` AutoSum below A1:A3
  await s.click(3, 0); // A4
  await s.keys.press('Alt+Equal');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(3, 0), '60');
  assert.equal((await s.cell(3, 0)).formula, '=SUM(A1:A3)');

  // 3. `Ctrl+C` -> `Enter` one-shot paste shifts relative formula `=SUM(A1:A3)` -> `=SUM(C1:C3)` = 600,
  //    keeps selection on C4, and clears marching ants so a second Enter moves to C5 without re-pasting!
  await s.click(3, 0);
  await s.keys.press('Control+c');
  await s.click(3, 2); // C4
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(3, 2), '600');
  assert.equal((await s.cell(3, 2)).formula, '=SUM(C1:C3)');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'C4');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'C5');
  assert.equal(await s.show(4, 2), '');

  // 4. `Alt+Enter` multiline auto-expands row height
  const beforeBox = await s.box(5, 0);
  await s.click(5, 0);
  await s.keys.type('Dòng 1');
  await s.keys.press('Alt+Enter');
  await s.keys.type('Dòng 2');
  await s.keys.press('Enter');
  await s.settle();
  const afterBox = await s.box(5, 0);
  assert.ok(afterBox.height > beforeBox.height + 10, `expected row 6 height to grow (${beforeBox.height} -> ${afterBox.height})`);

  // 5. Cross-sheet Point Mode from Formula Bar (`fx`) via `.rs-all-sheets` menu + selection border drag Move!
  const origSheetName = (await s.host.locator('.rs-sheet-tab[aria-selected="true"]').textContent()).trim();
  await s.keys.press('Shift+F11'); // insert second sheet via Shift+F11 shortcut!
  await s.settle();
  const newSheetName = (await s.host.locator('.rs-sheet-tab[aria-selected="true"]').textContent()).trim();
  await s.click(0, 0);
  await s.type('42'); // newSheet!A1 = 42
  // Switch back to original sheet
  await s.host.locator('.rs-sheet-tab', { hasText: origSheetName }).click();
  await s.settle();
  await s.click(0, 4); // E1 on original sheet
  const fxInput = s.host.locator('.rs-formula-input');
  await fxInput.click();
  await s.keys.type('=SUM(');
  await s.host.locator('.rs-all-sheets').click();
  await s.host.locator('.rs-context-menu .rs-menu-item', { hasText: newSheetName }).click();
  await s.settle();
  await s.click(0, 0); // click A1 on newSheet in Point Mode!
  await s.keys.press('Enter'); // auto-closes missing `)` and commits on origSheet!E1!
  await s.settle();
  assert.equal(await s.show(0, 4), '42');

  // Drag E1 top border (avoiding bottom-right fill handle) down to E3 to Move cell E1 -> E3
  await s.click(0, 4);
  await s.settle();
  const e1Box = await s.box(0, 4);
  const e3Box = await s.box(2, 4);
  await s.drag(
    { x: e1Box.x + e1Box.width / 3, y: e1Box.y },
    { x: e3Box.x + e3Box.width / 2, y: e3Box.y + e3Box.height / 2 },
  );
  assert.equal(await s.show(0, 4), '');
  assert.equal(await s.show(2, 4), '42');
});

test('vi-VN omitted args (`,,2`), Alt+= blank-cell ArrowUp Point Mode, Ctrl+1 custom/checkbox safety, Ctrl+- dialog title, cross-sheet fx error focus, and en-US error copy', async (t) => {
  const s = await open(t);
  await s.fill([
    ['10', '99', '', ''],
    ['-5', '', '', '88'],
  ]);

  // 1. vi-VN omitted argument before digits (`,,2`, `,,1`, `,,5`) vs leading-comma decimal (`=,5`, `; ,5`)
  await s.click(2, 0); // A3
  await s.type('=INDEX(A1:B1,,2)');
  assert.equal(await s.show(2, 0), '99');

  await s.click(2, 1); // B3
  await s.type('=OFFSET(A1,,1)');
  assert.equal(await s.show(2, 1), '99');

  await s.click(2, 2); // C3
  await s.type('=IF(A2>0,,5)');
  assert.equal(await s.show(2, 2), '5');

  // 2. Alt+= on isolated blank cell D4 (D3 is blank, D2 = 88) enters Point Mode so ArrowUp x2 points to D2!
  await s.click(3, 3); // D4
  await s.keys.press('Alt+Equal');
  await s.keys.press('ArrowUp');
  await s.keys.press('ArrowUp');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await s.show(3, 3), '88');
  assert.equal((await s.cell(3, 3)).formula, '=SUM(D2)');

  // 3. Ctrl+1 sparse patch preserves custom number format (`#,##0.000` -> `10,000`) and checkbox (`checkbox: true`)
  await s.host.evaluate((el) => {
    el.backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { numberFormatCode: '#,##0.000' });
    el.backend.setRangeStyle(0, { startRow: 0, startCol: 2, endRow: 0, endCol: 2 }, { checkbox: true });
  });
  assert.equal(await s.show(0, 0), '10,000');

  await s.click(0, 0); // A1 (custom format `#,##0.000`)
  await s.keys.press('Control+1');
  await s.settle();
  const dialog = s.host.locator('.rs-dialog');
  await dialog.locator('input[type="checkbox"]').nth(1).click(); // toggle Bold
  await dialog.locator('.rs-btn-primary').click();
  await s.settle();
  assert.equal(await s.show(0, 0), '10,000', 'Ctrl+1 Bold must preserve custom #,##0.000 format');
  assert.equal((await s.cell(0, 0)).style.bold, true);

  await s.click(0, 2); // C1 (checkbox: true)
  await s.keys.press('Control+1');
  await s.settle();
  await dialog.locator('input[type="checkbox"]').nth(1).click(); // toggle Bold
  await dialog.locator('.rs-btn-primary').click();
  await s.settle();
  assert.equal((await s.cell(0, 2)).style.checkbox, true, 'Ctrl+1 Bold must preserve checkbox: true');
  assert.equal((await s.cell(0, 2)).style.bold, true);

  // 4. Ctrl+- on a single cell displays industrial title "Xóa" (never "Xóa nội dung ô") and deletes selected row on confirm
  await s.click(3, 3); // row 4 (D4 = 88)
  await s.keys.press('Control+Minus');
  await s.settle();
  assert.equal((await dialog.locator('.rs-dialog-head span').textContent()).trim(), 'Xóa');
  await dialog.locator('.rs-btn-primary').click();
  await s.settle();
  assert.equal(await s.show(3, 3), '');

  // 5. Cross-sheet syntax error started inline on Sheet 1 promotes visible focus onto Formula Bar `fx`
  await s.click(4, 0); // A5 on Sheet 1
  await s.keys.press('Shift+F11'); // adds Sheet 2
  await s.settle();
  const tabs = s.host.locator('.rs-sheet-tab');
  await tabs.first().click(); // back to Sheet 1
  await s.settle();
  await s.click(4, 0);
  await s.keys.type('=SUM(');
  await tabs.nth(1).click(); // switch to Sheet 2 in Point Mode!
  await s.settle();
  await s.click(0, 0); // points Sheet2!A1
  await s.keys.type('+*');
  await s.keys.press('Enter');
  await s.settle();
  const fxFocused = await s.host.evaluate(
    (el) => el.shadowRoot?.activeElement?.classList.contains('rs-formula-input') ?? false,
  );
  assert.equal(fxFocused, true, 'cross-sheet syntax error must focus visible Formula Bar input');
  await s.keys.press('Escape');
  await s.settle();

  // 6. en-US formula syntax error humanizes EOF without leaking `token Eof`
  await s.host.evaluate((el) => {
    el.setAttribute('locale', 'en-US');
  });
  await s.settle();
  await s.click(4, 0);
  await s.keys.type('=SUM(A1+');
  await s.keys.press('Enter');
  await s.settle();
  const enErrText = await s.host.locator('.rs-error-banner-text').textContent();
  assert.ok(enErrText.includes('unexpected end of formula'), `expected clean en-US error, got: ${enErrText}`);
  assert.equal(/token Eof/i.test(enErrText), false, `must not leak internal token Eof: ${enErrText}`);
  await s.keys.press('Escape');
  await s.settle();
});

test('Ctrl+E, Ctrl+R and Ctrl+D belong to the sheet while a cell is typed, and to the browser when it is read-only or not focused', async (t) => {
  const s = await open(t);
  await s.page.evaluate(() => {
    window.kept = [];
    window.addEventListener('keydown', (e) => e.key.length === 1 && e.ctrlKey && window.kept.push(e.defaultPrevented));
    document.body.append(Object.assign(document.createElement('input'), { id: 'outside' }));
  });
  const press = async (...keys) => {
    await s.page.evaluate(() => (window.kept.length = 0));
    for (const key of keys) await s.page.keyboard.press(key);
    await s.settle();
    return s.page.evaluate(() => window.kept);
  };
  const column = (col) => Promise.all([0, 1, 2].map((row) => s.show(row, col)));
  const names = [['Nguyen Van An'], ['Tran Thi Binh'], ['Le Hoang Chi']];
  await s.fill(names);

  // The text being typed is stored and is the example Flash Fill follows.
  await s.click(0, 1);
  await s.keys.type('An');
  assert.deepEqual(await press('Control+e'), [true]);
  assert.deepEqual(await column(1), ['An', 'Binh', 'Chi']);

  // The same from the formula bar.
  await s.click(0, 2);
  const bar = s.host.locator('.rs-formula-input');
  await bar.click();
  await s.page.keyboard.type('Nguyen');
  assert.deepEqual(await press('Control+e'), [true]);
  assert.deepEqual(await column(2), ['Nguyen', 'Tran', 'Le']);

  // A fill from the typed cell runs; one that would write over it leaves the text being typed.
  await s.select(5, 1, 5, 3);
  await s.keys.type('x');
  assert.deepEqual(await press('Control+r'), [true]);
  assert.deepEqual([await s.show(5, 1), await s.show(5, 2), await s.show(5, 3)], ['x', 'x', 'x']);
  await s.click(1, 3);
  await s.keys.type('abc');
  assert.deepEqual(await press('Control+r', 'Control+d', 'Control+k'), [true, true, true]);
  await s.page.keyboard.press('Enter');
  await s.settle();
  assert.equal(await s.show(1, 3), 'abc');

  await s.host.locator('.rs-name-box').click();
  assert.deepEqual(await press('Control+e', 'Control+r'), [true, true]);
  await s.page.locator('#outside').click();
  assert.deepEqual(await press('Control+e', 'Control+r'), [false, false]);
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  await s.click(1, 1);
  assert.deepEqual(await press('Control+e', 'Control+r'), [false, false]);
});
