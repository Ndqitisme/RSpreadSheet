/** Regression tests for all Round 1 TS/UI fixes (#1..#22). Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

test('#1 & #10 & #14: filter popup search-then-OK, >250 truncation notice, clear button hidden when empty, aria & focus trap', async (t) => {
  const s = await open(t);
  await s.fill([['Mục'], ...Array.from({ length: 30 }, (_, i) => [`Giá trị ${i + 1}`])]);
  await s.click(0, 0);
  await s.tool('Bật hoặc tắt lọc cột').click();
  await s.keys.press('Alt+ArrowDown');

  const popup = s.host.locator('.rs-filter-popup');
  await popup.waitFor();
  assert.ok((await popup.getAttribute('aria-label'))?.length > 0, 'filter popup needs aria-label');

  // #10: clear button hidden when search box is empty
  const clearBtn = popup.locator('.rs-filter-clear-btn');
  assert.equal(await clearBtn.isVisible(), false);
  assert.ok((await clearBtn.getAttribute('aria-label'))?.length > 0);
  assert.ok((await clearBtn.getAttribute('title'))?.length > 0);

  // #14: Shift+Tab from first focusable wraps inside filter popup (does not escape to toolbar)
  await popup.locator('button').first().focus();
  await s.keys.press('Shift+Tab');
  const stayedInside = await s.host.evaluate((el) =>
    el.shadowRoot.querySelector('.rs-filter-popup').contains(el.shadowRoot.activeElement),
  );
  assert.equal(stayedInside, true, 'Shift+Tab must remain trapped inside filter popup');

  // #1: typing "giá trị 2" and pressing OK filters to the 11 matching rows (2, 20..29)
  const search = popup.locator('.rs-filter-search');
  await search.fill('giá trị 2');
  assert.equal(await clearBtn.isVisible(), true);
  await popup.locator('.rs-btn-primary').click();
  await popup.waitFor({ state: 'detached' });
  await s.settle();

  const visibleCount = await s.host.evaluate((el) => {
    let n = 0;
    for (let r = 1; r <= 30; r++) if (!el.backend.isRowHidden(0, r)) n++;
    return n;
  });
  assert.equal(visibleCount, 11);

  // #1: >250 distinct values renders via virtual scroll without artificial 250 truncation
  await s.host.evaluate((el) => {
    const b = el.backend;
    b.setAutoFilterRange(0, null);
    b.batch(() => {
      for (let r = 1; r <= 300; r++) b.setCellInput(0, r, 0, `Mục ${r}`);
    });
    b.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 300, endCol: 0 });
  });
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  await popup.waitFor();
  const trunc = popup.locator('.rs-filter-truncated');
  assert.equal(await trunc.isVisible(), false);
  const mountedRows = await popup.locator('.rs-filter-list .rs-filter-row').count();
  assert.ok(mountedRows <= 25, `Virtual filter list must mount <= 25 rows at once, got ${mountedRows}`);
  await s.host.evaluate((el) => {
    const list = el.shadowRoot.querySelector('.rs-filter-list');
    list.scrollTop = list.scrollHeight;
    list.dispatchEvent(new Event('scroll'));
  });
  // Natural order, as in Excel: the last entry is 300, not 99.
  assert.equal(await popup.locator('.rs-filter-list label', { hasText: 'Mục 300' }).count(), 1);
  await s.keys.press('Escape');
});

test('#2: zoomed F2 mirror, Shift+F10 context menu and Alt+ArrowDown filter popup align with zoomed cell', async (t) => {
  const s = await open(t);
  await s.fill([['H1', 'H2', 'H3'], ['a', 'b', 'c'], ['d', 'e', 'f']]);
  await s.click(0, 0);
  await s.tool('Bật hoặc tắt lọc cột').click();

  await s.host.getByLabel('Thu phóng').selectOption('150');
  await s.settle();
  await s.click(2, 2); // C3
  const cellBox = await s.box(2, 2);

  await s.keys.press('F2');
  const mirrorBox = await s.host.locator('.rs-cell-mirror').boundingBox();
  assert.ok(Math.abs(mirrorBox.x - cellBox.x) <= 3, `mirror x=${mirrorBox.x} vs cell x=${cellBox.x}`);
  assert.ok(Math.abs(mirrorBox.y - cellBox.y) <= 3, `mirror y=${mirrorBox.y} vs cell y=${cellBox.y}`);
  assert.ok(Math.abs(mirrorBox.width - cellBox.width) <= 3, `mirror w=${mirrorBox.width} vs cell w=${cellBox.width}`);
  await s.keys.press('Escape');

  await s.keys.press('Shift+F10');
  const menuBox = await s.host.locator('.rs-context-menu').boundingBox();
  assert.ok(menuBox.x >= cellBox.x - 10, `Shift+F10 menu x=${menuBox.x} should align near cell x=${cellBox.x}`);
  await s.keys.press('Escape');

  await s.keys.press('Alt+ArrowDown');
  const filterBox = await s.host.locator('.rs-filter-popup').boundingBox();
  const headerBox = await s.box(0, 2);
  assert.ok(filterBox.y >= headerBox.y + headerBox.height - 2, 'filter popup must open below zoomed header row');
  await s.keys.press('Escape');
});

test('#3, #5 & #11: Shift+PageDown, Ctrl+Shift+End, Shift+Home, Ctrl+Shift+Home, and Ctrl+Arrow across >5000 rows', async (t) => {
  const s = await open(t);
  await s.host.evaluate((el) => {
    const b = el.backend;
    b.batch(() => {
      b.setCellInput(0, 0, 0, 'A1');
      b.setCellInput(0, 6000, 0, 'A6001');
      for (let r = 0; r < 6000; r++) b.setCellInput(0, r, 1, String(r + 1));
    });
  });
  await s.settle();

  // #5a: B1 + Ctrl+ArrowDown -> B6000
  await s.click(0, 1);
  await s.keys.press('Control+ArrowDown');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'B6000');

  // #5b: A1 + Ctrl+ArrowDown -> A6001
  await s.keys.press('Control+Home');
  await s.settle();
  await s.keys.press('Control+ArrowDown');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A6001');

  // #3: A1 + Shift+PageDown -> continuous range A1:A.. with 0 extra ranges
  await s.keys.press('Control+Home');
  await s.settle();
  await s.keys.press('Shift+PageDown');
  const pageAddr = await s.host.locator('.rs-name-box').inputValue();
  assert.match(pageAddr, /^A1:A\d+$/);
  const extrasAfterPage = await s.host.evaluate((el) => el.inputController.currentExtraRanges.length);
  assert.equal(extrasAfterPage, 0);

  // #3: A1 + Ctrl+Shift+End -> A1:B6001 with 0 extra ranges
  await s.keys.press('Control+Home');
  await s.settle();
  await s.keys.press('Control+Shift+End');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A1:B6001');
  assert.equal(await s.host.evaluate((el) => el.inputController.currentExtraRanges.length), 0);

  // #11: C3 + Shift+Home -> A3:C3; C3 + Ctrl+Shift+Home -> A1:C3
  await s.keys.press('Control+Home');
  await s.settle();
  await s.click(2, 2);
  await s.keys.press('Shift+Home');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A3:C3');
  await s.click(2, 2);
  await s.keys.press('Control+Shift+Home');
  assert.equal(await s.host.locator('.rs-name-box').inputValue(), 'A1:C3');
});

test('#6 & #7: readOnly closes open DV/CF dialogs and blocks writes; null AutoFilter guards condition dialog', async (t) => {
  const s = await open(t);
  await s.fill([['Tên'], ['Cam'], ['Ổi']]);
  await s.click(1, 0);

  // #6: Open Data Validation dialog -> toggle readonly -> dialog closes cleanly & no rule written
  await s.host.locator('[data-cmd=data-menu]').click();
  await s.menu(/^Xác thực dữ liệu/).click();
  await s.host.getByRole('dialog').waitFor();
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  assert.equal(await s.host.getByRole('dialog').count(), 0);
  assert.equal(await s.call('getDataValidationAt', 0, 1, 0), null);

  await s.host.evaluate((el) => el.removeAttribute('readonly'));
  await s.host.locator('[data-cmd=format-menu]').click();
  await s.menu(/^Định dạng có điều kiện/).click();
  await s.host.getByRole('dialog').waitFor();
  await s.host.evaluate((el) => el.setAttribute('readonly', ''));
  assert.equal(await s.host.getByRole('dialog').count(), 0);
  assert.equal((await s.call('listConditionalFormats', 0, { row: 1, col: 0 })).length, 0);

  // #7: Null AutoFilter while filter popup is open does not throw pageerror
  await s.host.evaluate((el) => el.removeAttribute('readonly'));
  const pageErrors = [];
  s.page.on('pageerror', (e) => pageErrors.push(e));
  await s.click(0, 0);
  await s.tool('Bật hoặc tắt lọc cột').click();
  await s.keys.press('Alt+ArrowDown');
  const popup = s.host.locator('.rs-filter-popup');
  await popup.waitFor();
  await s.call('setAutoFilterRange', 0, null);
  await popup.getByRole('button', { name: /^Bộ lọc/ }).click();
  await s.settle();
  assert.deepEqual(pageErrors, []);
  assert.equal(await popup.count(), 0);
});

test('#8, #12, #13, #14b, #15, #17, #18, #19, #20 & #21: UI polish, focus trap, locale, errors & sheet tabs', async (t) => {
  const s = await open(t);
  await s.fill([['10'], ['20'], ['abcdefghij']]);

  // #12: Alt+Enter grows multiline textarea and Escape does not leak wrap:true
  await s.click(3, 3);
  await s.keys.press('F2');
  await s.keys.type('line1');
  await s.keys.press('Alt+Enter');
  await s.keys.type('line2');
  const editBox = await s.host.locator('.rs-cell-mirror').boundingBox();
  assert.ok(editBox.height >= 40, `multiline mirror should expand >= 40px, got ${editBox.height}`);
  await s.keys.press('Escape');
  assert.equal((await s.cell(3, 3)).style.wrap ?? false, false);
  assert.equal(await s.show(3, 3), '');

  // #13: Escape closes Find/Replace when focus is inside Replace input
  await s.keys.press('Control+h');
  const findBar = s.host.locator('.rs-find-bar');
  await findBar.waitFor();
  await findBar.locator('input').nth(1).focus();
  await s.keys.press('Escape');
  assert.equal(await findBar.count(), 0);

  // #14b: Print Preview has aria-label and traps Tab
  await s.keys.press('Control+p');
  const printDialog = s.host.locator('.rs-dialog');
  await printDialog.waitFor();
  assert.ok((await printDialog.getAttribute('aria-label'))?.length > 0);
  for (let i = 0; i < 12; i++) {
    await s.keys.press('Tab');
    const inPrint = await s.host.evaluate((el) =>
      el.shadowRoot.querySelector('.rs-dialog').contains(el.shadowRoot.activeElement),
    );
    assert.equal(inPrint, true, `Tab step ${i} escaped Print Preview dialog`);
  }
  await s.keys.press('Escape');
  await printDialog.waitFor({ state: 'detached' });

  // #17: Validation alert title keeps trailing "…" verbatim
  await s.click(0, 2);
  await s.host.locator('[data-cmd=data-menu]').click();
  await s.menu(/^Xác thực dữ liệu/).click();
  const dvDialog = s.host.getByRole('dialog');
  await dvDialog.getByLabel(/^Cho phép/).selectOption('whole');
  await dvDialog.getByLabel('Tối thiểu').fill('1');
  await dvDialog.getByLabel('Tối đa').fill('5');
  await dvDialog.getByText('Cảnh báo khi nhập sai').click();
  await dvDialog.getByLabel('Tiêu đề').last().fill('Lỗi nhập…');
  await dvDialog.locator('.rs-btn-primary').click();
  await dvDialog.waitFor({ state: 'detached' });
  await s.click(0, 2);
  await s.type('99');
  const alertTitle = await s.host.locator('.rs-dialog .rs-dialog-head span').textContent();
  assert.equal(alertTitle, 'Lỗi nhập…');
  await s.keys.press('Escape');

  // #19: Text-to-Columns deduplicates and clamps fixed-width breaks
  await s.select(2, 0, 2, 0);
  await s.tool('Dữ liệu').click();
  await s.menu(/^Tách văn bản/).click();
  const ttcDialog = s.host.getByRole('dialog');
  await ttcDialog.getByLabel('Theo độ rộng cố định').check();
  await ttcDialog.getByLabel(/Vị trí cắt/).fill('8, 3, 3, 999999');
  const rulerStats = await ttcDialog.locator('.rs-split-ruler').evaluate((el) => ({
    scrollWidth: el.scrollWidth,
    lines: [...el.querySelectorAll('pre i')].map((i) => i.style.left),
  }));
  assert.ok(rulerStats.scrollWidth < 2000, `scrollWidth=${rulerStats.scrollWidth}`);
  assert.equal(new Set(rulerStats.lines).size, rulerStats.lines.length, `duplicate lines: ${rulerStats.lines}`);
  await s.keys.press('Escape');

  // #20: Escape in NameBox restores previous address
  await s.click(0, 0);
  const nameBox = s.host.locator('.rs-name-box');
  await nameBox.click();
  await nameBox.fill('INVALID_ADDR');
  await s.keys.press('Escape');
  assert.equal(await nameBox.inputValue(), 'A1');

  // #21: Rapid clicks on `+` create all sheets, roving tabIndex, tab menu flips above tab
  const addBtn = s.host.getByRole('button', { name: 'Thêm trang tính' });
  await addBtn.click();
  await addBtn.click();
  await addBtn.click();
  await s.settle();
  const tabs = s.host.getByRole('tab');
  assert.equal(await tabs.count(), 4);
  const tabIndices = await tabs.evaluateAll((els) => els.map((el) => el.tabIndex));
  assert.equal(tabIndices.filter((i) => i === 0).length, 1);
  assert.equal(tabIndices.filter((i) => i === -1).length, 3);

  const tabBox = await tabs.nth(0).boundingBox();
  await tabs.nth(0).click({ button: 'right' });
  const tabMenuBox = await s.host.locator('.rs-context-menu').boundingBox();
  assert.ok(
    tabMenuBox.y + tabMenuBox.height <= tabBox.y + 2,
    `tab menu bottom ${tabMenuBox.y + tabMenuBox.height} should flip above tab top ${tabBox.y}`,
  );
  await s.keys.press('Escape');

  // #8: Delete sheet opens themed showDialog (works in dark theme too)
  await s.host.evaluate((el) => el.setAttribute('theme', 'dark'));
  await tabs.nth(3).click({ button: 'right' });
  await s.menu('Xóa trang tính').click();
  const delDialog = s.host.getByRole('dialog');
  await delDialog.waitFor();
  await delDialog.locator('.rs-btn-primary').click();
  await delDialog.waitFor({ state: 'detached' });
  assert.equal(await tabs.count(), 3);

  // #15: Bad/Name shows Vietnamese banner (no raw English Rust text), valid rename auto-clears banner
  await tabs.nth(0).dblclick();
  await s.keys.press('Control+a');
  await s.keys.type('Bad/Name');
  await s.keys.press('Enter');
  const banner = s.host.locator('.rs-error-banner');
  await banner.waitFor({ state: 'visible' });
  const errText = await banner.textContent();
  assert.doesNotMatch(errText, /worksheet name contains forbidden character/i);
  assert.match(errText, /ký tự không hợp lệ/);

  await tabs.nth(0).dblclick();
  await s.keys.press('Control+a');
  await s.keys.type('HopLe');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await banner.isVisible(), false, 'successful rename must auto-dismiss error banner');

  // #18: Dynamic locale switch updates mirror, zoom, nameBox & ariaLive
  assert.equal(await s.host.locator('.rs-cell-mirror').getAttribute('aria-label'), 'Trình chỉnh sửa ô bảng tính');
  await s.host.evaluate((el) => el.setAttribute('locale', 'en-US'));
  await s.settle();
  assert.equal(await s.host.locator('.rs-cell-mirror').getAttribute('aria-label'), 'Spreadsheet Cell Editor');
  assert.equal(await s.host.locator('.rs-name-box').getAttribute('aria-label'), 'Selection Address');
  assert.equal(await s.host.locator('.rs-zoom-select').getAttribute('aria-label'), 'Zoom');
  assert.match(await s.host.evaluate((el) => el.ariaLiveElement.textContent), /^Cell /);
});

test('#22: dialog secondary button wraps run() in try/catch and shows inline error instead of uncaught exception', async (t) => {
  const s = await open(t);
  await s.fill([['Nhóm', 'Số'], ['A', '10'], ['A', '20'], ['B', '5']]);
  const pageErrors = [];
  s.page.on('pageerror', (e) => pageErrors.push(e));
  await s.click(1, 0);
  await s.tool('Dữ liệu').click();
  await s.menu(/^Tổng phụ/).click();
  const dialog = s.host.getByRole('dialog');
  await dialog.waitFor();

  // Force addSubtotals to throw when Remove All secondary button runs
  await s.host.evaluate((el) => {
    const orig = el.backend.addSubtotals.bind(el.backend);
    el.backend.addSubtotals = (...args) => {
      if (args[2]?.cols?.length === 0) throw new Error('Simulated remove-all failure');
      return orig(...args);
    };
  });
  await dialog.locator('.rs-dialog-secondary').click();
  const errEl = dialog.locator('.rs-dialog-error');
  await errEl.waitFor({ state: 'visible' });
  assert.match(await errEl.textContent(), /Simulated remove-all failure/);
  assert.deepEqual(pageErrors, []);
  await s.keys.press('Escape');
});

test('#43: Filter by Color (fill, no fill, font, auto font, active mark, clear, undo, dark/en-US, and XLSX round-trip)', async (t) => {
  const s = await open(t);
  await s.fill([
    ['Mục', 'Nhóm'],
    ['Vàng 1', 'X'],
    ['Xanh 1', 'X'],
    ['Chữ đỏ', 'Y'],
    ['Mặc định', 'Y'],
  ]);
  await s.host.evaluate((el) => {
    const b = el.backend;
    b.setRangeStyle(0, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, { bgColor: '#FEF3C7' });
    b.setRangeStyle(0, { startRow: 2, startCol: 0, endRow: 2, endCol: 0 }, { bgColor: '#DBEAFE' });
    b.setRangeStyle(0, { startRow: 3, startCol: 0, endRow: 3, endCol: 0 }, { fgColor: '#BE3B3B' });
    b.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 4, endCol: 1 });
  });
  await s.settle();

  const hiddenRows = () =>
    s.host.evaluate((el) => [1, 2, 3, 4].filter((r) => el.backend.isRowHidden(0, r)));

  // 1. Open filter popup -> expand "Lọc theo màu" -> filter by fill #FEF3C7
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  const popup = s.host.locator('.rs-filter-popup');
  await popup.waitFor();
  const toggle = popup.locator('.rs-filter-color-toggle');
  assert.equal(await toggle.getAttribute('aria-expanded'), 'false');
  await toggle.click();
  assert.equal(await toggle.getAttribute('aria-expanded'), 'true');
  await popup.locator('[data-filter-color-kind="fill"][data-filter-color="#FEF3C7"]').click();
  await popup.waitFor({ state: 'detached' });
  await s.settle();
  assert.deepEqual(await hiddenRows(), [2, 3, 4]);

  // 2. Reopen popup -> color panel auto-expanded with active checkmark on #FEF3C7; test XLSX round-trip
  await s.reopen();
  assert.deepEqual(await hiddenRows(), [2, 3, 4]);
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  await popup.waitFor();
  assert.equal(await toggle.getAttribute('aria-expanded'), 'true');
  assert.equal(
    await popup.locator('[data-filter-color-kind="fill"][data-filter-color="#FEF3C7"]').getAttribute('aria-pressed'),
    'true',
  );

  // 3. Filter by No Fill -> rows 3 & 4 visible
  await popup.locator('[data-filter-color-kind="fill"][data-filter-color="none"]').click();
  await popup.waitFor({ state: 'detached' });
  await s.settle();
  assert.deepEqual(await hiddenRows(), [1, 2]);

  // 4. Filter by Font Color #BE3B3B -> only row 3 visible
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  await popup.waitFor();
  await popup.locator('[data-filter-color-kind="font"][data-filter-color="#BE3B3B"]').click();
  await popup.waitFor({ state: 'detached' });
  await s.settle();
  assert.deepEqual(await hiddenRows(), [1, 2, 4]);

  // 5. Filter by Automatic Font Color -> rows 1, 2, 4 visible
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  await popup.waitFor();
  await popup.locator('[data-filter-color-kind="font"][data-filter-color="auto"]').click();
  await popup.waitFor({ state: 'detached' });
  await s.settle();
  assert.deepEqual(await hiddenRows(), [3]);

  // 6. Clear filter -> all rows visible, Undo restores color filter
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  await popup.waitFor();
  await popup.getByRole('button', { name: 'Xóa điều kiện lọc' }).click();
  await popup.waitFor({ state: 'detached' });
  await s.settle();
  assert.deepEqual(await hiddenRows(), []);

  await s.keys.press('Control+z');
  await s.settle();
  assert.deepEqual(await hiddenRows(), [3]);

  // 7. Dark theme + en-US labels
  await s.host.evaluate((el) => {
    el.setAttribute('theme', 'dark');
    el.setAttribute('locale', 'en-US');
  });
  await s.settle();
  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  await popup.waitFor();
  assert.match(await popup.locator('.rs-filter-color-toggle').textContent(), /Filter by Color/);
  assert.match(await popup.locator('.rs-filter-color-panel').textContent(), /Filter by Cell Color/);
  assert.match(await popup.locator('.rs-filter-color-panel').textContent(), /No Fill/);
  assert.match(await popup.locator('.rs-filter-color-panel').textContent(), /Filter by Font Color/);
  assert.match(await popup.locator('.rs-filter-color-panel').textContent(), /Automatic Font Color/);
  await s.keys.press('Escape');
});

test('#48 #2: filter popup with 30 fill + 30 font colors at 800x600 keeps search, value list, Cancel & OK visible and clickable', async (t) => {
  const s = await open(t, { context: { viewport: { width: 800, height: 600 } } });
  await s.host.evaluate((el) => {
    const b = el.backend;
    b.batch(() => {
      b.setCellInput(0, 0, 0, 'Màu');
      for (let i = 1; i <= 30; i++) {
        b.setCellInput(0, i, 0, `Nền ${i}`);
        const hex = `#${(0x30 + ((i * 7) % 180)).toString(16).padStart(2, '0')}${(0x40 + ((i * 13) % 180)).toString(16).padStart(2, '0')}${(0x50 + ((i * 19) % 180)).toString(16).padStart(2, '0')}`;
        b.setRangeStyle(0, { startRow: i, startCol: 0, endRow: i, endCol: 0 }, { bgColor: hex });
      }
      for (let i = 1; i <= 30; i++) {
        const r = 30 + i;
        b.setCellInput(0, r, 0, `Chữ ${i}`);
        const hex = `#${(0x20 + ((i * 11) % 180)).toString(16).padStart(2, '0')}${(0x30 + ((i * 17) % 180)).toString(16).padStart(2, '0')}${(0x40 + ((i * 23) % 180)).toString(16).padStart(2, '0')}`;
        b.setRangeStyle(0, { startRow: r, startCol: 0, endRow: r, endCol: 0 }, { fgColor: hex });
      }
      b.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 60, endCol: 0 });
    });
  });
  await s.settle();

  await s.click(0, 0);
  await s.keys.press('Alt+ArrowDown');
  const popup = s.host.locator('.rs-filter-popup');
  await popup.waitFor();
  await popup.locator('.rs-filter-color-toggle').click();
  await s.settle();

  const metrics = await s.host.evaluate((el) => {
    const root = el.shadowRoot;
    const pop = root.querySelector('.rs-filter-popup');
    const panel = root.querySelector('.rs-filter-color-panel');
    const search = root.querySelector('.rs-filter-search');
    const list = root.querySelector('.rs-filter-list');
    const foot = root.querySelector('.rs-filter-foot');
    const cancelBtn = foot.querySelector('.rs-btn-secondary');
    const okBtn = foot.querySelector('.rs-btn-primary');
    const rect = (node) => {
      const r = node.getBoundingClientRect();
      return { top: r.top, bottom: r.bottom, left: r.left, right: r.right, height: r.height, width: r.width };
    };
    return {
      viewportH: window.innerHeight,
      popup: rect(pop),
      panel: { ...rect(panel), scrollHeight: panel.scrollHeight, clientHeight: panel.clientHeight },
      search: rect(search),
      list: rect(list),
      foot: rect(foot),
      cancel: rect(cancelBtn),
      ok: rect(okBtn),
    };
  });

  assert.ok(metrics.panel.scrollHeight > metrics.panel.clientHeight, 'color panel must scroll when 60 colors are shown');
  assert.ok(metrics.popup.bottom <= metrics.viewportH + 1, `popup bottom ${metrics.popup.bottom} overflows viewport ${metrics.viewportH}`);
  assert.ok(metrics.search.height >= 28 && metrics.search.bottom <= metrics.popup.bottom + 1, 'search input must remain visible');
  assert.ok(metrics.list.height >= 60 && metrics.list.bottom <= metrics.popup.bottom + 1, `value list height=${metrics.list.height} must remain visible`);
  assert.ok(metrics.foot.height >= 40 && metrics.foot.bottom <= metrics.popup.bottom + 1 && metrics.foot.bottom <= metrics.viewportH + 1, `footer bottom=${metrics.foot.bottom} must remain visible`);
  assert.ok(metrics.cancel.bottom <= metrics.viewportH + 1 && metrics.ok.bottom <= metrics.viewportH + 1, 'Cancel and OK buttons must stay inside 800x600 viewport');

  // Verify search input and OK/Cancel buttons are genuinely interactive & clickable
  await popup.locator('.rs-filter-search').fill('Nền 1');
  await popup.locator('.rs-btn-secondary').click();
  await popup.waitFor({ state: 'detached' });
});

test('#48 #9: filter popup syncs Select All checked/indeterminate state and disables OK when 0 items are selected', async (t) => {
  const s = await open(t);
  await s.fill([['Mục'], ...Array.from({ length: 30 }, (_, i) => [`Giá trị ${i + 1}`])]);
  await s.click(0, 0);
  await s.tool('Bật hoặc tắt lọc cột').click();
  await s.keys.press('Alt+ArrowDown');

  const popup = s.host.locator('.rs-filter-popup');
  await popup.waitFor();

  const readState = () =>
    s.host.evaluate((el) => {
      const pop = el.shadowRoot.querySelector('.rs-filter-popup');
      const allCb = pop.querySelector('.rs-filter-list .rs-filter-checkbox');
      const okBtn = pop.querySelector('.rs-filter-foot .rs-btn-primary');
      return { checked: allCb.checked, indeterminate: allCb.indeterminate, okDisabled: okBtn.disabled };
    });

  // 1. Without search query: unchecking one item sets Select All to unchecked + indeterminate
  assert.deepEqual(await readState(), { checked: true, indeterminate: false, okDisabled: false });
  await popup.locator('.rs-filter-list .rs-filter-row').nth(1).locator('input').uncheck();
  assert.deepEqual(await readState(), { checked: false, indeterminate: true, okDisabled: false });

  // Clicking Select All from indeterminate re-selects all; clicking again unchecks all & disables OK
  const allCb = popup.locator('.rs-filter-list .rs-filter-checkbox').first();
  await allCb.click();
  assert.deepEqual(await readState(), { checked: true, indeterminate: false, okDisabled: false });
  await allCb.click();
  assert.deepEqual(await readState(), { checked: false, indeterminate: false, okDisabled: true });

  // Re-select all, then filter with search query "giá trị 2" (11 matches: 2, 20..29)
  await allCb.click();
  await popup.locator('.rs-filter-search').fill('giá trị 2');
  assert.deepEqual(await readState(), { checked: true, indeterminate: false, okDisabled: false });

  // Uncheck "Giá trị 20" -> Select All must immediately flip to checked=false, indeterminate=true
  await popup.locator('.rs-filter-list label', { hasText: 'Giá trị 20' }).locator('input').uncheck();
  assert.deepEqual(await readState(), { checked: false, indeterminate: true, okDisabled: false });

  // Click Select All -> selects all 11 matching items; click again -> 0/11 selected -> OK disabled
  await allCb.click();
  assert.deepEqual(await readState(), { checked: true, indeterminate: false, okDisabled: false });
  await allCb.click();
  assert.deepEqual(await readState(), { checked: false, indeterminate: false, okDisabled: true });

  // Pressing Enter while OK is disabled must NOT close popup or hide all 30 rows
  await s.keys.press('Enter');
  assert.equal(await popup.isVisible(), true);
  await s.keys.press('Escape');
  await popup.waitFor({ state: 'detached' });

  const visibleCount = await s.host.evaluate((el) => {
    let n = 0;
    for (let r = 1; r <= 30; r++) if (!el.backend.isRowHidden(0, r)) n++;
    return n;
  });
  assert.equal(visibleCount, 30);
});

test('#48 #10: dynamic locale change re-translates visible .rs-error-banner content live', async (t) => {
  const s = await open(t);
  const firstTab = s.host.getByRole('tab').nth(0);
  await firstTab.dblclick();
  await s.keys.press('Control+a');
  await s.keys.type('Bad/Name');
  await s.keys.press('Enter');

  const banner = s.host.locator('.rs-error-banner');
  await banner.waitFor({ state: 'visible' });
  const viText = await banner.locator('.rs-error-banner-text').textContent();
  assert.match(viText, /^Thao tác trang tính không hợp lệ: /);
  assert.match(viText, /ký tự không hợp lệ/);
  assert.equal(await banner.locator('button').getAttribute('aria-label'), 'Đóng');

  // Dynamically switch locale to en-US while error banner is still visible
  await s.host.evaluate((el) => el.setAttribute('locale', 'en-US'));
  await s.settle();
  assert.equal(await banner.isVisible(), true);
  const enText = await banner.locator('.rs-error-banner-text').textContent();
  assert.match(enText, /^Workbook constraint error /);
  assert.match(enText, /forbidden character/i);
  assert.doesNotMatch(enText, /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i);
  assert.equal(await banner.locator('button').getAttribute('aria-label'), 'Close');

  // Switching back to vi-VN translates the banner back to Vietnamese
  await s.host.evaluate((el) => el.setAttribute('locale', 'vi-VN'));
  await s.settle();
  const viAgain = await banner.locator('.rs-error-banner-text').textContent();
  assert.equal(viAgain, viText);
  assert.match(viAgain, /ký tự không hợp lệ/);
  assert.equal(await banner.locator('button').getAttribute('aria-label'), 'Đóng');
});

test('the home ribbon fits common window widths in every language, and never cuts a button in half', async (t) => {
  const s = await open(t, { context: { viewport: { width: 1600, height: 700 } } });
  const measure = (locale, width) =>
    s.host.evaluate(
      async (el, [loc, w]) => {
        el.setAttribute('locale', loc);
        for (let box = el; box && box !== document.body; box = box.parentElement) {
          box.style.width = `${w}px`;
          box.style.maxWidth = 'none';
        }
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r, 50))));
        const track = el.shadowRoot.querySelector('.rs-ribbon-track');
        const view = track.getBoundingClientRect();
        const [, right = 0, , left = 0] = (track.style.clipPath.match(/[\d.]+/g) ?? []).map(Number);
        const cut = [...track.children].filter((group) => {
          const r = group.getBoundingClientRect();
          const [from, to] = [view.left + left, view.right - right];
          const shown = Math.min(r.right, to) - Math.max(r.left, from);
          return r.width > 2 && shown > 3 && shown < r.width - 3;
        }).length;
        return { hiddenPx: track.scrollWidth - track.clientWidth, cut };
      },
      [locale, width],
    );
  for (const locale of ['vi-VN', 'en-US', 'zh-CN']) {
    for (const width of [1366, 1240, 1000]) {
      const { hiddenPx } = await measure(locale, width);
      assert.ok(hiddenPx <= 2, `${locale} at ${width}px hides ${hiddenPx}px of the ribbon`);
    }
    const narrow = await measure(locale, 800);
    assert.equal(narrow.cut, 0, `${locale} at 800px cuts a group in half`);
    const regrown = await measure(locale, 1000);
    assert.ok(regrown.hiddenPx <= 2, `${locale} back at 1000px still hides ${regrown.hiddenPx}px`);
  }
});

test('every ribbon tab keeps its groups together in the middle of a wide window', async (t) => {
  const s = await open(t, { context: { viewport: { width: 2000, height: 700 } } });
  await s.host.evaluate((el) => {
    for (let box = el; box && box !== document.body; box = box.parentElement) {
      box.style.width = '1920px';
      box.style.maxWidth = 'none';
    }
  });
  for (const tab of ['home', 'insert', 'page-layout', 'formulas', 'data', 'view']) {
    const { gaps, left, right } = await s.host.evaluate(async (el, id) => {
      el.shadowRoot.querySelector(`[data-ribbon-tab="${id}"]`).click();
      await new Promise((r) => setTimeout(r, 300));
      const track = el.shadowRoot.querySelector('.rs-ribbon-track');
      const view = track.getBoundingClientRect();
      const boxes = [...track.children].map((child) => child.getBoundingClientRect());
      return {
        gaps: [...track.querySelectorAll('.rs-rb-sep')].map((sep) => sep.getBoundingClientRect().width),
        left: boxes[0].left - view.left,
        right: view.right - boxes.at(-1).right,
      };
    }, tab);
    assert.ok(Math.max(...gaps) <= 44.5 && Math.max(...gaps) - Math.min(...gaps) < 1, `${tab}: gaps ${gaps}`);
    assert.ok(Math.abs(left - right) <= 1, `${tab}: ${left}px left of the groups, ${right}px right of them`);
  }
});

const shown = (s, r, c) => s.host.evaluate((el, [r, c]) => el.backend.getCellSnapshot(0, r, c).displayText, [r, c]);

test('merging moves the first value into a blank top-left cell instead of dropping it', async (t) => {
  const s = await open(t);
  await s.fill([['', 'abc'], ['', '']]);
  await s.select(0, 0, 1, 1);
  await s.click(0, 0, { button: 'right' });
  await s.menu(/Gộp/).click();
  await s.host.locator('.rs-dialog .rs-btn-primary').click();
  await s.settle();
  assert.equal(await shown(s, 0, 0), 'abc');
  await s.keys.press('Control+z');
  await s.settle();
  assert.deepEqual([await shown(s, 0, 0), await shown(s, 0, 1)], ['', 'abc']);
});

test('the cell menu of a whole-column selection offers no row commands, which would hit every row', async (t) => {
  const s = await open(t);
  await s.fill([['a', 'b'], ['c', 'd']]);
  const b = await s.box(0, 1);
  await s.page.mouse.click(b.x + b.width / 2, b.y - 8);
  await s.settle();
  await s.click(0, 1, { button: 'right' });
  await s.menu(/cột/).first().waitFor();
  const labels = await s.host.locator('[role="menuitem"]').allInnerTexts();
  assert.deepEqual(labels.filter((l) => /(Chèn|Xóa) dòng/.test(l)), []);
  await s.menu(/Xóa cột/).click();
  await s.settle();
  assert.deepEqual([await shown(s, 0, 0), await shown(s, 0, 1), await shown(s, 1, 0)], ['a', '', 'c']);
});

test('AutoSum over a selection never overwrites the cells after it', async (t) => {
  const s = await open(t);
  await s.fill([['1', '2', 'KEEP'], ['2', '', ''], ['3', '', ''], ['QUAN TRONG', '', '']]);
  await s.select(0, 0, 2, 0);
  await s.keys.press('Alt+Equal');
  await s.settle();
  assert.deepEqual([await shown(s, 3, 0), await shown(s, 4, 0)], ['QUAN TRONG', '6']);
  await s.select(0, 0, 0, 1);
  await s.keys.press('Alt+Equal');
  await s.settle();
  assert.deepEqual([await shown(s, 0, 2), await shown(s, 0, 3)], ['KEEP', '3']);
});

test('a dialog that picks cells stays open while the grid is clicked, and column stats follow the column', async (t) => {
  const s = await open(t);
  await s.fill([['1', '=A1*2'], ['5', '7']]);
  await s.click(0, 1);
  await s.host.evaluate((el) => el.runFeatureCommand('goal-seek'));
  const inputs = s.host.locator('.rs-dialog input');
  await inputs.nth(1).fill('10');
  await inputs.nth(2).fill('');
  await inputs.nth(2).focus();
  await s.click(0, 0);
  await s.settle();
  assert.equal(await inputs.nth(1).inputValue(), '10');
  assert.match(await inputs.nth(2).inputValue(), /A\$?1/);
  await s.keys.press('Escape');
  await s.host.evaluate((el) => el.runFeatureCommand('column-stats'));
  const dialog = s.host.locator('.rs-dialog');
  const before = await dialog.innerText();
  await s.click(1, 0);
  await s.page.waitForTimeout(200);
  assert.notEqual(await dialog.innerText(), before);
});

test('page layout follows edits and sheets, and its keys do not change cells hidden behind it', async (t) => {
  const s = await open(t);
  await s.fill([['CU', 'Y']]);
  await s.click(0, 0);
  const page = () =>
    s.host.evaluate((el) => el.shadowRoot.querySelector('.rs-page-layout-card iframe')?.srcdoc ?? '');
  await s.host.evaluate((el) => el.setViewMode('page-layout'));
  await s.settle();
  assert.match(await page(), /CU/);
  await s.keys.press('Delete');
  await s.keys.type('x');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await shown(s, 0, 0), 'CU');
  await s.host.evaluate((el) => el.backend.setCellInput(0, 0, 0, 'MOI', Date.now()));
  await s.page.waitForTimeout(200);
  assert.match(await page(), /MOI/);
  await s.host.evaluate((el) => el.backend.addSheet('Hai', Date.now()));
  await s.page.waitForTimeout(200);
  const active = await s.host.evaluate((el) => el.backend.getActiveSheetIndex());
  assert.equal(/MOI/.test(await page()), active === 0);
  await s.host.evaluate((el) => el.setViewMode('normal'));
  await s.settle();
  await s.click(2, 0);
  await s.type('gõ được');
  await s.settle();
  assert.equal(await s.host.evaluate((el) => el.backend.getCellSnapshot(el.backend.getActiveSheetIndex(), 2, 0).displayText), 'gõ được');
});

test('a host that saves while the user is typing keeps the cell open, in the grid and in the formula bar', async (t) => {
  const s = await open(t);
  const save = () => s.host.evaluate(async (el) => (await el.saveXlsx()).byteLength);
  await s.click(0, 0);
  await s.keys.type('Nguyen');
  await save();
  assert.equal(await shown(s, 0, 0), 'Nguyen');
  await s.keys.type(' Van A');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await shown(s, 0, 0), 'Nguyen Van A');
  await s.click(1, 0);
  await s.host.locator('.rs-formula-input').click();
  await s.keys.type('Mot');
  await save();
  await s.keys.type(' hai');
  await s.keys.press('Enter');
  await s.settle();
  assert.equal(await shown(s, 1, 0), 'Mot hai');
});

test('a drag the system cancels moves nothing, and page breaks survive re-attaching the element', async (t) => {
  const s = await open(t);
  await s.fill([['1', '2'], ['3', '4']]);
  await s.select(0, 0, 1, 1);
  const [from, to] = [await s.box(0, 0), await s.box(4, 3)];
  await s.page.mouse.move(from.x + 30, from.y);
  await s.page.mouse.down();
  await s.page.mouse.move(to.x + 30, to.y + 4, { steps: 5 });
  await s.host.evaluate((el) =>
    el.shadowRoot.querySelector('canvas').dispatchEvent(new PointerEvent('pointercancel', { pointerId: 1, bubbles: true })),
  );
  await s.page.mouse.up();
  await s.settle();
  assert.deepEqual([await shown(s, 0, 0), await shown(s, 4, 3)], ['1', '']);

  await s.host.evaluate((el) => el.setViewMode('page-break'));
  const overlay = () => s.host.evaluate((el) => Boolean(el.renderer.pageBreakOverlay));
  assert.equal(await overlay(), true);
  await s.host.evaluate((el) => {
    const parent = el.parentElement;
    el.remove();
    parent.append(el);
  });
  await s.settle();
  await s.click(1, 1);
  assert.equal(await overlay(), true);
});

test('dragging a row edge with every row selected previews only what is on screen', async (t) => {
  const s = await open(t);
  await s.host.evaluate((el) => {
    el.backend.setCellInput(0, 199_999, 0, 'cuối', Date.now());
    const preview = el.backend.previewRowHeight.bind(el.backend);
    window.previews = 0;
    el.backend.previewRowHeight = (...args) => ((window.previews += 1), preview(...args));
  });
  await s.click(0, 0);
  await s.keys.press('Control+a');
  await s.keys.press('Control+a');
  const b = await s.box(2, 0);
  await s.drag({ x: b.x - 20, y: b.y + b.height - 1 }, { x: b.x - 20, y: b.y + b.height + 11 });
  await s.settle();
  assert.ok((await s.page.evaluate(() => window.previews)) < 2000);
  const heights = await s.host.evaluate((el) => [2, 150_000].map((r) => el.backend.getRowHeightPx(0, r)));
  assert.equal(heights[0], heights[1]);
  assert.ok(heights[0] > b.height);
});

/** Header, then "x" and "y" in turn with 1, 2, 3… beside them, filtered to "x". */
async function filtered(t) {
  const s = await open(t);
  await s.fill([['Loại', 'Số'], ...Array.from({ length: 8 }, (_, i) => [i % 2 ? 'y' : 'x', String(i + 1)])]);
  await s.host.evaluate((el) => {
    el.backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 8, endCol: 1 });
    el.backend.applyColumnFilter(0, 0, ['x']);
  });
  await s.settle();
  return s;
}
const column = (s, col, last) =>
  s.host.evaluate(
    (el, [c, n]) => Array.from({ length: n + 1 }, (_, r) => el.backend.getCellSnapshot(0, r, c).displayText),
    [col, last],
  );

test('on a filtered sheet, clearing, formatting, filling and deleting leave the hidden rows alone', async (t) => {
  const s = await filtered(t);
  await s.select(1, 1, 7, 1);
  await s.keys.press('Control+b');
  const bold = await s.host.evaluate((el) =>
    [1, 2, 3, 4].map((r) => Boolean(el.backend.getCellSnapshot(0, r, 1).style.bold)),
  );
  assert.deepEqual(bold, [true, false, true, false]);
  await s.keys.press('Delete');
  assert.deepEqual(await column(s, 1, 8), ['Số', '', '2', '', '4', '', '6', '', '8']);
  await s.keys.type('0');
  await s.keys.press('Control+Enter');
  assert.deepEqual(await column(s, 1, 8), ['Số', '0', '2', '0', '4', '0', '6', '0', '8']);

  await s.keys.press('Control+-');
  await s.settle();
  const dialog = s.host.getByRole('dialog');
  if (await dialog.count()) await dialog.locator('.rs-btn-primary').click();
  await s.settle();
  await s.host.evaluate((el) => el.backend.undo());
  assert.deepEqual(await column(s, 1, 8), ['Số', '0', '2', '0', '4', '0', '6', '0', '8']);
  await s.host.evaluate((el) => el.backend.redo());
  await s.host.evaluate((el) => el.backend.clearFilters(0));
  assert.deepEqual(await column(s, 1, 4), ['Số', '2', '4', '6', '8']);
});

test('a number too wide for its column is rounded or shown as ####, never cut', async (t) => {
  const s = await open(t);
  await s.fill([['1234,56789'], ['98765432109'], ['Tên khách hàng rất dài'], ["'123456789012"]]);
  await s.host.evaluate((el) => el.backend.setColWidth(0, 0, 56));
  await s.settle();
  const drawn = await s.host.evaluate((el) =>
    [...el.shadowRoot.querySelectorAll('canvas')].flatMap((c) => c.drawn ?? []).map((d) => d.text),
  );
  assert.ok(!drawn.includes('1234,56789') && drawn.some((d) => /^1234(,\d+)?$|^1235$/.test(d)), drawn.join('|'));
  assert.ok(!drawn.includes('98765432109') && drawn.some((d) => /^#+$/.test(d)), drawn.join('|'));
  assert.ok(drawn.includes('Tên khách hàng rất dài') && drawn.includes('123456789012'));
});

test('typing after a click on a column header goes to the first cell in view', async (t) => {
  const s = await open(t);
  await s.click(6, 3);
  const b = await s.box(0, 1);
  await s.page.mouse.click(b.x + b.width / 2, b.y - 8);
  await s.keys.type('Tiêu đề');
  await s.keys.press('Enter');
  assert.equal(await shown(s, 0, 1), 'Tiêu đề');
  assert.equal(await shown(s, 6, 1), '');
});

test('Ctrl+Home goes to the first cell below and right of the frozen panes', async (t) => {
  const s = await open(t);
  await s.host.evaluate((el) => el.backend.setFreezePanes(0, 2, 1));
  await s.click(8, 4);
  await s.keys.press('Control+Home');
  assert.deepEqual(await s.host.evaluate((el) => el.inputController.currentActiveCell), { row: 2, col: 1 });
});

test('the ribbon commands of conditional formatting open their dialogs', async (t) => {
  const s = await open(t);
  await s.fill([['1'], ['2']]);
  for (const id of ['conditional-format', 'conditional-format-rules']) {
    await s.select(0, 0, 1, 0);
    await s.host.evaluate((el, cmd) => el.runFeatureCommand(cmd), id);
    await s.host.getByRole('dialog').waitFor();
    await s.keys.press('Escape');
  }
});

test('Replace All reports how many cells changed, and Ctrl+H keeps what Ctrl+F looked for', async (t) => {
  const s = await open(t);
  await s.fill([['táo'], ['cam'], ['táo xanh']]);
  await s.click(0, 0);
  await s.keys.press('Control+f');
  await s.keys.type('táo');
  await s.keys.press('Enter');
  await s.keys.press('Control+h');
  const find = s.host.locator('.rs-find-bar input').first();
  assert.equal(await find.inputValue(), 'táo');
  await s.host.locator('.rs-find-bar input').nth(1).fill('lê');
  await s.host.locator('.rs-find-bar').getByRole('button', { name: /tất cả/i }).click();
  await s.settle();
  assert.deepEqual(await column(s, 0, 2), ['lê', 'cam', 'lê xanh']);
  assert.match(await s.host.evaluate((el) => el.shadowRoot.textContent), /Đã thay thế 2 kết quả/);
});

test('a circular formula says why it shows an error', async (t) => {
  const s = await open(t);
  await s.fill([['=B1+1', '=A1+1']]);
  await s.click(0, 0);
  const badge = s.host.locator('.rs-formula-status-badge');
  assert.match(await badge.textContent(), /^Tham chiếu vòng/);
  await s.click(3, 3);
  assert.equal(await badge.isVisible(), false);
});

test('a rejected sheet name stays in the box, and the message does not move the grid', async (t) => {
  const s = await open(t);
  const top = async () => (await s.host.locator('canvas').first().boundingBox()).y;
  const before = await top();
  await s.host.getByRole('tab').first().dblclick();
  await s.keys.press('Control+a');
  await s.keys.type('Quý 1/2027');
  await s.keys.press('Enter');
  await s.host.locator('.rs-error-banner').waitFor();
  assert.equal(await s.host.locator('.rs-tab-rename-input').inputValue(), 'Quý 1/2027');
  assert.equal(await top(), before);
  await s.keys.press('Control+a');
  await s.keys.type('Quý 1-2027');
  await s.keys.press('Enter');
  assert.match(await s.host.getByRole('tab').first().textContent(), /Quý 1-2027/);
});

const place = (s) =>
  s.host.evaluate((el) => ({
    sheet: el.backend.getActiveSheetIndex(),
    cell: el.inputController.currentActiveCell,
    scrollY: el.renderer.viewport.scrollY,
  }));
const wheel = async (s, dy) => {
  await s.page.mouse.move(400, 400);
  await s.page.mouse.wheel(0, dy);
  await s.settle();
};

test('undo and redo show the cell they change, on another sheet and out of view', async (t) => {
  const s = await open(t);
  await s.host.evaluate((el) => (el.backend.addSheet('Hai'), el.backend.setActiveSheetIndex(0)));
  await s.settle();
  await s.click(4, 2);
  await s.keys.type('999');
  await s.keys.press('Enter');
  await wheel(s, 1500);
  await s.click(55, 1);
  await s.keys.press('Control+z');
  await s.settle();
  let at = await place(s);
  assert.deepEqual(at.cell, { row: 4, col: 2 });
  assert.ok(at.scrollY < 5 * 30, `scrolled to ${at.scrollY}`);
  await s.host.getByRole('tab', { name: 'Hai' }).click();
  await s.keys.press('Control+y');
  await s.settle();
  at = await place(s);
  assert.equal(at.sheet, 0);
  assert.equal(await shown(s, 4, 2), '999');
});

test('undo of a new sheet returns to where it was added, redo opens it again', async (t) => {
  const s = await open(t);
  await s.click(3, 1);
  await s.host.getByRole('button', { name: 'Thêm trang tính' }).click();
  await s.settle();
  const tabs = s.host.getByRole('tab');
  const added = await tabs.last().textContent();
  await s.keys.press('Control+z');
  await s.settle();
  assert.deepEqual((await place(s)).cell, { row: 3, col: 1 });
  assert.equal((await place(s)).sheet, 0);
  await s.keys.press('Control+y');
  await s.settle();
  assert.equal((await place(s)).sheet, 1);
  assert.equal(await s.host.getByRole('tab', { selected: true }).textContent(), added);
});

test('every sheet keeps its own selection and scroll position', async (t) => {
  const s = await open(t);
  await s.click(5, 2);
  await wheel(s, 600);
  const first = await place(s);
  assert.ok(first.scrollY > 0);
  await s.host.getByRole('button', { name: 'Thêm trang tính' }).click();
  await s.settle();
  assert.deepEqual(await place(s), { sheet: 1, cell: { row: 0, col: 0 }, scrollY: 0 });
  await s.host.getByRole('tab').first().click();
  await s.settle();
  assert.deepEqual(await place(s), first);
});

test('Cancel in the print dialog takes its changes back, Save Setup keeps them', async (t) => {
  const s = await open(t);
  // More edits than the undo history holds.
  await s.host.evaluate((el) => {
    for (let i = 0; i < 300; i++) el.backend.setCellInput(0, i, 0, String(i));
  });
  await s.click(0, 0);
  const setup = () =>
    s.host.evaluate((el) => {
      const { orientation, fitMode } = el.backend.getSheetPageSetup(0);
      return [orientation, fitMode];
    });
  const dialog = s.host.getByRole('dialog');
  const change = async (button) => {
    await s.keys.press('Control+p');
    await dialog.waitFor();
    await dialog.getByLabel('Hướng giấy').selectOption('landscape');
    await dialog.getByLabel('Tỉ lệ trang').selectOption('fit-columns');
    await dialog.getByRole('button', { name: button }).click();
    await dialog.waitFor({ state: 'hidden' });
  };
  await change('Hủy');
  assert.deepEqual(await setup(), ['portrait', 'actual']);
  assert.equal(await shown(s, 299, 0), '299');
  await change('Lưu thiết lập');
  assert.deepEqual(await setup(), ['landscape', 'fit-columns']);
});

test('checkboxes are not put over data', async (t) => {
  const s = await open(t);
  await s.fill([['Giày', '29'], ['Dép', '36']]);
  await s.select(0, 1, 1, 1);
  await s.host.locator('.rs-ribbon-tab', { hasText: 'Chèn' }).click();
  await s.host.locator('[data-cmd="checkbox"]').first().click();
  await s.settle();
  assert.deepEqual(await column(s, 1, 1), ['29', '36']);
  assert.match(await s.host.locator('.rs-notice').textContent(), /Chọn ô trống/);
});

test('a pasted cell with several lines is shown with all of them', async (t) => {
  const s = await open(t);
  await s.click(2, 1);
  await s.page.evaluate(() => navigator.clipboard.writeText('"Địa chỉ 1\r\nQuận 2"\tX'));
  await s.keys.press('Control+v');
  await s.settle();
  const cell = await s.cell(2, 1);
  assert.equal(cell.rawValue, 'Địa chỉ 1\nQuận 2');
  assert.equal(cell.style.wrap, true);
  assert.equal(await shown(s, 2, 2), 'X');
  assert.ok((await s.box(2, 1)).height > (await s.box(3, 1)).height);
});

test('the status bar shows dates for a column of dates', async (t) => {
  const s = await open(t);
  await s.fill([['01/12/2026'], ['03/12/2026']]);
  await s.select(0, 0, 1, 0);
  const text = await s.host.locator('.rs-status-right').innerText();
  assert.match(text, /02\/12\/2026[\s\S]*01\/12\/2026[\s\S]*03\/12\/2026/);
  assert.doesNotMatch(text, /Tổng/);
});

test('the Find bar opened again counts what it looked for', async (t) => {
  const s = await open(t);
  await s.fill([['táo'], ['cam'], ['táo xanh']]);
  await s.click(1, 0);
  await s.keys.press('Control+f');
  await s.keys.type('táo');
  await s.keys.press('Enter');
  await s.keys.press('Escape');
  await s.keys.press('Control+f');
  await s.settle();
  assert.match(await s.host.locator('.rs-find-bar').innerText(), /0 \/ 2/);
  await s.keys.press('Enter');
  await s.settle();
  assert.match(await s.host.locator('.rs-find-bar').innerText(), /1 \/ 2|2 \/ 2/);
});

test('the cell editor covers its cell exactly, on short rows and narrow columns too, and grows only for longer text', async (t) => {
  const s = await open(t);
  await s.fill([['DX6180A', '', '']]);
  const sizes = [[20, 120], [18, 120], [30, 40], [48, 90]];
  await s.host.evaluate((el, list) => {
    list.forEach(([height, width], i) => {
      el.backend.setRowHeight(0, i + 1, height);
      el.backend.setColWidth(0, i + 1, width);
    });
    el.renderer.invalidate();
  }, sizes);
  await s.settle();
  const editor = s.host.locator('.rs-cell-mirror');
  const off = async (row, col) => {
    const [cell, box] = [await s.box(row, col), await editor.boundingBox()];
    return Object.fromEntries(['x', 'y', 'width', 'height'].map((k) => [k, Math.round(box[k] - cell[k])]));
  };
  const exact = { x: 0, y: 0, width: 0, height: 0 };
  for (const zoom of ['100', '150']) {
    await s.host.getByLabel('Thu phóng').selectOption(zoom);
    await s.settle();
    for (let i = 1; i <= sizes.length; i++) {
      await s.click(i, i);
      await s.keys.press('F2');
      assert.deepEqual(await off(i, i), exact, `row ${sizes[i - 1][0]}px, column ${sizes[i - 1][1]}px at ${zoom}%`);
      await s.keys.press('Escape');
    }
  }
  await s.host.getByLabel('Thu phóng').selectOption('100');
  await s.settle();
  await s.click(1, 1);
  await s.keys.type('DX6180A 客户');
  assert.deepEqual(await off(1, 1), exact, 'text that fits leaves the size alone');
  await s.keys.type(' CONG TY TNHH VMC HOANG GIA');
  const long = await off(1, 1);
  assert.ok(long.width > 60 && long.height === 0, `long text widens one line: ${JSON.stringify(long)}`);
  assert.equal(await editor.evaluate((el) => el.scrollWidth > el.clientWidth || el.scrollHeight > el.clientHeight), false);
});
