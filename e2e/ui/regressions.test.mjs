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

  // #1: >250 distinct values displays clear truncation notice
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
  assert.equal(await trunc.isVisible(), true);
  assert.match(await trunc.textContent(), /250\s*\/\s*300/);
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
  assert.match(viText, /Không thực hiện được thao tác/);
  assert.match(viText, /ký tự không hợp lệ/);
  assert.equal(await banner.locator('button').getAttribute('aria-label'), 'Đóng');

  // Dynamically switch locale to en-US while error banner is still visible
  await s.host.evaluate((el) => el.setAttribute('locale', 'en-US'));
  await s.settle();
  assert.equal(await banner.isVisible(), true);
  const enText = await banner.locator('.rs-error-banner-text').textContent();
  assert.match(enText, /The action could not be completed/i);
  assert.match(enText, /forbidden character/i);
  assert.doesNotMatch(enText, /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i);
  assert.equal(await banner.locator('button').getAttribute('aria-label'), 'Close');

  // Switching back to vi-VN translates the banner back to Vietnamese
  await s.host.evaluate((el) => el.setAttribute('locale', 'vi-VN'));
  await s.settle();
  const viAgain = await banner.locator('.rs-error-banner-text').textContent();
  assert.match(viAgain, /Không thực hiện được thao tác/);
  assert.match(viAgain, /ký tự không hợp lệ/);
  assert.equal(await banner.locator('button').getAttribute('aria-label'), 'Đóng');
});
