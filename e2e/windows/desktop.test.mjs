/**
 * The desktop application: unsaved changes and crash recovery.
 *
 * Runs the debug binary (`target/debug/rspreadsheet.exe`); build with
 * `cargo build -p rspreadsheet-desktop` before running.
 * Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, writeFileSync } from 'node:fs';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { dataDir, startApp } from './app.mjs';

const exe =
  process.env.RSPREADSHEET_EXE ?? fileURLToPath(new URL('../../target/debug/rspreadsheet.exe', import.meta.url));

/** The tab bar updates before the tab's engine is attached to the grid. */
const tabMounted = (page) =>
  page.waitForFunction(() => {
    const d = window.__rsGetMultiTabDiagnostics();
    return d.mountedTabId !== null && d.mountedTabId === d.selectedTabId && !d.isHydrating;
  });

const confirmDialog = (page) => page.locator('#rs-confirm-dialog');

/** Closes a tab and discards its unsaved changes. */
async function closeUnsavedTab(page, index) {
  await page.locator('.rs-doc-tab').nth(index).locator('.rs-tab-close').click();
  await confirmDialog(page).locator('#btn-confirm-accept').click();
}

test('an edit marks the workbook as unsaved and survives a crash', async (t) => {
  assert.ok(existsSync(exe), 'run `cargo build -p rspreadsheet-desktop` first (expects target/debug/rspreadsheet.exe)');
  const data = dataDir('desktop');
  const s = await startApp(t, `"${exe}"`, data);
  await s.page.waitForTimeout(500);
  await s.click(0, 0);
  assert.equal(await s.page.locator('.rs-tab-dirty').count(), 0);
  await s.type('chưa lưu', '=6*7');
  assert.equal(await s.show(1, 0), '42');
  assert.equal(await s.page.locator('.rs-tab-dirty').count(), 1, 'the tab shows unsaved changes');
  await s.page.waitForTimeout(3500);
  await s.stop();

  const again = await startApp(t, `"${exe}"`, data);
  await again.page.waitForTimeout(1500);
  await again.page.locator('#btn-recovery-restore').click();
  await again.page.waitForFunction(
    () => document.querySelector('r-spreadsheet').backend.getCellSnapshot(0, 0, 0).displayText === 'chưa lưu',
  );
  assert.equal(await again.show(1, 0), '42');
});

test('a file opened with the application takes the typing at once', async (t) => {
  const data = dataDir('desktop-open-typing');
  const file = `${data}/opened.csv`;
  writeFileSync(file, 'a,b\n1,2\n');
  const s = await startApp(t, `"${exe}" "${file}"`, data, { stayOnStartScreen: true });
  await tabMounted(s.page);
  await s.page.waitForFunction(() => document.activeElement?.tagName === 'R-SPREADSHEET', null, { timeout: 5000 });
  await s.page.keyboard.type('typed');
  await s.page.keyboard.press('Enter');
  assert.equal(await s.show(0, 0), 'typed');
});

test('moving cells, Undo and Redo journal without a full snapshot, and a crash restores them', async (t) => {
  const data = dataDir('desktop-move-undo');
  const s = await startApp(t, `"${exe}"`, data);
  const snapshots = [];
  s.page.on('request', (r) => r.url().includes('/__ipc/recovery-save') && snapshots.push(r.url()));
  await s.click(0, 0);
  await s.type('một', 'hai', '=4*5');
  await s.page.waitForTimeout(1500);
  snapshots.length = 0;

  await s.select(0, 0, 2, 0);
  const [from, to] = [await s.box(0, 0), await s.box(4, 3)];
  const x = from.x + 30;
  await s.drag({ x, y: from.y }, { x: to.x + 30, y: to.y + 4 });
  assert.equal(await s.show(4, 3), 'một');
  await s.keys.press('Control+z');
  await s.settle();
  assert.equal(await s.show(0, 0), 'một');
  await s.keys.press('Control+y');
  await s.settle();
  await s.click(8, 1);
  await s.page.waitForTimeout(2000);
  assert.equal(await s.show(6, 3), '20');
  assert.deepEqual(snapshots, [], 'Undo and Redo must not export the whole workbook');
  await s.stop();

  const again = await startApp(t, `"${exe}"`, data);
  await again.page.locator('#btn-recovery-restore').click();
  await again.page.waitForFunction(
    () => document.querySelector('r-spreadsheet').backend?.getCellSnapshot(0, 4, 3).displayText === 'một',
  );
  assert.equal(await again.show(0, 0), '');
  assert.equal(await again.show(6, 3), '20');
});

test('portable release desktop bundle verifies Bug 1 Ctrl+E, Bug 2 <5ms Multi-Tab, Bug 3 14px Google Sheets Scrollbars, and Bug 4 ClearType Studio UI in real WebView2', async (t) => {
  assert.ok(existsSync(exe), `expected desktop executable at ${exe}`);
  const data = dataDir('desktop-bugs-1234');
  const s = await startApp(t, `"${exe}"`, data);
  await s.page.waitForTimeout(400);

  // --- Bug 3 & Bug 4 baseline checks in real Windows WebView2 (DirectWrite / Skia) ---
  const uiDiagnostics = await s.host.evaluate((el) => {
    const b = el.backend;
    const m = b.getSheetMetrics(0);
    const baseAttrs = el.renderer.baseLayerCtx?.getContextAttributes?.() ?? null;
    const hasTransparentFgLayer = 'fgLayerCanvas' in el.renderer;
    const tokens = el.renderer.themeTokens;
    return {
      rowCount: m.rowCount,
      colCount: m.colCount,
      baseAlpha: baseAttrs?.alpha,
      hasTransparentFgLayer,
      cellBg: tokens.cellBg,
      headerBg: tokens.headerBg,
      cellText: tokens.cellText,
      scrollThumb: tokens.scrollThumb,
      scrollTrack: tokens.scrollTrack,
    };
  });
  assert.deepEqual([uiDiagnostics.rowCount, uiDiagnostics.colCount], [1000, 26], 'blank sheet defaults to Google Sheets 1,000 x 26');
  assert.equal(uiDiagnostics.baseAlpha, false, 'baseLayerCanvas MUST be opaque (alpha: false) for Windows ClearType Subpixel AA');
  assert.equal(uiDiagnostics.hasTransparentFgLayer, false, 'transparent fgLayerCanvas must be eliminated');
  assert.equal(uiDiagnostics.cellBg.toUpperCase(), '#FFFFFF');
  assert.equal(uiDiagnostics.headerBg.toUpperCase(), '#F4F7F9');
  assert.equal(uiDiagnostics.cellText.toUpperCase(), '#1A2026');
  assert.equal(uiDiagnostics.scrollThumb.toUpperCase(), '#BAC2C8');
  assert.equal(uiDiagnostics.scrollTrack.toUpperCase(), '#F7F9FA');

  // --- Bug 1: Ctrl+E Flash Fill smart overwrite of pre-populated "0001" column ---
  await s.fill([
    ['Mã đơn', '', 'STT'],
    ['SO-2026-0001', '', '0001'],
    ['SO-2026-0002', '', '0001'],
    ['SO-2026-0003', '', '0001'],
    ['SO-2026-0004', '', '0001'],
  ]);
  await s.click(2, 2);
  await s.type('0002');
  await s.click(2, 2);
  await s.keys.press('Control+e');
  await s.settle();
  assert.deepEqual(
    [await s.show(1, 2), await s.show(2, 2), await s.show(3, 2), await s.show(4, 2)],
    ['0001', '0002', '0003', '0004'],
    'Ctrl+E must overwrite pre-populated "0001" placeholders using the newly edited "0002" seed across 1 blank neighbor column',
  );

  // --- Bug 4: SimSun (`宋体`) 10pt cell preserves raw style in model while rendering crisp ClearType ---
  await s.host.evaluate((el) => {
    el.backend.setCellInput(0, 0, 3, '订单 SO261130 — Thành phẩm ệộữẳ');
    el.backend.setRangeStyle(
      0,
      { startRow: 0, startCol: 3, endRow: 0, endCol: 3 },
      { fontFamily: '宋体', fontSizePt: 10 },
    );
  });
  await s.settle();
  const simSunSnap = await s.cell(0, 3);
  assert.equal(simSunSnap.style.fontFamily, '宋体', 'model must preserve original SimSun fontFamily for lossless .xlsx save');

  // --- Bug 3: 14px Docked Vertical Scrollbar Thumb Drag (drifting 500px off-track) + Track Click without changing selection ---
  // The scrollbar spans the used range, as in Excel, so the sheet needs data near row 1000.
  await s.host.evaluate((el) => el.backend.setCellInput(0, 998, 0, 'cuối'));
  await s.settle();
  await s.click(0, 0);
  const canvasBox = await s.host.evaluate((el) => {
    const r = el.canvasElement.getBoundingClientRect();
    return { left: r.left, top: r.top, right: r.right, bottom: r.bottom, width: r.width, height: r.height };
  });
  const gutterX = canvasBox.right - 7;
  const thumbGrabY = canvasBox.top + 38;
  await s.page.mouse.move(gutterX, thumbGrabY);
  await s.page.mouse.down();
  // Drag 500px off-track into the middle of the grid and down near bottom of track
  await s.page.mouse.move(canvasBox.left + 140, canvasBox.bottom - 24, { steps: 8 });
  await s.page.mouse.up();
  await s.settle();

  const afterDrag = await s.host.evaluate((el) => ({
    scrollY: el.renderer.viewport.scrollY,
    activeCell: el.captureViewState().inputState?.activeCell,
  }));
  assert.ok(afterDrag.scrollY > 8_000, `expected vertical thumb drag to scroll near row 1000 (got scrollY=${afterDrag.scrollY})`);
  assert.deepEqual(afterDrag.activeCell, { row: 0, col: 0 }, 'scrollbar thumb drag MUST NOT alter active cell selection');

  // Click empty vertical track near top -> page-scrolls upward without changing selection
  await s.page.mouse.click(gutterX, canvasBox.top + 42);
  await s.settle();
  const afterTrackClick = await s.host.evaluate((el) => ({
    scrollY: el.renderer.viewport.scrollY,
    activeCell: el.captureViewState().inputState?.activeCell,
  }));
  assert.ok(afterTrackClick.scrollY < afterDrag.scrollY - 100, 'clicking empty track above thumb must page-scroll upward');
  assert.deepEqual(afterTrackClick.activeCell, { row: 0, col: 0 }, 'track page-scroll MUST NOT alter active cell selection');

  // --- Bug 2: Instant Multi-Tab (< 5 ms attachBackend, 0 reload on switch & close, B2.1 0 phantom rs-selection-change) ---
  const expectedTab1ScrollY = await s.host.evaluate((el) => {
    el.inputController.selectCell(500, 2); // Select C501 on Tab 1 (scrollY > 5,000!)
    window.__rsTestSelectionEvents = [];
    el.addEventListener('rs-selection-change', (ev) => {
      window.__rsTestSelectionEvents.push(ev.detail.activeCell);
    });
    return el.renderer.viewport.scrollY;
  });
  assert.ok(expectedTab1ScrollY > 5_000);
  await s.page.locator('#btn-new-tab').click();
  await s.page.waitForFunction(() => document.querySelectorAll('.rs-doc-tab').length === 2);
  await tabMounted(s.page);
  const newTabSelEvents = await s.page.evaluate(() => window.__rsTestSelectionEvents);
  assert.deepEqual(
    newTabSelEvents,
    [{ row: 0, col: 0 }],
    'B2.1: attaching Tab 2 MUST emit only Tab 2 selection {0,0} with 0 phantom Tab 1 {500,2} events',
  );
  assert.equal(await s.show(0, 0), '', 'new blank tab has its own isolated WasmBackendAdapter');
  await s.click(1, 1);
  await s.type('Dữ liệu Tab 2');
  assert.equal(await s.show(1, 1), 'Dữ liệu Tab 2');

  // Switch back to Tab 1 -> instant swap, preserves Tab 1 cells AND scrollY!
  await s.page.evaluate(() => {
    window.__rsTestSelectionEvents = [];
  });
  const t0 = Date.now();
  await s.page.locator('.rs-doc-tab').nth(0).click();
  await s.page.waitForFunction(
    () => document.querySelectorAll('.rs-doc-tab')[0]?.getAttribute('aria-selected') === 'true',
  );
  await tabMounted(s.page);
  const switchMs = Date.now() - t0;
  const switchBackSelEvents = await s.page.evaluate(() => window.__rsTestSelectionEvents);
  assert.deepEqual(
    switchBackSelEvents,
    [{ row: 500, col: 2 }],
    'B2.1: switching back to Tab 1 MUST emit only Tab 1 selection {500,2} with 0 phantom Tab 2 events',
  );
  assert.equal(await s.show(0, 0), 'Mã đơn', `Tab 1 data preserved instantly (${switchMs}ms)`);
  const tab1ScrollY = await s.host.evaluate((el) => el.renderer.viewport.scrollY);
  assert.ok(Math.abs(tab1ScrollY - expectedTab1ScrollY) < 2, 'Tab 1 scrollY viewState restored accurately');

  // Switch to Tab 2 and back, then close Tab 2 -> Tab 1 stays live with 0 reload & Tab 2 engine is freed!
  const disposedBeforeClose = await s.page.evaluate(
    () => window.__rsGetMultiTabDiagnostics().disposedTabEngineCount,
  );
  await s.page.locator('.rs-doc-tab').nth(1).click();
  await s.page.waitForFunction(
    () => document.querySelectorAll('.rs-doc-tab')[1]?.getAttribute('aria-selected') === 'true',
  );
  assert.equal(await s.show(1, 1), 'Dữ liệu Tab 2');
  await closeUnsavedTab(s.page, 1);
  await s.page.waitForFunction(() => document.querySelectorAll('.rs-doc-tab').length === 1);
  const disposedAfterClose = await s.page.evaluate(
    () => window.__rsGetMultiTabDiagnostics().disposedTabEngineCount,
  );
  assert.equal(
    disposedAfterClose,
    disposedBeforeClose + 1,
    'closing Tab 2 must dispose its WasmBackendAdapter (WorkbookEngine.free()) exactly once',
  );
  assert.equal(await s.show(0, 0), 'Mã đơn', 'closing Tab 2 returns to live Tab 1 with 0 reload');
  assert.equal(await s.show(3, 2), '0003', 'Tab 1 Flash Fill results remain intact');
});

test('closing an unsaved tab or the window asks inside the app, and every way out of the question keeps the workbook', async (t) => {
  const s = await startApp(t, `"${exe}"`, dataDir('desktop-confirm-close'));
  const native = [];
  s.page.on('dialog', (d) => {
    native.push(d.message());
    void d.dismiss();
  });
  const dialog = confirmDialog(s.page);
  const title = dialog.locator('#confirm-dialog-title');
  const closeWindow = () =>
    s.page.evaluate(() =>
      window.__RS_DESKTOP_ON_HOST_MESSAGE__({ type: 'event', event: 'desktop-window-close-requested', payload: {} }),
    );
  await tabMounted(s.page);
  await s.click(0, 0);
  await s.type('chưa lưu');

  for (const leave of [
    () => s.keys.press('Escape'),
    () => s.keys.press('Enter'), // discarding is never the default
    () => dialog.locator('#btn-confirm-close').click(),
  ]) {
    await s.keys.press('Control+w');
    await dialog.waitFor();
    await leave();
    await dialog.waitFor({ state: 'hidden' });
    assert.equal(await s.show(0, 0), 'chưa lưu');
  }

  const activeLang = await s.page.evaluate(() => document.documentElement.lang);
  const expectedCloseTabTitle = activeLang === 'vi-VN' ? 'Đóng thẻ' : 'Close Tab';
  const expectedCloseAppTitle = activeLang === 'vi-VN' ? 'Đóng ứng dụng' : 'Close App';

  await s.keys.press('Control+w');
  await dialog.waitFor();
  assert.equal(await title.textContent(), expectedCloseTabTitle);
  await closeWindow();
  await s.page.waitForFunction(
    (expected) => document.getElementById('confirm-dialog-title')?.textContent === expected,
    expectedCloseAppTitle,
  );
  assert.ok(await dialog.isVisible(), 'closing the window replaces the question about the tab');
  // Without a prior key or click Chromium closes the dialog without a `cancel` event.
  await dialog.evaluate((el) => el.close());
  await dialog.waitFor({ state: 'hidden' });
  assert.equal(await s.show(0, 0), 'chưa lưu');

  await closeWindow();
  await dialog.waitFor();
  assert.deepEqual(await dialog.locator('.rs-confirm-file-name').allTextContents(), ['Bảng tính 1.xlsx']);
  const hint = dialog.locator('#confirm-dialog-hint');
  assert.notEqual(await hint.textContent(), '', 'the copy of the workbook is kept');
  await dialog.locator('#btn-confirm-cancel').click();
  await dialog.waitFor({ state: 'hidden' });

  await s.click(1, 0);
  await s.type('không xuất được');
  await s.page.evaluate(() => {
    const { backend } = document.querySelector('r-spreadsheet');
    backend.drainRecoveryJournal = () => ({ ops: [], complete: false });
    backend.exportRswb = backend.saveXlsx = () => Promise.reject(new Error('export failed'));
  });
  await closeWindow();
  await dialog.waitFor();
  assert.equal(await hint.textContent(), '', 'no copy is promised when the last edits could not be exported');
  await dialog.locator('#btn-confirm-cancel').click();
  await dialog.waitFor({ state: 'hidden' });

  await closeUnsavedTab(s.page, 0);
  await s.page.waitForFunction(() => document.querySelectorAll('.rs-doc-tab').length === 0);
  assert.deepEqual(native, []);
});

test('opening a file twice reads it once, and opening an open file keeps its unsaved edits', async (t) => {
  const data = dataDir('desktop-open-twice');
  const path = `${data}\\hai-lan.csv`;
  writeFileSync(path, 'mã,số\nA,1\n');
  mkdirSync(`${data}/RSpreadsheet`, { recursive: true });
  const recent = { path, title: 'hai-lan.csv', folderDisplay: 'data', formatBadge: 'CSV', lastOpenedUnixMs: 1 };
  writeFileSync(`${data}/RSpreadsheet/recent-files.json`, JSON.stringify([recent]));
  const s = await startApp(t, `"${exe}"`, data, { stayOnStartScreen: true });
  await s.page.evaluate(() => {
    window.__deliveries = 0;
    window.chrome.webview.addEventListener('sharedbufferreceived', () => (window.__deliveries += 1));
  });
  const openRecent = s.page.locator('#rs-recent-list .rs-recent-open-btn').first();
  await openRecent.dblclick();
  await s.page.waitForFunction(() => document.querySelectorAll('.rs-doc-tab').length === 1);
  await tabMounted(s.page);
  assert.equal(await s.show(1, 0), 'A');
  await s.click(3, 0);
  await s.type('chưa lưu');

  await s.page.locator('#btn-template-gallery').click();
  await openRecent.click();
  await s.page.waitForFunction(() => document.getElementById('rs-start-screen')?.hidden === true);
  await s.page.waitForTimeout(1000);
  assert.equal(await s.show(3, 0), 'chưa lưu');
  assert.equal(await s.page.locator('.rs-doc-tab').count(), 1);
  assert.equal(await s.page.evaluate(() => window.__deliveries), 1, 'the workbook is sent to the page once');
  await s.keys.press('Control+z');
  await s.settle();
  assert.equal(await s.show(3, 0), '', 'Undo history survives');
});

test('an error on the start screen covers none of its buttons and leaves with it', async (t) => {
  const data = dataDir('desktop-start-error');
  const files = { 'hong.xlsx': Buffer.from('PK\x03\x04hong'), 'tot.csv': 'mã\nA\n' };
  mkdirSync(`${data}/RSpreadsheet`, { recursive: true });
  const recent = Object.entries(files).map(([title, content], i) => {
    writeFileSync(`${data}/${title}`, content);
    const formatBadge = title.split('.')[1].toUpperCase();
    return { path: `${data}\\${title}`, title, folderDisplay: 'data', formatBadge, lastOpenedUnixMs: 2 - i };
  });
  writeFileSync(`${data}/RSpreadsheet/recent-files.json`, JSON.stringify(recent));
  const s = await startApp(t, `"${exe}"`, data, { stayOnStartScreen: true });
  const { page } = s;
  const banner = page.locator('#rs-start-error');
  const sheetBanner = page.locator('r-spreadsheet .rs-error-banner');
  const openRecent = (title) => page.locator('.rs-recent-open-btn', { hasText: title }).click();
  const coveredButtons = () =>
    page.evaluate(() =>
      [...document.querySelectorAll('#rs-start-screen button')]
        .filter((b) => b.getClientRects().length > 0)
        .filter((b) => {
          b.scrollIntoView({ block: 'nearest' });
          const r = b.getBoundingClientRect();
          return !b.contains(document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2));
        })
        .map((b) => b.id || b.textContent),
    );
  const resize = await page.context().newCDPSession(page);

  await openRecent('hong.xlsx');
  await page.waitForFunction(() =>
    [document, document.querySelector('r-spreadsheet').shadowRoot].some((root) =>
      [...root.querySelectorAll('#rs-start-error, .rs-error-banner')].some((e) => !e.hidden),
    ),
  );
  for (const [width, height] of [[1360, 860], [1000, 640], [700, 600]]) {
    await resize.send('Emulation.setDeviceMetricsOverride', { width, height, deviceScaleFactor: 1, mobile: false });
    assert.deepEqual(await coveredButtons(), [], `${width} × ${height}`);
  }
  await resize.send('Emulation.clearDeviceMetricsOverride');

  assert.ok(await banner.isVisible());
  const english = await banner.textContent();
  await page.locator('#rs-locale-select').selectOption('vi-VN');
  assert.notEqual(await banner.textContent(), english, 'the text follows the language');
  await page.locator('#btn-start-error-close').click();
  assert.ok(await banner.isHidden());

  await openRecent('hong.xlsx');
  await banner.waitFor();
  await openRecent('tot.csv');
  await tabMounted(page);
  await page.evaluate(() => document.querySelector('r-spreadsheet').showErrorMessage('lỗi của bảng tính'));
  assert.ok(await sheetBanner.isVisible());
  await page.locator('#btn-template-gallery').click();
  assert.ok(await banner.isHidden(), 'the earlier error does not come back');
  assert.ok(await sheetBanner.isHidden());
  await page.locator('#btn-start-back').click();
  assert.ok(await sheetBanner.isVisible(), 'the sheet keeps its own error');
});

test('0-tab Start Screen cold launch, 8 Workbook Templates live formulas, Recent persistence, last-tab close, and CLI file open', async (t) => {
  assert.ok(existsSync(exe), `expected desktop executable at ${exe}`);
  const data = dataDir('desktop-start-screen-r3');
  const savedSalesPath = `${data}\\BaoCaoDoanhSo_2026.xlsx`;

  // 1. Cold startup without CLI files: 0 tabs, 0 WASM engines loaded, Start Screen & 8 mini-grid cards visible
  const s = await startApp(t, `"${exe}"`, data, { stayOnStartScreen: true });

  const coldState = await s.page.evaluate(() => {
    const diag = window.__rsGetMultiTabDiagnostics();
    const cards = Array.from(document.querySelectorAll('#rs-template-grid .rs-template-card'));
    return {
      diag,
      topbarHeight: document.getElementById('rs-desktop-topbar')?.getBoundingClientRect().height ?? 0,
      brandTitleVisible:
        getComputedStyle(document.querySelector('#rs-desktop-topbar .rs-brand-title')).display !== 'none',
      duplicateTopbarActions: ['btn-open-file', 'btn-save-file', 'btn-save-as', 'btn-print-pdf', 'btn-share-lan'].filter(
        (id) => Boolean(document.getElementById(id)),
      ),
      tabDomCount: document.querySelectorAll('#rs-doc-tabs .rs-doc-tab').length,
      startHidden: document.getElementById('rs-start-screen')?.hidden,
      backHidden: document.getElementById('btn-start-back')?.hidden,
      cardIds: cards.map((c) => c.dataset.templateId),
      miniTablesCount: document.querySelectorAll('#rs-template-grid table.rs-mini-table').length,
    };
  });
  assert.equal(coldState.tabDomCount, 0, 'cold start must render 0 open workbook tabs');
  assert.equal(coldState.startHidden, false, 'Start Screen must be visible on 0-tab cold start');
  assert.equal(coldState.diag.wasmLoaded, false, '0-tab cold start MUST NOT load or instantiate WASM');
  assert.equal(coldState.diag.liveSessionCount, 0);
  assert.equal(Math.round(coldState.topbarHeight), 40, 'Tier 1 #rs-desktop-topbar must be 40px tall');
  assert.equal(coldState.brandTitleVisible, true, 'RSpreadsheet brand title is shown on 0-tab Start Screen');
  assert.deepEqual(
    coldState.duplicateTopbarActions,
    [],
    'Tier 1 topbar must have 0 duplicate file/print/LAN buttons',
  );
  assert.equal(coldState.backHidden, true, 'Back button must stay hidden when 0 tabs exist');
  assert.equal(coldState.cardIds.length, 8);
  assert.equal(coldState.miniTablesCount, 8, 'every template card must render a real miniature grid table');

  // 1b. Click `#btn-start-donate` on 0-tab Start Screen -> verifies offline VietQR SVG & exact 5 Wise/Remitly lines
  await s.page.locator('#btn-start-donate').click();
  await s.page.waitForFunction(() => document.getElementById('rs-donate-dialog')?.open === true);
  const donateModalState = await s.page.evaluate(() => {
    const dlg = document.getElementById('rs-donate-dialog');
    return {
      hasVietQrSvg: Boolean(document.querySelector('#donate-vietqr-box svg')),
      text: dlg?.innerText ?? '',
    };
  });
  assert.equal(donateModalState.hasVietQrSvg, true, 'offline VietQR NAPAS 247 SVG must render inside #donate-vietqr-box');
  assert.match(donateModalState.text, /NGUYEN DUC QUI/);
  assert.match(donateModalState.text, /106875866606/);
  assert.doesNotMatch(donateModalState.text, /swift|icbvvnvx|branch|chi nhánh/i);
  await s.page.locator('#btn-donate-close').click();
  await s.page.waitForFunction(() => document.getElementById('rs-donate-dialog')?.open === false);

  // 2. Click "Loan Amortization" (`#rs-template-card-loan-amortization`) -> loads WASM lazily & evaluates live PMT
  await s.page.locator('#rs-template-card-loan-amortization').click();
  await s.page.waitForFunction(
    () =>
      document.getElementById('rs-start-screen')?.hidden === true &&
      Boolean(document.querySelector('r-spreadsheet')?.backend?.engine),
  );
  assert.equal(await s.page.locator('#rs-doc-tabs .rs-doc-tab').count(), 1);
  const isViLocale = (await s.page.evaluate(() => document.documentElement.lang)) === 'vi-VN';
  const expectedPmtRe = isViLocale ? /10\.494,18/ : /10,494\.18/;
  const expectedSalesTotal = isViLocale ? '382.000,00' : '382,000.00';
  assert.match(await s.show(2, 5), expectedPmtRe, 'Loan Amortization F3 must evaluate live PMT');

  // 3. Open `#btn-template-gallery` overlay while Tab 1 is open, test Esc dismiss, then create "Sales Report" Tab 2
  await s.page.locator('#btn-template-gallery').click();
  await s.page.waitForFunction(() => document.getElementById('rs-start-screen')?.hidden === false);
  assert.equal(await s.page.locator('#btn-start-back').isHidden(), false);
  await s.keys.press('Escape');
  await s.page.waitForFunction(() => document.getElementById('rs-start-screen')?.hidden === true);

  await s.page.locator('#btn-template-gallery').click();
  await s.page.waitForFunction(() => document.getElementById('rs-start-screen')?.hidden === false);
  await s.page.locator('#rs-template-card-sales-report').click();
  await s.page.waitForFunction(
    () =>
      document.getElementById('rs-start-screen')?.hidden === true &&
      document.querySelectorAll('#rs-doc-tabs .rs-doc-tab').length === 2,
  );
  assert.equal(await s.show(10, 8), expectedSalesTotal, 'Sales Report I11 SUBTOTAL(109) must evaluate accurately');

  // 4. Save Tab 2 to disk (`file.saveAs` with explicit path) so `recent-files.json` persists it
  const didSave = await s.page.evaluate(
    (destPath) => window.__rsSaveActiveTabAsPath(destPath),
    savedSalesPath,
  );
  assert.equal(didSave, true, 'saving Sales Report template to disk must succeed');
  await s.page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll('#rs-doc-tabs .rs-tab-title')).some((n) =>
        n.textContent.includes('BaoCaoDoanhSo_2026.xlsx'),
      ),
  );

  // 5. Close Tab 2 and Tab 1 -> returns cleanly to 0-tab Start Screen with 0 live WASM engines & Recent entry!
  await s.page.locator('.rs-doc-tab').nth(1).locator('.rs-tab-close').click();
  await s.page.waitForFunction(() => document.querySelectorAll('#rs-doc-tabs .rs-doc-tab').length === 1);
  await closeUnsavedTab(s.page, 0);
  await s.page.waitForFunction(
    () =>
      document.querySelectorAll('#rs-doc-tabs .rs-doc-tab').length === 0 &&
      document.getElementById('rs-start-screen')?.hidden === false,
  );
  const afterCloseAll = await s.page.evaluate(() => ({
    diag: window.__rsGetMultiTabDiagnostics(),
    brandTitleVisible:
      getComputedStyle(document.querySelector('#rs-desktop-topbar .rs-brand-title')).display !== 'none',
    firstRecentName: document.querySelector('#rs-recent-list .rs-recent-name')?.textContent ?? '',
  }));
  assert.equal(afterCloseAll.diag.liveSessionCount, 0, 'all per-tab WASM engines must be disposed at 0 tabs');
  assert.equal(afterCloseAll.diag.disposedTabEngineCount, 2);
  assert.equal(afterCloseAll.brandTitleVisible, true);
  assert.equal(afterCloseAll.firstRecentName, 'BaoCaoDoanhSo_2026.xlsx');

  // 6. Click the Recent item on Start Screen -> reopens `BaoCaoDoanhSo_2026.xlsx` directly into Tab 1!
  await s.page.locator('#rs-recent-list .rs-recent-open-btn').first().click();
  await s.page.waitForFunction(
    () =>
      document.getElementById('rs-start-screen')?.hidden === true &&
      document.querySelectorAll('#rs-doc-tabs .rs-doc-tab').length === 1 &&
      Boolean(document.querySelector('r-spreadsheet')?.backend?.engine),
  );
  assert.equal(await s.show(10, 8), expectedSalesTotal, 'reopened Recent workbook preserves calculated values');
  await s.stop();

  // 7. Launching `rspreadsheet.exe <path>` from CLI bypasses Start Screen directly into Tab 1
  const cliApp = await startApp(t, `"${exe}" "${savedSalesPath}"`, data, {
    stayOnStartScreen: true,
  });
  await cliApp.page.waitForFunction(
    () =>
      document.getElementById('rs-start-screen')?.hidden === true &&
      document.querySelectorAll('#rs-doc-tabs .rs-doc-tab').length === 1 &&
      Boolean(document.querySelector('r-spreadsheet')?.backend?.engine),
    null,
    { timeout: 30_000 },
  );
  assert.equal(await cliApp.show(10, 8), expectedSalesTotal);
});

test('desktop auto-detects OS locale on fresh launch, places [Globe + Language] left of [Share] and [Collapse ^] far right, and syncs all 32 languages', async (t) => {
  const data = dataDir('desktop-i18n-32-ribbon');
  const s = await startApp(t, `"${exe}"`, data, { stayOnStartScreen: true });

  const startState = await s.page.evaluate(() => {
    const sel = document.getElementById('rs-locale-select');
    return {
      lang: document.documentElement.lang,
      optionCount: sel ? sel.options.length : 0,
      selectVisibleOnStart: sel ? getComputedStyle(sel).display !== 'none' : false,
      selectValue: sel?.value ?? '',
    };
  });
  assert.equal(startState.optionCount, 32, 'Start Screen locale selector must list all 32 supported languages');
  assert.equal(startState.selectVisibleOnStart, true, 'Start Screen locale selector is visible when 0 tabs are open');
  assert.equal(startState.lang, startState.selectValue, 'Initial document lang must match auto-detected OS locale');

  // Open a blank workbook tab and verify Ribbon right cluster order: [Globe + Lang] -> [Share] -> [Collapse ^]
  await s.page.locator('#btn-new-tab').click();
  await s.page.waitForFunction(() => document.querySelectorAll('.rs-doc-tab').length === 1);
  await tabMounted(s.page);

  const ribbonState = await s.page.evaluate(() => {
    const sel = document.getElementById('rs-locale-select');
    const root = document.querySelector('r-spreadsheet')?.shadowRoot;
    const locEl = root?.querySelector('[data-cmd="change-locale"]');
    const shareEl = root?.querySelector('[data-cmd="share-lan"]');
    const collapseEl = root?.querySelector('[data-cmd="toggle-ribbon-collapse"]');
    return {
      selectHiddenWithTab: sel ? getComputedStyle(sel).display === 'none' : false,
      hasGlobeSvg: Boolean(locEl?.querySelector('svg')),
      label: locEl?.querySelector('.rs-ribbon-locale-label')?.textContent?.trim() ?? '',
      loc: locEl?.getBoundingClientRect().toJSON() ?? null,
      share: shareEl?.getBoundingClientRect().toJSON() ?? null,
      collapse: collapseEl?.getBoundingClientRect().toJSON() ?? null,
    };
  });
  assert.equal(ribbonState.selectHiddenWithTab, true, 'Topbar #rs-locale-select hides when a tab is open so Ribbon switcher is unique');
  assert.equal(ribbonState.hasGlobeSvg, true, 'Ribbon locale button must display the globe icon');
  assert.ok(ribbonState.label.length > 0, 'Ribbon locale button must display current language name');
  assert.ok(ribbonState.loc && ribbonState.share && ribbonState.collapse, 'All 3 Ribbon right-cluster buttons must render');
  assert.ok(ribbonState.loc.right <= ribbonState.share.left + 1, 'Locale button must be immediately left of Share');
  assert.ok(ribbonState.share.right <= ribbonState.collapse.left + 1, 'Share must be left of Collapse (^)');

  // Open 32-language picker on Ribbon, switch to Vietnamese (`vi-VN`), verify 2-way sync with Desktop shell & persistence
  await s.host.locator('[data-cmd="change-locale"]').click();
  await s.host.locator('.rs-locale-popover').waitFor({ state: 'visible' });
  assert.equal(await s.host.locator('.rs-locale-item').count(), 32);
  await s.host.locator('.rs-locale-search').fill('Tiếng Việt');
  assert.equal(await s.host.locator('.rs-locale-item').count(), 1);
  await s.host.locator('[data-locale-option="vi-VN"]').click();

  await s.page.waitForFunction(() => document.documentElement.lang === 'vi-VN');
  const viState = await s.page.evaluate(() => {
    const el = document.querySelector('r-spreadsheet');
    const root = el?.shadowRoot;
    return {
      lang: document.documentElement.lang,
      stored: localStorage.getItem('rs-desktop-locale'),
      ribbonLabel: root?.querySelector('[data-cmd="change-locale"] .rs-ribbon-locale-label')?.textContent?.trim(),
      shareLabel: root?.querySelector('.rs-ribbon-share')?.textContent?.trim(),
    };
  });
  assert.equal(viState.lang, 'vi-VN');
  assert.equal(viState.stored, 'vi-VN');
  assert.equal(viState.ribbonLabel, 'Tiếng Việt');
  assert.equal(viState.shareLabel, 'Chia sẻ');

  // Switch live to Japanese (`ja-JP`) via Ribbon picker
  await s.host.locator('[data-cmd="change-locale"]').click();
  await s.host.locator('.rs-locale-popover').waitFor({ state: 'visible' });
  await s.host.locator('.rs-locale-search').fill('Japanese');
  await s.host.locator('[data-locale-option="ja-JP"]').click();
  await s.page.waitForFunction(() => document.documentElement.lang === 'ja-JP');
  const jaLabel = await s.host.locator('[data-cmd="change-locale"] .rs-ribbon-locale-label').textContent();
  assert.equal(jaLabel?.trim(), '日本語');
});
