/**
 * Comprehensive regression unit tests for Core Hidden Bugs (#76), Zero-Jank Hot Paths &
 * Excel View Modes (#77/#78), and UX/UI 70-Screenshot Flow Dissection (#79/#82).
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import {
  DEFAULT_PRINT_PAGE_SETUP,
  EXCEL_STANDARD_SWATCHES,
  EXCEL_THEME_SWATCHES,
  StandaloneLightBackend,
  VI_VN_MESSAGES,
  WasmBackendAdapter,
  buildSpreadsheetShadowCss,
  paginateSheetForPrint,
  resolvePaperDimensionsMm,
} from '../dist/index.js';
import { installMiniDom, MiniEvent } from './_mini-dom.mjs';
import { loadExtras } from '../dist/lazy-extras.js';

// The dialogs that load on demand are here from the start, so that they open at once.
await loadExtras();

let wasmPromise = null;
async function createWasmBackend(localeId = 'vi-VN') {
  if (!wasmPromise) wasmPromise = initWasm();
  const wasmModule = await wasmPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

test('BUG-1: Formula Bar blur draft sync, hasUncommittedEditChanges(), and strict save/export/print guards on invalid edits', async () => {
  const dom = installMiniDom();
  const backend = await createWasmBackend('vi-VN');
  const el = dom.makeEl(backend);
  el.setAttribute('locale', 'vi-VN');

  try {
    el.connectedCallback();
    backend.setCellInput(0, 0, 0, '100');
    el.inputController.selectCell(0, 0);
    assert.equal(el.hasUncommittedEditChanges(), false);

    // 1. Start editing in Formula Bar, mutate formulaInputEl.value, then simulate external focus blur before save
    el.inputController.startEdit({ initialText: '100', byTyping: false });
    el.inputController.notifyEditSource('formula-bar');
    const fb = el.shadowRoot.querySelector('.rs-formula-input');
    fb.value = '100';
    assert.equal(el.hasUncommittedEditChanges(), false, 'Unchanged draft must report false');

    fb.value = '250';
    assert.equal(el.hasUncommittedEditChanges(), true, 'Modified Formula Bar draft must report true even without input event');
    // Blur focus away from formulaInputEl to an external button (activeElement becomes null)
    el.cellMirrorElement.focus();
    el.inputController.notifyEditSource('formula-bar');
    dom.focusState?.active && (dom.focusState.active = null);

    const savedBytes = await el.saveXlsx();
    assert.ok(savedBytes.byteLength > 0);
    assert.equal(el.inputController.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 0, 0).rawValue, 250, 'saveXlsx() must commit blurred Formula Bar draft');

    // 2. Invalid formula syntax blocks commitActiveEdit() and causes saveXlsx / saveCsv / exportRswb / openPrintPreview / requestPrint to throw!
    const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
    const el2 = dom.makeEl(light);
    el2.setAttribute('locale', 'vi-VN');
    el2.connectedCallback();
    light.setCellInput(0, 0, 0, '42');
    el2.inputController.selectCell(0, 0);
    el2.inputController.startEdit({ initialText: '=SUM(1+', byTyping: true });
    assert.equal(el2.hasUncommittedEditChanges(), true);

    await assert.rejects(() => el2.saveXlsx(), /Không thể lưu|không hợp lệ/i);
    await assert.rejects(() => el2.saveCsv(), /Không thể lưu|không hợp lệ/i);
    await assert.rejects(() => el2.exportRswb(), /Không thể lưu|không hợp lệ/i);
    assert.throws(() => el2.openPrintPreview(), /Không thể lưu|không hợp lệ/i);
    assert.throws(() => el2.requestPrint(), /Không thể lưu|không hợp lệ/i);
    assert.equal(light.getCellSnapshot(0, 0, 0).rawValue, 42, 'Stale value must not be overwritten');
    assert.equal(el2.inputController.isEditing, true, 'Invalid edit draft must stay open for correction');
    el2.disconnectedCallback();
  } finally {
    el.disconnectedCallback();
    backend.dispose();
    dom.restore();
  }
});

test('BUG-2: StandaloneLightBackend vi-VN supports comma argument separators alongside decimal comma literals', () => {
  const b = new StandaloneLightBackend({ localeId: 'vi-VN' });
  b.setCellInput(0, 0, 0, 'SP02'); // A1
  b.setCellInput(0, 0, 1, 'SP01'); // B1
  b.setCellInput(0, 0, 2, '150'); // C1
  b.setCellInput(0, 1, 1, 'SP02'); // B2
  b.setCellInput(0, 1, 2, '380'); // C2
  b.setCellInput(0, 2, 1, 'SP03'); // B3
  b.setCellInput(0, 2, 2, '500'); // C3
  b.setCellInput(0, 0, 3, 'OK'); // D1
  b.setCellInput(0, 0, 4, '5'); // E1
  b.setCellInput(0, 0, 5, '99'); // F1

  b.setCellInput(0, 4, 0, '=VLOOKUP(A1,B1:C3,2,0)');
  assert.equal(b.getCellSnapshot(0, 4, 0).rawValue, 380);

  b.setCellInput(0, 4, 1, '=IF(D1="OK",1,0)');
  assert.equal(b.getCellSnapshot(0, 4, 1).rawValue, 1);

  b.setCellInput(0, 4, 2, '=IF(E1>0,10,F1)');
  assert.equal(b.getCellSnapshot(0, 4, 2).rawValue, 10);

  b.setCellInput(0, 4, 3, '=INDEX(1:10,2,3)');
  assert.equal(b.getCellSnapshot(0, 4, 3).rawValue, 380);

  b.setCellInput(0, 4, 4, '=OFFSET(B1,1,1)');
  assert.equal(b.getCellSnapshot(0, 4, 4).rawValue, 380);

  b.setCellInput(0, 4, 5, '=LOG(100,10)');
  assert.equal(b.getCellSnapshot(0, 4, 5).rawValue, 2);

  // Preserves vi-VN decimal commas when spaced or combined with `;`
  b.setCellInput(0, 5, 0, '=SUM(10,5; 2)');
  assert.equal(b.getCellSnapshot(0, 5, 0).rawValue, 12.5);
  b.setCellInput(0, 5, 1, '=SUM(10,5, 2)');
  assert.equal(b.getCellSnapshot(0, 5, 1).rawValue, 12.5);
  b.setCellInput(0, 5, 2, '=AVERAGE(1,5, 2,5)');
  assert.equal(b.getCellSnapshot(0, 5, 2).rawValue, 2);
});

test('Hạng mục 1 & BUG-4b, BUG-4c, BUG-6: Empty default Header/Footer 100% flush margins, CustomMm paper, Web Embed Ribbon Print, and readOnly local Print Preview', async () => {
  assert.equal(DEFAULT_PRINT_PAGE_SETUP.headerTemplate, '');
  assert.equal(DEFAULT_PRINT_PAGE_SETUP.footerTemplate, '');

  const customDims = resolvePaperDimensionsMm('Custom', 'portrait', 250, 350);
  assert.deepEqual(customDims, { widthMm: 250, heightMm: 350 });
  const customLand = resolvePaperDimensionsMm('Custom', 'landscape', 250, 350);
  assert.deepEqual(customLand, { widthMm: 350, heightMm: 250 });

  const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
  light.setCellInput(0, 0, 0, 'A');
  const snap = light.getPrintSheetSnapshot(0, 'Test');
  const flushCustomMargins = {
    ...DEFAULT_PRINT_PAGE_SETUP,
    marginsMm: { top: 6, right: 6, bottom: 6, left: 6, header: 8, footer: 8 },
  };
  const flushPlan = paginateSheetForPrint(snap, flushCustomMargins);
  const expectedFlushPx = ((297 - 6 - 6) * 96) / 25.4;
  assert.ok(
    Math.abs(flushPlan.printableHeightPx - expectedFlushPx) < 0.5,
    `Expected 100% flush printableHeightPx=${expectedFlushPx}, got ${flushPlan.printableHeightPx}`,
  );
  const withHfPlan = paginateSheetForPrint(snap, {
    ...flushCustomMargins,
    headerTemplate: '&F',
    footerTemplate: '&P',
  });
  assert.ok(withHfPlan.printableHeightPx < flushPlan.printableHeightPx - 40);

  const dom = installMiniDom();
  const backend = await createWasmBackend('vi-VN');
  const el = dom.makeEl(backend);
  el.setAttribute('locale', 'vi-VN');

  try {
    el.hideAppActions = true;
    el.connectedCallback();

    // BUG-4b: Ctrl+P (no triggerBtn) respects hide-app-actions, while Ribbon In & PDF button opens internal Print Preview!
    assert.equal(el.requestPrint(), false);
    assert.equal(el.shadowRoot.querySelector('.rs-dialog-print'), null);

    el.shadowRoot.querySelector('.rs-ribbon-tab[data-ribbon-tab="page-layout"]').click();
    const printTiles = el.shadowRoot
      .querySelectorAll('.rs-rb-tile')
      .filter((b) => b.getAttribute('aria-label') === VI_VN_MESSAGES.printPdf);
    assert.equal(printTiles.length, 1);
    printTiles[0].click();
    assert.ok(
      el.shadowRoot.querySelector('.rs-dialog-print'),
      'Clicking Ribbon In & PDF must open internal Print Preview even with hide-app-actions',
    );
    el.closeFloatingMenus(false);

    // BUG-6: readOnly Print Preview keeps PageSetup changes strictly local (0 rs-cell-change, 0 backend mutations)
    el.setAttribute('readonly', '');
    let cellChangeCount = 0;
    el.addEventListener('rs-cell-change', () => {
      cellChangeCount += 1;
    });
    el.openPrintPreview();
    const dlg = el.shadowRoot.querySelector('.rs-dialog-print');
    assert.ok(dlg);
    const orientSel = dlg
      .querySelectorAll('.rs-select')
      .find((s) => Array.from(s.options).some((o) => o.value === 'landscape'));
    orientSel.value = 'landscape';
    orientSel.dispatchEvent(new MiniEvent('change', { target: orientSel }));
    assert.equal(cellChangeCount, 0, 'readOnly Print Preview must never emit rs-cell-change');
    assert.equal(
      el.controller.printSetup.orientation,
      'portrait',
      'readOnly Print Preview must not mutate persisted sheet PageSetup',
    );
  } finally {
    el.disconnectedCallback();
    backend.dispose();
    dom.restore();
  }
});

test('BUG-5a & BUG-5b: Cross-sheet edit preserves per-sheet scroll positions and allows returning directly to origin sheet on broken formula', async () => {
  const dom = installMiniDom();
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.addSheet('Trang 2');
  backend.setActiveSheetIndex(0);
  backend.setCellInput(0, 140, 0, 'End0');
  backend.setCellInput(1, 140, 0, 'End1');
  const el = dom.makeEl(backend);

  try {
    el.connectedCallback();
    // Scroll Sheet 0 to Y=420, switch to Sheet 1, scroll Sheet 1 to Y=960
    el.renderer.setViewport({ scrollX: 30, scrollY: 420 }, false);
    const tabs = () => el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    tabs()[1].click();
    assert.equal(backend.getActiveSheetIndex(), 1);
    el.renderer.setViewport({ scrollX: 0, scrollY: 960 }, false);

    // Return to Sheet 0: scrollY must be 420
    tabs()[0].click();
    assert.equal(el.renderer.viewport.scrollY, 420);

    // Start valid edit on Sheet 0 (at visible row 20 so selectCell keeps scrollY=420), switch to Sheet 1 via tab click -> Sheet 1 restores Y=960 and Sheet 0 keeps Y=420!
    el.inputController.selectCell(20, 0);
    assert.equal(el.renderer.viewport.scrollY, 420);
    el.inputController.startEdit({ initialText: '123', byTyping: true });
    tabs()[1].click();
    assert.equal(backend.getActiveSheetIndex(), 1);
    assert.equal(el.renderer.viewport.scrollY, 960, 'Sheet 1 scrollY must remain 960');
    tabs()[0].click();
    assert.equal(el.renderer.viewport.scrollY, 420, 'Sheet 0 scrollY must remain 420');

    // BUG-5b: Start Point Mode formula on Sheet 0, click Sheet 1 tab, make formula syntactically incomplete/broken `=1+*`,
    // then click Sheet 0 tab -> MUST switch back to Sheet 0 without trapping user on Sheet 1!
    el.inputController.selectCell(1, 0);
    el.inputController.startEdit({ initialText: '=SUM(', byTyping: false });
    tabs()[1].click();
    assert.equal(backend.getActiveSheetIndex(), 1);
    el.inputController.applyInlineEditText('=1+*', 4);
    tabs()[0].click();
    assert.equal(backend.getActiveSheetIndex(), 0, 'User must never be trapped on Sheet 2 when returning to origin edit sheet');
    assert.equal(el.inputController.isEditing, true);
  } finally {
    el.disconnectedCallback();
    dom.restore();
  }
});

test('B1, B2, B3 & B4: WAL undo/redo journal, SharedBuffer chunk progress, lastRibbonStateKey, hidden Đơn lẻ, and 3 View Modes (0ms normal/page-break cache + 8M px virtualized page-layout)', async () => {
  const backend = await createWasmBackend('vi-VN');
  const dom = installMiniDom();
  const el = dom.makeEl(backend);

  try {
    // B1: undo & redo record compact O(1) WAL ops (and no-op undo on empty stack records nothing)
    backend.resetRecoveryJournal();
    assert.equal(backend.undo(1000), false);
    assert.equal(backend.drainRecoveryJournal().ops.length, 0);

    backend.setCellInput(0, 0, 0, '500', 1001);
    backend.drainRecoveryJournal(); // clear setCellInput op
    assert.equal(backend.undo(1002), true);
    let wal = backend.drainRecoveryJournal();
    assert.equal(wal.ops.length, 1);
    assert.equal(wal.ops[0].m, 'undo');
    assert.equal(backend.redo(1003), true);
    wal = backend.drainRecoveryJournal();
    assert.equal(wal.ops.length, 1);
    assert.equal(wal.ops[0].m, 'redo');

    // B2: loadSharedBufferChunks reports progress and releases buffer before finalizing
    const csvBytes = new TextEncoder().encode('A,B\n10,20\n30,40\n');
    let released = false;
    const progresses = [];
    await backend.loadSharedBufferChunks(
      csvBytes.buffer,
      csvBytes.byteLength,
      () => {
        released = true;
      },
      false,
      {
        onProgress: (info) => progresses.push(info.progress),
      },
    );
    assert.equal(released, true, 'SharedBuffer must be released cleanly');
    assert.ok(progresses.length >= 1, 'loadSharedBufferChunks must emit progress notifications');

    el.connectedCallback();

    // B4: Idle offline sync chip is hidden (never displays "Đơn lẻ")
    const syncChip = el.shadowRoot.querySelector('.rs-sync-chip');
    assert.equal(syncChip.hidden, true, 'Idle disconnected sync chip must be hidden');
    assert.equal(syncChip.textContent, '');

    // Sheet Tabs wrap in .rs-tabs-scroll with persistent + button outside scroll container
    assert.ok(el.shadowRoot.querySelector('.rs-tabs-scroll'));
    assert.ok(el.shadowRoot.querySelector('.rs-add-sheet-btn'));

    // B4 View Modes: 3 buttons in .rs-view-mode-group (`normal`, `page-break`, `page-layout`)
    const viewBtns = el.shadowRoot.querySelectorAll('.rs-view-mode-btn');
    assert.equal(viewBtns.length, 3);
    assert.equal(el.viewMode, 'normal');

    // Even when printArea exists in PageSetup, `normal` mode calls computePrintPlan 0 times!
    el.controller.updatePrintSetup({
      printArea: { startRow: 0, startCol: 0, endRow: 10, endCol: 5 },
    });
    let planCalls = 0;
    const origCompute = el.controller.computePrintPlan.bind(el.controller);
    el.controller.computePrintPlan = (override) => {
      planCalls += 1;
      return origCompute(override);
    };
    el.inputController.selectCell(1, 0);
    backend.setCellInput(0, 1, 0, '999');
    el.syncDomChrome();
    assert.equal(planCalls, 0, 'Normal view mode must execute 0 computePrintPlan calls');

    // Switch to `page-break`: computes layout plan once, and subsequent cell value edits cost 0 computePrintPlan calls!
    viewBtns[1].click();
    assert.equal(el.viewMode, 'page-break');
    assert.equal(planCalls, 1);
    backend.setCellInput(0, 1, 0, '888');
    el.syncDomChrome();
    assert.equal(planCalls, 1, 'Editing cell values in page-break mode must reuse layout-geometry PrintPlan cache (0 calls)');

    // Switch to `page-layout` with simulated 156,552-page plan -> mounts <= 3 cards and caps track height <= 8,000,000 px!
    el.controller.computePrintPlan = () => ({
      totalPages: 156_552,
      pagesWide: 12,
      pagesTall: 13_046,
      effectiveScale: 1,
      paperWidthMm: 210,
      paperHeightMm: 297,
      printableWidthMm: 174,
      printableHeightMm: 259,
      rowBreaks: [],
      colBreaks: [],
      printArea: { startRow: 0, startCol: 0, endRow: 500_000, endCol: 50 },
      explicitPrintArea: null,
    });
    el.controller.renderPrintPagesHtml = (s) => `<html><body>Page ${s}</body></html>`;
    viewBtns[2].click();
    assert.equal(el.viewMode, 'page-layout');
    const stage = el.shadowRoot.querySelector('.rs-page-layout-stage');
    const track = el.shadowRoot.querySelector('.rs-page-layout-track');
    const cards = el.shadowRoot.querySelectorAll('.rs-page-layout-card');
    assert.ok(stage && !stage.hidden);
    assert.ok(cards.length <= 3, `Expected <= 3 virtualized page cards, got ${cards.length}`);
    assert.ok(
      Number.parseInt(track.style.height, 10) <= 8_000_000,
      `Virtual scroll track height must be capped <= 8,000,000 px, got ${track.style.height}`,
    );

    // B3: Selecting > 50,000 cells defers getSelectionAggregates off the synchronous pointer/key frame
    viewBtns[0].click();
    backend.ensureGridSize(0, 12_000, 26);
    let syncAggCalled = false;
    const origAgg = backend.getSelectionAggregates.bind(backend);
    backend.getSelectionAggregates = (...args) => {
      syncAggCalled = true;
      return origAgg(...args);
    };
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 10_000, endCol: 10 });
    assert.equal(syncAggCalled, false, '> 50,000-cell selection must not block synchronous frame on getSelectionAggregates');
  } finally {
    el.disconnectedCallback();
    backend.dispose();
    dom.restore();
  }
});

test('P0/P1/P2 UX Dissection: cell cursor, 6px Ghost Move & overwrite confirm, Merge warning, 18px list-arrow, Virtual Filter + Add Current, 2-row Find, Swatch Popover, 10 SVG Borders, Format Cells Sample, Numeric Top-10 Stats & Locked Format Painter', async () => {
  const css = buildSpreadsheetShadowCss();
  assert.match(css, /\.rs-canvas\s*\{[^}]*cursor:\s*cell/s, 'P0-1: Canvas default cursor must be cell');

  // P1-11: Numeric tie-break sorting in Column Stats Top-10
  const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
  for (const [r, v] of [
    [0, '10'],
    [1, '2'],
    [2, '1'],
    [3, '20'],
  ]) {
    light.setCellInput(0, r, 0, v);
  }
  const stats = light.columnStats(0, 0, 0, 3);
  assert.deepEqual(
    stats.topValues.map((tv) => tv.value),
    ['1', '2', '10', '20'],
    'P1-11: Equal-frequency numeric values in Column Stats must sort numerically, not lexicographically',
  );

  const dom = installMiniDom();
  const el = dom.makeEl(light);
  el.setAttribute('locale', 'vi-VN');
  try {
    el.connectedCallback();

    // P0-3: Merging 2 non-empty cells opens confirmation dialog; confirming keeps top-left & clears secondary cells
    light.setCellInput(0, 0, 0, 'Giữ');
    light.setCellInput(0, 0, 1, 'Xóa');
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 1 });
    el.shadowRoot.querySelector('[data-cmd="merge"]').click();
    const mergeDlg = el.shadowRoot.querySelector('.rs-dialog');
    assert.ok(mergeDlg, 'P0-3: Merging >= 2 non-empty cells must open confirmation dialog');
    mergeDlg.querySelector('.rs-btn-primary').click();
    assert.equal(light.listMergedRegions(0).length, 1);
    assert.equal(light.getCellSnapshot(0, 0, 0).displayText, 'Giữ');
    assert.equal(light.getCellSnapshot(0, 0, 1).displayText, '', 'Secondary merged cell must be cleared');

    // P1-6: Excel Swatch Popover (50 Theme + 10 Standard + Reset + Custom color picker)
    assert.equal(EXCEL_THEME_SWATCHES.length, 50);
    assert.equal(EXCEL_STANDARD_SWATCHES.length, 10);
    el.shadowRoot.querySelector('[data-cmd="fill-color-menu"]').click();
    const swatchPop = el.shadowRoot.querySelector('.rs-swatch-popover');
    assert.ok(swatchPop);
    assert.ok(swatchPop.querySelectorAll('.rs-swatch-cell').length >= 60);
    el.closeFloatingMenus(false);

    // P1-7: Borders menu renders 10 Excel accounting items with SVG icons and applies outer border only to perimeter
    el.inputController.selectRange({ startRow: 2, startCol: 0, endRow: 3, endCol: 1 });
    const bordersBtn = el.shadowRoot
      .querySelectorAll('button')
      .find((b) => b.getAttribute('aria-label') === VI_VN_MESSAGES.borders);
    bordersBtn.click();
    const borderItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    assert.equal(borderItems.length, 10, 'P1-7: Borders menu must offer all 10 Excel border presets');
    // Click Double Bottom Border (`borderItems[8]`)
    borderItems[8].click();
    assert.equal(light.getCellSnapshot(0, 2, 0).style.borders?.bottom ?? undefined, undefined, 'Top row of 2x2 selection must not receive bottom border');
    assert.equal(light.getCellSnapshot(0, 3, 0).style.borders?.bottom?.style, 'double', 'Bottom row of 2x2 selection must receive double bottom border');

    // P0-7: 2-row Find & Replace bar with Aa / [ab] toggles & Replace One / Replace All
    el.inputController.handleKeyDown({ key: 'h', ctrlKey: true, preventDefault() {} });
    const findBar = el.shadowRoot.querySelector('.rs-find-bar');
    assert.ok(findBar);
    assert.equal(findBar.querySelectorAll('.rs-find-row').length, 2);
    assert.equal(findBar.querySelectorAll('.rs-find-opt-btn').length, 2);
    el.shadowRoot.querySelector('.rs-find-bar').dispatchEvent(new MiniEvent('keydown', { key: 'Escape' }));

    // P1-5: Ctrl+1 opens "Định dạng ô" with live Sample box & clean checkbox labels without "(Ctrl+B)"
    el.inputController.selectCell(1, 0);
    el.inputController.handleKeyDown({ key: '1', ctrlKey: true, preventDefault() {} });
    const fmtDlg = el.shadowRoot.querySelector('.rs-dialog');
    assert.ok(fmtDlg);
    assert.equal(fmtDlg.getAttribute('aria-label'), 'Định dạng ô');
    assert.ok(fmtDlg.querySelector('.rs-format-sample-box'));
    assert.equal(fmtDlg.textContent.includes('(Ctrl+B)'), false);
    el.closeFloatingMenus(false);

    // P2-1: Double-clicking Format Painter locks multi-paste mode until Escape
    el.inputController.startFormatPainter(true);
    assert.equal(el.inputController.isFormatPainterLocked, true);
    el.inputController.handleKeyDown({ key: 'Escape', preventDefault() {} });
    assert.equal(el.inputController.isPaintingFormat, false);
    assert.equal(el.inputController.isFormatPainterLocked, false);

    // P0-2: Inline editing (`activeEditSource === 'mirror'`) anchors autocomplete & param-hint in px below mirrorEl
    el.inputController.selectCell(2, 2);
    el.inputController.startEdit({ initialText: '=SUM(', byTyping: true });
    el.inputController.notifyEditSource('mirror');
    el.refreshFormulaAssist('=SUM(', 5, true);
    const paramHint = el.shadowRoot.querySelector('.rs-param-hint');
    assert.equal(paramHint.hidden, false);
    assert.match(paramHint.style.top, /^\d+px$/, 'Inline cell edit must position .rs-param-hint in px relative to mirror');
    el.inputController.cancelEdit();

    // P0-6: AutoFilter popup virtualizes 1,200 distinct items (<= 25 rows in DOM) + additive "Thêm lựa chọn hiện tại vào bộ lọc"
    const filterSheet = light.addSheet('Lọc lớn');
    light.setActiveSheetIndex(filterSheet);
    light.setCellInput(filterSheet, 0, 0, 'Mã');
    for (let r = 1; r <= 1200; r++) {
      light.setCellInput(filterSheet, r, 0, `SP-${r}`);
    }
    light.setAutoFilterRange(filterSheet, { startRow: 0, startCol: 0, endRow: 1200, endCol: 0 });
    el.showFilterPopup(0, 40, 60);
    const filterPop = el.shadowRoot.querySelector('.rs-filter-popup');
    assert.ok(filterPop);
    const mountedRows = filterPop.querySelector('.rs-filter-list').querySelectorAll('.rs-filter-row');
    assert.ok(mountedRows.length <= 25, `Expected <= 25 virtualized filter rows for 1,200 distinct values, got ${mountedRows.length}`);
    assert.equal(filterPop.querySelector('.rs-filter-truncated').hidden, true);
    const searchInp = filterPop.querySelector('.rs-filter-search');
    searchInp.value = 'SP-100';
    searchInp.dispatchEvent(new MiniEvent('input', { target: searchInp }));
    assert.equal(filterPop.querySelector('.rs-filter-add-current').hidden, false, 'Add-current checkbox must appear when search has text');
    el.closeFloatingMenus(false);

    // P0-9: RefEdit (`form.range`) sets data-ref-picking="true" on scrim when focused and receives pointer range from grid
    let pickedInput = null;
    el.openDialog({
      title: 'Tìm mục tiêu',
      build(form) {
        pickedInput = form.range('Ô công thức', 'A1', { mode: 'cell' });
      },
      submit() {},
    });
    assert.ok(pickedInput);
    pickedInput.focus();
    pickedInput.dispatchEvent(new MiniEvent('focus', { target: pickedInput }));
    el.lastFocusedRefEditInput = pickedInput;
    const scrim = el.shadowRoot.querySelector('.rs-modal-scrim');
    assert.equal(scrim.dataset.refPicking, 'true');
    assert.equal(el.applyRefEditPointerRange({ startRow: 9, startCol: 2, endRow: 9, endCol: 2 }, 'end'), true);
    assert.equal(pickedInput.value, 'C10');
    el.closeFloatingMenus(false);
  } finally {
    el.disconnectedCallback();
    dom.restore();
  }
});
