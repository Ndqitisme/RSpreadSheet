/**
 * @rspreadsheet/core — End-to-End WASM Two-Phase Print Pagination, 50,000 × 26 AutoFilter Stress,
 * Persisted PageSetup + Print Area Round-Trip, Defense-in-Depth Fallback Gridlines, and
 * Canvas Print Area / Dashed Page Break Overlay Tests.
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import {
  CanvasViewportRenderer,
  EXCEL_MARGIN_PRESETS_MM,
  RSpreadsheetController,
  StandaloneLightBackend,
  WasmBackendAdapter,
  detectPrintMarginPreset,
  formatPrintAreaA1,
} from '../dist/index.js';
import { EmptyPlaceholderBackend } from '../dist/empty-placeholder-backend.js';
import { MiniEvent, installMiniDom } from './_mini-dom.mjs';
import { loadExtras } from '../dist/lazy-extras.js';

// The dialogs that load on demand are here from the start, so that they open at once.
await loadExtras();

function createRecordingCanvas(width = 800, height = 500) {
  const ops = [];
  const noop = () => {};
  const ctx = {
    fillStyle: '#000000',
    strokeStyle: '#000000',
    lineWidth: 1,
    font: '12px sans-serif',
    textAlign: 'left',
    textBaseline: 'middle',
    globalAlpha: 1,
    lineDashOffset: 0,
    globalCompositeOperation: 'source-over',
    save: () => ops.push({ op: 'save' }),
    restore: () => ops.push({ op: 'restore' }),
    setTransform: noop,
    scale: noop,
    translate: noop,
    rotate: noop,
    beginPath: () => ops.push({ op: 'beginPath' }),
    closePath: noop,
    rect: (x, y, w, h) => ops.push({ op: 'rect', x, y, w, h }),
    clip: () => ops.push({ op: 'clip' }),
    fillRect(x, y, w, h) { ops.push({ op: 'fillRect', x, y, w, h, fillStyle: this.fillStyle }); },
    strokeRect(x, y, w, h) { ops.push({ op: 'strokeRect', x, y, w, h, strokeStyle: this.strokeStyle, lineWidth: this.lineWidth }); },
    moveTo: (x, y) => ops.push({ op: 'moveTo', x, y }),
    lineTo: (x, y) => ops.push({ op: 'lineTo', x, y }),
    stroke() { ops.push({ op: 'stroke', strokeStyle: this.strokeStyle, lineWidth: this.lineWidth, dash: this._dash ? [...this._dash] : [] }); },
    fill: noop,
    arc: noop,
    arcTo: noop,
    quadraticCurveTo: noop,
    ellipse: noop,
    setLineDash(segments) { this._dash = [...segments]; ops.push({ op: 'setLineDash', segments: [...segments] }); },
    fillText: (text, x, y) => ops.push({ op: 'fillText', text, x, y }),
    measureText: (text) => ({ width: String(text).length * 7 }),
    createLinearGradient: () => ({ addColorStop: noop }),
  };
  return { ops, canvas: { width, height, style: {}, getContext: () => ctx } };
}

test('WasmBackendAdapter 50,000 x 26 AutoFilter lazy print preview (< 50 ms, 0 OOM), Print Area A1:H40, Undo/Redo, and .xlsx round-trip', async () => {
  const backend = new WasmBackendAdapter({ localeId: 'zh-CN' });
  await backend.whenReady();
  backend.renameSheet(0, '销售订单明细');

  // Seed a 50,000-row × 26-column filtered table via fast TSV blocks + bottom anchor at row 49,999 col Z
  const headerCols = Array.from({ length: 26 }, (_, c) => `字段_${String(c + 1).padStart(2, '0')}`);
  const topLines = [headerCols.join('\t')];
  for (let r = 1; r <= 120; r++) {
    const status = r % 3 === 0 ? '已审核' : '草稿_HIDDEN';
    const rowVals = [`SO-${String(r).padStart(6, '0')}`, status];
    for (let c = 2; c < 26; c++) rowVals.push(String(r * 10 + c));
    topLines.push(rowVals.join('\t'));
  }
  backend.applyBatchTsv(0, 0, 0, topLines.join('\n'), 1000);

  // Anchor rows near row 50,000 across all 26 columns so the sheet spans 50,000 × 26 (`A1:Z50000`)
  const tailLines = [];
  for (let r = 49_960; r < 50_000; r++) {
    const status = r % 2 === 0 ? '已审核' : '草稿_HIDDEN';
    const rowVals = [`SO-${String(r).padStart(6, '0')}`, status];
    for (let c = 2; c < 26; c++) rowVals.push(String(r * 10 + c));
    tailLines.push(rowVals.join('\t'));
  }
  backend.applyBatchTsv(0, 49_960, 0, tailLines.join('\n'), 1001);

  // Enable AutoFilter across A1:Z50000 and filter column B to ONLY "已审核"
  backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 49_999, endCol: 25 }, 1002);
  backend.applyColumnFilter(0, 1, ['已审核'], 1003);

  const ctrl = new RSpreadsheetController({ backend, locale: 'zh-CN', theme: 'dark' });

  // 1. Phase-1 computePrintPlan: < 50 ms, 0 whole-sheet JSON dump, engine stays 100% live!
  const t0 = performance.now();
  const plan = ctrl.computePrintPlan();
  const planMs = performance.now() - t0;
  assert.ok(planMs < 50, `computePrintPlan on 50,000 x 26 took ${planMs.toFixed(2)} ms (expected < 50 ms)`);
  assert.ok(plan.totalPages >= 6, `Expected multi-page plan across 26 cols, got ${plan.totalPages}`);
  assert.deepEqual(plan.printArea, { startRow: 0, startCol: 0, endRow: 49_999, endCol: 25 });
  assert.ok(plan.colBreaks.length >= 3, `Expected horizontal column breaks across A..Z: ${plan.colBreaks}`);

  // 2. Lazy Per-Page Preview: page 1 -> page 2 -> last page (< 50 ms per page, 0 OOM, Light Paper enforced in Dark UI)
  for (const pageNo of [1, 2, plan.totalPages]) {
    const tp = performance.now();
    const html = ctrl.renderPrintPagesHtml(pageNo, pageNo, '销售订单明细信息');
    const dt = performance.now() - tp;
    assert.ok(dt < 50, `Lazy render page ${pageNo} took ${dt.toFixed(2)} ms (expected < 50 ms)`);
    assert.ok(html.includes('data-rs-print="light-only"'));
    assert.ok(html.includes(`data-page="${pageNo}"`));
    assert.equal(html.includes('草稿_HIDDEN'), false, `Filtered-out rows must never leak onto page ${pageNo}`);
    assert.ok(html.length < 120_000, `Single-page HTML must stay compact (<120 KB), got ${html.length} B`);
  }

  // Verify WASM engine NEVER crashed or degraded to EmptyPlaceholderBackend (`Sheet1` / `A1:Z1000`)
  assert.equal(backend.listSheets()[0]?.name, '销售订单明细');
  assert.equal(backend.getCellSnapshot(0, 3, 0).displayText, 'SO-000003');

  // 3. Set Print Area `A1:H40` + Landscape + Narrow Margins + Center Horizontally + Black & White + Repeat Row 1
  const printArea = { startRow: 0, startCol: 0, endRow: 39, endCol: 7 };
  assert.equal(formatPrintAreaA1(printArea), 'A1:H40');
  ctrl.updatePrintSetup({
    printArea,
    paperSize: 'Legal',
    orientation: 'landscape',
    fitMode: 'fit-columns',
    marginsMm: EXCEL_MARGIN_PRESETS_MM.narrow,
    centerHorizontally: true,
    blackAndWhite: true,
    repeatHeaderRows: 1,
    showHeadings: true,
  });

  assert.deepEqual(ctrl.printSetup.printArea, printArea);
  assert.equal(ctrl.printSetup.paperSize, 'Legal');
  assert.equal(ctrl.printSetup.orientation, 'landscape');
  assert.equal(detectPrintMarginPreset(ctrl.printSetup.marginsMm), 'narrow');
  assert.equal(ctrl.printSetup.centerHorizontally, true);
  assert.equal(ctrl.printSetup.blackAndWhite, true);
  assert.equal(ctrl.printSetup.repeatHeaderRows, 1);

  const paPlan = ctrl.computePrintPlan();
  assert.deepEqual(paPlan.explicitPrintArea, printArea);
  assert.equal(paPlan.totalPages, 1);

  // 4. Undo & Redo restore and reapply PageSetup + Print Area cleanly!
  assert.equal(backend.undo(2000), true);
  assert.equal(ctrl.printSetup.printArea, null);
  assert.equal(ctrl.printSetup.orientation, 'portrait');
  assert.equal(backend.redo(2001), true);
  assert.deepEqual(ctrl.printSetup.printArea, printArea);
  assert.equal(ctrl.printSetup.orientation, 'landscape');

  // 5. Save `.xlsx` and reload into a fresh WasmBackendAdapter -> Print Area A1:H40 & PageSetup survive 100%!
  const xlsxBytes = await backend.saveXlsx();
  const backend2 = new WasmBackendAdapter({ localeId: 'vi-VN' });
  await backend2.loadBytes(xlsxBytes);
  const ctrl2 = new RSpreadsheetController({ backend: backend2, locale: 'vi-VN' });

  assert.equal(backend2.listSheets()[0]?.name, '销售订单明细');
  assert.deepEqual(ctrl2.printSetup.printArea, printArea);
  assert.equal(formatPrintAreaA1(ctrl2.printSetup.printArea), 'A1:H40');
  assert.equal(ctrl2.printSetup.paperSize, 'Legal');
  assert.equal(ctrl2.printSetup.orientation, 'landscape');
  assert.equal(ctrl2.printSetup.fitMode, 'fit-columns');
  assert.equal(detectPrintMarginPreset(ctrl2.printSetup.marginsMm), 'narrow');
  assert.equal(ctrl2.printSetup.centerHorizontally, true);
  assert.equal(ctrl2.printSetup.blackAndWhite, true);
  assert.equal(ctrl2.printSetup.repeatHeaderRows, 1);
  assert.equal(ctrl2.printSetup.showHeadings, true);

  backend.dispose();
  backend2.dispose();
});

test('Defense-in-depth EmptyPlaceholderBackend fallback gridlines and Canvas Print Area + dashed Page Break overlay', () => {
  // 1. EmptyPlaceholderBackend emits a 32-byte RSF1 frame with cellCount === 0:
  //    CanvasViewportRenderer MUST still draw crisp default gridlines when showGridlines is true!
  const emptyBackend = new EmptyPlaceholderBackend({ localeId: 'vi-VN', mode: 'sheet' });
  const rec1 = createRecordingCanvas(640, 360);
  const emptyRenderer = new CanvasViewportRenderer({
    canvas: rec1.canvas,
    backend: emptyBackend,
    themeMode: 'light',
    createOffscreenCanvas: null,
  });
  emptyRenderer.renderNow();

  const lineTosWhenVisible = rec1.ops.filter((o) => o.op === 'lineTo').length;
  assert.ok(
    lineTosWhenVisible >= 12,
    `EmptyPlaceholderBackend must draw fallback gridlines instead of blank white canvas (got ${lineTosWhenVisible} lineTo ops)`,
  );

  // Toggling showGridlines = false suppresses fallback gridlines
  rec1.ops.length = 0;
  emptyBackend.setSheetShowGridlines(0, false);
  emptyRenderer.renderNow();
  // Only header borders remain, far fewer than full gridlines
  const lineTosWhenHidden = rec1.ops.filter((o) => o.op === 'lineTo').length;
  assert.ok(
    lineTosWhenHidden < lineTosWhenVisible - 8,
    `Hiding gridlines must suppress fallback cell gridlines (${lineTosWhenHidden} vs ${lineTosWhenVisible})`,
  );
  emptyRenderer.dispose();

  // 2. CanvasViewportRenderer.setPageBreakOverlay draws both dashed interior breaks and solid Print Area perimeter
  const lightBackend = new StandaloneLightBackend({ initialRowCount: 60, initialColCount: 12 });
  const rec2 = createRecordingCanvas(800, 500);
  const renderer = new CanvasViewportRenderer({
    canvas: rec2.canvas,
    backend: lightBackend,
    themeMode: 'light',
    createOffscreenCanvas: null,
  });
  renderer.setPageBreakOverlay({
    sheetIndex: 0,
    printArea: { startRow: 0, startCol: 0, endRow: 39, endCol: 7 },
    explicitPrintArea: { startRow: 0, startCol: 0, endRow: 39, endCol: 7 },
    rowBreaks: [8],
    colBreaks: [3],
  });
  renderer.renderNow();

  const dashedStrokes = rec2.ops.filter(
    (o) => o.op === 'stroke' && Array.isArray(o.dash) && o.dash.length === 2 && o.dash[0] === 5,
  );
  assert.ok(dashedStrokes.length >= 1, 'Expected dashed [5, 4] page-break stroke on canvas');
  const printAreaFrames = rec2.ops.filter(
    (o) => o.op === 'strokeRect' && o.lineWidth === 1.5 && o.strokeStyle === '#3F5168',
  );
  assert.ok(printAreaFrames.length >= 1, 'Expected solid 1.5px #3F5168 explicit Print Area perimeter');
  renderer.dispose();
});

test('Ribbon Bố cục trang Vùng in / Ngắt trang menu and Web Core Lazy Per-Page Print Preview Dialog sync 1:1 with PageSetup', async () => {
  const dom = installMiniDom();
  const backend = new WasmBackendAdapter({ localeId: 'vi-VN' });
  await backend.whenReady();
  const el = dom.makeEl(backend);
  el.setAttribute('locale', 'vi-VN');

  try {
    el.connectedCallback();
    // Seed 90 rows x 10 cols so actual-size pagination spans multiple pages
    const rows = [Array.from({ length: 10 }, (_, c) => `Cột_${c + 1}`).join('\t')];
    for (let r = 1; r <= 90; r++) {
      rows.push(Array.from({ length: 10 }, (_, c) => `R${r}C${c + 1}`).join('\t'));
    }
    backend.applyBatchTsv(0, 0, 0, rows.join('\n'), 3000);

    // 1. Switch Ribbon to Bố cục trang (`page-layout`)
    el.shadowRoot.querySelector('.rs-ribbon-tab[data-ribbon-tab="page-layout"]').click();
    const paBtn = el.shadowRoot.querySelector('[data-cmd="print-area"]');
    const pbBtn = el.shadowRoot.querySelector('[data-cmd="toggle-page-breaks"]');
    const paperSel = el.shadowRoot.querySelector('[data-cmd="ribbon-paper-size"]');
    assert.ok(paBtn, 'Ribbon must expose Vùng in button');
    assert.ok(pbBtn, 'Ribbon must expose Ngắt trang button');
    assert.equal(pbBtn.getAttribute('aria-pressed'), 'false');
    assert.ok(
      Array.from(paperSel.options).some((o) => o.value === 'Legal'),
      'Ribbon paper size dropdown must include Legal',
    );

    // 2. Select B2:G20 and click Vùng in -> Đặt vùng in theo vùng chọn
    el.inputController.selectRange({ startRow: 1, startCol: 1, endRow: 19, endCol: 6 });
    paBtn.click();
    let menuItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    assert.equal(menuItems.length, 1, 'Before setting print area, only Set Print Area item appears');
    menuItems[0].click();

    assert.deepEqual(el.controller.printSetup.printArea, {
      startRow: 1,
      startCol: 1,
      endRow: 19,
      endCol: 6,
    });
    assert.equal(
      el.shadowRoot.querySelector('[data-cmd="print-area"]').getAttribute('aria-pressed'),
      'true',
    );
    assert.equal(
      el.shadowRoot.querySelector('[data-cmd="toggle-page-breaks"]').getAttribute('aria-pressed'),
      'true',
      'Setting Print Area must auto-enable Page Break lines on grid matching Excel',
    );

    // 3. Move selection away to A1, then click Vùng in -> Chọn vùng in hiện tại (B2:G20)
    el.inputController.selectCell(0, 0, false);
    el.shadowRoot.querySelector('[data-cmd="print-area"]').click();
    menuItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    assert.equal(menuItems.length, 3, 'When Print Area exists, Set / Select / Clear items appear');
    assert.ok(menuItems[1].innerHTML.includes('B2:G20'));
    menuItems[1].click();
    assert.deepEqual(el.inputController.currentPrimaryRange, {
      startRow: 1,
      startCol: 1,
      endRow: 19,
      endCol: 6,
    });

    // 4. Click Vùng in -> Xóa vùng in
    el.shadowRoot.querySelector('[data-cmd="print-area"]').click();
    menuItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    menuItems[2].click();
    assert.equal(el.controller.printSetup.printArea, null);

    // 5. Open Print Preview Dialog: renders ONLY 1 page at a time (`data-page="1"`), navigates 1 -> 2 -> last -> 1, and auto-enables Page Breaks
    el.controller.updatePrintSetup({ fitMode: 'actual', scalePercent: 100 });
    el.openPrintPreview();
    const dlg = el.shadowRoot.querySelector('.rs-dialog-print');
    assert.ok(dlg, 'openPrintPreview() must mount .rs-dialog-print');
    const frame = dlg.querySelector('.rs-print-preview-frame');
    const meta = dlg.querySelector('.rs-print-page-meta');
    const pagerBtns = dlg.querySelectorAll('.rs-print-pager-btn');
    assert.equal(pagerBtns.length, 4);
    assert.ok(meta.textContent.startsWith('Trang 1 / '), `Unexpected page indicator: ${meta.textContent}`);
    const page1Sections = (frame.srcdoc.match(/class="rs-print-page"/g) || []).length;
    assert.equal(page1Sections, 1, 'Lazy preview iframe must render strictly 1 page at a time');
    assert.ok(frame.srcdoc.includes('data-page="1"'));

    // Step to Page 2 (`›`)
    pagerBtns[2].click();
    assert.ok(meta.textContent.startsWith('Trang 2 / '));
    assert.ok(frame.srcdoc.includes('data-page="2"'));
    assert.equal((frame.srcdoc.match(/class="rs-print-page"/g) || []).length, 1);

    // Jump to Last Page (`›|`), then First Page (`|‹`)
    pagerBtns[3].click();
    const plan = el.controller.computePrintPlan();
    assert.equal(meta.textContent, `Trang ${plan.totalPages} / ${plan.totalPages}`);
    assert.equal(pagerBtns[2].disabled, true);
    assert.equal(pagerBtns[3].disabled, true);

    pagerBtns[0].click();
    assert.equal(meta.textContent, `Trang 1 / ${plan.totalPages}`);
    assert.equal(pagerBtns[0].disabled, true);

    // Changing Paper Size & Orientation inside dialog immediately updates persisted sheet PageSetup & Ribbon
    const selects = dlg.querySelectorAll('.rs-select');
    const paperSelectInDlg = Array.from(selects).find((s) =>
      Array.from(s.options).some((o) => o.value === 'Legal'),
    );
    const orientSelectInDlg = Array.from(selects).find((s) =>
      Array.from(s.options).some((o) => o.value === 'landscape'),
    );
    paperSelectInDlg.value = 'Legal';
    paperSelectInDlg.dispatchEvent(new MiniEvent('change', { target: paperSelectInDlg }));
    orientSelectInDlg.value = 'landscape';
    orientSelectInDlg.dispatchEvent(new MiniEvent('change', { target: orientSelectInDlg }));

    assert.equal(el.controller.printSetup.paperSize, 'Legal');
    assert.equal(el.controller.printSetup.orientation, 'landscape');

    // 6. Setting repeatHeaderRows = 4 (> 2) dynamically updates Ribbon `ribbon-repeat-rows` to `1–4` without clamping to 2
    const numInputs = dlg.querySelectorAll('.rs-input');
    const repeatRowsInput = numInputs.find((inp) => inp.max === '50');
    assert.ok(repeatRowsInput, 'Expected Repeat Header Rows numeric input (max=50)');
    repeatRowsInput.value = '4';
    repeatRowsInput.dispatchEvent(new MiniEvent('change', { target: repeatRowsInput }));
    assert.equal(el.controller.printSetup.repeatHeaderRows, 4);

    const ribbonRepSel = el.shadowRoot.querySelector('[data-cmd="ribbon-repeat-rows"]');
    assert.equal(ribbonRepSel.value, '4', 'Ribbon repeat-rows select must reflect 4 instead of clamping to 2');
    const customRepOpt = ribbonRepSel.options.find((o) => o.value === '4');
    assert.equal(customRepOpt?.textContent, 'Lặp dòng tiêu đề: 1–4');

    // Resetting repeatHeaderRows back to 1 removes the custom option cleanly
    repeatRowsInput.value = '1';
    repeatRowsInput.dispatchEvent(new MiniEvent('change', { target: repeatRowsInput }));
    assert.equal(ribbonRepSel.value, '1');
    assert.equal(ribbonRepSel.options.some((o) => o.value === '4'), false);

    // 7. Header & Footer preset classification: default `""` (`none` = Không in) + switching to `file-sheet` and back to `none`
    const hfSelects = selects.filter((s) => Array.from(s.options).some((o) => o.value === 'file-sheet'));
    assert.equal(hfSelects.length, 2, 'Expected Header and Footer preset selects');
    assert.equal(hfSelects[0].value, 'none');
    assert.equal(hfSelects[1].value, 'none');
    hfSelects[0].value = 'file-sheet';
    hfSelects[0].dispatchEvent(new MiniEvent('change', { target: hfSelects[0] }));
    assert.equal(el.controller.printSetup.headerTemplate, '&F — &A');
    hfSelects[0].value = 'none';
    hfSelects[0].dispatchEvent(new MiniEvent('change', { target: hfSelects[0] }));
    assert.equal(el.controller.printSetup.headerTemplate, '');
  } finally {
    el.disconnectedCallback();
    backend.dispose();
    dom.restore();
  }
});
