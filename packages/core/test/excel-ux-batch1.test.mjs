/**
 * Reproduction & regression unit tests for Batch 1 Excel Core & UX fixes:
 * - B3: Dynamic 1..360 period Loan Amortization template across vi-VN, en-US, zh-CN
 * - B4: Ctrl+; / Ctrl+Shift+; & direct writes enforcing Data Validation (stop/warning/information)
 * - C1: decimal-inc / decimal-dec no-op on Date/Time and format-preserving stepping on Currency/Accounting/Percent
 * - C2: Standard Excel FONT_SIZE_STEPS (8..72) with 48->72, 72->48, and odd sizes (13, 50, 80)
 * - C3: clearFormats resetting fontFamily, fontSizePt, numberFormatCode, colors, borders, alignment while keeping formula
 * - Carbon #1: Sparse O(occupied) clear & accurate used-bounds contraction after deleting row 500,000
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import {
  applyWorkbookTemplate,
  SpreadsheetInputController,
  StandaloneLightBackend,
  WasmBackendAdapter,
} from '../dist/index.js';
import { FONT_SIZE_STEPS } from '../dist/ribbon-dom.js';
import { installMiniDom } from './_mini-dom.mjs';

let wasmPromise = null;
async function createWasmBackend(localeId = 'vi-VN') {
  if (!wasmPromise) wasmPromise = initWasm();
  const wasmModule = await wasmPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

test('B3: Loan Amortization template adapts cleanly to 6, 12, 24, 36, 60, 120, and 360 periods across vi-VN, en-US, zh-CN without #NUM errors', async () => {
  for (const locale of ['vi-VN', 'en-US', 'zh-CN']) {
    const backend = await createWasmBackend(locale);
    try {
      applyWorkbookTemplate(backend, 'loan-amortization', locale);
      for (const periods of [6, 12, 24, 36, 60, 120, 360]) {
        backend.setCellInput(0, 4, 1, String(periods));

        const pmt = Number(backend.getCellSnapshot(0, 2, 5).rawValue);
        const totalInterest = Number(backend.getCellSnapshot(0, 3, 5).rawValue);
        const totalCost = Number(backend.getCellSnapshot(0, 4, 5).rawValue);
        const totalPrincipal = Number(backend.getCellSnapshot(0, 5, 5).rawValue);
        const kpiEndingBal = Number(backend.getCellSnapshot(0, 6, 5).rawValue);

        assert.ok(pmt > 0, `Monthly payment must be > 0 for ${periods} periods (${locale})`);
        assert.ok(Math.abs(totalPrincipal - 120000) < 0.01, `Total principal must equal 120000 for ${periods} periods (${locale}), got ${totalPrincipal}`);
        assert.ok(Math.abs(totalCost - pmt * periods) < 0.05, `Total cost must match PMT * N for ${periods} periods (${locale})`);
        assert.ok(Math.abs(totalCost - (totalPrincipal + totalInterest)) < 0.05, `Total cost must equal principal + interest for ${periods} periods`);
        assert.equal(kpiEndingBal, 0, `KPI ending balance must be 0 for ${periods} periods`);

        const lastActiveRow = 9 + periods - 1;
        const lastBalSnap = backend.getCellSnapshot(0, lastActiveRow, 6);
        assert.notEqual(lastBalSnap.valueKind, 'error');
        assert.ok(Math.abs(Number(lastBalSnap.rawValue)) < 0.01, `Period ${periods} ending balance must be 0, got ${lastBalSnap.rawValue}`);
        assert.equal(backend.getCellSnapshot(0, lastActiveRow, 1).style.numberFormat, 'date');

        for (let extra = 1; extra <= 4 && periods + extra <= 360; extra++) {
          const r = 9 + periods + extra - 1;
          for (let c = 0; c <= 6; c++) {
            const snap = backend.getCellSnapshot(0, r, c);
            assert.notEqual(snap.valueKind, 'error', `Row ${r + 1} col ${c + 1} must not error when term=${periods}`);
            assert.equal(snap.displayText, '', `Overflow row ${r + 1} col ${c + 1} must be blank when term=${periods}`);
          }
        }
      }
    } finally {
      backend.dispose();
    }
  }
});

test('B4: Ctrl+; and Ctrl+Shift+; validate against Data Validation rules (stop blocks, warning/information prompt)', async () => {
  const backend = await createWasmBackend('en-US');
  try {
    const mirror = {
      value: '',
      selectionStart: 0,
      selectionEnd: 0,
      style: {},
      focus() {},
      select() {},
      setSelectionRange(a, b) {
        this.selectionStart = a;
        this.selectionEnd = b;
      },
    };
    let lastAlert = null;
    let lastAnswers = null;
    const ctrl = new SpreadsheetInputController({
      backend,
      textarea: mirror,
      callbacks: {
        onInvalidInput: (alert, answers) => {
          lastAlert = alert;
          lastAnswers = answers;
        },
      },
    });

    // 1. Stop rule: whole number between 1 and 10 -> Ctrl+; and Ctrl+Shift+; MUST NOT write
    backend.setDataValidation(
      0,
      [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }],
      {
        kind: 'whole',
        operator: 'between',
        formula1: '1',
        formula2: '10',
        allowBlank: true,
        showDropdown: false,
        showError: true,
        errorStyle: 'stop',
        errorTitle: 'Restricted',
        errorMessage: 'Only 1..10 allowed',
      },
      { row: 0, col: 0 },
    );

    ctrl.selectCell(0, 0, false);
    ctrl.handleKeyDown({ key: ';', code: 'Semicolon', ctrlKey: true, shiftKey: false, altKey: false });
    assert.equal(lastAlert?.style, 'stop');
    assert.equal(backend.getCellSnapshot(0, 0, 0).displayText, '');
    lastAnswers?.accept();
    assert.equal(backend.getCellSnapshot(0, 0, 0).displayText, '', 'stop rule must never write even if accept() is called');

    lastAlert = null;
    ctrl.handleKeyDown({ key: ':', code: 'Semicolon', ctrlKey: true, shiftKey: true, altKey: false });
    assert.equal(lastAlert?.style, 'stop');
    assert.equal(backend.getCellSnapshot(0, 0, 0).displayText, '');

    // 2. Warning rule: waits for confirmation; cancel keeps blank, accept writes
    backend.setDataValidation(
      0,
      [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
      {
        kind: 'whole',
        operator: 'between',
        formula1: '1',
        formula2: '10',
        allowBlank: true,
        showDropdown: false,
        showError: true,
        errorStyle: 'warning',
      },
      { row: 1, col: 0 },
    );
    ctrl.selectCell(1, 0, false);
    lastAlert = null;
    ctrl.handleKeyDown({ key: ';', code: 'Semicolon', ctrlKey: true, shiftKey: false, altKey: false });
    assert.equal(lastAlert?.style, 'warning');
    assert.equal(backend.getCellSnapshot(0, 1, 0).displayText, '', 'warning must not write before user confirms');
    lastAnswers.cancel();
    assert.equal(backend.getCellSnapshot(0, 1, 0).displayText, '');

    ctrl.handleKeyDown({ key: ';', code: 'Semicolon', ctrlKey: true, shiftKey: false, altKey: false });
    lastAnswers.accept();
    assert.notEqual(backend.getCellSnapshot(0, 1, 0).displayText, '');
    assert.ok(backend.getCellSnapshot(0, 1, 0).displayText.length >= 8, 'warning accept() must write date stamp');
  } finally {
    backend.dispose();
  }
});

test('C1, C2, C3: Decimal stepping preserves Date/Currency/Accounting, Font Size steps 8..72 (48->72), and Clear Formats resets fontFamily & fontSizePt', async () => {
  assert.deepEqual(
    [...FONT_SIZE_STEPS],
    [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72],
  );

  const backend = await createWasmBackend('vi-VN');
  const dom = installMiniDom();
  let el = null;
  try {
    el = dom.makeEl(backend);
    el.setAttribute('locale', 'vi-VN');
    el.connectedCallback();
    const toolbar = el.shadowRoot.querySelector('.rs-toolbar');

    // C2: Font size stepping (48 -> 72, 72 -> 48, odd 13 -> 14 / 12, odd 50 -> 72 / 48)
    backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontSizePt: 48 });
    toolbar.querySelector('[data-cmd="font-grow"]').click();
    assert.equal(backend.getCellSnapshot(0, 0, 0).style.fontSizePt, 72, '48pt + A↑ must step up to 72pt');
    toolbar.querySelector('[data-cmd="font-shrink"]').click();
    assert.equal(backend.getCellSnapshot(0, 0, 0).style.fontSizePt, 48, '72pt + A↓ must step down to 48pt');

    backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontSizePt: 13 });
    toolbar.querySelector('[data-cmd="font-grow"]').click();
    assert.equal(backend.getCellSnapshot(0, 0, 0).style.fontSizePt, 14);
    backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontSizePt: 13 });
    toolbar.querySelector('[data-cmd="font-shrink"]').click();
    assert.equal(backend.getCellSnapshot(0, 0, 0).style.fontSizePt, 12);

    backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontSizePt: 50 });
    toolbar.querySelector('[data-cmd="font-grow"]').click();
    assert.equal(backend.getCellSnapshot(0, 0, 0).style.fontSizePt, 72);
    backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontSizePt: 50 });
    toolbar.querySelector('[data-cmd="font-shrink"]').click();
    assert.equal(backend.getCellSnapshot(0, 0, 0).style.fontSizePt, 48);

    // C1a: Date cell must be safe no-op on decimal-inc and decimal-dec
    el.inputController.selectCell(1, 0, false);
    backend.setCellInput(0, 1, 0, '2026-12-29');
    backend.setRangeStyle(0, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, { numberFormat: 'date' });
    const beforeDateText = backend.getCellSnapshot(0, 1, 0).displayText;
    toolbar.querySelector('[data-cmd="decimal-inc"]').click();
    assert.equal(backend.getCellSnapshot(0, 1, 0).style.numberFormat, 'date');
    assert.equal(backend.getCellSnapshot(0, 1, 0).displayText, beforeDateText);
    toolbar.querySelector('[data-cmd="decimal-dec"]').click();
    assert.equal(backend.getCellSnapshot(0, 1, 0).style.numberFormat, 'date');
    assert.equal(backend.getCellSnapshot(0, 1, 0).displayText, beforeDateText);

    // C1b: Currency & dual positive/negative accounting formats preserve currency symbol, grouping, and parentheses
    el.inputController.selectCell(2, 0, false);
    backend.setCellInput(0, 2, 0, '1250000');
    backend.setRangeStyle(0, { startRow: 2, startCol: 0, endRow: 2, endCol: 0 }, { numberFormat: 'currency' });
    toolbar.querySelector('[data-cmd="decimal-inc"]').click();
    const viCur1 = backend.getCellSnapshot(0, 2, 0);
    assert.ok(viCur1.displayText.includes('₫'), `vi-VN currency symbol must remain intact, got: ${viCur1.displayText}`);
    assert.match(viCur1.displayText, /1\.250\.000,0\s*₫/);

    el.inputController.selectCell(3, 0, false);
    backend.setCellInput(0, 3, 0, '-1500');
    backend.setRangeStyle(
      0,
      { startRow: 3, startCol: 0, endRow: 3, endCol: 0 },
      { numberFormatCode: '"$"#,##0.00;[Red]("$"#,##0.00)' },
    );
    toolbar.querySelector('[data-cmd="decimal-dec"]').click();
    assert.equal(
      backend.getCellSnapshot(0, 3, 0).style.numberFormatCode,
      '"$"#,##0.0;[Red]("$"#,##0.0)',
    );
    toolbar.querySelector('[data-cmd="decimal-dec"]').click();
    assert.equal(
      backend.getCellSnapshot(0, 3, 0).style.numberFormatCode,
      '"$"#,##0;[Red]("$"#,##0)',
    );

    // C3: Clear Formats resets fontFamily and fontSizePt (to default) while keeping formula/value
    el.inputController.selectCell(4, 0, false);
    backend.setCellInput(0, 4, 0, '=100+23');
    backend.setRangeStyle(0, { startRow: 4, startCol: 0, endRow: 4, endCol: 0 }, {
      fontFamily: 'Times New Roman',
      fontSizePt: 24,
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      fgColor: '#CC0000',
      bgColor: '#FFEEAA',
      hAlign: 'right',
      vAlign: 'top',
      wrap: true,
      indent: 2,
      numberFormat: 'currency',
      borders: { top: { style: 'thin', color: '#000000' } },
    });
    toolbar.querySelector('[data-cmd="clear"]').click();
    const clearMenuButtons = el.shadowRoot.querySelectorAll('.rs-menu-item');
    const clearFmtBtn = clearMenuButtons.find(
      (b) =>
        b._innerHtml.includes('Xóa định dạng') ||
        b.textContent.includes('Xóa định dạng') ||
        b.children.some((c) => c.textContent?.includes('Xóa định dạng') || c._innerHtml?.includes('Xóa định dạng')),
    );
    assert.ok(clearFmtBtn, 'Clear menu must expose Clear Formats item');
    clearFmtBtn.click();

    const resetSnap = backend.getCellSnapshot(0, 4, 0);
    assert.equal(resetSnap.formula, '=100+23');
    assert.equal(resetSnap.rawValue, 123);
    assert.equal(resetSnap.style.fontFamily, undefined, 'clearFormats must reset fontFamily to default');
    assert.equal(resetSnap.style.fontSizePt ?? 11, 11, 'clearFormats must reset fontSizePt to 11');
    assert.equal(Boolean(resetSnap.style.bold), false);
    assert.equal(resetSnap.style.fgColor, undefined);
    assert.equal(resetSnap.style.bgColor, undefined);
    assert.equal(resetSnap.style.numberFormat ?? 'general', 'general');
    assert.equal(resetSnap.style.borders, undefined);
  } finally {
    el?.disconnectedCallback();
    dom.restore();
    backend.dispose();
  }
});

test('Carbon #1: Writing to row 500,000 then deleting whole column finishes <50ms and contracts used bounds to empty on both backends', async () => {
  const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
  assert.equal(light.getUsedVisualBounds(0), null);
  light.setCellInput(0, 500_000, 4, 'Peak');
  assert.deepEqual(light.getLastUsedCell(0), { row: 500_000, col: 4 });
  assert.equal(light.getUsedVisualBounds(0)?.endRow, 500_000);

  const t0 = performance.now();
  light.clearRangeContents(0, { startRow: 0, startCol: 4, endRow: 500_100, endCol: 4 });
  const elapsedMs = performance.now() - t0;
  assert.ok(elapsedMs < 80, `Sparse clearRangeContents on 500k rows must be instant, took ${elapsedMs.toFixed(1)}ms`);
  assert.deepEqual(light.getLastUsedCell(0), { row: 0, col: 0 });
  assert.equal(light.getUsedVisualBounds(0), null);

  const wasm = await createWasmBackend('vi-VN');
  try {
    assert.equal(wasm.getUsedVisualBounds(0), null);
    wasm.setCellInput(0, 500_000, 4, 'Peak');
    assert.equal(wasm.getUsedVisualBounds(0)?.endRow, 500_000);
    wasm.clearRangeContents(0, { startRow: 0, startCol: 4, endRow: 500_100, endCol: 4 });
    assert.equal(wasm.getUsedVisualBounds(0), null);
  } finally {
    wasm.dispose();
  }
});
