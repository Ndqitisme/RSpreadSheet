/**
 * Unit tests for `@rspreadsheet/core` 8 built-in Workbook Templates across
 * `vi-VN`, `en-US`, and `zh-CN` using real WASM `WorkbookEngine` + `WasmBackendAdapter`.
 */

import assert from 'node:assert/strict';
import test from 'node:test';

import { initWasm } from '@rspreadsheet/wasm';
import {
  applyWorkbookTemplate,
  EmptyPlaceholderBackend,
  getWorkbookTemplate,
  pickLocalizedTemplateText,
  WasmBackendAdapter,
  WORKBOOK_TEMPLATES,
} from '../dist/index.js';

let wasmBindingPromise = null;

async function createWasmBackend(localeId = 'vi-VN') {
  if (!wasmBindingPromise) {
    wasmBindingPromise = initWasm();
  }
  const wasmModule = await wasmBindingPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

test('WORKBOOK_TEMPLATES exposes all 8 enterprise templates with 3-locale copy and 6-row mini-grid previews', () => {
  assert.equal(WORKBOOK_TEMPLATES.length, 8);
  const ids = WORKBOOK_TEMPLATES.map((t) => t.id);
  assert.deepEqual(ids, [
    'blank',
    'billing-statement',
    'expense-report',
    'loan-amortization',
    'monthly-budget',
    'sales-report',
    'time-card',
    'order-inventory',
  ]);

  for (const spec of WORKBOOK_TEMPLATES) {
    assert.equal(getWorkbookTemplate(spec.id)?.id, spec.id);
    for (const locale of ['vi-VN', 'en-US', 'zh-CN']) {
      assert.ok(pickLocalizedTemplateText(spec.name, locale).length > 0);
      assert.ok(pickLocalizedTemplateText(spec.subtitle, locale).length > 0);
      assert.ok(pickLocalizedTemplateText(spec.suggestedFileName, locale).endsWith('.xlsx'));
      assert.ok(pickLocalizedTemplateText(spec.sheetName, locale).length > 0);
      for (const row of spec.preview.rows) {
        for (const cell of row) {
          assert.equal(typeof pickLocalizedTemplateText(cell.text, locale), 'string');
        }
      }
    }
    assert.equal(spec.preview.rows.length, 6, `${spec.id} preview must have 6 grid rows`);
  }
});

test('EmptyPlaceholderBackend provides 0-WASM 1,000 x 26 grid state for 0-tab Start Screen', () => {
  const placeholder = new EmptyPlaceholderBackend({ localeId: 'vi-VN', mode: 'sheet' });
  assert.equal(placeholder.listSheets().length, 1);
  assert.equal(placeholder.listSheets()[0].name, 'Trang tính 1');
  const metrics = placeholder.getSheetMetrics(0);
  assert.equal(metrics.rowCount, 1000);
  assert.equal(metrics.colCount, 26);
  assert.equal('engine' in placeholder, false);
});

test('applyWorkbookTemplate evaluates live Excel formulas across all 8 templates in vi-VN, en-US, and zh-CN', async () => {
  for (const locale of ['vi-VN', 'en-US', 'zh-CN']) {
    for (const spec of WORKBOOK_TEMPLATES) {
      const backend = await createWasmBackend(locale);
      try {
        applyWorkbookTemplate(backend, spec.id, locale);
        for (let r = 0; r < 24; r++) {
          for (let c = 0; c < 10; c++) {
            const snap = backend.getCellSnapshot(0, r, c);
            assert.notEqual(
              snap.valueKind,
              'error',
              `Formula error in template "${spec.id}" (${locale}) at R${r + 1}C${c + 1}: ${snap.displayText}`,
            );
          }
        }
      } finally {
        backend.dispose();
      }
    }
  }
});

test('applyWorkbookTemplate verifies domain calculations, Freeze Panes, AutoFilter, and Conditional Formatting', async () => {
  // 1. Loan Amortization (`vi-VN`): PMT(9%/12; 12; -120000) = 10.494,18 and period 12 balance = 0
  const loan = await createWasmBackend('vi-VN');
  try {
    applyWorkbookTemplate(loan, 'loan-amortization', 'vi-VN');
    assert.equal(loan.listSheets()[0].name, 'Lịch trả nợ');
    const loanMetrics = loan.getSheetMetrics(0);
    assert.equal(loanMetrics.frozenRows, 9);
    assert.equal(loanMetrics.frozenCols, 0);
    const monthlyPmt = loan.getCellSnapshot(0, 2, 5); // F3
    assert.match(monthlyPmt.displayText, /10\.494,18/);
    const finalBalance = loan.getCellSnapshot(0, 20, 6); // G21
    assert.match(finalBalance.displayText, /^0([.,]00)?$/);
  } finally {
    loan.dispose();
  }

  // 2. Sales Report (`en-US`): AutoFilter + Freeze Panes + SUBTOTAL(109, I5:I10) = 382,000.00
  const sales = await createWasmBackend('en-US');
  try {
    applyWorkbookTemplate(sales, 'sales-report', 'en-US');
    assert.equal(sales.listSheets()[0].name, 'Sales');
    const salesMetrics = sales.getSheetMetrics(0);
    assert.equal(salesMetrics.frozenRows, 4);
    assert.equal(salesMetrics.frozenCols, 0);
    assert.deepEqual(sales.getAutoFilterRange(0), {
      startRow: 3,
      startCol: 0,
      endRow: 9,
      endCol: 8,
    });
    assert.equal(sales.getCellSnapshot(0, 10, 8).displayText, '382,000.00');
  } finally {
    sales.dispose();
  }

  // 3. Order & Inventory (`zh-CN`): COUNTIF reorder SKUs = 2 + Conditional Formatting
  const inv = await createWasmBackend('zh-CN');
  try {
    applyWorkbookTemplate(inv, 'order-inventory', 'zh-CN');
    assert.equal(inv.listSheets()[0].name, '库存台账');
    assert.equal(inv.getCellSnapshot(0, 10, 6).displayText, '1,485');
    assert.equal(inv.getCellSnapshot(0, 10, 8).displayText, '2');
    assert.equal(inv.listConditionalFormats(0, { row: 4, col: 8 }).length, 1);
  } finally {
    inv.dispose();
  }

  // 4. Time Card (`en-US`) & Billing Statement (`en-US`) & Expense Report (`en-US`) & Monthly Budget (`en-US`)
  const timeCard = await createWasmBackend('en-US');
  try {
    applyWorkbookTemplate(timeCard, 'time-card', 'en-US');
    assert.equal(timeCard.getCellSnapshot(0, 13, 8).displayText, '1,268.75');
  } finally {
    timeCard.dispose();
  }

  const billing = await createWasmBackend('en-US');
  try {
    applyWorkbookTemplate(billing, 'billing-statement', 'en-US');
    assert.equal(billing.getCellSnapshot(0, 13, 5).displayText, '28,050.00');
  } finally {
    billing.dispose();
  }

  const expense = await createWasmBackend('en-US');
  try {
    applyWorkbookTemplate(expense, 'expense-report', 'en-US');
    assert.equal(expense.getCellSnapshot(0, 12, 4).displayText, '4,190.00');
  } finally {
    expense.dispose();
  }

  const budget = await createWasmBackend('en-US');
  try {
    applyWorkbookTemplate(budget, 'monthly-budget', 'en-US');
    assert.equal(budget.getCellSnapshot(0, 4, 5).displayText, '22,700.00');
    assert.equal(budget.listConditionalFormats(0, { row: 11, col: 4 }).length, 1);
  } finally {
    budget.dispose();
  }
});
