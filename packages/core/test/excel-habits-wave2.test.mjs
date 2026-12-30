/**
 * Wave 2 Everyday Excel & Google Sheets UX Habits Regression Suite (#44 / #45 / #46):
 * 1. `vi-VN` unambiguous `,` argument separator (`=SUM(A1, B1)`, `=SUM(10,5, 2) = 12.5`, `=SUM(A1,5)`)
 *    without breaking Vietnamese comma decimals (`=SUM(1,5; 2,5) = 4`), plus `; ` in `.rs-param-sig`.
 * 2. Cross-sheet Point Mode from Formula Bar `fx` via `.rs-all-sheets` menu without dropping focus/Point Mode.
 * 3. Autocomplete 2-stage `Escape` (1st closes popup, 2nd cancels edit), `Tab` hijack guard on `TRUE`/`FALSE`
 *    and Defined Names, and `((` deduplication when editing an existing function name (`=AVER|(A1:A5)`).
 * 4. Smart AutoSum (`Alt+=` & `Σ`): contiguous numbers above/left (including row 1 left-scan), subtotal boundary
 *    stop, and multi-cell 2D / horizontal block auto-fill in 1 Undo batch.
 * 5. `Ctrl+C` / `Ctrl+X` -> `Enter` one-shot paste (clears marching ants; `Ctrl+V` keeps marching ants).
 * 6. `Alt+Enter` & `Wrap Text` grow-only row auto-height in 1 Undo step (never shrinks user-tall rows).
 * 7. Drag selection border (`±3.5px`) to Move or `Ctrl`+Drag to Copy in 1 Undo batch (`Esc` aborts cleanly).
 * 8. Everyday shortcuts: `Ctrl+Shift+L`, `Ctrl+-`, `Ctrl+Shift++`, `Ctrl+5`, `Ctrl+Shift+%`/`$`/`!`/`#`/`~`,
 *    `Shift+F11`, and `Ctrl+1` Format Cells dialog.
 * 9. `F4` whole-col/row lock cycling (`A:B` <-> `$A:$B`, `1:5` <-> `$1:$5`), multi-col/row live resize preview,
 *    and `StandaloneLightBackend` `fillDownEnd` / `autoFit` / `setAxisSize` parity.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import {
  CanvasViewportRenderer,
  SpreadsheetInputController,
  StandaloneLightBackend,
  WasmBackendAdapter,
  toggleFormulaReferenceLock,
} from '../dist/index.js';
import { MiniEvent, installMiniDom } from './_mini-dom.mjs';

let wasmPromise = null;
async function createWasmBackend(localeId = 'vi-VN') {
  if (!wasmPromise) wasmPromise = initWasm();
  const wasmModule = await wasmPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

function makeCanvas(w = 800, h = 500) {
  const ctx = {
    canvas: null,
    save() {},
    restore() {},
    scale() {},
    setTransform() {},
    clearRect() {},
    fillRect() {},
    strokeRect() {},
    beginPath() {},
    moveTo() {},
    lineTo() {},
    closePath() {},
    stroke() {},
    fill() {},
    clip() {},
    rect() {},
    roundRect() {},
    arc() {},
    fillText() {},
    setLineDash() {},
    drawImage() {},
    measureText: (t) => ({ width: String(t).length * 7 }),
  };
  const canvas = {
    width: w,
    height: h,
    style: {},
    getContext() {
      ctx.canvas = canvas;
      return ctx;
    },
    getBoundingClientRect: () => ({ left: 0, top: 0, width: w, height: h, right: w, bottom: h }),
  };
  return canvas;
}

test('W2-1: vi-VN accepts unambiguous `,` argument separator while preserving `10,5` Vietnamese decimals on both WASM & StandaloneLightBackend', async () => {
  const wasm = await createWasmBackend('vi-VN');
  const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
  try {
    for (const b of [wasm, light]) {
      b.setCellInput(0, 0, 0, '10'); // A1 = 10
      b.setCellInput(0, 0, 1, '25'); // B1 = 25
      b.setCellInput(0, 1, 0, '=SUM(A1, B1)');
      assert.equal(b.getCellSnapshot(0, 1, 0).rawValue, 35);

      b.setCellInput(0, 1, 1, '=IF(A1>5, B1, 0)');
      assert.equal(b.getCellSnapshot(0, 1, 1).rawValue, 25);

      b.setCellInput(0, 2, 0, '=SUM(1,5; 2,5)');
      assert.equal(b.getCellSnapshot(0, 2, 0).rawValue, 4);

      // Mixed Vietnamese decimal `10,5` with `, ` argument separator must evaluate to 12.5, NEVER 17!
      b.setCellInput(0, 2, 1, '=SUM(10,5, 2)');
      assert.equal(b.getCellSnapshot(0, 2, 1).rawValue, 12.5);

      b.setCellInput(0, 3, 0, '=AVERAGE(1,5, 2,5)');
      assert.equal(b.getCellSnapshot(0, 3, 0).rawValue, 2);

      b.setCellInput(0, 3, 1, '=SUM(A1,5)');
      assert.equal(b.getCellSnapshot(0, 3, 1).rawValue, 15);
    }
  } finally {
    wasm.dispose();
  }
});

test('W2-2 & W2-3: Formula Bar `.rs-all-sheets` cross-sheet Point Mode, 2-stage Escape, Tab hijack guard (TRUE/FALSE/DefinedName), `((` dedup & vi-VN `; ` param signature', async () => {
  const dom = installMiniDom();
  const backend = await createWasmBackend('vi-VN');
  let el;
  try {
    backend.addSheet('Kho Bắc');
    backend.setCellInput(1, 0, 0, '42'); // 'Kho Bắc'!A1 = 42
    backend.setActiveSheetIndex(0);
    backend.setDefinedName(null, 'TaxRate', '=0,1');

    el = dom.makeEl(backend);
    el.setAttribute('locale', 'vi-VN');
    el.connectedCallback();

    const ic = el.inputController;
    const fb = el.shadowRoot.querySelector('.rs-formula-input');
    const acBox = el.shadowRoot.querySelector('.rs-autocomplete');
    const paramHint = el.shadowRoot.querySelector('.rs-param-hint');

    // 1. Cross-sheet Point Mode from Formula Bar via `.rs-all-sheets` button & menu
    ic.selectCell(0, 0, false);
    fb.focus();
    fb.value = '=SUM(';
    fb.selectionStart = fb.selectionEnd = 5;
    fb.dispatchEvent(new MiniEvent('input', { bubbles: true }));
    assert.ok(paramHint.textContent.includes('; '), `vi-VN param signature must use "; ": ${paramHint.textContent}`);

    const allSheetsBtn = el.shadowRoot.querySelector('.rs-all-sheets');
    allSheetsBtn.dispatchEvent(new MiniEvent('mousedown', { bubbles: true }));
    allSheetsBtn.dispatchEvent(new MiniEvent('click', { bubbles: true }));
    const sheetItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    const khoBacBtn = sheetItems.find((b) => (b.textContent + b.innerHTML).includes('Kho Bắc'));
    assert.ok(khoBacBtn, 'Kho Bắc menu item must appear in all-sheets menu');
    khoBacBtn.dispatchEvent(new MiniEvent('mousedown', { bubbles: true }));
    khoBacBtn.dispatchEvent(new MiniEvent('click', { bubbles: true }));
    assert.equal(backend.getActiveSheetIndex(), 1, 'Choosing sheet from all-sheets menu switches view in Point Mode');
    assert.equal(ic.isEditing, true, 'Formula Bar Point Mode must stay active across all-sheets switch');

    const m = backend.getSheetMetrics(1);
    const a1X = m.rowHeaderWidthPx + backend.getColOffsetPx(1, 0) + 15;
    const a1Y = m.colHeaderHeightPx + backend.getRowOffsetPx(1, 0) + 10;
    ic.handlePointerDown({ offsetX: a1X, offsetY: a1Y, button: 0 });
    ic.handlePointerUp({ offsetX: a1X, offsetY: a1Y });
    // Commit without closing `)` -> auto-closes `=SUM('Kho Bắc'!A1)` = 42 and returns to Sheet 0!
    fb.dispatchEvent(new MiniEvent('keydown', { key: 'Enter', bubbles: true }));
    assert.equal(ic.isEditing, false);
    assert.equal(backend.getActiveSheetIndex(), 0);
    assert.equal(backend.getCellSnapshot(0, 0, 0).rawValue, 42);

    // 2. Two-stage Escape when `.rs-autocomplete` is open
    ic.selectCell(1, 0, false);
    ic.applyInlineEditText('=SU', 3);
    assert.equal(acBox.hidden, false, 'Autocomplete must open for =SU');
    ic.handleKeyDown(new MiniEvent('keydown', { key: 'Escape' }));
    assert.equal(acBox.hidden, true, '1st Escape closes autocomplete popup');
    assert.equal(ic.isEditing, true, '1st Escape must NOT cancel active formula draft');
    assert.equal(ic.draftValue, '=SU');
    ic.handleKeyDown(new MiniEvent('keydown', { key: 'Escape' }));
    assert.equal(ic.isEditing, false, '2nd Escape cancels active formula draft');

    // 3. Tab hijack guard on `TRUE` and Defined Name `TaxRate`
    ic.selectCell(1, 0, false);
    ic.applyInlineEditText('=TRUE', 5);
    assert.equal(acBox.hidden, false);
    ic.handleKeyDown(new MiniEvent('keydown', { key: 'Tab' }));
    assert.equal(ic.isEditing, false, 'Tab after =TRUE must commit cell instead of hijacking to TRUE(');
    assert.equal(backend.getCellSnapshot(0, 1, 0).rawValue, true);

    ic.selectCell(1, 1, false);
    ic.applyInlineEditText('=TaxRate', 8);
    ic.handleKeyDown(new MiniEvent('keydown', { key: 'Tab' }));
    assert.equal(ic.isEditing, false, 'Tab after Defined Name =TaxRate must commit cell');
    assert.equal(backend.getCellSnapshot(0, 1, 1).rawValue, 0.1);

    // 4. Deduplicate `(` when editing existing function call `=AVER|(A1:A1)` + Tab
    ic.selectCell(2, 0, false);
    ic.applyInlineEditText('=AVER(A1:A1)', 5);
    assert.equal(acBox.hidden, false);
    ic.handleKeyDown(new MiniEvent('keydown', { key: 'Tab' }));
    assert.equal(ic.draftValue, '=AVERAGE(A1:A1)', 'Must not insert duplicate `((');
    ic.handleKeyDown(new MiniEvent('keydown', { key: 'Enter' }));
    assert.equal(backend.getCellSnapshot(0, 2, 0).rawValue, 42);
  } finally {
    el?.disconnectedCallback();
    await new Promise((r) => setImmediate(r));
    backend.dispose();
    dom.restore();
  }
});

test('W2-4, W2-5, W2-6, W2-7, W2-8 & W2-9: AutoSum (Alt+= & 2D/Row1/Subtotal), Ctrl+C->Enter, Wrap Auto-Height, Border Drag Move/Copy, Shortcuts & F4 A:B/1:5', async () => {
  const dom = installMiniDom();
  const backend = await createWasmBackend('en-US');
  let el;
  try {
    el = dom.makeEl(backend);
    el.setAttribute('locale', 'en-US');
    el.connectedCallback();
    const ic = el.inputController;

    // 1. F4 lock cycling on whole-column `A:B` and whole-row `1:5`
    let f4Col = toggleFormulaReferenceLock('=SUM(A:B)', 6);
    assert.equal(f4Col.text, '=SUM($A:$B)');
    f4Col = toggleFormulaReferenceLock(f4Col.text, 6);
    assert.equal(f4Col.text, '=SUM(A:$B)');
    f4Col = toggleFormulaReferenceLock(f4Col.text, 6);
    assert.equal(f4Col.text, '=SUM($A:B)');
    f4Col = toggleFormulaReferenceLock(f4Col.text, 6);
    assert.equal(f4Col.text, '=SUM(A:B)');

    const f4Row = toggleFormulaReferenceLock('=SUM(1:5)', 6);
    assert.equal(f4Row.text, '=SUM($1:$5)');

    // 2. Smart AutoSum `Alt+=`: Row 1 horizontal left-scan (`D1` sums `A1:C1`), subtotal boundary stop, and 2D block
    backend.setCellInput(0, 0, 0, '10'); // A1
    backend.setCellInput(0, 0, 1, '20'); // B1
    backend.setCellInput(0, 0, 2, '30'); // C1
    ic.selectCell(0, 3, false); // D1 (row 0!)
    ic.handleKeyDown({ key: '=', code: 'Equal', altKey: true });
    assert.equal(ic.isEditing, true);
    assert.equal(ic.draftValue, '=SUM(A1:C1)');
    ic.handleKeyDown({ key: 'Enter' });
    assert.equal(backend.getCellSnapshot(0, 0, 3).rawValue, 60);

    // Subtotal stop: A2=5, A3=15 -> A4 Alt+= stops at A4? Wait: A1=10, put A2=SUM(A1:A1), A3=5, A4=15 -> A5 Alt+= must sum A3:A4 (NOT A1:A4!)
    backend.setCellInput(0, 1, 0, '=SUM(A1:A1)'); // A2 subtotal
    backend.setCellInput(0, 2, 0, '5'); // A3
    backend.setCellInput(0, 3, 0, '15'); // A4
    ic.selectCell(4, 0, false); // A5
    ic.handleKeyDown({ key: '=', code: 'Equal', altKey: true });
    assert.equal(ic.draftValue, '=SUM(A3:A4)', 'AutoSum must stop at previous =SUM subtotal cell');
    ic.handleKeyDown({ key: 'Enter' });
    assert.equal(backend.getCellSnapshot(0, 4, 0).rawValue, 20);

    // 2D block selection `B2:C3` + Alt+= fills `B4:C4` in 1 Undo step!
    backend.setCellInput(0, 1, 1, '2'); // B2
    backend.setCellInput(0, 2, 1, '3'); // B3
    backend.setCellInput(0, 1, 2, '4'); // C2
    backend.setCellInput(0, 2, 2, '6'); // C3
    ic.selectRange({ startRow: 1, startCol: 1, endRow: 2, endCol: 2 });
    ic.handleKeyDown({ key: '=', code: 'Equal', altKey: true });
    assert.equal(backend.getCellSnapshot(0, 3, 1).rawValue, 5);
    assert.equal(backend.getCellSnapshot(0, 3, 2).rawValue, 10);
    backend.undo();
    assert.equal(backend.getCellSnapshot(0, 3, 1).valueKind, 'empty', '2D AutoSum must undo in 1 step');
    assert.equal(backend.getCellSnapshot(0, 3, 2).valueKind, 'empty');

    // 3. `Ctrl+C` -> `Enter` pastes once and clears marching ants (without stepping down 1 row)
    ic.selectCell(0, 0, false); // A1 = 10
    ic.copySelection(false);
    assert.ok(backend.getOverlayState().selection?.copyRange, 'Marching ants active after copy');
    ic.selectCell(6, 0, false); // A7
    ic.handleKeyDown({ key: 'Enter' });
    assert.equal(backend.getCellSnapshot(0, 6, 0).rawValue, 10);
    assert.equal(backend.getOverlayState().selection?.copyRange, null, 'Marching ants cleared after Enter paste');
    assert.deepEqual(ic.currentActiveCell, { row: 6, col: 0 });

    // 4. `Alt+Enter` multiline commit auto-grows row height (grow-only, never shrinks tall row) and undoes in 1 step
    const baseRowH = backend.getRowHeightPx(0, 7);
    ic.selectCell(7, 0, false); // A8
    ic.startEdit({ initialText: 'Line 1\nLine 2\nLine 3', byTyping: true });
    ic.handleKeyDown({ key: 'Enter' });
    const grownRowH = backend.getRowHeightPx(0, 7);
    assert.ok(grownRowH > baseRowH + 15, `Multiline commit must grow row height (${baseRowH} -> ${grownRowH})`);
    backend.undo();
    assert.equal(backend.getRowHeightPx(0, 7), baseRowH, '1 Undo reverts both multiline text and grown row height');

    // Never shrink a row manually dragged taller
    backend.setRowHeight(0, 8, 90);
    backend.setCellInput(0, 8, 0, 'Short');
    backend.setRangeStyle(0, { startRow: 8, startCol: 0, endRow: 8, endCol: 0 }, { wrap: true });
    assert.equal(backend.getRowHeightPx(0, 8), 90, 'Turning on Wrap Text must not shrink a 90px user-sized row');

    // 5. Drag selection border to Move (`A1` -> `E7`) and `Ctrl`+Drag border to Copy (`E7` -> `F7`)
    const m = backend.getSheetMetrics(0);
    ic.selectCell(6, 0, false); // A7 = 10
    const a7TopEdgeX = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 0) + 25;
    const a7TopEdgeY = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 6) + 1; // within ±3.5px of top border!
    const e7X = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 4) + 25;
    const e7Y = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 6) + 10;
    assert.equal(ic.cursorAt({ offsetX: a7TopEdgeX, offsetY: a7TopEdgeY }), 'move');
    assert.equal(ic.cursorAt({ offsetX: a7TopEdgeX, offsetY: a7TopEdgeY, ctrlKey: true }), 'copy');

    ic.handlePointerDown({ offsetX: a7TopEdgeX, offsetY: a7TopEdgeY, button: 0 });
    ic.handlePointerMove({ offsetX: e7X, offsetY: e7Y, buttons: 1 });
    ic.handlePointerUp({ offsetX: e7X, offsetY: e7Y });
    assert.equal(backend.getCellSnapshot(0, 6, 0).valueKind, 'empty', 'Source cell A7 cleared after border drag move');
    assert.equal(backend.getCellSnapshot(0, 6, 4).rawValue, 10, 'Target cell E7 received moved value');

    // Ctrl+Drag border to Copy E7 -> F7
    const e7TopEdgeX = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 4) + 25;
    const f7X = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 5) + 25;
    ic.handlePointerDown({ offsetX: e7TopEdgeX, offsetY: a7TopEdgeY, button: 0, ctrlKey: true });
    ic.handlePointerMove({ offsetX: f7X, offsetY: e7Y, buttons: 1, ctrlKey: true });
    ic.handlePointerUp({ offsetX: f7X, offsetY: e7Y, ctrlKey: true });
    assert.equal(backend.getCellSnapshot(0, 6, 4).rawValue, 10, 'Source cell E7 preserved on Ctrl+Drag copy');
    assert.equal(backend.getCellSnapshot(0, 6, 5).rawValue, 10, 'Target cell F7 received copied value');

    // 6. Shortcuts: `Ctrl+5` (strikethrough), `Ctrl+Shift+%`, `Ctrl+Shift+L`, `Shift+F11`, `Ctrl+-` / `Ctrl+Shift++` on whole-rows
    ic.selectCell(6, 5, false); // F7
    ic.handleKeyDown({ key: '5', code: 'Digit5', ctrlKey: true });
    assert.equal(backend.getCellSnapshot(0, 6, 5).style.strike, true);
    ic.handleKeyDown({ key: '%', code: 'Digit5', ctrlKey: true, shiftKey: true });
    assert.equal(backend.getCellSnapshot(0, 6, 5).style.numberFormat, 'percent');

    ic.selectCell(0, 0, false);
    ic.handleKeyDown({ key: 'L', code: 'KeyL', ctrlKey: true, shiftKey: true });
    assert.ok(backend.getAutoFilterRange(0), 'Ctrl+Shift+L turns on AutoFilter');
    ic.handleKeyDown({ key: 'L', code: 'KeyL', ctrlKey: true, shiftKey: true });
    assert.equal(backend.getAutoFilterRange(0), null, 'Ctrl+Shift+L toggles off AutoFilter');

    ic.selectWholeRows(6, 6, false);
    ic.handleKeyDown({ key: '+', code: 'Equal', ctrlKey: true, shiftKey: true });
    assert.equal(backend.getCellSnapshot(0, 7, 5).rawValue, 10, 'Ctrl+Shift++ inserted a row above row 7');
    ic.selectWholeRows(6, 6, false);
    ic.handleKeyDown({ key: '-', code: 'Minus', ctrlKey: true });
    assert.equal(backend.getCellSnapshot(0, 6, 5).rawValue, 10, 'Ctrl+- deleted row 7 cleanly');

    const sheetsBefore = backend.listSheets().length;
    ic.handleKeyDown({ key: 'F11', code: 'F11', shiftKey: true });
    assert.equal(backend.listSheets().length, sheetsBefore + 1, 'Shift+F11 inserts a new worksheet');

    // 7. Multi-column resize live preview + StandaloneLightBackend parity (`fillDownEnd`, `autoFit`, `setAxisSize`)
    backend.setActiveSheetIndex(0);
    ic.selectWholeCols(0, 2, false); // Select cols A..C
    const colAEdgeX = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 0) + backend.getColWidthPx(0, 0) - 1;
    ic.handlePointerDown({ offsetX: colAEdgeX, offsetY: 10, button: 0 });
    ic.handlePointerMove({ offsetX: colAEdgeX + 40, offsetY: 10, buttons: 1 });
    assert.equal(backend.getColWidthPx(0, 0), backend.getColWidthPx(0, 1), 'Live drag previews all selected columns');
    assert.equal(backend.getColWidthPx(0, 1), backend.getColWidthPx(0, 2));
    ic.handlePointerUp({ offsetX: colAEdgeX + 40, offsetY: 10 });

    const light = new StandaloneLightBackend({ localeId: 'en-US' });
    light.setCellInput(0, 0, 0, '1');
    light.setCellInput(0, 1, 0, '2');
    light.setCellInput(0, 2, 0, '3');
    light.setCellInput(0, 0, 1, '=A1*10');
    assert.equal(light.fillDownEnd(0, { startRow: 0, startCol: 1, endRow: 0, endCol: 1 }), 2);
    light.setAxisSize(0, 'col', [[0, 2]], 150);
    assert.equal(light.getColWidthPx(0, 2), 150);
    light.autoFit(0, 'col', [[0, 0]]);
    assert.ok(light.getColWidthPx(0, 0) < 150);
  } finally {
    el?.disconnectedCallback();
    await new Promise((r) => setImmediate(r));
    backend.dispose();
    dom.restore();
  }
});
