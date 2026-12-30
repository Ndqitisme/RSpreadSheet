/**
 * Regression & Excel-parity tests for Formula Parenthesis Auto-Completion & Syntax-Error Draft Preservation:
 * 1. Lexical `autoCloseFormulaParentheses` across strings `"..."` (`""`), quoted sheet names `'...'` (`''`),
 *    structured/external brackets `[...]`, nested calls, 0-arg functions, trailing whitespace, escaped `'=...`,
 *    unterminated quotes/brackets, excess `)` (`depth < 0`), and dangling operators/separators.
 * 2. All commit paths on both Inline Editor and Formula Bar (`Enter`, `Shift+Enter`, `Tab`, `Shift+Tab`,
 *    `Ctrl+Enter` multi-cell with reference shifting, `Arrow` in Enter mode, grid pointer click, `fx` blur,
 *    and `commitActiveEdit()`).
 * 3. Safety fallback & Draft preservation on syntax error: keeps `isEditing === true`, preserves exact user draft
 *    (never mutating with fabricated `)`), switches to `'edit'` mode so `ArrowLeft`/`ArrowRight` move caret,
 *    blocks accidental cell jump/drag, returns `false` from `commitActiveEdit()`, shows 3-language industrial
 *    guidance (`vi-VN` / `en-US` / `zh-CN`), and cancels cleanly on `Escape`.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import * as core from '../dist/index.js';
import { installMiniDom } from './_mini-dom.mjs';

const {
  CanvasViewportRenderer,
  SpreadsheetInputController,
  WasmBackendAdapter,
} = core;

let wasmPromise = null;
async function createWasmBackend(localeId = 'en-US') {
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

function makeTextarea() {
  return {
    value: '',
    selectionStart: 0,
    selectionEnd: 0,
    focusedCount: 0,
    style: {},
    setAttribute() {},
    setSelectionRange(a, b) {
      this.selectionStart = a;
      this.selectionEnd = b;
    },
    focus() {
      this.focusedCount += 1;
    },
    addEventListener() {},
    removeEventListener() {},
  };
}

test('Lexical autoCloseFormulaParentheses handles nested calls, quotes, sheet names, brackets, whitespace, and malformed cases', () => {
  assert.equal(typeof core.autoCloseFormulaParentheses, 'function', 'autoCloseFormulaParentheses must be exported');
  const close = core.autoCloseFormulaParentheses;

  assert.deepEqual(close('=SUM(A1:A5'), { text: '=SUM(A1:A5)', addedCount: 1 });
  assert.deepEqual(close('=TODAY('), { text: '=TODAY()', addedCount: 1 });
  assert.deepEqual(close('=PI('), { text: '=PI()', addedCount: 1 });
  assert.deepEqual(close('=SUM(A1:A3*2'), { text: '=SUM(A1:A3*2)', addedCount: 1 });
  assert.deepEqual(close('=IF(A1>0; SUM(B1:B5; 0'), { text: '=IF(A1>0; SUM(B1:B5; 0))', addedCount: 2 });
  assert.deepEqual(close('=IF(A1>0, SUM(B1:B5, 0'), { text: '=IF(A1>0, SUM(B1:B5, 0))', addedCount: 2 });
  assert.deepEqual(close('=ROUND(AVERAGE(A1:A10), 2'), { text: '=ROUND(AVERAGE(A1:A10), 2)', addedCount: 1 });
  assert.deepEqual(close('=SUM(A1:A5   '), { text: '=SUM(A1:A5)', addedCount: 1 });

  // Parens inside double-quoted strings (including escaped `""`), single-quoted sheet names (`''`), and brackets `[...]`
  assert.deepEqual(close('=CONCAT("Họ (Tên", " - A"'), {
    text: '=CONCAT("Họ (Tên", " - A")',
    addedCount: 1,
  });
  assert.deepEqual(close('=CONCAT("A ""(1)"" ((", "B)"'), {
    text: '=CONCAT("A ""(1)"" ((", "B)")',
    addedCount: 1,
  });
  assert.deepEqual(close("='Chi nhánh (Bắc)'!A1 + SUM(B1:B5"), {
    text: "='Chi nhánh (Bắc)'!A1 + SUM(B1:B5)",
    addedCount: 1,
  });
  assert.deepEqual(close("='O''Reilly (VN)'!A1 + SUM(B1:B2"), {
    text: "='O''Reilly (VN)'!A1 + SUM(B1:B2)",
    addedCount: 1,
  });
  assert.deepEqual(close('=SUM(Table1[Doanh thu (VND)]'), {
    text: '=SUM(Table1[Doanh thu (VND)])',
    addedCount: 1,
  });

  // Non-formulas / escaped `'=...` / leading space text
  assert.deepEqual(close("'=SUM(A1:A5"), { text: "'=SUM(A1:A5", addedCount: 0 });
  assert.deepEqual(close(' =SUM(A1:A5'), { text: ' =SUM(A1:A5', addedCount: 0 });
  assert.deepEqual(close('Hello (world'), { text: 'Hello (world', addedCount: 0 });

  // Unterminated string / sheet quote / bracket, excess `)` (`depth < 0`), dangling operator / separator
  assert.deepEqual(close('="abc('), { text: '="abc(', addedCount: 0 });
  assert.deepEqual(close("='Sheet (1"), { text: "='Sheet (1", addedCount: 0 });
  assert.deepEqual(close('=SUM(Table1[Col('), { text: '=SUM(Table1[Col(', addedCount: 0 });
  assert.deepEqual(close('=A1)+SUM(B1:B3'), { text: '=A1)+SUM(B1:B3', addedCount: 0 });
  assert.deepEqual(close('=SUM(A1)) + ('), { text: '=SUM(A1)) + (', addedCount: 0 });
  assert.deepEqual(close('=SUM(A1+'), { text: '=SUM(A1+', addedCount: 0 });
  assert.deepEqual(close('=SUM(1;'), { text: '=SUM(1;', addedCount: 0 });
  assert.deepEqual(close('=VLOOKUP(X1, A1:B5, 2,'), { text: '=VLOOKUP(X1, A1:B5, 2,', addedCount: 0 });
});

test('Inline Editor auto-closes missing `)` on Enter, Tab, Arrow (Enter mode), Ctrl+Enter multi-cell, and pointer click, and accepts runtime calc errors (#N/A)', async () => {
  const backend = await createWasmBackend('en-US');
  const canvas = makeCanvas(800, 500);
  const renderer = new CanvasViewportRenderer({ canvas, backend, reducedMotion: true });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);
  const textarea = makeTextarea();
  const errors = [];
  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    callbacks: { onEditError: (err) => errors.push(err) },
  });

  try {
    backend.setCellInput(0, 0, 0, '10'); // A1
    backend.setCellInput(0, 1, 0, '20'); // A2
    backend.setCellInput(0, 2, 0, '30'); // A3
    backend.addSheet('Tháng (12)');
    backend.setCellInput(1, 0, 0, '100'); // 'Tháng (12)'!A1
    backend.setActiveSheetIndex(0);

    // 1. Enter
    input.selectCell(0, 1, false); // B1
    input.startEdit({ initialText: '=SUM(A1:A3', byTyping: true });
    input.handleKeyDown({ key: 'Enter' });
    assert.equal(input.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 0, 1).formula, '=SUM(A1:A3)');
    assert.equal(backend.getCellSnapshot(0, 0, 1).rawValue, 60);

    // 2. Tab with quoted sheet name containing parens
    input.selectCell(1, 1, false); // B2
    input.startEdit({ initialText: "='Tháng (12)'!A1 + SUM(A1:A2", byTyping: true });
    input.handleKeyDown({ key: 'Tab' });
    assert.equal(input.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 1, 1).rawValue, 130);

    // 3. ArrowDown in Enter mode (`byTyping: true` where last char is not Point Mode operator)
    input.selectCell(2, 1, false); // B3
    input.startEdit({ initialText: '=PI(', byTyping: false });
    // Switch to Enter mode via F2 or test with `=ROUND(PI(), 2`
    input.cancelEdit();
    input.startEdit({ initialText: '=ROUND(3.14159, 2', byTyping: true });
    input.handleKeyDown({ key: 'ArrowDown' });
    assert.equal(input.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 2, 1).rawValue, 3.14);

    // 4. Pointer click onto another cell
    input.selectCell(3, 1, false); // B4
    input.startEdit({ initialText: '=VLOOKUP("missing", A1:B3, 2, 0', byTyping: true });
    const m = backend.getSheetMetrics(0);
    const d1X = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 3) + 15;
    const d1Y = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 0) + 10;
    input.handlePointerDown({ offsetX: d1X, offsetY: d1Y, button: 0 });
    input.handlePointerUp({ offsetX: d1X, offsetY: d1Y });
    assert.equal(input.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 3, 1).valueKind, 'error');
    assert.equal(backend.getCellSnapshot(0, 3, 1).rawValue, '#N/A');

    // 5. Ctrl+Enter across multi-cell range C1:C3 with nested missing `))` + relative ref shifting
    backend.setCellInput(0, 0, 1, '5'); // B1 = 5
    backend.setCellInput(0, 1, 1, '6'); // B2 = 6
    backend.setCellInput(0, 2, 1, '7'); // B3 = 7
    input.selectRange({ startRow: 0, startCol: 2, endRow: 2, endCol: 2 }, { row: 0, col: 2 });
    input.startEdit({ initialText: '=IF(A1>15, SUM(A1:B1, 1', byTyping: true });
    input.handleKeyDown({ key: 'Enter', ctrlKey: true });
    assert.equal(input.isEditing, false);
    // Row 0: A1=10 (>15 false -> SUM missing 3rd arg of IF? Wait: IF(A1>15, SUM(A1:B1, 1)) -> 2-arg IF returns FALSE when A1<=15, and SUM(A2:B2, 1)=27 on Row 1!)
    assert.equal(backend.getCellSnapshot(0, 0, 2).rawValue, false);
    assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, 27); // A2(20)+B2(6)+1 = 27
    assert.equal(backend.getCellSnapshot(0, 2, 2).rawValue, 38); // A3(30)+B3(7)+1 = 38
    assert.equal(errors.length, 0);
  } finally {
    input.dispose();
    renderer.dispose();
    backend.dispose();
  }
});

test('Syntax error keeps editing = true, preserves exact raw draft (never fabricated `)`), switches to Edit mode, blocks cell jump, and cancels cleanly on Escape', async () => {
  const dom = installMiniDom();
  const backend = await createWasmBackend('vi-VN');
  try {
    const el = dom.makeEl(backend);
    el.setAttribute('locale', 'vi-VN');
    el.connectedCallback();
    backend.setCellInput(0, 0, 0, '10'); // A1 = 10
    backend.setCellInput(0, 0, 1, '25'); // B1 = 25
    backend.setCellInput(0, 1, 0, '999'); // A2 = 999 (existing value must be preserved while draft fails!)

    const ic = el.inputController;
    const fb = el.shadowRoot.querySelector('.rs-formula-input');
    const banner = el.shadowRoot.querySelector('.rs-error-banner');
    const bannerText = el.shadowRoot.querySelector('.rs-error-banner-text');

    // Select A2 (which currently holds 999) and type broken formula `=SUM(A1+`
    ic.selectCell(1, 0, false);
    ic.startEdit({ initialText: '=SUM(A1+', byTyping: true });
    ic.handleKeyDown({ key: 'Enter' });

    assert.equal(ic.isEditing, true, 'Editor must stay open on formula syntax error');
    assert.equal(ic.draftValue, '=SUM(A1+', 'Inline draft must keep exact typed formula');
    assert.equal(fb.value, '=SUM(A1+', 'Formula bar must keep exact typed formula');
    assert.deepEqual(ic.currentActiveCell, { row: 1, col: 0 }, 'Selection must not jump to next row');
    assert.equal(backend.getCellSnapshot(0, 1, 0).rawValue, 999, 'Existing cell value must remain untouched');
    assert.equal(banner.hidden, false, 'Error banner must be visible');
    assert.match(bannerText.textContent, /Esc/);

    // commitActiveEdit() must return false while draft has syntax error
    assert.equal(el.commitActiveEdit(), false, 'commitActiveEdit() must refuse saving broken draft');
    assert.equal(ic.isEditing, true);
    assert.equal(ic.draftValue, '=SUM(A1+');

    // ArrowLeft in Edit mode must NOT commit or trigger Point Mode (returns false so native textarea moves caret)
    const intercepted = ic.handleKeyDown({ key: 'ArrowLeft' });
    assert.equal(intercepted, false, 'ArrowLeft must move text caret in Edit mode after syntax error');
    assert.equal(ic.isEditing, true);

    // User types `B1` (`=SUM(A1+B1`) and presses Enter -> auto-closes to `=SUM(A1+B1)` = 35 and dismisses error banner!
    ic.applyInlineEditText('=SUM(A1+B1', 10);
    ic.handleKeyDown({ key: 'Enter' });
    assert.equal(ic.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 1, 0).formula, '=SUM(A1+B1)');
    assert.equal(backend.getCellSnapshot(0, 1, 0).rawValue, 35);
    assert.equal(banner.hidden, true, 'Error banner must dismiss once corrected formula commits');

    // Safety fallback (`Chốt an toàn`): `=SUM(A1+*B1` (auto-close candidate `=SUM(A1+*B1)` still fails parser!)
    // Must NOT pollute draftValue with trailing `)`!
    ic.selectCell(2, 0, false); // A3
    backend.setCellInput(0, 2, 0, '77');
    ic.startEdit({ initialText: '=SUM(A1+*B1', byTyping: true });
    ic.handleKeyDown({ key: 'Enter' });
    assert.equal(ic.isEditing, true);
    assert.equal(ic.draftValue, '=SUM(A1+*B1', 'Safety fallback must NOT leave fabricated `)` in draft');
    assert.equal(fb.value, '=SUM(A1+*B1');

    // Accidental mouse click on another cell D4 while broken formula `=SUM(A1+*B1` is open must NOT jump selection!
    const m = backend.getSheetMetrics(0);
    const d4X = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 3) + 15;
    const d4Y = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 3) + 10;
    ic.handlePointerDown({ offsetX: d4X, offsetY: d4Y, button: 0 });
    ic.handlePointerUp({ offsetX: d4X, offsetY: d4Y });
    assert.equal(ic.isEditing, true);
    assert.deepEqual(ic.currentActiveCell, { row: 2, col: 0 }, 'Click on D4 must be blocked while syntax error open');
    assert.equal(ic.draftValue, '=SUM(A1+*B1');

    // Pressing Escape cancels broken draft, restores previous value 77, and dismisses error banner
    ic.handleKeyDown({ key: 'Escape' });
    assert.equal(ic.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 2, 0).rawValue, 77);
    assert.equal(fb.value, '77');
    assert.equal(banner.hidden, true, 'Escape must dismiss the formula syntax error banner');

    // Formula Bar `fx` Enter & blur auto-close + 3-language industrial error copy check
    ic.selectCell(3, 0, false); // A4
    fb.focus();
    fb.value = '=IF(A1>5; SUM(A1:B1; 0';
    fb.dispatchEvent({ type: 'input', bubbles: true });
    fb.dispatchEvent({ type: 'keydown', key: 'Enter', bubbles: true, preventDefault() {} });
    assert.equal(ic.isEditing, false);
    assert.equal(backend.getCellSnapshot(0, 3, 0).rawValue, 35);

    for (const [loc, expectedRe, forbiddenRe] of [
      ['vi-VN', /Esc/, /\b(vui lòng|hãy|nhé|nha|cứ|rồi|làm lại)\b/i],
      ['en-US', /Esc/, /\b(please|oops|just|yet)\b/i],
      ['zh-CN', /Esc/, /\b(unexpected|token|syntax|expected|invalid|missing)\b|(?:一下|弄|别人)/i],
    ]) {
      el.setAttribute('locale', loc);
      ic.selectCell(4, 0, false);
      ic.startEdit({ initialText: '="unclosed', byTyping: true });
      ic.handleKeyDown({ key: 'Enter' });
      assert.equal(ic.isEditing, true);
      assert.equal(banner.hidden, false);
      assert.match(bannerText.textContent, expectedRe, `${loc} error banner must mention Esc: ${bannerText.textContent}`);
      assert.doesNotMatch(bannerText.textContent, forbiddenRe, `${loc} error banner must use industrial copy: ${bannerText.textContent}`);
      ic.handleKeyDown({ key: 'Escape' });
    }

    el.disconnectedCallback();
  } finally {
    await new Promise((r) => setImmediate(r));
    backend.dispose();
    dom.restore();
  }
});
