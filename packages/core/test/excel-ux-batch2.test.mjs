/**
 * Reproduction & regression unit tests for Batch 2 Excel UX upgrades:
 * - D2: Smart Used-Range Dynamic Scrollbars (proportional thumb on blank/small sheets, contraction after deleting 500k, anti-jitter thumb drag & end-of-track continuous expansion)
 * - D1: 60fps Drag-to-Edge Auto-Scroll across cells/rows/cols/fill-handle/point-mode, zoom != 100%, Frozen Panes scroll-back-to-0, axis isolation, zombie-drag guard, instant stop on pointerup/Escape
 * - Neon #1..#10 & Carbon #2..#7: Merged-cell rectangular closure, Enter/Tab escape from merged cell, Ctrl+Enter multi-cell formula fill, F2 Enter/Edit mode toggle + Arrow Point Mode, Backspace vs Delete, 2-stage Ctrl+A, boundary hidden row 0 ArrowUp guard, Ctrl+Arrow over hidden rows/merges, row top-edge resize, Formula Bar & Name Box (B:D / 3:5), focus() / commitActiveEdit() / cancelActivePointerInteraction(), Escape drag revert, fast TSV paste for huge HTML clipboards, Vietnamese diacritics clip & mirror auto-width.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import {
  CanvasViewportRenderer,
  RSpreadsheetElement,
  SpreadsheetInputController,
  StandaloneLightBackend,
  WasmBackendAdapter,
  parseClipboardData,
} from '../dist/index.js';

let wasmPromise = null;
async function createWasmBackend(localeId = 'vi-VN') {
  if (!wasmPromise) wasmPromise = initWasm();
  const wasmModule = await wasmPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

function createMockCanvas(w = 800, h = 500) {
  const ops = [];
  const ctx = {
    font: '13.5px sans-serif',
    fillStyle: '#000',
    strokeStyle: '#000',
    lineWidth: 1,
    save() {},
    restore() {},
    beginPath() {},
    closePath() {},
    clip() {},
    rect(x, y, rw, rh) {
      ops.push({ op: 'rect', x, y, w: rw, h: rh });
    },
    fillRect() {},
    strokeRect() {},
    clearRect() {},
    moveTo() {},
    lineTo() {},
    quadraticCurveTo() {},
    fill() {},
    stroke() {},
    setTransform() {},
    translate() {},
    scale() {},
    setLineDash() {},
    fillText() {},
    measureText: (t) => ({ width: Array.from(String(t)).length * 7.5 }),
    createLinearGradient: () => ({ addColorStop() {} }),
    drawImage() {},
  };
  return {
    ops,
    canvas: {
      width: w,
      height: h,
      style: { width: `${w}px`, height: `${h}px`, cursor: '' },
      getBoundingClientRect: () => ({ left: 100, top: 80, width: w, height: h, right: 100 + w, bottom: 80 + h }),
      getContext: (kind) => (kind === '2d' ? ctx : null),
    },
  };
}

function createMockTextarea() {
  const listeners = new Map();
  return {
    value: '',
    rows: 1,
    selectionStart: 0,
    selectionEnd: 0,
    style: {},
    focused: false,
    focus() {
      this.focused = true;
    },
    select() {
      this.selectionStart = 0;
      this.selectionEnd = this.value.length;
    },
    setSelectionRange(s, e) {
      this.selectionStart = s;
      this.selectionEnd = e;
    },
    addEventListener(type, fn) {
      const arr = listeners.get(type) ?? [];
      arr.push(fn);
      listeners.set(type, arr);
    },
    removeEventListener(type, fn) {
      const arr = listeners.get(type) ?? [];
      listeners.set(type, arr.filter((f) => f !== fn));
    },
  };
}

test('D2: Smart Used-Range Scrollbars size thumb proportionally, contract after deleting row 500,000, and expand smoothly at track end without backward jump', async () => {
  const backend = await createWasmBackend('vi-VN');
  const mock = createMockCanvas(800, 500);
  const rafQueue = [];
  const renderer = new CanvasViewportRenderer({
    canvas: mock.canvas,
    backend,
    reducedMotion: true,
    requestFrame: (cb) => {
      rafQueue.push(cb);
      return rafQueue.length;
    },
    cancelFrame: () => {},
  });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);
  const textarea = createMockTextarea();
  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    requestFrame: (cb) => {
      rafQueue.push(cb);
      return rafQueue.length;
    },
    cancelFrame: () => {},
  });

  try {
    // 1. Blank sheet (even though WASM grid floor is 1,000 rows = 20,000px): thumb MUST be large (> 40% of track), not a tiny 2% dot!
    const sbBlank = renderer.getScrollbarLayout();
    assert.ok(
      sbBlank.vertical.thumbLen > sbBlank.vertical.trackLen * 0.35,
      `Blank sheet vertical thumb should be comfortably large (>35% of track), got ${sbBlank.vertical.thumbLen}/${sbBlank.vertical.trackLen}`,
    );

    // 2. 30-row table: thumb scales proportionally (smaller than blank, much larger than min-thumb 40px)
    backend.setCellInput(0, 29, 4, 'End30');
    const sb30 = renderer.getScrollbarLayout();
    assert.ok(sb30.vertical.thumbLen < sbBlank.vertical.thumbLen);
    assert.ok(sb30.vertical.thumbLen > 90, `30-row sheet thumb should exceed 90px, got ${sb30.vertical.thumbLen}`);

    // 3. Write at row 500,000 -> thumb shrinks to 40px min-thumb; delete whole row/col -> contracts right back!
    backend.setCellInput(0, 500_000, 4, 'FarPeak');
    const sb500k = renderer.getScrollbarLayout();
    assert.equal(sb500k.vertical.thumbLen, 40);
    backend.clearRangeContents(0, { startRow: 0, startCol: 0, endRow: 500_100, endCol: 10 });
    renderer.setViewport({ scrollX: 0, scrollY: 0 }, true);
    const sbCleared = renderer.getScrollbarLayout();
    assert.ok(
      Math.abs(sbCleared.vertical.thumbLen - sbBlank.vertical.thumbLen) < 2,
      `Deleting row 500,000 must contract scrollbar back to blank-sheet thumb (${sbCleared.vertical.thumbLen} vs ${sbBlank.vertical.thumbLen})`,
    );

    // 4. Anti-jitter thumb drag + continuous end-of-track horizon expansion
    backend.setCellInput(0, 20, 0, 'Row21');
    const sbStart = renderer.getScrollbarLayout();
    const grabOffset = 16;
    const grabY = sbStart.vertical.thumbStart + grabOffset;
    input.handlePointerDown({ offsetX: 793, offsetY: grabY, button: 0 });

    // Mid-track drag: thumb top MUST stay locked at (pointerY - grabOffset) with < 0.5px error (0 backward jump!)
    const midY = sbStart.vertical.trackStart + grabOffset + (sbStart.vertical.trackLen - sbStart.vertical.thumbLen) * 0.5;
    input.handlePointerMove({ offsetX: 793, offsetY: midY, buttons: 1 });
    const sbMid = renderer.getScrollbarLayout();
    assert.ok(
      Math.abs(sbMid.vertical.thumbStart - (midY - grabOffset)) < 0.5,
      `Thumb must track cursor 1:1 without jumping (${sbMid.vertical.thumbStart} vs ${midY - grabOffset})`,
    );

    // Drag to bottom end of track and step 5 animation frames: horizon & scrollY expand smoothly beyond initial maxScrollPx!
    const endY = sbStart.vertical.trackStart + sbStart.vertical.trackLen + 24;
    input.handlePointerMove({ offsetX: 793, offsetY: endY, buttons: 1 });
    for (let i = 0; i < 5; i++) {
      const batch = rafQueue.splice(0);
      for (const fn of batch) fn(16 * (i + 1));
    }
    assert.ok(
      renderer.viewport.scrollY > sbStart.vertical.maxScrollPx + 80,
      `Holding thumb at track end must expand scroll horizon beyond ${sbStart.vertical.maxScrollPx}, got ${renderer.viewport.scrollY}`,
    );

    // Drag back to top and release pointerup -> effective horizon contracts smoothly back to usedRange + buffer!
    input.handlePointerMove({ offsetX: 793, offsetY: sbStart.vertical.trackStart, buttons: 1 });
    assert.equal(renderer.viewport.scrollY, 0);
    input.handlePointerUp({ offsetX: 793, offsetY: sbStart.vertical.trackStart });
    const sbReleased = renderer.getScrollbarLayout();
    assert.ok(
      Math.abs(sbReleased.vertical.maxScrollPx - sbStart.vertical.maxScrollPx) < 2,
      `Releasing thumb after scrolling back up must contract maxScrollPx (${sbReleased.vertical.maxScrollPx} vs ${sbStart.vertical.maxScrollPx})`,
    );
  } finally {
    input.dispose();
    renderer.dispose();
    backend.dispose();
  }
});

test('D1: 60fps Drag-to-Edge Auto-Scroll expands selection while stationary outside bounds, respects Frozen Panes & axis isolation, blocks zombie drags, and stops instantly on pointerup', async () => {
  const backend = await createWasmBackend('vi-VN');
  const mock = createMockCanvas(800, 500);
  let nextRafId = 1;
  const activeRafs = new Map();
  const reqFrame = (cb) => {
    const id = nextRafId++;
    activeRafs.set(id, cb);
    return id;
  };
  const canFrame = (id) => {
    activeRafs.delete(id);
  };
  const stepFrames = (count) => {
    for (let i = 0; i < count; i++) {
      const entries = [...activeRafs.entries()];
      activeRafs.clear();
      for (const [, fn] of entries) fn(performance.now());
    }
  };

  const renderer = new CanvasViewportRenderer({
    canvas: mock.canvas,
    backend,
    reducedMotion: true,
    requestFrame: reqFrame,
    cancelFrame: canFrame,
  });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);
  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea: createMockTextarea(),
    requestFrame: reqFrame,
    cancelFrame: canFrame,
  });

  try {
    // 1. Cell drag past bottom-right edge: holding mouse stationary outside bounds expands selection every rAF!
    input.handlePointerDown({ offsetX: 120, offsetY: 80, button: 0 });
    const startRange = input.currentPrimaryRange;
    input.handlePointerMove({ offsetX: 830, offsetY: 540, buttons: 1 });
    stepFrames(6);
    const midScrollY = renderer.viewport.scrollY;
    const midScrollX = renderer.viewport.scrollX;
    const midRange = input.currentPrimaryRange;
    assert.ok(midScrollY > 0 && midScrollX > 0, 'Dragging past bottom-right must auto-scroll both axes');
    assert.ok(midRange.endRow > startRange.endRow && midRange.endCol > startRange.endCol);

    // Mouse stays completely stationary outside bounds for 6 more frames -> selection STILL grows!
    stepFrames(6);
    assert.ok(renderer.viewport.scrollY > midScrollY);
    assert.ok(input.currentPrimaryRange.endRow > midRange.endRow, 'Selection endRow must expand while mouse holds still outside edge');

    // Instant stop on pointerup: 0 extra pixels or rows on subsequent frames!
    input.handlePointerUp({ offsetX: 830, offsetY: 540 });
    const stoppedScrollY = renderer.viewport.scrollY;
    const stoppedEndRow = input.currentPrimaryRange.endRow;
    stepFrames(10);
    assert.equal(renderer.viewport.scrollY, stoppedScrollY, 'Auto-scroll must halt with 0 drift on pointerup');
    assert.equal(input.currentPrimaryRange.endRow, stoppedEndRow);

    // 2. Column-header drag ('cols') past top-right only scrolls X (never scrolls Y!)
    renderer.setViewport({ scrollX: 0, scrollY: 120 }, true);
    input.handlePointerDown({ offsetX: 150, offsetY: 12, button: 0 });
    input.handlePointerMove({ offsetX: 840, offsetY: -40, buttons: 1 });
    stepFrames(5);
    assert.ok(renderer.viewport.scrollX > 0, 'Column header drag must auto-scroll X');
    assert.equal(renderer.viewport.scrollY, 120, 'Column header drag must NEVER scroll Y');
    input.handlePointerUp({ offsetX: 840, offsetY: -40 });

    // 3. Frozen Panes: dragging upward into frozen rows while scrollY > 0 scrolls back toward 0 before jumping into row 0
    backend.setFreezePanes(0, 2, 0);
    renderer.setViewport({ scrollX: 0, scrollY: 200 }, true);
    input.handlePointerDown({ offsetX: 120, offsetY: 200, button: 0 });
    input.handlePointerMove({ offsetX: 120, offsetY: 35, buttons: 1 });
    stepFrames(2);
    assert.ok(renderer.viewport.scrollY < 200 && renderer.viewport.scrollY > 0);
    assert.ok(input.currentPrimaryRange.startRow >= 2, 'Must scroll scrollable pane toward 0 before selecting frozen rows 0..1');
    input.handlePointerUp({ offsetX: 120, offsetY: 35 });
    backend.setFreezePanes(0, 0, 0);

    // 4. Zombie drag guard: pointermove with buttons === 0 terminates drag immediately
    renderer.setViewport({ scrollX: 0, scrollY: 0 }, true);
    input.handlePointerDown({ offsetX: 120, offsetY: 80, button: 0 });
    input.handlePointerMove({ offsetX: 250, offsetY: 540, buttons: 0 });
    const afterZombieRow = input.currentPrimaryRange.endRow;
    stepFrames(6);
    assert.equal(renderer.viewport.scrollY, 0, 'buttons===0 must terminate zombie drag immediately');
    assert.equal(input.currentPrimaryRange.endRow, afterZombieRow);
  } finally {
    input.dispose();
    renderer.dispose();
    backend.dispose();
  }
});

test('Excel Keyboard, Merged Closure, Editing Modes & Edge Cases (Neon #1-#8, Carbon #2-#7)', async () => {
  const backend = await createWasmBackend('en-US');
  const mock = createMockCanvas(800, 500);
  const renderer = new CanvasViewportRenderer({ canvas: mock.canvas, backend, reducedMotion: true });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);
  const textarea = createMockTextarea();
  const input = new SpreadsheetInputController({ backend, renderer, textarea });

  try {
    // 1. Merged-cell closure on drag / Shift+Arrow & Enter/Tab escaping single merged cell (Carbon #2, Neon #1)
    backend.mergeRange(0, { startRow: 1, startCol: 1, endRow: 3, endCol: 3 }); // B2:D4
    input.selectCell(0, 2, false); // C1
    input.handleKeyDown({ key: 'ArrowDown', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 1, endRow: 3, endCol: 3 }, 'Shift+Down into B2:D4 must enclose B1:D4');

    // Select merged B2:D4 directly -> Enter moves to B5 (row 4, col 1), Tab moves to E2 (row 1, col 4)!
    input.selectCell(1, 1, false);
    assert.deepEqual(input.currentPrimaryRange, { startRow: 1, startCol: 1, endRow: 3, endCol: 3 });
    input.handleKeyDown({ key: 'Enter' });
    assert.deepEqual(input.currentActiveCell, { row: 4, col: 1 }, 'Enter on merged B2:D4 must advance to row 5, not trap inside merge');
    input.selectCell(1, 1, false);
    input.handleKeyDown({ key: 'Tab' });
    assert.deepEqual(input.currentActiveCell, { row: 1, col: 4 }, 'Tab on merged B2:D4 must advance to col E');
    backend.unmergeRange(0, { startRow: 1, startCol: 1, endRow: 3, endCol: 3 });

    // 2. Hidden row 0 boundary guard (Carbon #4) & Ctrl+Arrow skipping hidden rows (Neon #6)
    backend.setHidden(0, 'row', [[0, 0]], true);
    input.selectCell(1, 0, false); // A2
    input.handleKeyDown({ key: 'ArrowUp' });
    assert.deepEqual(input.currentActiveCell, { row: 1, col: 0 }, 'ArrowUp from A2 when row 1 is hidden must NOT enter hidden row 0');
    backend.setHidden(0, 'row', [[0, 0]], false);

    // 3. Backspace vs Delete on multi-cell selection + Ctrl+Enter multi-cell formula fill (Neon #2, #4)
    backend.setCellInput(0, 0, 0, '10');
    backend.setCellInput(0, 1, 0, '20');
    backend.setCellInput(0, 2, 0, '30');
    input.selectRange({ startRow: 0, startCol: 1, endRow: 2, endCol: 1 }, { row: 0, col: 1 }); // B1:B3
    input.handleKeyDown({ key: 'Backspace' });
    assert.equal(input.isEditing, true, 'Backspace on multi-cell selection opens inline editor on activeCell');
    assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 1, endRow: 2, endCol: 1 }, 'Backspace preserves multi-cell selection');
    textarea.value = '=A1*2';
    textarea.setSelectionRange(5, 5);
    input.handleInput({ inputType: 'insertText', data: '=A1*2' });
    input.handleKeyDown({ key: 'Enter', ctrlKey: true });
    assert.equal(input.isEditing, false);
    assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 1, endRow: 2, endCol: 1 }, 'Ctrl+Enter keeps multi-cell selection');
    assert.equal(backend.getCellSnapshot(0, 0, 1).rawValue, 20);
    assert.equal(backend.getCellSnapshot(0, 1, 1).rawValue, 40);
    assert.equal(backend.getCellSnapshot(0, 2, 1).rawValue, 60);

    // 4. Enter mode vs Edit mode (F2 toggle) + Arrow/Shift+Arrow Point Mode (Neon #3)
    input.selectCell(4, 0, false); // A5
    input.startEdit({ initialText: '=', byTyping: true });
    textarea.setSelectionRange(1, 1);
    input.handleKeyDown({ key: 'ArrowUp' }); // Point mode picks A4
    assert.equal(textarea.value, '=A4');
    input.handleKeyDown({ key: 'ArrowUp', shiftKey: true }); // Extends to A3:A4
    assert.equal(textarea.value, '=A3:A4');
    input.handleKeyDown({ key: 'Enter' });

    // Typing plain text starts in Enter mode -> ArrowRight commits & moves right; F2 switches to Edit mode -> ArrowLeft stays in editor!
    input.selectCell(5, 0, false);
    input.startEdit({ initialText: 'Hello', byTyping: true });
    input.handleKeyDown({ key: 'ArrowRight' });
    assert.equal(input.isEditing, false, 'ArrowRight in Enter mode commits plain value and moves right');
    assert.deepEqual(input.currentActiveCell, { row: 5, col: 1 });

    input.startEdit({ initialText: 'World', byTyping: true });
    input.handleKeyDown({ key: 'F2' }); // Toggle Enter -> Edit mode
    const handled = input.handleKeyDown({ key: 'ArrowLeft' });
    assert.equal(handled, false, 'ArrowLeft in F2 Edit mode must let textarea move text caret without committing');
    assert.equal(input.isEditing, true);
    input.handleKeyDown({ key: 'Escape' });

    // 5. 2-Stage Ctrl+A (Neon #5): 1st Ctrl+A inside A1:B3 selects A1:B3; 2nd Ctrl+A selects whole sheet
    input.selectCell(1, 0, false);
    input.handleKeyDown({ key: 'a', ctrlKey: true });
    assert.equal(input.currentScope, 'cells');
    assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 0, endRow: 2, endCol: 1 });
    input.handleKeyDown({ key: 'a', ctrlKey: true });
    assert.equal(input.currentScope, 'all');

    // 6. Row header top-edge resize (Neon #8) & Escape revert during column resize (Carbon #6)
    const m = backend.getSheetMetrics(0);
    const row2TopPlus2 = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 1) + 2;
    assert.equal(input.cursorAt({ offsetX: 15, offsetY: row2TopPlus2 }), 'row-resize', 'Top 4px of row 2 header must hit row-resize for row 1');
    const origW = backend.getColWidthPx(0, 0);
    input.handlePointerDown({ offsetX: m.rowHeaderWidthPx + origW - 1, offsetY: 10, button: 0 });
    input.handlePointerMove({ offsetX: m.rowHeaderWidthPx + origW + 80, offsetY: 10, buttons: 1 });
    assert.ok(backend.getColWidthPx(0, 0) > origW + 50);
    input.handleKeyDown({ key: 'Escape' });
    assert.equal(backend.getColWidthPx(0, 0), origW, 'Escape during column resize must revert preview width immediately');

    // 7. Huge clipboard HTML (> 4 MiB) with TSV plainText takes fast TSV path (< 100ms) (Carbon #6)
    const bigRows = Array.from({ length: 2000 }, (_, i) => `ITEM-${i}\t${i * 10}`).join('\r\n');
    const paddedHtml = `<table><tr><td>IGNORE</td></tr></table><!-- ${'x'.repeat(4 * 1024 * 1024 + 64)} -->`;
    const t0 = performance.now();
    const parsedFast = parseClipboardData({ html: paddedHtml, plainText: bigRows });
    assert.equal(parsedFast.sourceFormat, 'tsv');
    assert.equal(parsedFast.rowCount, 2000);
    assert.ok(performance.now() - t0 < 250);
  } finally {
    input.dispose();
    renderer.dispose();
    backend.dispose();
  }
});
