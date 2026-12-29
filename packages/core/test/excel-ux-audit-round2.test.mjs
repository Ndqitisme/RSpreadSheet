/**
 * Stage 2 Audit Regression Tests for @ux-audit-carbon (#24) & @ux-audit-neon (#23):
 * - #24-1: Shift+Arrow & Shift+Click across merged cells contract cleanly back to immutable origin (C5 / E3)
 * - #24-2: StandaloneLightBackend sparse O(occupied) Clear Formats across 500,000+ rows (<50ms) + accounting negative/Euro/Pound
 * - #24-3: 20px default Excel row with 11pt Vietnamese stacked diacritics skips clip when fitting and preserves 20px vertical headroom when overflowing
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { initWasm } from '@rspreadsheet/wasm';
import {
  CanvasViewportRenderer,
  SpreadsheetInputController,
  StandaloneLightBackend,
  WasmBackendAdapter,
} from '../dist/index.js';

let wasmPromise = null;
async function createWasmBackend(localeId = 'en-US') {
  if (!wasmPromise) wasmPromise = initWasm();
  const wasmModule = await wasmPromise;
  const backend = new WasmBackendAdapter({ localeId, wasmModule });
  await backend.init();
  return backend;
}

function makeCanvas(w = 600, h = 240, onRect) {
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
    rect(x, y, rw, rh) {
      onRect?.({ x, y, w: rw, h: rh });
    },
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

test('Carbon #24-1: Shift+Arrow, Shift+Click, and drag across merged B2:D4 contract cleanly back to immutable origin C5 / E3', async () => {
  const backend = await createWasmBackend('en-US');
  const canvas = makeCanvas(800, 500);
  const renderer = new CanvasViewportRenderer({ canvas, backend, reducedMotion: true });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);
  const textarea = {
    value: '',
    selectionStart: 0,
    selectionEnd: 0,
    style: {},
    setAttribute() {},
    setSelectionRange(a, b) {
      this.selectionStart = a;
      this.selectionEnd = b;
    },
    focus() {},
    addEventListener() {},
    removeEventListener() {},
  };
  const input = new SpreadsheetInputController({ backend, renderer, textarea });

  try {
    backend.mergeRange(0, { startRow: 1, startCol: 1, endRow: 3, endCol: 3 }); // B2:D4

    // Vertical: C5 -> Shift+Up -> B2:D5 -> Shift+Down -> C5 (row 4, col 2)
    input.selectCell(4, 2, false);
    input.handleKeyDown({ key: 'ArrowUp', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 1, startCol: 1, endRow: 4, endCol: 3 });
    input.handleKeyDown({ key: 'ArrowDown', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 4, startCol: 2, endRow: 4, endCol: 2 });

    // Vertical overshoot past merge: C5 -> Shift+Up (B2:D5) -> Shift+Up (B1:D5) -> Shift+Down (B2:D5) -> Shift+Down (C5)
    input.handleKeyDown({ key: 'ArrowUp', shiftKey: true });
    input.handleKeyDown({ key: 'ArrowUp', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 1, endRow: 4, endCol: 3 });
    input.handleKeyDown({ key: 'ArrowDown', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 1, startCol: 1, endRow: 4, endCol: 3 });
    input.handleKeyDown({ key: 'ArrowDown', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 4, startCol: 2, endRow: 4, endCol: 2 });

    // Horizontal: E3 -> Shift+Left -> B2:E4 -> Shift+Right -> E3 (row 2, col 4)
    input.selectCell(2, 4, false);
    input.handleKeyDown({ key: 'ArrowLeft', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 1, startCol: 1, endRow: 3, endCol: 4 });
    input.handleKeyDown({ key: 'ArrowRight', shiftKey: true });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 2, startCol: 4, endRow: 2, endCol: 4 });

    // Shift+Click onto B2:D4 then Shift+Click back onto C5
    input.selectCell(4, 2, false);
    const m = backend.getSheetMetrics(0);
    const c3X = m.rowHeaderWidthPx + backend.getColOffsetPx(0, 2) + 10;
    const c3Y = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 2) + 10;
    const c5Y = m.colHeaderHeightPx + backend.getRowOffsetPx(0, 4) + 10;
    input.handlePointerDown({ offsetX: c3X, offsetY: c3Y, button: 0, shiftKey: true });
    input.handlePointerUp({ offsetX: c3X, offsetY: c3Y });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 1, startCol: 1, endRow: 4, endCol: 3 });
    input.handlePointerDown({ offsetX: c3X, offsetY: c5Y, button: 0, shiftKey: true });
    input.handlePointerUp({ offsetX: c3X, offsetY: c5Y });
    assert.deepEqual(input.currentPrimaryRange, { startRow: 4, startCol: 2, endRow: 4, endCol: 2 });
  } finally {
    input.dispose();
    renderer.dispose();
    backend.dispose();
  }
});

test('Carbon #24-2 & #24-3: StandaloneLightBackend sparse Clear Formats after row 500,000 (<50ms), accounting negative/Euro/Pound, and 20px row Vietnamese diacritic headroom', () => {
  const light = new StandaloneLightBackend({ localeId: 'en-US' });
  light.setCellInput(0, 500_000, 0, '-1234.5');
  light.setRangeStyle(
    0,
    { startRow: 500_000, startCol: 0, endRow: 500_000, endCol: 0 },
    { bold: true, numberFormatCode: '"€"#,##0.0;[Red]("€"#,##0.0)' },
  );
  assert.equal(light.getCellSnapshot(0, 500_000, 0).displayText, '(€1,234.5)');

  light.setCellInput(0, 2, 1, '-89.25');
  light.setRangeStyle(0, { startRow: 2, startCol: 1, endRow: 2, endCol: 1 }, { numberFormatCode: '"£"#,##0.00;-"£"#,##0.00' });
  assert.equal(light.getCellSnapshot(0, 2, 1).displayText, '-£89.25');

  const t0 = performance.now();
  light.setRangeStyle(
    0,
    { startRow: 0, startCol: 0, endRow: 500_010, endCol: 25 },
    {
      fontFamily: null,
      fontSizePt: 11,
      bold: false,
      italic: false,
      underline: false,
      strike: false,
      fgColor: null,
      bgColor: null,
      hAlign: 'general',
      vAlign: 'middle',
      wrap: false,
      indent: 0,
      numberFormat: 'general',
      numberFormatCode: 'General',
      checkbox: false,
      borders: { top: null, right: null, bottom: null, left: null },
    },
  );
  assert.ok(performance.now() - t0 < 50, 'Sparse Clear Formats across 13M cells on StandaloneLightBackend must finish < 50ms');
  assert.equal(light.getCellSnapshot(0, 500_000, 0).displayText, '-1234.5');

  // 20px row with 11pt (14.67px) Vietnamese stacked diacritics
  const viLight = new StandaloneLightBackend({ localeId: 'vi-VN' });
  viLight.setRowHeight(0, 0, 20);
  viLight.setCellInput(0, 0, 0, 'Ấn tượng');
  viLight.setCellInput(0, 0, 1, 'Ấn tượng chất lượng xuất sắc vượt biên ngang cột');
  const clipRects = [];
  const canvas = makeCanvas(600, 200, (rc) => clipRects.push(rc));
  const r20 = new CanvasViewportRenderer({ canvas, backend: viLight, reducedMotion: true });
  r20.setViewport({ viewportWidth: 600, viewportHeight: 200, dpr: 1, zoom: 1 }, false);
  clipRects.length = 0;
  r20.renderNow();

  const row0Y = viLight.getSheetMetrics(0).colHeaderHeightPx;
  const cellA1Clips = clipRects.filter((rc) => rc.x === 45 && rc.h <= 20);
  assert.equal(cellA1Clips.length, 0, '11pt Vietnamese text fitting inside 20px row A1 must skip ctx.clip()');
  const cellB1Clips = clipRects.filter((rc) => rc.x > 100 && rc.y === row0Y && rc.h === 20);
  assert.equal(cellB1Clips.length, 1, 'Horizontally overflowing 11pt text on 20px row B1 must preserve full 20px vertical headroom');
  r20.dispose();
});
