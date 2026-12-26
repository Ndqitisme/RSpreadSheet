/**
 * @rspreadsheet/core — Comprehensive Unit & Integration Test Suite (`node --test`)
 *
 * Covers:
 * 1. RSF1 Zero-Copy Codec (round-trip, non-zero byteOffset, SharedArrayBuffer, truncated/corrupt/bad-magic/bad-UTF8)
 * 2. Backend Contract (WasmBackendAdapter zero-copy + memory.grow + OLE2 .xls lazy-load + GD5 race guard,
 *    RemoteHostBackendAdapter SharedBuffer, CellInkMap WCAG 2.1 Dark Mode, formulas & #SPILL!)
 * 3. Canvas 4-Viewport 60 FPS Renderer (HiDPI crispLine, 4-pane clips, 6px FrozenEdgeShadow,
 *    SelectionFillUnderContent 4-strip active cutout, 4px MarchingAnts gap underlay, 12-color Peer Presence,
 *    #SPILL! dashed border, Checkbox, Filter, Comment dot, CJK run split, CellDecoratorPlugin isolation)
 * 4. Two-Way Excel Clipboard (HTML + TSV round-trip, merges, styles, leading zeros `0518431563`,
 *    `vi-VN` <-> `en-US` decimal/group conversion, TD3 XSS script/handler stripping)
 * 5. InputController & Vietnamese/CJK IME (inline `<textarea>` mirror coordinates != -9999px,
 *    Telex/VNI compositionstart/update/end 0 lost diacritics / 0 duplicate chars, ReoGrid `ArrowOrigin`
 *    after whole-row/col selection, `ClearSelection`, `F4` `$A$1` lock cycle, multi-range Ctrl+Click, ARIA live)
 * 6. Print Pagination & Vector HTML Generator (Dark Mode bypass -> white paper `#FFFFFF`, `@page`,
 *    `Fit All Columns on One Page`, repeat header rows, whole-cell & merge non-splitting pagination)
 * 7. Full Integration (`RSpreadsheetController` + `PluginRegistry` + `@rspreadsheet/collab` `LanCollabClient`
 *    RSWS v1 sync + GD6 active edit preservation + GD8 live Light/Dark/Light theme switch)
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import {
  DARK_CANVAS_TOKENS,
  LIGHT_CANVAS_TOKENS,
  PEER_PRESENCE_PALETTE,
  cssColorToArgb,
  meetsWcagAA,
  wcagContrastRatio,
} from '@rspreadsheet/theme';
import { PluginRegistry } from '@rspreadsheet/plugin-sdk';
import {
  LanCollabClient,
  RswsFrameType,
  decodeRswsFrame,
  encodeRswsFrame,
} from '@rspreadsheet/collab';

import {
  CellInkMap,
  CanvasViewportRenderer,
  EN_US_MESSAGES,
  OLE2_XLS_MAGIC,
  RSF1_HEADER_BYTES,
  RSF1_MAGIC,
  RSpreadsheetController,
  RemoteHostBackendAdapter,
  Rsf1BorderLineStyle,
  Rsf1CheckboxOverlayFlags,
  Rsf1DataBarOverlayFlags,
  Rsf1DecodeError,
  Rsf1HAlign,
  Rsf1MarchingAntsOverlayFlags,
  Rsf1OverlayKind,
  Rsf1PaneId,
  Rsf1PeerOverlayFlags,
  Rsf1VAlign,
  Rsf1ViewportFlags,
  SpreadsheetInputController,
  StandaloneLightBackend,
  VI_VN_MESSAGES,
  WasmBackendAdapter,
  ZIP_XLSX_MAGIC,
  buildSpreadsheetShadowCss,
  crispLine,
  decodeRsf1Frame,
  detectMachineNumberConflict,
  detectSpreadsheetFormat,
  encodeRsf1Frame,
  escapeTsvField,
  generatePrintDocumentHtml,
  paginateSheetForPrint,
  parseClipboardData,
  parseTsvRows,
  queryFormulaAutocomplete,
  serializeClipboardData,
  shiftFormula,
  splitCjkTextRuns,
  toggleFormulaReferenceLock,
  tryParseLocaleNumber,
} from '../dist/index.js';
import { EngineStub } from './engine-stub.mjs';

/* ============================================================================
 * Mock Helpers (2D Canvas Recorder, Textarea Mirror, RSWS WebSocket Pair)
 * ============================================================================ */

function createRecordingCanvas() {
  const ops = [];
  const ctx = {
    fillStyle: '#000000',
    strokeStyle: '#000000',
    lineWidth: 1,
    globalAlpha: 1,
    font: '12px sans-serif',
    textAlign: 'left',
    textBaseline: 'alphabetic',
    lineCap: 'butt',
    lineJoin: 'miter',
    lineDashOffset: 0,
    save() {
      ops.push({ op: 'save' });
    },
    restore() {
      ops.push({ op: 'restore' });
    },
    beginPath() {
      ops.push({ op: 'beginPath' });
    },
    closePath() {
      ops.push({ op: 'closePath' });
    },
    moveTo(x, y) {
      ops.push({ op: 'moveTo', x, y });
    },
    lineTo(x, y) {
      ops.push({ op: 'lineTo', x, y });
    },
    quadraticCurveTo(cpx, cpy, x, y) {
      ops.push({ op: 'quadraticCurveTo', cpx, cpy, x, y });
    },
    rect(x, y, w, h) {
      ops.push({ op: 'rect', x, y, w, h });
    },
    arc(x, y, radius, startAngle, endAngle) {
      ops.push({ op: 'arc', x, y, radius, startAngle, endAngle });
    },
    clip() {
      ops.push({ op: 'clip' });
    },
    fill() {
      ops.push({ op: 'fill', fillStyle: this.fillStyle });
    },
    stroke() {
      ops.push({
        op: 'stroke',
        strokeStyle: this.strokeStyle,
        lineWidth: this.lineWidth,
        dashOffset: this.lineDashOffset,
      });
    },
    fillRect(x, y, w, h) {
      ops.push({ op: 'fillRect', x, y, w, h, fillStyle: this.fillStyle });
    },
    strokeRect(x, y, w, h) {
      ops.push({
        op: 'strokeRect',
        x,
        y,
        w,
        h,
        strokeStyle: this.strokeStyle,
        lineWidth: this.lineWidth,
        dashOffset: this.lineDashOffset,
      });
    },
    clearRect(x, y, w, h) {
      ops.push({ op: 'clearRect', x, y, w, h });
    },
    setTransform(a, b, c, d, e, f) {
      ops.push({ op: 'setTransform', a, b, c, d, e, f });
    },
    translate(x, y) {
      ops.push({ op: 'translate', x, y });
    },
    scale(x, y) {
      ops.push({ op: 'scale', x, y });
    },
    setLineDash(segments) {
      ops.push({ op: 'setLineDash', segments: [...segments] });
    },
    fillText(text, x, y) {
      ops.push({ op: 'fillText', text, x, y, fillStyle: this.fillStyle, font: this.font });
    },
    measureText(text) {
      return { width: Array.from(text).length * 7 };
    },
    createLinearGradient(x0, y0, x1, y1) {
      const stops = [];
      const grad = {
        kind: 'linear-gradient',
        x0,
        y0,
        x1,
        y1,
        stops,
        addColorStop(offset, color) {
          stops.push({ offset, color });
        },
      };
      ops.push({ op: 'createLinearGradient', x0, y0, x1, y1, stops });
      return grad;
    },
  };

  const canvas = {
    width: 800,
    height: 500,
    style: { width: '800px', height: '500px' },
    getContext(id) {
      return id === '2d' ? ctx : null;
    },
  };

  return { canvas, ctx, ops };
}

function createMockTextarea() {
  const listeners = new Map();
  return {
    value: '',
    selectionStart: 0,
    selectionEnd: 0,
    readOnly: false,
    focused: false,
    style: {},
    focus() {
      this.focused = true;
    },
    setSelectionRange(s, e) {
      this.selectionStart = s;
      this.selectionEnd = e;
    },
    addEventListener(type, fn) {
      if (!listeners.has(type)) listeners.set(type, new Set());
      listeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      listeners.get(type)?.delete(fn);
    },
    dispatch(type, eventObj = {}) {
      for (const fn of listeners.get(type) ?? []) {
        fn(eventObj);
      }
    },
  };
}

/* ============================================================================
 * 1. RSF1 Zero-Copy Codec Tests
 * ============================================================================ */

test('RSF1: round-trips header, 32B CellDrawCmd, BorderSegCmd, OverlayCmd, Vietnamese & CJK UTF-8 strings', () => {
  const encoded = encodeRsf1Frame({
    viewportFlags:
      Rsf1ViewportFlags.ShowFrozenRowShadow |
      Rsf1ViewportFlags.ShowFrozenColShadow |
      Rsf1ViewportFlags.DarkMode,
    paneCount: 4,
    frozenXPx: 164,
    frozenYPx: 58,
    cells: [
      {
        xPx: 44,
        yPx: 28,
        wPx: 120,
        hPx: 30,
        bgArgb: 0xff2b2724,
        fgArgb: 0xffede9e4,
        text: 'Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ',
        style: {
          hAlign: Rsf1HAlign.Center,
          vAlign: Rsf1VAlign.Middle,
          bold: true,
          italic: true,
          underline: true,
          strike: false,
          wrap: true,
          spillGhost: false,
          hasFilterBtn: true,
          hasCommentDot: true,
          indentLevel: 3,
        },
      },
      {
        xPx: 164,
        yPx: 58,
        wPx: 140,
        hPx: 30,
        bgArgb: 0xff2b2724,
        fgArgb: 0xff6eb0f8,
        text: '东莞ALDO 9×12 塑胶袋',
        style: {
          hAlign: Rsf1HAlign.Right,
          vAlign: Rsf1VAlign.Bottom,
          spillGhost: true,
          indentLevel: 0,
        },
      },
    ],
    borders: [
      {
        x1Px: 44,
        y1Px: 58,
        x2Px: 164,
        y2Px: 58,
        colorArgb: 0xff4295f5,
        lineStyle: Rsf1BorderLineStyle.Medium,
        pane: Rsf1PaneId.TopLeft,
        widthPx: 2,
      },
    ],
    overlays: [
      {
        kind: Rsf1OverlayKind.PeerPresence,
        pane: Rsf1PaneId.BottomRight,
        flags: 5 | (1 << 4),
        xPx: 164,
        yPx: 58,
        wPx: 140,
        hPx: 30,
        label: 'Trần Minh Anh',
        aux: 42,
      },
    ],
  });

  // Wrap inside a larger ArrayBuffer at non-zero byteOffset (16) to prove zero-copy subarray accuracy!
  const arena = new Uint8Array(encoded.byteLength + 32);
  arena.fill(0xaa);
  arena.set(encoded, 16);
  const subView = arena.subarray(16, 16 + encoded.byteLength);

  const frame = decodeRsf1Frame(subView, { strictFlags: true, eagerValidate: true });
  assert.equal(frame.header.magic, RSF1_MAGIC);
  assert.equal(frame.header.showFrozenRowShadow, true);
  assert.equal(frame.header.showFrozenColShadow, true);
  assert.equal(frame.header.darkMode, true);
  assert.equal(frame.header.paneCount, 4);
  assert.equal(frame.header.frozenXPx, 164);
  assert.equal(frame.header.frozenYPx, 58);
  assert.equal(frame.header.cellCount, 2);
  assert.equal(frame.header.borderCount, 1);
  assert.equal(frame.header.overlayCount, 1);

  const c0 = frame.getCell(0);
  assert.equal(c0.text, 'Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ');
  assert.equal(c0.hAlign, Rsf1HAlign.Center);
  assert.equal(c0.vAlign, Rsf1VAlign.Middle);
  assert.equal(c0.bold, true);
  assert.equal(c0.italic, true);
  assert.equal(c0.underline, true);
  assert.equal(c0.wrap, true);
  assert.equal(c0.hasFilterBtn, true);
  assert.equal(c0.hasCommentDot, true);
  assert.equal(c0.indentLevel, 3);

  const c1 = frame.getCell(1);
  assert.equal(c1.text, '东莞ALDO 9×12 塑胶袋');
  assert.equal(c1.hAlign, Rsf1HAlign.Right);
  assert.equal(c1.vAlign, Rsf1VAlign.Bottom);
  assert.equal(c1.spillGhost, true);

  const b0 = frame.getBorder(0);
  assert.equal(b0.lineStyle, Rsf1BorderLineStyle.Medium);
  assert.equal(b0.widthPx, 2);
  assert.equal(b0.colorArgb, 0xff4295f5);

  const ov0 = frame.getOverlay(0);
  assert.equal(ov0.kind, Rsf1OverlayKind.PeerPresence);
  assert.equal(ov0.label, 'Trần Minh Anh');
  assert.equal(ov0.aux, 42);

  // Also test SharedArrayBuffer zero-crash UTF-8 decoding (WebView2 SharedBuffer compatibility)
  if (typeof SharedArrayBuffer !== 'undefined') {
    const sab = new SharedArrayBuffer(encoded.byteLength);
    new Uint8Array(sab).set(encoded);
    const sabFrame = decodeRsf1Frame(sab, { eagerValidate: true });
    assert.equal(sabFrame.getCell(0).text, 'Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ');
    assert.equal(sabFrame.getOverlay(0).label, 'Trần Minh Anh');
  }
});

test('RSF1: strictly rejects truncated, bad magic, overflowed, out-of-bounds, and malformed UTF-8 buffers', () => {
  // 1. Buffer < 32 bytes
  assert.throws(
    () => decodeRsf1Frame(new Uint8Array(31)),
    (err) => err instanceof Rsf1DecodeError && err.code === 'BUFFER_TOO_SHORT',
  );

  // 2. Invalid magic
  const badMagic = new Uint8Array(RSF1_HEADER_BYTES);
  assert.throws(
    () => decodeRsf1Frame(badMagic),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_MAGIC',
  );

  // 3. Invalid paneCount = 0 and 5
  const validEmpty = encodeRsf1Frame({ paneCount: 1 });
  const badPane = validEmpty.slice();
  new DataView(badPane.buffer).setUint16(6, 5, true);
  assert.throws(
    () => decodeRsf1Frame(badPane),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_PANE_COUNT',
  );

  // 4. Negative / NaN frozen bounds
  const badFrozen = validEmpty.slice();
  new DataView(badFrozen.buffer).setFloat32(8, -10, true);
  assert.throws(
    () => decodeRsf1Frame(badFrozen),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_FROZEN_BOUNDS',
  );

  // 5. Reserved flags rejected in strictFlags mode
  const unkFlags = validEmpty.slice();
  new DataView(unkFlags.buffer).setUint16(4, 0x8000, true);
  assert.throws(
    () => decodeRsf1Frame(unkFlags, { strictFlags: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'RESERVED_FLAGS',
  );

  // 6. Huge cellCount u32 overflow / truncated table
  const overflowCells = validEmpty.slice();
  new DataView(overflowCells.buffer).setUint32(16, 0x1000_0000, true);
  assert.throws(
    () => decodeRsf1Frame(overflowCells),
    (err) => err instanceof Rsf1DecodeError && err.code === 'OUT_OF_BOUNDS',
  );

  // 7. String offset + len exceeding string pool
  const withCell = encodeRsf1Frame({
    cells: [{ xPx: 0, yPx: 0, wPx: 100, hPx: 30, bgArgb: 0xffffffff, fgArgb: 0xff000000, text: 'ABC' }],
  });
  const badStrOff = withCell.slice();
  new DataView(badStrOff.buffer).setUint16(32 + 28, 10, true); // strByteLen = 10 > pool length 3
  assert.throws(
    () => decodeRsf1Frame(badStrOff, { eagerValidate: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'STRING_OUT_OF_BOUNDS',
  );

  // 8. Invalid UTF-8 bytes in string pool
  const badUtf8 = withCell.slice();
  badUtf8[badUtf8.byteLength - 1] = 0xff;
  badUtf8[badUtf8.byteLength - 2] = 0xfe;
  assert.throws(
    () => decodeRsf1Frame(badUtf8, { eagerValidate: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_UTF8',
  );
});

/* ============================================================================
 * 2. Backend Contract, OLE2 `.xls` Lazy Loader, `CellInkMap` & `#SPILL!`
 * ============================================================================ */

test('Backend: detects OLE2/ZIP/CSV magic bytes, lazy-loads .xls in WasmBackendAdapter, handles memory.grow & GD5 race', async () => {
  const xlsSample = new Uint8Array([...OLE2_XLS_MAGIC, 0x01, 0x02, 0x03]);
  const xlsxSample = new Uint8Array([...ZIP_XLSX_MAGIC, 0x14, 0x00]);
  const csvSample = new TextEncoder().encode('Mã,Tên\n001,Bút bi');

  assert.equal(detectSpreadsheetFormat(xlsSample), 'xls');
  assert.equal(detectSpreadsheetFormat(xlsxSample), 'xlsx');
  assert.equal(detectSpreadsheetFormat(csvSample), 'csv');

  let xlsLoaderCalls = 0;
  const wasmModule = { WorkbookEngine: EngineStub, memory: EngineStub.memory };
  const adapter = new WasmBackendAdapter({
    wasmModule,
    xlsLazyLoader: async (ole2Bytes) => {
      xlsLoaderCalls++;
      assert.equal(ole2Bytes.byteLength, xlsSample.byteLength);
      return { kind: 'xlsx-bytes', bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x99]) };
    },
  });

  // Loading .xlsx does NOT invoke xlsLazyLoader
  const first = adapter.wasmEngine;
  await adapter.loadBytes(xlsxSample, false);
  assert.equal(xlsLoaderCalls, 0);
  assert.equal(adapter.wasmEngine.tag, `loaded:${xlsxSample.byteLength}`);
  assert.equal(first.freed, true, 'the replaced engine must be released');

  // Loading OLE2 .xls DOES invoke xlsLazyLoader
  await adapter.loadBytes(xlsSample, false);
  assert.equal(xlsLoaderCalls, 1);
  assert.equal(adapter.wasmEngine.tag, 'loaded:5');

  // The frame is a view into WASM memory, read after rendering may have grown it
  const frameBytes = adapter.renderViewportFrame(0, 0, 0, 800, 500, 1);
  assert.equal(frameBytes.buffer, EngineStub.memory.buffer);
  assert.equal(decodeRsf1Frame(frameBytes).getCell(0).text, 'loaded:5');

  // GD5 race test: slow earlier load suspended inside xlsLazyLoader must not overwrite newer fast load
  let resolveSlow;
  const raceAdapter = new WasmBackendAdapter({
    wasmModule,
    xlsLazyLoader: () =>
      new Promise((res) => {
        resolveSlow = () => res({ kind: 'xlsx-bytes', bytes: new Uint8Array(99) });
      }),
  });
  const slowPromise = raceAdapter.loadBytes(xlsSample);
  while (!resolveSlow) await new Promise((r) => setTimeout(r, 1));
  await raceAdapter.loadBytes(new Uint8Array([...ZIP_XLSX_MAGIC, 1, 2, 3]));
  resolveSlow();
  await slowPromise;
  assert.equal(raceAdapter.wasmEngine.tag, 'loaded:7');

  // RemoteHostBackendAdapter SharedBuffer zero-copy test
  const posted = [];
  const hostAdapter = new RemoteHostBackendAdapter({
    postCommand: (cmd) => posted.push(cmd),
  });
  const hostFrame = encodeRsf1Frame({ paneCount: 1 });
  const sharedBuf = new ArrayBuffer(hostFrame.byteLength + 64);
  new Uint8Array(sharedBuf).set(hostFrame, 32);
  hostAdapter.attachSharedBuffer(sharedBuf, 32, hostFrame.byteLength);
  const hostSlice = hostAdapter.renderViewportFrame(0, 0, 0, 600, 400, 1);
  assert.equal(hostSlice.buffer, sharedBuf);
  assert.equal(hostSlice.byteOffset, 32);
  assert.ok(posted.some((c) => c.cmd === 'render_viewport'));
});

test('CellInkMap: lifts low-contrast dark inks in Dark Mode to WCAG >= 4.5:1 without mutating stored data', () => {
  const darkMap = CellInkMap.fromThemeTokens(DARK_CANVAS_TOKENS);
  const darkSurfaceArgb = cssColorToArgb(DARK_CANVAS_TOKENS.cellBg); // #2B2724

  // Black ink (#000000) without fill lifts to neutral theme cellText (#EDE9E4, 12.25:1)
  const liftedBlack = darkMap.resolveTextArgb(0, true, cssColorToArgb('#000000'));
  assert.equal(liftedBlack, cssColorToArgb(DARK_CANVAS_TOKENS.cellText));
  assert.ok(meetsWcagAA(liftedBlack, darkSurfaceArgb, 'normal-text'));

  // Dark blue ink (#102A70) without fill preserves hue & lifts to >= 4.5:1
  const liftedBlue = darkMap.resolveTextArgb(0, true, cssColorToArgb('#102A70'));
  assert.ok(wcagContrastRatio(liftedBlue, darkSurfaceArgb) >= 4.5);

  // Light conditional pink fill (#FFC7CE) without explicit ink keeps dark ink (#22252A) in Dark Mode!
  const autoOnLightPink = darkMap.resolveTextArgb(cssColorToArgb('#FFC7CE'), false, 0);
  assert.equal(autoOnLightPink, cssColorToArgb('#22252A'));
  assert.ok(meetsWcagAA(autoOnLightPink, cssColorToArgb('#FFC7CE'), 'normal-text'));
});

/* ============================================================================
 * 3. Canvas 4-Viewport 60 FPS Renderer Tests
 * ============================================================================ */

test('CanvasViewportRenderer: crispLine HiDPI, 4-pane clips, 6px FrozenEdgeShadow, MarchingAnts 4px gap, 12 Peer colors, #SPILL! & CellDecoratorPlugin', () => {
  assert.equal(crispLine(120, 1), 120.5);
  assert.equal(crispLine(120, 2), 120.25);

  const runs = splitCjkTextRuns('Kế hoạch ệộữẳ — 东莞ALDO 9×12 塑胶袋');
  assert.equal(runs.length, 4);
  assert.equal(runs[0].isCjk, false);
  assert.equal(runs[1].isCjk, true);
  assert.equal(runs[2].isCjk, false);
  assert.equal(runs[3].isCjk, true);

  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setFreezePanes(0, 1, 1);
  backend.setCellInput(0, 0, 0, 'Mã SP');
  backend.setCellInput(0, 1, 1, '=SEQUENCE(3, 1)');
  backend.setCellInput(0, 2, 1, 'Cản tràn'); // Obstructs SEQUENCE(3,1) -> #SPILL!
  backend.setRangeStyle(0, { startRow: 1, startCol: 2, endRow: 1, endCol: 2 }, { checkbox: true });
  backend.setCellInput(0, 1, 2, 'TRUE');
  backend.setCellComment(0, 0, 0, 'Ghi chú kiểm tra');
  backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 5, endCol: 2 });

  // Confirm #SPILL! was detected
  assert.equal(backend.getCellSnapshot(0, 1, 1).displayText, '#SPILL!');

  const registry = new PluginRegistry();
  let paintDecoCalls = 0;
  // Register 1 working CellDecoratorPlugin (with textIndentLeft + paintDecoration) and 1 throwing plugin (error isolation!)
  registry.register({
    id: 'test.data-bar',
    name: 'Data Bar Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    getLook(ctx) {
      if (ctx.row === 0 && ctx.col === 0) {
        return {
          backColor: '#EAF3FE',
          hasDecoration: true,
          textIndentLeft: 18,
        };
      }
      if (ctx.row === 2 && ctx.col === 1) {
        return { hideText: true };
      }
      return null;
    },
    paintDecoration(canvas, rect) {
      paintDecoCalls++;
      canvas.fillStyle = '#4295F5';
      canvas.fillRect(rect.x + 2, rect.y + 4, 12, rect.height - 8);
    },
  });
  registry.register({
    id: 'test.faulty-decorator',
    name: 'Faulty Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    getLook() {
      throw new Error('Simulated plugin failure');
    },
  });
  backend.attachPluginRegistry(registry);

  // Set multi-cell selection, MarchingAnts copy range, and 2 peers across the 12-color palette
  backend.setSelectionState({
    activeCell: { row: 1, col: 1 },
    primaryRange: { startRow: 1, startCol: 1, endRow: 2, endCol: 2 },
    extraRanges: [{ startRow: 4, startCol: 0, endRow: 4, endCol: 0 }],
    copyRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 1 },
    isCut: false,
  });
  backend.setPeerPresences([
    {
      peerId: 2,
      displayName: 'Lê Hoàng Nam',
      colorSlot: 3, // Amber
      activeSheetId: 1,
      cursor: { row: 1, col: 2 },
      selection: { startRow: 1, startCol: 2, endRow: 2, endCol: 2 },
    },
    {
      peerId: 3,
      displayName: 'Phạm Thu Hà',
      colorSlot: 11, // Magenta
      activeSheetId: 1,
      cursor: { row: 0, col: 0 },
    },
  ]);

  const { canvas, ops } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    themeMode: 'dark',
    pluginRegistry: registry,
    reducedMotion: true,
  });

  // 1) At scrollX=0, scrollY=0: NO FrozenEdgeShadow gradient should be created!
  renderer.setViewport({ scrollX: 0, scrollY: 0, viewportWidth: 640, viewportHeight: 400, dpr: 2 }, true);
  assert.equal(canvas.width, 1280);
  assert.equal(canvas.height, 800);
  assert.equal(
    ops.filter((o) => o.op === 'createLinearGradient').length,
    0,
    'FrozenEdgeShadow must NOT draw when scrollX === 0 and scrollY === 0',
  );
  assert.ok(paintDecoCalls >= 1, 'CellDecoratorPlugin.paintDecoration must be called');
  // hideText: true on (2, 1) ("Cản tràn") must suppress drawing "Cản tràn"!
  assert.equal(
    ops.some((o) => o.op === 'fillText' && o.text === 'Cản tràn'),
    false,
    'CellLook.hideText=true must suppress rendering cell text',
  );

  // Verify MarchingAnts drew 4px gap underlay BEFORE 2px [4, 4] dashed stroke
  const gapStrokeIdx = ops.findIndex(
    (o) =>
      o.op === 'strokeRect' &&
      o.lineWidth === 4 &&
      o.strokeStyle === DARK_CANVAS_TOKENS.marchingAntsGap,
  );
  const antsStrokeIdx = ops.findIndex(
    (o) =>
      o.op === 'strokeRect' &&
      o.lineWidth === 2 &&
      o.strokeStyle === DARK_CANVAS_TOKENS.marchingAnts,
  );
  assert.ok(gapStrokeIdx >= 0 && antsStrokeIdx > gapStrokeIdx, 'MarchingAnts 4px gap underlay must precede 2px dashed stroke');

  // Verify #SPILL! dashed [4, 3] stroke was emitted
  assert.ok(
    ops.some((o) => o.op === 'setLineDash' && o.segments.length === 2 && o.segments[0] === 4 && o.segments[1] === 3),
    '#SPILL! obstructed range must render dashed [4, 3] border',
  );

  // Verify Peer Presence name tags drew EXACTLY ONCE per peer (never duplicated/clamped across freeze panes!)
  assert.equal(
    ops.filter((o) => o.op === 'fillText' && o.text === 'Lê Hoàng Nam').length,
    1,
    'Peer name tag must draw strictly once in its anchor pane, never phantom-clamped into frozen siblings',
  );
  assert.equal(
    ops.filter((o) => o.op === 'fillText' && o.text === 'Phạm Thu Hà').length,
    1,
    'TopLeft peer name tag must draw strictly once',
  );

  // 2) Now scroll past freeze split (scrollX = 50, scrollY = 40): BOTH 6px FrozenEdgeShadows must draw!
  ops.length = 0;
  renderer.setViewport({ scrollX: 50, scrollY: 40 }, true);
  const gradients = ops.filter((o) => o.op === 'createLinearGradient');
  assert.equal(gradients.length, 2, 'Both horizontal and vertical 6px FrozenEdgeShadows must render when scrolled');
  assert.equal(gradients[0].x1 - gradients[0].x0, 6);
  assert.equal(gradients[1].y1 - gradients[1].y0, 6);

  renderer.dispose();
});

/* ============================================================================
 * 4. Two-Way Excel Clipboard (HTML + TSV, Merges, Styles, Leading Zeros, Locales, TD3)
 * ============================================================================ */

test('Clipboard: round-trips HTML + TSV with merges, styles, leading zeros (0518431563), vi-VN <-> en-US numbers & strips scripts', () => {
  // Machine conflict detector (`"1,000"` on `en-US` = 1000 vs pinned `vi-VN` = 1)
  const conflict = detectMachineNumberConflict('1,000', 'en-US');
  assert.deepEqual(conflict, { pinned: 1, machine: 1000 });

  const block = {
    rowCount: 2,
    colCount: 3,
    merges: [{ rowOffset: 0, colOffset: 0, rowSpan: 1, colSpan: 2 }],
    cells: [
      [
        {
          kind: 'text',
          rawValue: 'Báo cáo Quý 4',
          displayText: 'Báo cáo Quý 4',
          style: {
            bold: true,
            italic: true,
            bgColor: '#FEF3C7',
            fgColor: '#92400E',
            hAlign: 'center',
            borders: { bottom: { style: 'medium', color: '#1D6AD0' } },
          },
        },
        { kind: 'empty', rawValue: null, displayText: '' },
        {
          kind: 'text',
          rawValue: '0518431563',
          displayText: '0518431563',
        },
      ],
      [
        {
          kind: 'number',
          rawValue: 1234.56,
          displayText: '1.234,56',
        },
        {
          kind: 'text',
          rawValue: 'Dòng 1\nDòng 2 "VIP"',
          displayText: 'Dòng 1\nDòng 2 "VIP"',
          style: { wrap: true },
        },
        {
          kind: 'boolean',
          rawValue: true,
          displayText: 'TRUE',
        },
      ],
    ],
  };

  // Serialize from `vi-VN` sheet for an `en-US` host machine clipboard!
  const payload = serializeClipboardData(block, {
    sheetLocale: 'vi-VN',
    machineLocale: 'en-US',
  });

  // Verify HTML includes `colspan="2"` and `mso-number-format:'\@'` for `"0518431563"`
  assert.ok(payload.html.includes('colspan="2"'));
  assert.ok(payload.html.includes("mso-number-format:'\\@'"));
  // Verify TSV converted `1.234,56` (`vi-VN`) -> `1,234.56` (`en-US`) while keeping `0518431563` intact!
  assert.ok(payload.plainText.includes('0518431563'));
  assert.ok(payload.plainText.includes('1,234.56'));

  // Parse HTML back into a `vi-VN` target sheet (injecting malicious <script> & onclick to verify TD3 stripping!)
  const untrustedHtml = payload.html.replace(
    '<body>',
    '<body><script>throw new Error("XSS")</script>',
  ).replace('<td ', '<td onclick="evil()" ');

  const parsedHtml = parseClipboardData(
    { html: untrustedHtml, plainText: payload.plainText },
    { sourceLocale: 'en-US', targetLocale: 'vi-VN' },
  );

  assert.equal(parsedHtml.sourceFormat, 'html');
  assert.equal(parsedHtml.rowCount, 2);
  assert.equal(parsedHtml.colCount, 3);
  assert.deepEqual(parsedHtml.merges, [{ rowOffset: 0, colOffset: 0, rowSpan: 1, colSpan: 2 }]);
  assert.equal(parsedHtml.cells[0][0].value, 'Báo cáo Quý 4');
  assert.equal(parsedHtml.cells[0][0].style.bold, true);
  assert.equal(parsedHtml.cells[0][0].style.bgColor, '#FEF3C7');
  assert.equal(parsedHtml.cells[0][0].style.borders.bottom.style, 'medium');

  // Leading zero preserved strictly as text (`'0518431563`)!
  assert.equal(parsedHtml.cells[0][2].kind, 'text');
  assert.equal(parsedHtml.cells[0][2].value, '0518431563');
  assert.equal(parsedHtml.cells[0][2].forceText, true);

  // Number round-tripped back to `1234.56` (`"1234,56"` in vi-VN)
  assert.equal(parsedHtml.cells[1][0].kind, 'number');
  assert.equal(parsedHtml.cells[1][0].value, 1234.56);
  assert.equal(parsedHtml.cells[1][0].inputText, '1234,56');
  assert.equal(parsedHtml.cells[1][1].value, 'Dòng 1\nDòng 2 "VIP"');

  // Also test pure TSV paste from `en-US` Excel into `vi-VN` sheet (`"1,000\t00789\t2,500.75\r\n"`)
  const parsedTsv = parseClipboardData(
    { plainText: '1,000\t00789\t2,500.75\r\n' },
    { sourceLocale: 'en-US', targetLocale: 'vi-VN' },
  );
  assert.equal(parsedTsv.sourceFormat, 'tsv');
  assert.equal(parsedTsv.rowCount, 1);
  assert.equal(parsedTsv.cells[0][0].value, 1000);
  assert.equal(parsedTsv.cells[0][1].kind, 'text');
  assert.equal(parsedTsv.cells[0][1].value, '00789');
  assert.equal(parsedTsv.cells[0][2].value, 2500.75);
  assert.equal(parsedTsv.cells[0][2].inputText, '2500,75');
});

/* ============================================================================
 * 5. InputController: Vietnamese/CJK IME, `ArrowOrigin`, `F4` Lock, Multi-Range & ARIA
 * ============================================================================ */

test('InputController: Vietnamese Telex/VNI IME composition, inline mirror != -9999px, ArrowOrigin, F4 toggle, multi-range & ARIA', async () => {
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const { canvas } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend });
  const textarea = createMockTextarea();
  const ariaLive = { textContent: '' };
  const ariaCell = { attrs: {}, setAttribute(k, v) { this.attrs[k] = v; } };

  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    ariaLiveRegion: ariaLive,
    ariaActiveCellNode: ariaCell,
  });

  // 1. Verify `<textarea>` mirror sits right on cell A1 (44px, 28px), NEVER offscreen at -9999px!
  assert.equal(textarea.style.left, '44px');
  assert.equal(textarea.style.top, '28px');
  assert.notEqual(textarea.style.left, '-9999px');

  // 2. Simulate full Vietnamese IME sequence (Unikey/EVKey composing "Nguyễn ệộữẳ")
  input.selectCell(2, 1); // B3 -> left = 44 + 120 = 164px, top = 28 + 60 = 88px
  assert.equal(textarea.style.left, '164px');
  assert.equal(textarea.style.top, '88px');
  assert.ok(ariaLive.textContent.includes('B3'));

  textarea.dispatch('compositionstart', { data: 'N' });
  assert.equal(input.isEditing, true);
  assert.equal(input.isComposing, true);

  textarea.value = 'Nguyê';
  textarea.dispatch('compositionupdate', { data: 'Nguyê' });
  textarea.dispatch('input', { inputType: 'insertCompositionText', isComposing: true });

  // Pressing Enter DURING IME composition must NOT commit/close the cell editor!
  const stolenDuringIme = input.handleKeyDown({ key: 'Enter', isComposing: true, keyCode: 229 });
  assert.equal(stolenDuringIme, false);
  assert.equal(input.isEditing, true);

  textarea.value = 'Nguyễn ệộữẳ';
  textarea.dispatch('compositionupdate', { data: 'Nguyễn ệộữẳ' });
  textarea.dispatch('input', { inputType: 'insertCompositionText', isComposing: true });
  textarea.dispatch('compositionend', { data: 'Nguyễn ệộữẳ' });
  // Simulate WebKit post-compositionend input event too -> must remain idempotent (0 duplicated chars!)
  textarea.dispatch('input', { inputType: 'insertFromComposition', isComposing: false });

  await new Promise((r) => queueMicrotask(r));
  // Now press Enter to commit
  input.handleKeyDown({ key: 'Enter' });
  assert.equal(input.isEditing, false);
  assert.equal(backend.getCellSnapshot(0, 2, 1).displayText, 'Nguyễn ệộữẳ');
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 1 }); // Moved down 1 row to B4!

  // 3. ReoGrid B64 rule: F2 open + Enter without modifying text writes nothing!
  input.selectCell(2, 1);
  input.handleKeyDown({ key: 'F2' });
  assert.equal(textarea.value, 'Nguyễn ệộữẳ');
  const didMutateUnchanged = input.commitEdit();
  assert.equal(didMutateUnchanged, false);

  // 4. ReoGrid `ArrowOrigin` (NOTICE.md 2026-10-30):
  // Click row header 5 while focused on col 2 (C6) -> selects whole row 5 (cols 0..51), activeCell stays (5, 2)!
  input.selectCell(5, 2);
  input.selectWholeRows(5, 5);
  assert.equal(input.currentPrimaryRange.endCol, 51);
  assert.deepEqual(input.currentActiveCell, { row: 5, col: 2 });

  // Plain ArrowDown must step 1 cell from `ArrowOrigin` (5, 2) -> (6, 2), NOT jump to (6, 51)!
  input.handleKeyDown({ key: 'ArrowDown' });
  assert.deepEqual(input.currentActiveCell, { row: 6, col: 2 });
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 6,
    startCol: 2,
    endRow: 6,
    endCol: 2,
  });

  // Shift+ArrowDown on whole-row selection extends whole-row selection from row 5 to row 6!
  input.selectWholeRows(5, 5);
  input.handleKeyDown({ key: 'ArrowDown', shiftKey: true });
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 5,
    startCol: 0,
    endRow: 6,
    endCol: 51,
  });

  // Same `ArrowOrigin` check for whole-column selection:
  input.selectCell(4, 3); // D5
  input.selectWholeCols(3, 3);
  assert.equal(input.currentPrimaryRange.endRow, 999);
  input.handleKeyDown({ key: 'ArrowRight' });
  assert.deepEqual(input.currentActiveCell, { row: 4, col: 4 }); // E5, NOT E1000!

  // 5. `ClearSelection()` + plain Arrow selects top-left visible cell (ReoGrid NOTICE.md 2026-10-20)
  input.clearSelection();
  assert.equal(input.currentActiveCell, null);
  input.handleKeyDown({ key: 'ArrowRight' });
  assert.deepEqual(input.currentActiveCell, { row: 0, col: 0 });

  // 6. `F4` `$A$1` lock toggle cycle (single ref, range ref, and quoted sheet ref)
  let f = '=SUM(A1:B5)';
  let r1 = toggleFormulaReferenceLock(f, 6, 6);
  assert.equal(r1.text, '=SUM($A$1:$B$5)');
  let r2 = toggleFormulaReferenceLock(r1.text, 6, 6);
  assert.equal(r2.text, '=SUM(A$1:B$5)');
  let r3 = toggleFormulaReferenceLock(r2.text, 6, 6);
  assert.equal(r3.text, '=SUM($A1:$B5)');
  let r4 = toggleFormulaReferenceLock(r3.text, 6, 6);
  assert.equal(r4.text, '=SUM(A1:B5)');

  const quotedToggle = toggleFormulaReferenceLock("='Kho hàng'!C12+10", 13, 13);
  assert.equal(quotedToggle.text, "='Kho hàng'!$C$12+10");

  // 7. Multi-range selection (`Ctrl+Click`)
  input.selectCell(0, 0, false);
  input.selectRange({ startRow: 2, startCol: 2, endRow: 3, endCol: 3 }, { row: 2, col: 2 }, true);
  input.selectCell(5, 5, true);
  assert.equal(input.allSelectedRanges.length, 3);

  input.dispose();
  renderer.dispose();
});

/* ============================================================================
 * 6. Print Pagination & Vector HTML Generator (Dark Mode Bypass + Non-Splitting)
 * ============================================================================ */

test('Print: always bypasses Dark Mode (#FFFFFF paper, #22252A ink), emits @page, Fit All Columns on One Page & never splits cells/merges', () => {
  const controller = new RSpreadsheetController({
    theme: 'dark',
    locale: 'vi-VN',
  });
  const backend = controller.backend;

  // Populate 12 wide columns x 90 rows + a 5-row merged block spanning the natural page boundary (rows 66..70)
  for (let c = 0; c < 12; c++) {
    backend.setCellInput(0, 0, c, `Tiêu đề cột ${c + 1}`);
    backend.setRangeStyle(0, { startRow: 0, startCol: c, endRow: 0, endCol: c }, { bold: true });
  }
  for (let r = 1; r < 90; r++) {
    backend.setCellInput(0, r, 0, `Dòng dữ liệu ${r} — ệộữẳ`);
    backend.setCellInput(0, r, 1, String(r * 125000));
  }
  // Dark text explicit style (`#102A70`) which Dark Mode lifts on screen, MUST stay `#102A70` in print!
  backend.setRangeStyle(0, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, { fgColor: '#102A70' });
  backend.mergeRange(0, { startRow: 66, startCol: 0, endRow: 70, endCol: 1 });

  controller.updatePrintSetup({
    paperSize: 'A4',
    orientation: 'portrait',
    fitMode: 'fit-columns',
    repeatHeaderRows: 1,
    showGridlines: true,
  });

  const snap = backend.getPrintSheetSnapshot(0, 'Sổ Kế Toán 2026');
  const pagination = paginateSheetForPrint(snap, controller.printSetup);

  // Fit All Columns on One Page: 12 cols * 120px = 1440px scaled down onto 1 horizontal column group!
  assert.ok(pagination.scale < 1.0 && pagination.scale > 0.3);
  assert.ok(pagination.pages.length >= 2, '90 rows should span multiple vertical pages');

  for (const p of pagination.pages) {
    assert.deepEqual(p.repeatedRows, [0], 'Header row 0 must repeat on every printed page');
    assert.equal(p.bodyCols.length, 12, 'All 12 columns must fit on 1 page wide without horizontal split');
    // Merged rows 66..70 must NEVER be torn across two different pages!
    const has66 = p.bodyRows.includes(66);
    const has70 = p.bodyRows.includes(70);
    assert.equal(has66, has70, 'Merged block rows 66..70 must stay intact on a single page');
  }

  // Generate print HTML while controller is in DARK theme!
  const html = controller.generatePrintHtml('Sổ Kế Toán 2026');
  assert.ok(html.includes('@page{size:210mm 297mm;margin:0;}'));
  assert.ok(html.includes('color-scheme:light only !important'));
  assert.ok(html.includes('background:#FFFFFF !important'));
  assert.ok(html.includes('color:#22252A !important'));
  assert.ok(html.includes('color:#102A70'), 'Raw stored color #102A70 must be preserved on paper');
  assert.equal(
    html.toUpperCase().includes(DARK_CANVAS_TOKENS.cellBg.toUpperCase()),
    false,
    'Dark Mode surface #2B2724 must NEVER leak into print HTML!',
  );
});

/* ============================================================================
 * 7. Full Integration: PluginRegistry + `@rspreadsheet/collab` + GD6 & GD8
 * ============================================================================ */

test('Integration: RSpreadsheetController + PluginRegistry + LanCollabClient (RSWS v1) + GD6 edit protection + GD8 live theme switch', async () => {
  const peerA = new RSpreadsheetController({ locale: 'vi-VN', theme: 'light' });
  const peerB = new RSpreadsheetController({ locale: 'vi-VN', theme: 'dark' });

  // Register a localized CustomFunctionPlugin on Peer A & test Formula Autocomplete + Eval
  const regResult = peerA.registerPlugin({
    id: 'bdt.erp-pricing',
    name: 'BDT ERP Pricing',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      {
        name: 'ERP_VAT',
        category: 'ERP',
        summary: 'Compute VAT total',
        syntax: 'ERP_VAT(amount, [rate])',
        parameters: [
          { name: 'amount', description: 'Net amount', type: 'number' },
          { name: 'rate', description: 'Tax rate', optional: true, type: 'number' },
        ],
        i18n: {
          'vi-VN': {
            summary: 'Tính tổng tiền sau thuế GTGT',
          },
        },
        evaluate(args) {
          const amt = Number(args[0] ?? 0);
          const rate = args[1] !== undefined ? Number(args[1]) : 0.1;
          return Math.round(amt * (1 + rate));
        },
      },
    ],
  });
  assert.equal(regResult.ok, true);

  const suggestions = peerA.getFormulaSuggestions('=100 + ERP_', 11);
  assert.equal(suggestions.length, 1);
  assert.equal(suggestions[0].name, 'ERP_VAT');
  assert.equal(suggestions[0].summary, 'Tính tổng tiền sau thuế GTGT');

  const builtinLookup = queryFormulaAutocomplete('XLO', 'vi-VN', peerA.plugins);
  assert.ok(builtinLookup.some((fn) => fn.name === 'XLOOKUP'));

  peerA.backend.setCellInput(0, 0, 0, '=ERP_VAT(1000000; 0,08)');
  assert.equal(peerA.backend.getCellSnapshot(0, 0, 0).rawValue, 1080000);

  // Set up an in-memory RSWS v1 LAN relay connecting Peer A and Peer B via `@rspreadsheet/collab` `LanCollabClient`!
  const sockets = [];
  function createRelaySocket(peerLabel, assignedPeerId, colorSlot) {
    const sock = {
      peerLabel,
      assignedPeerId,
      colorSlot,
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      send(data) {
        const frame = decodeRswsFrame(new Uint8Array(data));
        if (frame.type === RswsFrameType.ClientHello) {
          const welcome = encodeRswsFrame({
            type: RswsFrameType.ServerWelcome,
            assignedPeerId,
            colorSlot,
            missingDelta: new Uint8Array(0),
            activePeers: [],
          });
          queueMicrotask(() => this.onmessage?.({ data: welcome }));
        } else if (frame.type === RswsFrameType.OpDelta) {
          // ACK sender & broadcast OP_DELTA to other connected peers
          const ack = encodeRswsFrame({
            type: RswsFrameType.AckCheckpoint,
            stateVector: new Uint8Array([1, 0, 0, 0]),
            ackedClientSeq: frame.clientSeq,
          });
          queueMicrotask(() => this.onmessage?.({ data: ack }));
          const relayDelta = encodeRswsFrame({
            type: RswsFrameType.OpDelta,
            delta: frame.delta,
            originPeerId: assignedPeerId,
          });
          for (const other of sockets) {
            if (other !== this && other.readyState === 1) {
              queueMicrotask(() => other.onmessage?.({ data: relayDelta }));
            }
          }
        } else if (frame.type === RswsFrameType.PresenceUpdate) {
          const relayPres = encodeRswsFrame(frame);
          for (const other of sockets) {
            if (other !== this && other.readyState === 1) {
              queueMicrotask(() => other.onmessage?.({ data: relayPres }));
            }
          }
        }
      },
      close() {
        this.readyState = 3;
        this.onclose?.({ code: 1000, reason: 'Normal', wasClean: true });
      },
    };
    sockets.push(sock);
    queueMicrotask(() => {
      sock.readyState = 1;
      sock.onopen?.({});
    });
    return sock;
  }

  const clientA = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:7878/ws', roomId: 'ke-toan', displayName: 'Nguyễn Minh' },
    { webSocketFactory: () => createRelaySocket('A', 101, 2) },
  );
  const clientB = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:7878/ws', roomId: 'ke-toan', displayName: 'Trần Lan' },
    { webSocketFactory: () => createRelaySocket('B', 102, 7) },
  );

  // Attach InputController on Peer B to verify GD6 (remote delta must NEVER clobber active IME/text edit!)
  const textareaB = createMockTextarea();
  const inputB = new SpreadsheetInputController({
    backend: peerB.backend,
    textarea: textareaB,
  });

  peerA.attachCollabSession(clientA, { displayName: 'Nguyễn Minh' });
  peerB.attachCollabSession(clientB, {
    displayName: 'Trần Lan',
    onRemoteMutation: () => inputB.notifyRemoteDeltaApplied(),
  });

  await Promise.all([
    clientA.connect(peerA.backend.collabStateVector()),
    clientB.connect(peerB.backend.collabStateVector()),
  ]);

  assert.equal(peerA.syncState, 'connected');
  assert.equal(peerB.syncState, 'connected');

  // Peer B selects C4 and begins typing Vietnamese text mid-composition (GD6 scenario!)
  inputB.selectCell(3, 2);
  textareaB.dispatch('compositionstart', { data: 'Đ' });
  textareaB.value = 'Đang gõ dở không được mất dấu ệộữẳ';
  textareaB.dispatch('compositionupdate', { data: textareaB.value });

  // Simultaneously, Peer A updates cell B2 (`(1, 1)`) and broadcasts presence!
  peerA.backend.setCellInput(0, 1, 1, 'Đồng bộ từ máy A: 2.500.000');
  await peerA.broadcastLocalChanges();
  peerA.broadcastLocalPresence({ row: 1, col: 1 }, { startRow: 1, startCol: 1, endRow: 1, endCol: 1 });

  await new Promise((r) => setTimeout(r, 25));

  // Verify Peer B received Peer A's cell B2 AND Peer A's presence (slot 2 Green),
  // WHILE Peer B's active edit buffer & selection on C4 remained 100% untouched (GD6)!
  assert.equal(peerB.backend.getCellSnapshot(0, 1, 1).displayText, 'Đồng bộ từ máy A: 2.500.000');
  assert.equal(peerB.activePeers.length, 1);
  assert.equal(peerB.activePeers[0].displayName, 'Nguyễn Minh');
  assert.equal(peerB.activePeers[0].colorSlot, 2);
  assert.equal(inputB.isEditing, true);
  assert.equal(textareaB.value, 'Đang gõ dở không được mất dấu ệộữẳ');
  assert.deepEqual(inputB.currentActiveCell, { row: 3, col: 2 });

  // GD8 verification: live theme switching Light -> Dark -> Light updates all layers & tokens with 0 stale values
  const shadowCss = buildSpreadsheetShadowCss();
  assert.ok(shadowCss.includes(LIGHT_CANVAS_TOKENS.cellBg));
  assert.ok(shadowCss.includes(DARK_CANVAS_TOKENS.cellBg));
  for (const p of PEER_PRESENCE_PALETTE) {
    assert.ok(shadowCss.includes(`--rs-peer-${p.slot}-tag:${p.tagFill}`));
  }

  peerB.setThemePreference('light');
  assert.equal(peerB.themeTokens.cellBg, LIGHT_CANVAS_TOKENS.cellBg);
  const lightFrame = decodeRsf1Frame(peerB.backend.renderViewportFrame(0, 0, 0, 600, 400, 1));
  assert.equal(lightFrame.header.darkMode, false);

  peerB.setThemePreference('dark');
  assert.equal(peerB.themeTokens.cellBg, DARK_CANVAS_TOKENS.cellBg);
  const darkFrame = decodeRsf1Frame(peerB.backend.renderViewportFrame(0, 0, 0, 600, 400, 1));
  assert.equal(darkFrame.header.darkMode, true);

  peerB.setThemePreference('auto', false);
  assert.equal(peerB.effectiveThemeMode, 'light');
  peerB.setSystemPrefersDark(true);
  assert.equal(peerB.effectiveThemeMode, 'dark');

  inputB.dispose();
  await clientA.dispose();
  await clientB.dispose();
});

/* ============================================================================
 * 8. Adversarial Audit Regression Tests (Round 2 Edge Cases & Industrial UI Copy)
 * ============================================================================ */

test('Adversarial Edge Cases: F4 ignores LOG10(A1) / "A1" strings / XFE1, HTML <th> & <td/>, RSF1 invalid border/pane, and industrial copy check', () => {
  // 1. F4 on `=LOG10(A1)` with caret on `LOG10` must NOT turn function name into `$LOG$10(A1)`!
  const logNoChange = toggleFormulaReferenceLock('=LOG10(A1)', 3, 3);
  assert.equal(logNoChange.changed, false);
  assert.equal(logNoChange.text, '=LOG10(A1)');

  // Caret on `A1` inside `=LOG10(A1)` DOES lock `A1` -> `$A$1`!
  const logArgLock = toggleFormulaReferenceLock('=LOG10(A1)', 8, 8);
  assert.equal(logArgLock.changed, true);
  assert.equal(logArgLock.text, '=LOG10($A$1)');

  // F4 inside a double-quoted string literal `"A1"` must NOT mutate `"A1"`!
  const strLiteralNoChange = toggleFormulaReferenceLock('="Mã ô A1"&B2', 8, 8);
  assert.equal(strLiteralNoChange.changed, false);
  assert.equal(strLiteralNoChange.text, '="Mã ô A1"&B2');

  // F4 on out-of-range Excel column `XFE1` (> XFD = 16384) or row `2000000` (> 1048576) must NOT lock!
  assert.equal(toggleFormulaReferenceLock('=XFE1', 2, 2).changed, false);
  assert.equal(toggleFormulaReferenceLock('=A2000000', 2, 2).changed, false);

  // 2. HTML Clipboard with `<th>` headers and self-closing `<td/>` empty cells
  const thTable =
    '<table><tr><th>Mã hàng</th><td/><th>Số lượng</th></tr><tr><td style=\'mso-number-format:"\\@"\'>0042</td><td/><td>150</td></tr></table>';
  const parsedTh = parseClipboardData({ html: thTable }, { sourceLocale: 'vi-VN', targetLocale: 'vi-VN' });
  assert.equal(parsedTh.rowCount, 2);
  assert.equal(parsedTh.colCount, 3);
  assert.equal(parsedTh.cells[0][0].style.bold, true);
  assert.equal(parsedTh.cells[0][1].kind, 'empty');
  assert.equal(parsedTh.cells[1][0].kind, 'text');
  assert.equal(parsedTh.cells[1][0].value, '0042');
  assert.equal(parsedTh.cells[1][0].forceText, true);

  // 3. RSF1 corrupted border lineStyle (99), invalid pane (9), and CellCoordTag when cellCount === 0
  const borderBuf = encodeRsf1Frame({
    borders: [{ x1Px: 0, y1Px: 0, x2Px: 10, y2Px: 0, colorArgb: 0xff000000, lineStyle: 1, pane: 0 }],
  });
  const badBorderStyle = borderBuf.slice();
  badBorderStyle[32 + 20] = 99;
  assert.throws(
    () => decodeRsf1Frame(badBorderStyle, { eagerValidate: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_GEOMETRY',
  );

  const badBorderPane = borderBuf.slice();
  badBorderPane[32 + 21] = 9;
  assert.throws(
    () => decodeRsf1Frame(badBorderPane, { eagerValidate: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_PANE_COUNT',
  );

  const badCoordTag = encodeRsf1Frame({
    overlays: [
      {
        kind: Rsf1OverlayKind.CellCoordTag,
        pane: 0,
        xPx: 0,
        yPx: 0,
        wPx: 10,
        hPx: 10,
        rawStrByteLen: 1,
        aux: 0,
      },
    ],
  });
  assert.throws(
    () => decodeRsf1Frame(badCoordTag, { eagerValidate: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'OUT_OF_BOUNDS',
  );

  // 4. Industrial Bilingual Copy & Zero-Emoji / Zero-Forbidden-Font Check (quy-chuan.md §4 & GD1/GD2)
  const forbiddenVi = /\b(thì mới|rồi|nhé|cứ|nhờ|đợi chút|làm lại|bị thừa)\b/i;
  const forbiddenEn = /\b(just|yet|someone else|this did not work)\b/i;
  const emojiRe = /\p{Extended_Pictographic}/u;

  assert.deepEqual(Object.keys(VI_VN_MESSAGES), Object.keys(EN_US_MESSAGES));
  for (const [k, v] of Object.entries(VI_VN_MESSAGES)) {
    assert.equal(forbiddenVi.test(v), false, `VI_VN_MESSAGES.${k} contains forbidden colloquial phrase: "${v}"`);
    assert.equal(emojiRe.test(v), false, `VI_VN_MESSAGES.${k} must not contain emojis`);
  }
  for (const [k, v] of Object.entries(EN_US_MESSAGES)) {
    assert.equal(forbiddenEn.test(v), false, `EN_US_MESSAGES.${k} contains forbidden colloquial phrase: "${v}"`);
    assert.equal(emojiRe.test(v), false, `EN_US_MESSAGES.${k} must not contain emojis`);
  }

  const css = buildSpreadsheetShadowCss();
  for (const badFont of ['Poppins', 'Outfit', 'Sora', 'DM Sans', 'Figtree']) {
    assert.equal(css.includes(badFont), false, `Shadow CSS must never reference ${badFont} (GD1)`);
  }
});

/* ============================================================================
 * 9. Round 1 Audit Fixes (#54 — All 11 Regression Suites)
 * ============================================================================ */

test('Regression #1 & #8 & #10: pointerdown calls preventDefault & retains textarea focus, Ctrl+PageUp/Down, Alt+ArrowDown & multi-ref F4', () => {
  const backend = new StandaloneLightBackend({
    localeId: 'vi-VN',
    sheetNames: ['Kế hoạch Q4', 'Kho vật tư', 'Đối soát'],
  });
  backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 10, endCol: 4 });
  const { canvas } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend });
  const textarea = createMockTextarea();

  let filterPopupReq = null;
  let switchedSheets = [];

  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    callbacks: {
      onRequestFilterPopup(col, rect) {
        filterPopupReq = { col, rect };
      },
      onSheetSwitched(idx) {
        switchedSheets.push(idx);
      },
    },
  });

  // 1. Left pointerdown on cell B4 MUST call preventDefault() AND focus textarea
  textarea.focused = false;
  let prevented = 0;
  input.handlePointerDown({
    offsetX: 44 + 120 + 20, // Col B
    offsetY: 28 + 30 * 3 + 10, // Row 4 (0-based 3)
    button: 0,
    detail: 0,
    preventDefault() {
      prevented++;
    },
  });
  assert.equal(prevented, 1, 'Primary pointerdown on canvas must call preventDefault()');
  assert.equal(textarea.focused, true, 'Primary pointerdown must keep textarea mirror focused');
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 1 });

  // Plain ArrowDown immediately after click moves cleanly from B4 -> B5
  input.handleKeyDown({ key: 'ArrowDown' });
  assert.deepEqual(input.currentActiveCell, { row: 4, col: 1 });

  // Double pointerdown with detail === 0 (real Chromium PointerEvent behavior) opens cell edit!
  input.handlePointerDown({ offsetX: 180, offsetY: 160, button: 0, detail: 0 });
  input.handlePointerDown({ offsetX: 181, offsetY: 160, button: 0, detail: 0 });
  assert.equal(input.isEditing, true);
  input.cancelEdit();

  // 2. Alt+ArrowDown on any row inside an AutoFilter column opens the Filter Popup anchored to header row
  input.selectCell(4, 2); // C5
  let altPrevented = false;
  const handledAltDown = input.handleKeyDown({
    key: 'ArrowDown',
    altKey: true,
    preventDefault() {
      altPrevented = true;
    },
  });
  assert.equal(handledAltDown, true);
  assert.equal(altPrevented, true);
  assert.ok(filterPopupReq);
  assert.equal(filterPopupReq.col, 2);
  assert.equal(filterPopupReq.rect.x, 44 + 240);
  assert.equal(filterPopupReq.rect.y, 28 + 30);

  // 3. Ctrl+PageDown & Ctrl+PageUp switch active sheets via keyboard
  input.handleKeyDown({ key: 'PageDown', ctrlKey: true });
  assert.equal(backend.getActiveSheetIndex(), 1);
  input.handleKeyDown({ key: 'PageDown', ctrlKey: true });
  assert.equal(backend.getActiveSheetIndex(), 2);
  input.handleKeyDown({ key: 'PageUp', ctrlKey: true });
  assert.equal(backend.getActiveSheetIndex(), 1);
  assert.deepEqual(switchedSheets, [1, 2, 1]);

  // 4. Multi-reference F4 selection lock cycling (`=A1+B2` -> `=$A$1+$B$2` -> `=A$1+B$2` -> `=$A1+$B2` -> `=A1+B2`)
  const step1 = toggleFormulaReferenceLock('=A1+B2', 1, 6);
  assert.equal(step1.changed, true);
  assert.equal(step1.text, '=$A$1+$B$2');
  const step2 = toggleFormulaReferenceLock(step1.text, step1.selectionStart, step1.selectionEnd);
  assert.equal(step2.text, '=A$1+B$2');
  const step3 = toggleFormulaReferenceLock(step2.text, step2.selectionStart, step2.selectionEnd);
  assert.equal(step3.text, '=$A1+$B2');
  const step4 = toggleFormulaReferenceLock(step3.text, step3.selectionStart, step3.selectionEnd);
  assert.equal(step4.text, '=A1+B2');

  // Multi-reference F4 ignores function names and string literals inside selection
  const mixed = toggleFormulaReferenceLock('=LOG10(A1)+"C3"+Sheet2!B2:D4', 0, 28);
  assert.equal(mixed.text, '=LOG10($A$1)+"C3"+Sheet2!$B$2:$D$4');

  input.dispose();
  renderer.dispose();
});

test('Regression #2 & #11: RSF1 OverlayKind.DataBar = 13 wire parity + Canvas rendering + non-overlapping Peer Presence tags', () => {
  assert.equal(Rsf1OverlayKind.DataBar, 13);
  assert.equal(Rsf1DataBarOverlayFlags.IsNegative, 1);
  assert.equal(Rsf1DataBarOverlayFlags.HasBorder, 2);
  assert.equal(Rsf1MarchingAntsOverlayFlags.IsCut, 1);
  assert.equal(Rsf1MarchingAntsOverlayFlags.DarkGap, 2);

  // Build RSF1 frame with DataBar (13), SpillBorder (5), PageBreak (10), and adjacent C2/C3 + Row 0 PeerPresence
  const frameBuf = encodeRsf1Frame({
    paneCount: 1,
    cells: [
      {
        // A1 (Row 0): left-aligned header text
        xPx: 44,
        yPx: 28,
        wPx: 140,
        hPx: 30,
        bgArgb: 0xffffffff,
        fgArgb: 0xff22252a,
        text: 'Mã vật tư',
        style: { hAlign: Rsf1HAlign.Left, bold: true },
      },
      {
        // C2 (Row 1): left-aligned CJK text directly above C3 peer
        xPx: 304,
        yPx: 58,
        wPx: 190,
        hPx: 30,
        bgArgb: 0xffffffff,
        fgArgb: 0xff22252a,
        text: '东莞ALDO 9×12 塑胶袋',
        style: { hAlign: Rsf1HAlign.Left },
      },
      {
        // C3 (Row 2): peer cell with DataBar + text
        xPx: 304,
        yPx: 88,
        wPx: 190,
        hPx: 30,
        bgArgb: 0xffffffff,
        fgArgb: 0xff22252a,
        text: '深圳YKK 5# 尼龙拉链',
        style: { hAlign: Rsf1HAlign.Left },
      },
    ],
    overlays: [
      {
        kind: Rsf1OverlayKind.PaneSlice,
        pane: Rsf1PaneId.BottomRight,
        xPx: 0,
        yPx: 0,
        wPx: 0,
        hPx: 0,
        colorArgb: 0,
        rawStrOffset: 3,
      },
      {
        kind: Rsf1OverlayKind.DataBar,
        pane: Rsf1PaneId.BottomRight,
        flags: Rsf1DataBarOverlayFlags.HasBorder,
        xPx: 306,
        yPx: 90,
        wPx: 120,
        hPx: 26,
        colorArgb: 0xff638ec6,
        aux: 650,
      },
      {
        kind: Rsf1OverlayKind.SpillBorder,
        pane: Rsf1PaneId.BottomRight,
        xPx: 44,
        yPx: 58,
        wPx: 120,
        hPx: 60,
        colorArgb: 0xff4295f5,
      },
      {
        kind: Rsf1OverlayKind.PageBreak,
        pane: Rsf1PaneId.BottomRight,
        flags: 0,
        xPx: 44,
        yPx: 148,
        wPx: 500,
        hPx: 1,
        colorArgb: 0xffd8d2c9,
      },
      {
        kind: Rsf1OverlayKind.PeerPresence,
        pane: Rsf1PaneId.BottomRight,
        flags: 1 | Rsf1PeerOverlayFlags.ShowNameTag,
        xPx: 304,
        yPx: 88,
        wPx: 190,
        hPx: 30,
        label: 'Trần Minh Anh',
        aux: 7,
      },
      {
        kind: Rsf1OverlayKind.PeerPresence,
        pane: Rsf1PaneId.BottomRight,
        flags: 2 | Rsf1PeerOverlayFlags.ShowNameTag,
        xPx: 44,
        yPx: 28,
        wPx: 140,
        hPx: 30,
        label: 'Lê Nam',
        aux: 8,
      },
    ],
  });

  const decoded = decodeRsf1Frame(frameBuf, { strictFlags: true, eagerValidate: true });
  const dbOv = decoded.getOverlay(1);
  assert.equal(dbOv.kind, Rsf1OverlayKind.DataBar);
  assert.equal(dbOv.aux, 650);
  assert.equal(dbOv.colorArgb, 0xff638ec6);

  // The first unassigned kind must still throw INVALID_OVERLAY
  const invalidKindBuf = frameBuf.slice();
  const overlaysBase = 32 + 3 * 32;
  invalidKindBuf[overlaysBase] = Math.max(...Object.values(Rsf1OverlayKind)) + 1;
  assert.throws(
    () => decodeRsf1Frame(invalidKindBuf, { eagerValidate: true }),
    (err) => err instanceof Rsf1DecodeError && err.code === 'INVALID_OVERLAY',
  );

  // Paint decoded frame and verify DataBar paints BEFORE cell text AND Peer tags do NOT overlap C2 or A1 text!
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const { canvas, ops } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend, reducedMotion: true });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1 });
  ops.length = 0;
  renderer.paintDecodedFrame(decoded, backend.getSheetMetrics(0), 0);

  const dataBarFillIdx = ops.findIndex(
    (o) => o.op === 'fill' && typeof o.fillStyle === 'string' && o.fillStyle.startsWith('rgba(99, 142, 198,'),
  );
  const c3TextIdx = ops.findIndex((o) => o.op === 'fillText' && o.text === '深圳');
  assert.ok(dataBarFillIdx >= 0, 'DataBar translucent fill must be painted');
  assert.ok(c3TextIdx > dataBarFillIdx, 'DataBar must paint underneath cell text');

  // Verify Peer tag "Trần Minh Anh" does NOT overlap C2 text "东莞ALDO"
  const c2TextOp = ops.find((o) => o.op === 'fillText' && o.text === '东莞');
  const peerTagOp = ops.find((o) => o.op === 'fillText' && o.text === 'Trần Minh Anh');
  assert.ok(c2TextOp && peerTagOp);
  const c2GlyphBottom = c2TextOp.y + 7;
  const tagTop = peerTagOp.y - 8;
  // Either vertically below C2's glyph bottom OR horizontally to the right of C2's text
  assert.ok(
    tagTop >= c2GlyphBottom - 0.5 || peerTagOp.x > c2TextOp.x + 80,
    'Peer presence tag must not cover C2 text above',
  );

  // Verify Row 0 Peer tag "Lê Nam" does NOT sit at A1 left edge over "Mã vật tư"
  const a1TextOp = ops.find((o) => o.op === 'fillText' && o.text === 'Mã vật tư');
  const row0PeerOp = ops.find((o) => o.op === 'fillText' && o.text === 'Lê Nam');
  assert.ok(a1TextOp && row0PeerOp);
  assert.ok(
    row0PeerOp.x > a1TextOp.x + 50 || row0PeerOp.y > a1TextOp.y + 10,
    'Row 0 peer presence tag must not cover A1 text',
  );

  renderer.dispose();
});

test('Regression #4: WasmBackendAdapter loads the module once, keeps edits made while loading, and quotes pasted cells', async () => {
  let moduleLoads = 0;
  const createdBefore = EngineStub.created;
  const adapter = new WasmBackendAdapter({
    wasmModule: async () => {
      moduleLoads++;
      await new Promise((r) => setTimeout(r, 10));
      return { WorkbookEngine: EngineStub, memory: EngineStub.memory };
    },
  });

  adapter.setThemeTokens(true, 0xff2b2724, 0xffede9e4, 0xff3b362f);
  adapter.setCellInput(0, 4, 2, 'gõ sớm', 111);
  await Promise.all([adapter.init(), adapter.init(), adapter.saveXlsx()]);
  assert.equal(moduleLoads, 1, 'concurrent init() calls must share one load');
  assert.equal(EngineStub.created - createdBefore, 1, 'and create one engine');
  const calls = (name) => adapter.wasmEngine.calls.filter((c) => c[0] === name);
  assert.deepEqual(calls('set_cell_input'), [['set_cell_input', 0, 4, 2, 'gõ sớm', 111]]);
  assert.equal(calls('set_theme_tokens').at(-1)[1], true);

  const multilineText = 'Dòng 1\nDòng 2\tCó tab "VIP"';
  const parsed = parseClipboardData({ plainText: `${escapeTsvField(multilineText)}\t1500` });
  adapter.applyParsedClipboard(0, 2, 1, parsed, 12345);
  const sent = parseTsvRows(calls('paste_cells').at(-1)[4]);
  assert.deepEqual(sent, [[multilineText, '1500']], 'newline, tab and quotes must survive');

  await adapter.loadBytes(new Uint8Array([...ZIP_XLSX_MAGIC, 0x10]));
  assert.equal(calls('set_theme_tokens').at(-1)[1], true, 'the theme must survive a load');

  const engine = adapter.wasmEngine;
  adapter.dispose();
  assert.equal(engine.freed, true);
  adapter.renderViewportFrame(0, 0, 0, 800, 500, 1);
  adapter.setCellInput(0, 0, 0, 'x');
  assert.equal(adapter.wasmEngine, null, 'a disposed adapter must not start a new engine');
});

test('A module that cannot be loaded is reported and can be retried', async () => {
  let attempts = 0;
  const adapter = new WasmBackendAdapter({
    wasmModule: async () => {
      if (++attempts === 1) throw new Error('404');
      return { WorkbookEngine: EngineStub, memory: EngineStub.memory };
    },
  });
  await assert.rejects(adapter.init(), /404/);
  assert.throws(() => adapter.collabJoin(1, null), { code: 'WASM_NOT_READY' });
  await adapter.init();
  assert.ok(adapter.wasmEngine);
});

test('shiftFormula moves relative references only', () => {
  for (const [formula, rows, cols, expected] of [
    ['=A1+$A1+A$1+$A$1', 2, 1, '=B3+$A3+B$1+$A$1'],
    ['=SUM(A1:B2)*2', 1, 0, '=SUM(A2:B3)*2'],
    ['=SUM(A:C)+SUM($1:3)', 1, 1, '=SUM(B:D)+SUM($1:4)'],
    ["='Kho A1'!B2&\"A1\"", 1, 0, "='Kho A1'!B3&\"A1\""],
    ['=LOG10(A10)+Thuế_A1+Sheet1!A1', 1, 0, '=LOG10(A11)+Thuế_A1+Sheet1!A2'],
    ['=A1', -1, 0, '=#REF!'],
    ['=XFD1', 0, 1, '=#REF!'],
  ]) {
    assert.equal(shiftFormula(formula, rows, cols), expected, formula);
  }
});

test('Regression #5, #6, #7 & #9: en-US locale number parsing/F2 (TD6), mobile CSS invariants, quote-aware HTML clipboard & sheet subscription', async () => {
  // #5: en-US locale must parse "1,234" as 1234 (not 1.234!) and F2 on 12.5 must edit as "12.5"
  assert.equal(tryParseLocaleNumber('1,234', 'en-US')?.value, 1234);
  assert.equal(tryParseLocaleNumber('12.5', 'en-US')?.value, 12.5);
  assert.equal(tryParseLocaleNumber('1.234.567', 'en-US'), null);

  const enBackend = new StandaloneLightBackend({ localeId: 'en-US' });
  enBackend.setCellInput(0, 0, 0, '1,234');
  enBackend.setCellInput(0, 0, 1, '12.5');
  enBackend.setCellInput(0, 0, 2, '=A1+B1');
  const snapA1 = enBackend.getCellSnapshot(0, 0, 0);
  const snapB1 = enBackend.getCellSnapshot(0, 0, 1);
  const snapC1 = enBackend.getCellSnapshot(0, 0, 2);
  assert.equal(snapA1.valueKind, 'number');
  assert.equal(snapA1.rawValue, 1234);
  assert.equal(snapB1.rawValue, 12.5);
  assert.equal(snapB1.editText, '12.5', 'F2 editText in en-US must use dot decimal "12.5"');
  assert.equal(snapC1.rawValue, 1246.5);

  // #7: HTML Clipboard with `>` inside quoted Excel style attribute + `</script >` trailing space
  const trickyExcelHtml = `
    <html>
      <head><meta name="note" content="a>b"></head>
      <body>
        <script data-expr="1>0"><table><tr><td>INJECTED_SCRIPT_TABLE</td></tr></table></script >
        <style media="screen">/* <table><tr><td>FAKE</td></tr></table> */</style\t>
        <table>
          <tr>
            <td style="mso-number-format:'[>1000]#,##0';font-weight:bold">2500</td>
            <td><span title="x>y">Hợp lệ</span></td>
          </tr>
        </table>
      </body>
    </html>
  `;
  const parsedExcel = parseClipboardData(
    { html: trickyExcelHtml },
    { sourceLocale: 'en-US', targetLocale: 'en-US' },
  );
  assert.equal(parsedExcel.sourceFormat, 'html');
  assert.equal(parsedExcel.rowCount, 1);
  assert.equal(parsedExcel.colCount, 2);
  assert.equal(parsedExcel.cells[0][0].kind, 'number');
  assert.equal(parsedExcel.cells[0][0].value, 2500);
  assert.equal(parsedExcel.cells[0][0].style.bold, true);
  assert.equal(parsedExcel.cells[0][1].value, 'Hợp lệ');

  // #6: Mobile Shadow CSS (`@media (max-width: 640px)`) single-row toolbar, 44px touch targets & agg-group hiding
  const shadowCss = buildSpreadsheetShadowCss();
  assert.match(shadowCss, /@media\s*\(max-width:\s*640px\)/);
  assert.match(shadowCss, /\.rs-agg-group/);
  assert.match(shadowCss, /min-height:\s*44px/);

  // #9: Backend sheet mutation subscription & removeSheet alias + owned collab session cleanup
  const sheetNotifications = [];
  const controller = new RSpreadsheetController({
    locale: 'vi-VN',
    onSheetChange: (ev) => sheetNotifications.push(ev.kind),
  });
  controller.backend.renameSheet(0, 'Kế hoạch Q4');
  controller.backend.addSheet('Kho vật tư');
  assert.equal(controller.backend.removeSheet?.(1), true);
  assert.deepEqual(sheetNotifications, ['rename', 'add', 'delete']);

  let activeSubs = 0;
  let disconnectCount = 0;
  controller.plugins.register({
    id: 'test.lan-sync',
    name: 'Test LAN Sync',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'sync-adapter',
    protocolId: 'test-lan',
    createSession() {
      return {
        state: 'disconnected',
        subscribe() {
          activeSubs++;
          let active = true;
          return () => {
            if (active) {
              active = false;
              activeSubs--;
            }
          };
        },
        async connect() {
          this.state = 'connected';
        },
        async disconnect() {
          disconnectCount++;
          this.state = 'disconnected';
        },
        async sendDelta() {},
        sendPresence() {},
      };
    },
  });
  await controller.connectViaRegisteredSyncPlugin('test-lan', {
    endpointUrl: 'ws://127.0.0.1:7878/ws',
    roomId: 'r1',
    displayName: 'Tester',
  });
  assert.equal(activeSubs, 1);
  controller.detachCollabSession();
  assert.equal(activeSubs, 0);
  assert.equal(disconnectCount, 1);
});

/* ============================================================================
 * 10. Round 2 Audit Fix (#89 — Formula Bar Focus Retention & F4 Lock Cycle)
 * ============================================================================ */

test('Regression #89 & #96: Formula Bar input & F4 lock never steal focus and commitEdit notifies onEditDraftChange after writing new cell value', () => {
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setCellInput(0, 0, 0, '10'); // A1 = 10
  backend.setCellInput(0, 1, 1, '20'); // B2 = 20
  backend.setCellInput(0, 0, 2, 'OldC1'); // C1 = 'OldC1' (#96 stale-value guard)
  const { canvas } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend });
  const textarea = createMockTextarea();

  let setSelectionCalls = 0;
  const origSetSelectionRange = textarea.setSelectionRange.bind(textarea);
  textarea.setSelectionRange = (s, e) => {
    setSelectionCalls++;
    origSetSelectionRange(s, e);
  };

  const draftLog = [];
  let formulaBarSyncedOnClose = null;
  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    callbacks: {
      onEditDraftChange(text, isEditing) {
        draftLog.push({ text, isEditing });
        if (!isEditing) {
          const ac = input.currentActiveCell;
          if (ac) {
            const snap = backend.getCellSnapshot(backend.getActiveSheetIndex(), ac.row, ac.col);
            formulaBarSyncedOnClose = snap.formula ?? snap.editText;
          }
        }
      },
    },
  });

  // Select C1 (0, 2) and simulate focus moving to `.rs-formula-input`
  input.selectCell(0, 2);
  textarea.focused = false;
  setSelectionCalls = 0;

  // Typing '=' then '=A1+B2' in Formula Bar must open edit WITHOUT focusing mirror textarea
  input.setDraftFromFormulaBar('=');
  assert.equal(input.isEditing, true);
  assert.equal(textarea.value, '=');
  assert.equal(textarea.focused, false, 'Formula Bar first keystroke must NOT steal focus to cell mirror');
  assert.equal(setSelectionCalls, 0, 'Formula Bar startEdit(focusMirror:false) must NOT call setSelectionRange on mirror');

  input.setDraftFromFormulaBar('=A1+B2');
  assert.equal(textarea.value, '=A1+B2');
  assert.equal(textarea.focused, false);

  // Simulate selecting `A1+B2` (1..6) in Formula Bar and pressing F4 -> `=$A$1+$B$2` (1..10)
  const f4Step1 = toggleFormulaReferenceLock('=A1+B2', 1, 6);
  assert.equal(f4Step1.changed, true);
  assert.equal(f4Step1.text, '=$A$1+$B$2');
  assert.equal(f4Step1.selectionStart, 1);
  assert.equal(f4Step1.selectionEnd, 10);
  input.setDraftFromFormulaBar(f4Step1.text);
  assert.equal(textarea.value, '=$A$1+$B$2');
  assert.equal(textarea.focused, false, 'F4 lock update from Formula Bar must NOT steal focus to cell mirror');

  // Commit formula and verify evaluated result `=10+20 = 30` AND that onEditDraftChange('', false)
  // saw the NEW committed formula `=$A$1+$B$2`, NOT stale `'OldC1'` (#96)
  formulaBarSyncedOnClose = null;
  assert.equal(input.commitEdit(), true);
  assert.equal(backend.getCellSnapshot(0, 0, 2).formula, '=$A$1+$B$2');
  assert.equal(backend.getCellSnapshot(0, 0, 2).rawValue, 30);
  assert.equal(
    formulaBarSyncedOnClose,
    '=$A$1+$B$2',
    'commitEdit must fire onEditDraftChange("", false) AFTER setCellInput so Formula Bar shows new value instead of stale OldC1',
  );

  // Pressing F4 directly on an unedited Formula Bar containing `=A1+B2` starts edit with focusMirror:false
  backend.setCellInput(0, 0, 3, '=A1+B2');
  input.selectCell(0, 3);
  textarea.focused = false;
  setSelectionCalls = 0;
  const f4Cold = toggleFormulaReferenceLock('=A1+B2', 1, 6);
  input.setDraftFromFormulaBar(f4Cold.text);
  assert.equal(input.isEditing, true);
  assert.equal(textarea.focused, false, 'Cold F4 from Formula Bar must NOT steal focus to cell mirror');
  assert.equal(setSelectionCalls, 0);
  formulaBarSyncedOnClose = null;
  input.cancelEdit();
  assert.equal(
    formulaBarSyncedOnClose,
    '=A1+B2',
    'cancelEdit must restore original cell formula via onEditDraftChange("", false)',
  );

  // Default startEdit() (e.g., F2 / double-click) MUST still focus the mirror textarea
  textarea.focused = false;
  setSelectionCalls = 0;
  assert.equal(input.startEdit({ byTyping: false }), true);
  assert.equal(textarea.focused, true, 'Default startEdit() must still focus mirror textarea');
  assert.equal(setSelectionCalls, 1);
  assert.ok(draftLog.length >= 3);

  input.dispose();
  renderer.dispose();
});



test('a room this computer cannot open ends the session and says so', async () => {
  const backend = new StandaloneLightBackend();
  backend.collabJoin = () => {
    throw new Error('not a workbook');
  };
  const errors = [];
  const controller = new RSpreadsheetController({ backend, onCollabError: (e) => errors.push(e.code) });
  let callbacks;
  let disconnected = 0;
  controller.attachCollabSession({
    state: 'connected',
    subscribe: (cb) => ((callbacks = cb), () => {}),
    connect: async () => {},
    disconnect: async () => void (disconnected += 1),
    sendDelta: async () => assert.fail('nothing to send without a room'),
    sendPresence() {},
  });
  callbacks.onWelcome({ assignedPeerId: 7, colorSlot: 0, missingDelta: new Uint8Array([1]), activePeers: [] });
  await new Promise((done) => setTimeout(done, 0));
  assert.deepEqual(errors, ['SYNC_FAILED']);
  assert.deepEqual([controller.syncState, disconnected], ['error', 1]);
  await controller.broadcastLocalChanges();
});

test('Regression #32-7: real Excel Desktop CF_HTML preserves <style> classes, multiline <br>\\r\\n, and currency numbers', () => {
  const excelDesktopHtml = [
    'Version:0.9',
    'StartHTML:0000000105',
    'EndHTML:0000002000',
    '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">',
    '<head><style>',
    '<!--table',
    '  {mso-displayed-decimal-separator:"\\.";',
    '   mso-displayed-thousand-separator:"\\,";}',
    'td {color:black;font-weight:400;white-space:nowrap;}',
    '.xl65 {color:white;font-weight:700;background:#4472C4;mso-pattern:black none;}',
    '.xl66 {mso-number-format:"\\@";}',
    '.xl67 {mso-number-format:"\\0022$\\0022\\#\\,\\#\\#0\\.00";}',
    '.xl68 {white-space:normal;}',
    '.xl69 {mso-number-format:Percent;}',
    '.xl70 {font-style:italic;text-decoration:underline;text-underline-style:single;}',
    '.xl71 {text-align:center;}',
    '-->',
    '</style></head>',
    '<body><table><!--StartFragment-->',
    '<tr><td class=xl65>Tiêu đề</td><td class=xl66>00123</td><td class=xl67 align=right>$1,250.50</td><td class=xl68>Dòng 1<br>\r\n    Dòng 2</td></tr>',
    '<tr><td class=xl69 align=right>12.5%</td><td class=xl70>Nghiêng gạch chân</td><td colspan=2 class=xl71>Gộp giữa</td></tr>',
    '<!--EndFragment--></table></body></html>',
  ].join('\r\n');

  const parsed = parseClipboardData(
    { html: excelDesktopHtml },
    { sourceLocale: 'vi-VN', targetLocale: 'vi-VN' },
  );
  assert.equal(parsed.sourceFormat, 'html');
  assert.equal(parsed.rowCount, 2);
  assert.equal(parsed.colCount, 4);

  // (a) Header class .xl65: bold, white text, #4472C4 background
  const header = parsed.cells[0][0];
  assert.equal(header.value, 'Tiêu đề');
  assert.equal(header.style?.bold, true);
  assert.equal(header.style?.fgColor, '#FFFFFF');
  assert.equal(header.style?.bgColor, '#4472C4');

  // (a) Leading zero via .xl66 mso-number-format:"\@"
  const code = parsed.cells[0][1];
  assert.equal(code.kind, 'text');
  assert.equal(code.value, '00123');
  assert.equal(code.forceText, true);
  assert.equal(code.style?.numberFormat, '@');

  // (c) Currency "$1,250.50" parsed as number 1250.5 with currency format
  const money = parsed.cells[0][2];
  assert.equal(money.kind, 'number');
  assert.equal(money.value, 1250.5);
  assert.equal(money.inputText, '1250,5');
  assert.equal(money.style?.numberFormat, 'currency');
  assert.equal(money.style?.numberFormatCode, '"$"#,##0.00');

  // (b) Multiline <br>\r\n    collapses to single \n without extra newline or spaces
  const multi = parsed.cells[0][3];
  assert.equal(multi.value, 'Dòng 1\nDòng 2');
  assert.equal(multi.style?.wrap, true);

  // Percent, italic+underline, centered merge
  assert.equal(parsed.cells[1][0].kind, 'number');
  assert.equal(parsed.cells[1][0].value, 0.125);
  assert.equal(parsed.cells[1][0].style?.numberFormat, 'percent');
  assert.equal(parsed.cells[1][1].style?.italic, true);
  assert.equal(parsed.cells[1][1].style?.underline, true);
  assert.equal(parsed.cells[1][2].style?.hAlign, 'center');
  assert.deepEqual(parsed.merges, [{ rowOffset: 1, colOffset: 2, rowSpan: 1, colSpan: 2 }]);

  // Plain TSV currency without <style> also parses as numeric + currency format
  const plainMoney = parseClipboardData(
    { plainText: '$1,250.50\t($42.25)\t1.500.000 ₫\r\n' },
    { sourceLocale: 'en-US', targetLocale: 'en-US' },
  );
  assert.equal(plainMoney.cells[0][0].kind, 'number');
  assert.equal(plainMoney.cells[0][0].value, 1250.5);
  assert.equal(plainMoney.cells[0][0].style?.numberFormat, 'currency');
  assert.equal(plainMoney.cells[0][1].kind, 'number');
  assert.equal(plainMoney.cells[0][1].value, -42.25);
  assert.equal(plainMoney.cells[0][1].style?.numberFormat, 'currency');
  assert.equal(plainMoney.cells[0][2].kind, 'number');
  assert.equal(plainMoney.cells[0][2].value, 1500000);
  assert.equal(plainMoney.cells[0][2].style?.numberFormat, 'currency');
});

test('Regression #30 #2,#3,#5,#9,#10,#11,#12,#15,#18: zoom, range keys, Ctrl+Arrow >5000, filter clip, wrap cancel & locale', async () => {
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 5, endCol: 3 });
  const { canvas, ops } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend });
  renderer.setViewport({ zoom: 1.5, viewportWidth: 900, viewportHeight: 600 }, false);

  const textarea = createMockTextarea();
  const ariaLive = { textContent: '' };
  let filterReq = null;
  let ctxMenuReq = null;
  let lastSelInfo = null;

  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    ariaLiveRegion: ariaLive,
    callbacks: {
      onRequestFilterPopup(col, rect) {
        filterReq = { col, rect };
      },
      onRequestContextMenu(info) {
        ctxMenuReq = info;
      },
      onSelectionChange(info) {
        lastSelInfo = info;
      },
    },
  });

  // #2: Zoom 150% scales mirror, Shift+F10, and Alt+ArrowDown coordinates
  input.selectCell(2, 2); // C3: unzoomed x=44+240=284, y=28+60=88, w=120, h=30
  input.handleKeyDown({ key: 'F2' });
  assert.equal(textarea.style.left, `${Math.round(284 * 1.5)}px`);
  assert.equal(textarea.style.top, `${Math.round(88 * 1.5)}px`);
  assert.equal(textarea.style.width, `${Math.round(120 * 1.5)}px`);
  assert.equal(textarea.style.height, `${Math.round(30 * 1.5)}px`);
  input.handleKeyDown({ key: 'Escape' });

  input.handleKeyDown({ key: 'F10', shiftKey: true });
  assert.ok(ctxMenuReq);
  assert.equal(ctxMenuReq.clientX, Math.max(8, 284 * 1.5 + 20 * 1.5));

  input.handleKeyDown({ key: 'ArrowDown', altKey: true });
  assert.ok(filterReq);
  assert.equal(filterReq.col, 2);
  assert.equal(filterReq.rect.x, 284 * 1.5);
  assert.equal(filterReq.rect.y, (28 + 30) * 1.5);

  // #12: Alt+Enter grows textarea height, Escape does NOT leak wrap:true
  renderer.setViewport({ zoom: 1 }, false);
  input.selectCell(3, 3); // D4
  input.handleKeyDown({ key: 'F2' });
  textarea.value = 'line1';
  textarea.selectionStart = 5;
  textarea.selectionEnd = 5;
  input.handleKeyDown({ key: 'Enter', altKey: true });
  assert.ok(parseInt(textarea.style.height, 10) > 30, `expected height > 30px, got ${textarea.style.height}`);
  input.handleKeyDown({ key: 'Escape' });
  assert.equal(backend.getCellSnapshot(0, 3, 3).style.wrap ?? false, false);
  assert.equal(backend.getCellSnapshot(0, 3, 3).valueKind, 'empty');

  // #3 & #11: Shift+PageDown, Ctrl+Shift+End, Shift+Home, Ctrl+Shift+Home extend continuous primary range
  backend.setCellInput(0, 20, 3, 'end');
  input.selectCell(0, 0);
  input.handleKeyDown({ key: 'PageDown', shiftKey: true });
  assert.equal(input.currentExtraRanges.length, 0);
  assert.equal(input.currentPrimaryRange.startRow, 0);
  assert.ok(input.currentPrimaryRange.endRow > 0);

  input.selectCell(0, 0);
  input.handleKeyDown({ key: 'End', ctrlKey: true, shiftKey: true });
  assert.equal(input.currentExtraRanges.length, 0);
  assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 0, endRow: 20, endCol: 3 });

  input.selectCell(2, 2);
  input.handleKeyDown({ key: 'Home', shiftKey: true });
  assert.equal(input.currentExtraRanges.length, 0);
  assert.deepEqual(input.currentPrimaryRange, { startRow: 2, startCol: 0, endRow: 2, endCol: 2 });

  input.selectCell(2, 2);
  input.handleKeyDown({ key: 'Home', ctrlKey: true, shiftKey: true });
  assert.equal(input.currentExtraRanges.length, 0);
  assert.deepEqual(input.currentPrimaryRange, { startRow: 0, startCol: 0, endRow: 2, endCol: 2 });

  // #5: computeCtrlArrowTarget handles >5000 consecutive rows & >5000 empty gaps accurately
  const bigBackend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  bigBackend.setCellInput(0, 0, 0, 'start');
  bigBackend.setCellInput(0, 6000, 0, 'far');
  for (let r = 0; r < 6000; r++) {
    bigBackend.setCellInput(0, r, 1, String(r + 1));
  }
  const bigInput = new SpreadsheetInputController({
    backend: bigBackend,
    textarea: createMockTextarea(),
  });
  bigInput.selectCell(0, 1); // B1
  bigInput.handleKeyDown({ key: 'ArrowDown', ctrlKey: true });
  assert.deepEqual(bigInput.currentActiveCell, { row: 5999, col: 1 });

  bigInput.selectCell(0, 0); // A1 -> A6001
  bigInput.handleKeyDown({ key: 'ArrowDown', ctrlKey: true });
  assert.deepEqual(bigInput.currentActiveCell, { row: 6000, col: 0 });
  bigInput.dispose();

  // #9: CanvasRenderer clips header text width away from 22px filter funnel button
  backend.setCellInput(0, 0, 0, 'Tiêu đề rất dài không được đè lên biểu tượng phễu lọc');
  ops.length = 0;
  renderer.renderNow();
  const filterHeaderClips = ops.filter(
    (o) => o.op === 'rect' && o.x === 45 && o.y === 29 && o.w === 120 - 2 - 22,
  );
  assert.ok(filterHeaderClips.length > 0, 'filter header cell text clip rect must reserve 22px for filter icon');

  // #10: CSS hides .rs-filter-clear-btn[hidden]
  assert.match(buildSpreadsheetShadowCss(), /\.rs-filter-clear-btn\[hidden\]\s*\{[^}]*display:\s*none/);

  // #18: clearSelection addressLabel & dynamic locale refresh
  input.clearSelection();
  assert.equal(lastSelInfo.addressLabel, 'Trống');
  assert.equal(ariaLive.textContent, 'Chưa chọn ô');
  backend.setLocale('en-US');
  input.refreshLocale();
  assert.equal(lastSelInfo.addressLabel, 'Empty');
  assert.equal(ariaLive.textContent, 'No cell selected');

  // #15: backend error strings respect en-US locale (no Vietnamese leak)
  const enStandalone = new StandaloneLightBackend({ localeId: 'en-US' });
  await assert.rejects(
    () => enStandalone.loadBytes(ZIP_XLSX_MAGIC),
    (err) => err.code === 'UNSUPPORTED_BINARY_FORMAT' && !/[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i.test(err.message),
  );
  const enWasm = new WasmBackendAdapter({ localeId: 'en-US' });
  assert.throws(
    () => enWasm.collabJoin(1, null),
    (err) => err.code === 'WASM_NOT_READY' && !/[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i.test(err.message),
  );

  input.dispose();
  renderer.dispose();
});

test('Regression #30 #4: sendOutbox drops non-retryable FRAME_TOO_LARGE delta so subsequent edits keep syncing', async () => {
  const backend = new StandaloneLightBackend();
  const controller = new RSpreadsheetController({ backend });
  let callbacks;
  const delivered = [];
  let seq = 0;
  controller.attachCollabSession({
    state: 'connected',
    subscribe: (cb) => ((callbacks = cb), () => {}),
    connect: async () => {},
    disconnect: async () => {},
    async sendDelta(delta) {
      seq += 1;
      if (seq === 1) {
        const err = new Error('Frame exceeds limit');
        err.code = 'FRAME_TOO_LARGE';
        throw err;
      }
      delivered.push(delta);
    },
    sendPresence() {},
  });

  callbacks.onWelcome({ assignedPeerId: 1, colorSlot: 0, missingDelta: new Uint8Array(0), activePeers: [] });
  backend.setCellInput(0, 0, 0, 'oversized');
  await controller.broadcastLocalChanges();
  assert.equal(delivered.length, 0);

  backend.setCellInput(0, 1, 0, 'after');
  await controller.broadcastLocalChanges();
  assert.equal(delivered.length, 1, 'subsequent edit must not be blocked by dropped FRAME_TOO_LARGE delta');
  assert.equal(controller.syncState, 'connected');
});

test('Filter by Color (#43): StandaloneLightBackend color listing, filtering, clearing, and bilingual chrome copy', () => {
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setCellInput(0, 0, 0, 'Mục');
  backend.setCellInput(0, 1, 0, 'A');
  backend.setCellInput(0, 2, 0, 'B');
  backend.setCellInput(0, 3, 0, 'C');
  backend.setRangeStyle(0, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, { bgColor: '#FEF3C7' });
  backend.setRangeStyle(0, { startRow: 2, startCol: 0, endRow: 2, endCol: 0 }, { fgColor: '#BE3B3B' });
  backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 3, endCol: 0 });

  const opts = backend.getColumnColors(0, 0);
  assert.deepEqual(opts.fills, ['#FEF3C7']);
  assert.deepEqual(opts.fonts, ['#BE3B3B']);
  assert.equal(opts.hasNoFill, true);
  assert.equal(opts.hasAutoFont, true);
  assert.equal(opts.active, null);

  backend.setFilterColor(0, 0, true, '#FEF3C7');
  assert.equal(backend.isColumnFiltered(0, 0), true);
  assert.deepEqual(backend.getColumnColors(0, 0).active, { cellColor: true, color: '#FEF3C7' });
  assert.deepEqual([backend.isRowHidden(0, 1), backend.isRowHidden(0, 2), backend.isRowHidden(0, 3)], [false, true, true]);

  backend.setFilterColor(0, 0, true, null);
  assert.deepEqual([backend.isRowHidden(0, 1), backend.isRowHidden(0, 2), backend.isRowHidden(0, 3)], [true, false, false]);

  backend.setFilterColor(0, 0, false, '#BE3B3B');
  assert.deepEqual([backend.isRowHidden(0, 1), backend.isRowHidden(0, 2), backend.isRowHidden(0, 3)], [true, false, true]);

  backend.applyColumnFilter(0, 0, null);
  assert.equal(backend.isColumnFiltered(0, 0), false);
  assert.deepEqual([backend.isRowHidden(0, 1), backend.isRowHidden(0, 2), backend.isRowHidden(0, 3)], [false, false, false]);

  assert.equal(VI_VN_MESSAGES.filterByColor, 'Lọc theo màu');
  assert.equal(EN_US_MESSAGES.filterByColor, 'Filter by Color');
  assert.match(buildSpreadsheetShadowCss(), /\.rs-filter-color-panel/);
});

test('Regression #48 #1 & #11: linear clipboard HTML/CSS/currency parsing (<150ms on 60KB), <script>/<template>/<noscript>, @media print, CSS strings & fontFamily quote strip', () => {
  // 1a. 60KB unclosed-quote payload inside <style>...</style> must stay linear (< 150ms; old O(N²) took >200–3200ms)
  const hostileStyleClosed = `<style>${'<a x="'.repeat(10_000)}</style><table><tr><td>ok</td></tr></table>`;
  const t0 = performance.now();
  const parsedClosed = parseClipboardData({ html: hostileStyleClosed });
  const elapsedClosed = performance.now() - t0;
  assert.ok(elapsedClosed < 150, `60KB closed <style> took ${elapsedClosed.toFixed(1)}ms (must be <150ms)`);
  assert.equal(parsedClosed.rowCount, 1);
  assert.equal(parsedClosed.cells[0][0].value, 'ok');

  // 1b. 60KB unclosed <style> must stay linear (< 150ms) and leak no table
  const hostileStyleUnclosed = `<style>${'<a x="'.repeat(10_000)}<table><tr><td>leak</td></tr></table>`;
  const t1 = performance.now();
  const parsedUnclosed = parseClipboardData({ html: hostileStyleUnclosed });
  const elapsedUnclosed = performance.now() - t1;
  assert.ok(elapsedUnclosed < 150, `60KB unclosed <style> took ${elapsedUnclosed.toFixed(1)}ms (must be <150ms)`);
  assert.equal(parsedUnclosed.rowCount, 0);

  // 1c. 60KB unclosed-quote malformed tags outside <style> must stay linear (< 150ms)
  const hostileOutside = `${'<a '.repeat(15_000)}x=">`;
  const t1c = performance.now();
  const parsedOutside = parseClipboardData({ html: hostileOutside });
  const elapsedOutside = performance.now() - t1c;
  assert.ok(elapsedOutside < 150, `malformed tags outside <style> took ${elapsedOutside.toFixed(1)}ms (must be <150ms)`);
  assert.equal(parsedOutside.rowCount, 0);

  // 1d. Class duplication & repeated declaration amplification must stay linear (< 150ms)
  const hostileClass = `<style>.a{${'color:#112233;'.repeat(500)}}</style><table><tr><td class="${'a '.repeat(500)}">ok</td></tr></table>`;
  const t2 = performance.now();
  const parsedClass = parseClipboardData({ html: hostileClass });
  const elapsedClass = performance.now() - t2;
  assert.ok(elapsedClass < 150, `class amplification took ${elapsedClass.toFixed(1)}ms (must be <150ms)`);
  assert.equal(parsedClass.cells[0][0].value, 'ok');
  assert.equal(parsedClass.cells[0][0].style?.fgColor, '#112233');

  // 1e. Linear tryParseLocaleCurrency: 20KB whitespace payload must stay linear (< 150ms)
  const t3 = performance.now();
  const nonCurrency = parseClipboardData({ plainText: `a${' '.repeat(20_000)}b\ta${' '.repeat(20_000)}$` });
  const elapsedCurr = performance.now() - t3;
  assert.ok(elapsedCurr < 150, `currency parser on 40KB whitespace took ${elapsedCurr.toFixed(1)}ms (must be <150ms)`);
  assert.equal(nonCurrency.cells[0][0].kind, 'text');
  assert.equal(nonCurrency.cells[0][1].kind, 'text');

  // 11a. <script>, <template>, <noscript> containing <style> MUST be skipped before extracting classes
  const inertStyleHtml = [
    '<script>var s = "<style>.a{color:#ff0000}</style>";</script>',
    '<template><style>.t{color:#ff0000}</style></template>',
    '<noscript><style>.n{color:#ff0000}</style></noscript>',
    '<style>.ok{color:#008000}</style>',
    '<table><tr><td class="a">A</td><td class="t">T</td><td class="n">N</td><td class="ok">OK</td></tr></table>',
  ].join('');
  const parsedInert = parseClipboardData({ html: inertStyleHtml });
  assert.equal(parsedInert.cells[0][0].style?.fgColor, undefined);
  assert.equal(parsedInert.cells[0][1].style?.fgColor, undefined);
  assert.equal(parsedInert.cells[0][2].style?.fgColor, undefined);
  assert.equal(parsedInert.cells[0][3].style?.fgColor, '#008000');

  // 11b. @media print & nested at-rules ignored; CSS quoted strings containing "} .b { ... }" do not inject rules
  const cssEdgeHtml = [
    '<style>',
    '@media print { .p { color: #ff0000; } }',
    '@supports (display: grid) { .g { color: #ff0000; } }',
    '.a { content: "} .b { color: #ff0000; }"; color: #0000ff; }',
    ".c { content: '\\' } .d { color: #ff0000; }'; color: #008000; }",
    '</style>',
    '<table><tr><td class="p">P</td><td class="g">G</td><td class="a">A</td><td class="b">B</td><td class="c">C</td><td class="d">D</td></tr></table>',
  ].join('');
  const parsedCssEdge = parseClipboardData({ html: cssEdgeHtml });
  assert.equal(parsedCssEdge.cells[0][0].style?.fgColor, undefined, '@media print rule must be ignored');
  assert.equal(parsedCssEdge.cells[0][1].style?.fgColor, undefined, '@supports rule must be ignored');
  assert.equal(parsedCssEdge.cells[0][2].style?.fgColor, '#0000FF', '.a rule after quoted string must apply');
  assert.equal(parsedCssEdge.cells[0][3].style?.fgColor, undefined, '.b inside quoted string must not be extracted');
  assert.equal(parsedCssEdge.cells[0][4].style?.fgColor, '#008000', '.c rule after single-quoted string must apply');
  assert.equal(parsedCssEdge.cells[0][5].style?.fgColor, undefined, '.d inside single-quoted string must not be extracted');

  // 11c. Single quotes stripped from fontFamily in both clipboard HTML & print HTML
  const dirtyFont = "Inter', 'Comic Sans',\\;<>\"";
  const clipPayload = serializeClipboardData({
    rowCount: 1,
    colCount: 1,
    cells: [[{ kind: 'text', rawValue: 'hi', displayText: 'hi', style: { fontFamily: dirtyFont } }]],
  });
  const clipFontMatch = /font-family:'([^']*)'/.exec(clipPayload.html);
  assert.ok(clipFontMatch, 'expected serialized font-family rule');
  assert.equal(clipFontMatch[1], 'Inter, Comic Sans,');
  assert.equal(clipPayload.html.includes("Inter'"), false);

  const printBackend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  printBackend.setCellInput(0, 0, 0, 'hi');
  printBackend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { fontFamily: dirtyFont });
  const printHtml = generatePrintDocumentHtml(printBackend.getPrintSheetSnapshot(0));
  assert.equal(printHtml.includes("font-family:&#39;Inter, Comic Sans,&#39;,var(--rs-print-font)"), true);
});

test('Regression #48 #7: sendOutbox drops OfflineStoreError(PAYLOAD_TOO_LARGE) so subsequent small edits keep syncing', async () => {
  const backend = new StandaloneLightBackend();
  const controller = new RSpreadsheetController({ backend });
  let callbacks;
  const delivered = [];
  let seq = 0;
  controller.attachCollabSession({
    state: 'connected',
    subscribe: (cb) => ((callbacks = cb), () => {}),
    connect: async () => {},
    disconnect: async () => {},
    async sendDelta(delta) {
      seq += 1;
      if (seq === 1) {
        const err = new Error('Delta exceeds maxDeltaBytes limit');
        err.name = 'OfflineStoreError';
        err.code = 'PAYLOAD_TOO_LARGE';
        throw err;
      }
      delivered.push(delta);
    },
    sendPresence() {},
  });

  callbacks.onWelcome({ assignedPeerId: 1, colorSlot: 0, missingDelta: new Uint8Array(0), activePeers: [] });
  backend.setCellInput(0, 0, 0, 'x'.repeat(200));
  await controller.broadcastLocalChanges();
  assert.equal(delivered.length, 0);

  backend.setCellInput(0, 1, 0, 'a');
  await controller.broadcastLocalChanges();
  assert.equal(delivered.length, 1, 'subsequent small edit must not be blocked by PAYLOAD_TOO_LARGE outbox head');
  assert.equal(controller.syncState, 'connected');
});

test('Regression #61 #1: nested <template> blocks track nesting depth without leaking styles or tables in linear time', () => {
  // 1a. Nested <template> containing <style> after inner </template> must NOT leak `.a` rule
  const nestedStyleHtml =
    '<template><template></template><style>.a{color:#ff0000}</style></template>' +
    '<table><tr><td class="a">x</td></tr></table>';
  const parsedNestedStyle = parseClipboardData({ html: nestedStyleHtml });
  assert.equal(parsedNestedStyle.rowCount, 1);
  assert.equal(parsedNestedStyle.cells[0][0].value, 'x');
  assert.equal(parsedNestedStyle.cells[0][0].style?.fgColor, undefined);

  // 1b. Nested <template> containing an injected <table> after inner </template> must NOT leak
  const nestedTableHtml =
    '<template><template></template><table><tr><td>injected</td></tr></table></template>' +
    '<table><tr><td>real</td></tr></table>';
  const parsedNestedTable = parseClipboardData({ html: nestedTableHtml });
  assert.equal(parsedNestedTable.rowCount, 1);
  assert.equal(parsedNestedTable.cells[0][0].value, 'real');

  // 1c. 3-level nesting, uppercase/attrs with `>` inside quotes, comments & rawtext <script> containing `</template>`
  const deepNestedHtml =
    '<TEMPLATE id="outer">' +
    '<!-- </template> -->' +
    '<template data-x=">"><script>var s = "</template>";</script><template></template></template>' +
    '<style>.leak{color:#ff0000}</style><table><tr><td>bad</td></tr></table>' +
    '</TEMPLATE >' +
    '<table><tr><td class="leak">clean</td></tr></table>';
  const parsedDeep = parseClipboardData({ html: deepNestedHtml });
  assert.equal(parsedDeep.rowCount, 1);
  assert.equal(parsedDeep.cells[0][0].value, 'clean');
  assert.equal(parsedDeep.cells[0][0].style?.fgColor, undefined);

  // 1d. Unclosed nested <template> drops remainder to EOF without leaking tables
  const unclosedNestedHtml =
    '<template><template></template><table><tr><td>leak</td></tr></table>';
  const parsedUnclosedNested = parseClipboardData({ html: unclosedNestedHtml });
  assert.equal(parsedUnclosedNested.rowCount, 0);

  // 1e. 60KB hostile unclosed nested <template> stays strictly linear (< 150ms)
  const hostileNested = `<template>${'<template x="'.repeat(5_000)}<table><tr><td>leak</td></tr></table>`;
  const t0 = performance.now();
  const parsedHostile = parseClipboardData({ html: hostileNested });
  const elapsed = performance.now() - t0;
  assert.ok(elapsed < 150, `hostile nested <template> took ${elapsed.toFixed(1)}ms (must be <150ms)`);
  assert.equal(parsedHostile.rowCount, 0);
});
