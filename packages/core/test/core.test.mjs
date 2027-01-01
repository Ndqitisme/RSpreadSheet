/**
 * @rspreadsheet/core — Comprehensive Unit & Integration Test Suite (`node --test`)
 *
 * Covers:
 * 1. RSF1 Zero-Copy Codec (round-trip, non-zero byteOffset, SharedArrayBuffer, truncated/corrupt/bad-magic/bad-UTF8)
 * 2. Backend Contract (WasmBackendAdapter zero-copy + memory.grow + OLE2 .xls lazy-load + async load race guard,
 *    RemoteHostBackendAdapter SharedBuffer, CellInkMap WCAG 2.1 Dark Mode, formulas & #SPILL!)
 * 3. Canvas 4-Viewport 60 FPS Renderer (HiDPI crispLine, 4-pane clips, 6px FrozenEdgeShadow,
 *    SelectionFillUnderContent 4-strip active cutout, 4px MarchingAnts gap underlay, 12-color Peer Presence,
 *    #SPILL! dashed border, Checkbox, Filter, Comment dot, CJK run split, CellDecoratorPlugin isolation)
 * 4. Two-Way Excel Clipboard (HTML + TSV round-trip, merges, styles, leading zeros `0518431563`,
 *    `vi-VN` <-> `en-US` decimal/group conversion, XSS script/handler stripping)
 * 5. InputController & Vietnamese/CJK IME (inline `<textarea>` mirror coordinates != -9999px,
 *    Telex/VNI compositionstart/update/end 0 lost diacritics / 0 duplicate chars, ReoGrid `ArrowOrigin`
 *    after whole-row/col selection, `ClearSelection`, `F4` `$A$1` lock cycle, multi-range Ctrl+Click, ARIA live)
 * 6. Print Pagination & Vector HTML Generator (Dark Mode bypass -> white paper `#FFFFFF`, `@page`,
 *    `Fit All Columns on One Page`, repeat header rows, whole-cell & merge non-splitting pagination)
 * 7. Full Integration (`RSpreadsheetController` + `PluginRegistry` + `@rspreadsheet/collab` `LanCollabClient`
 *    RSWS v1 sync + active edit preservation + live Light/Dark/Light theme switch)
 */

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';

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
  BUILTIN_FORMULA_CATALOG,
  CellInkMap,
  CanvasViewportRenderer,
  DV_CHIP_PALETTE,
  EN_US_MESSAGES,
  FORMULA_REF_PALETTE,
  OLE2_XLS_MAGIC,
  RSF1_HEADER_BYTES,
  RSF1_MAGIC,
  RSpreadsheetController,
  RSpreadsheetElement,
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
  ZH_CN_MESSAGES,
  ZH_CN_NUMBER_CULTURE,
  ZIP_XLSX_MAGIC,
  buildSpreadsheetShadowCss,
  cachedArgbToRgba,
  canInsertFormulaReferenceAt,
  createEmptyCellCmd,
  createEmptyCellGeom,
  crispLine,
  decodeRsf1Frame,
  defaultPrintFooterTemplate,
  detectMachineNumberConflict,
  detectSpreadsheetFormat,
  encodeRsf1Frame,
  escapeTsvField,
  extractFormulaFunctionPrefix,
  findDiacriticInsensitiveMatch,
  formatCellAddress,
  formatRangeAddress,
  formatSheetPrefixForFormula,
  generatePrintDocumentHtml,
  getChromeMessages,
  getFormulaParameterHint,
  getNumberCulture,
  hasCellDecorators,
  insertOrReplaceFormulaReference,
  normalizeDiacritics,
  paginateSheetForPrint,
  parseActiveFormulaCall,
  parseClipboardData,
  parseFormulaReferences,
  parseTsvRows,
  queryFormulaAutocomplete,
  resolveDvChipColors,
  serializeClipboardData,
  shiftFormula,
  splitCjkTextRuns,
  toggleFormulaReferenceLock,
  tryParseLocaleNumber,
  detectBrowserLocale,
  shortcutText,
  shortcutTexts,
  normalizeSupportedLocale,
} from '../dist/index.js';
import { CellPrompt } from '../dist/cell-prompt.js';
import { loadExtras } from '../dist/lazy-extras.js';
import { EngineStub } from './engine-stub.mjs';
import { joinBridge } from '../../../apps/desktop/tests/common/join-bridge.mjs';

// The commands that load on demand are here from the start, so that they open at once.
await loadExtras();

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

test('Backend: detects OLE2/ZIP/CSV magic bytes, lazy-loads .xls in WasmBackendAdapter, handles memory.grow & async load race', async () => {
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

  // Async race test: slow earlier load suspended inside xlsLazyLoader must not overwrite newer fast load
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

  // Light conditional pink fill (#FFC7CE) without explicit ink keeps dark ink (inkOnLightFill) in Dark Mode!
  const autoOnLightPink = darkMap.resolveTextArgb(cssColorToArgb('#FFC7CE'), false, 0);
  assert.equal(autoOnLightPink, cssColorToArgb(DARK_CANVAS_TOKENS.inkOnLightFill));
  assert.ok(meetsWcagAA(autoOnLightPink, cssColorToArgb('#FFC7CE'), 'normal-text'));
});

/* ============================================================================
 * 3. Canvas 4-Viewport 60 FPS Renderer Tests
 * ============================================================================ */

// hygiene-ignore: HYG-COPY-EXCLAMATION -- chuỗi mô tả kiểm thử chứa mã lỗi chuẩn Excel #SPILL!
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
 * 4. Two-Way Excel Clipboard (HTML + TSV, Merges, Styles, Leading Zeros, Locales, XSS Sanitization)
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

  // Parse HTML back into a `vi-VN` target sheet (injecting malicious <script> & onclick to verify XSS stripping!)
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
  // hygiene-ignore: HYG-COPY-EXCLAMATION -- cú pháp tham chiếu tên trang tính Excel A1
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
    'Dark Mode surface #2B2724 must NEVER leak into print HTML',
  );
});

/* ============================================================================
 * 7. Full Integration: PluginRegistry + `@rspreadsheet/collab` + Active Edit Protection & Live Theme Switch
 * ============================================================================ */

test('Integration: RSpreadsheetController + PluginRegistry + LanCollabClient (RSWS v1) + active edit protection + live theme switch', async () => {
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

  // Attach InputController on Peer B to verify remote delta NEVER clobbers active IME/text edit!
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

  // Peer B selects C4 and begins typing Vietnamese text mid-composition (concurrent remote edit scenario!)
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
  // WHILE Peer B's active edit buffer & selection on C4 remained 100% untouched!
  assert.equal(peerB.backend.getCellSnapshot(0, 1, 1).displayText, 'Đồng bộ từ máy A: 2.500.000');
  assert.equal(peerB.activePeers.length, 1);
  assert.equal(peerB.activePeers[0].displayName, 'Nguyễn Minh');
  assert.equal(peerB.activePeers[0].colorSlot, 2);
  assert.equal(inputB.isEditing, true);
  assert.equal(textareaB.value, 'Đang gõ dở không được mất dấu ệộữẳ');
  assert.deepEqual(inputB.currentActiveCell, { row: 3, col: 2 });

  // Live theme switch verification: Light -> Dark -> Light updates all layers & tokens with 0 stale values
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

  // 4. Industrial Bilingual Copy & Zero-Emoji / Zero-Forbidden-Font Check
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
    assert.equal(css.includes(badFont), false, `Shadow CSS must never reference ${badFont} (Vietnamese diacritic safety)`);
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

test('Regression #5, #6, #7 & #9: en-US locale number parsing/F2, mobile CSS invariants, quote-aware HTML clipboard & sheet subscription', async () => {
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
  assert.match(shadowCss, /@container rs-root \(max-width:\s*640px\)/);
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

/* ============================================================================
 * 8. Round 1 Performance, GPU Batching, Idle Pause, Grid Layer Cache & UI Polish Tests
 * ============================================================================ */

test('P0: hasCellDecorators gates set_cell_coord_tags & CellCoordTag; WasmBackendAdapter memoizes getCellSnapshot until mutation', () => {
  const registry = new PluginRegistry();
  assert.equal(hasCellDecorators(null), false);
  assert.equal(hasCellDecorators(registry), false);

  // Register non-decorator plugins (toolbar UI slot + custom function)
  registry.register({
    id: 'test.toolbar-only',
    name: 'Toolbar Only',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    toolbarItems: [{ id: 'btn-1', label: 'Export', onExecute() {} }],
  });
  registry.register({
    id: 'test.fn-only',
    name: 'Custom Fn Only',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      {
        name: 'DOUBLE_IT',
        summary: 'Doubles a number',
        syntax: 'DOUBLE_IT(x)',
        parameters: [{ name: 'x', description: 'number' }],
        evaluate: ([x]) => Number(x ?? 0) * 2,
      },
    ],
  });
  assert.equal(hasCellDecorators(registry), false);

  // 1. WasmBackendAdapter must pass set_cell_coord_tags(false) for non-decorator plugins
  const wasmModule = { WorkbookEngine: EngineStub, memory: EngineStub.memory };
  const wasmAdapter = new WasmBackendAdapter({ wasmModule });
  wasmAdapter.attachPluginRegistry(registry);
  const tagCalls = () => wasmAdapter.wasmEngine.calls.filter((c) => c[0] === 'set_cell_coord_tags');
  assert.equal(tagCalls().at(-1)[1], false, 'non-decorator plugins must NOT enable cell coord tags');

  // 2. StandaloneLightBackend must emit 0 CellCoordTag overlays for non-decorator plugins
  const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
  light.attachPluginRegistry(registry);
  const frameWithoutDeco = decodeRsf1Frame(light.renderViewportFrame(0, 0, 0, 600, 400, 1));
  let coordTagsWithout = 0;
  for (let i = 0; i < frameWithoutDeco.header.overlayCount; i++) {
    if (frameWithoutDeco.getOverlay(i).kind === Rsf1OverlayKind.CellCoordTag) coordTagsWithout++;
  }
  assert.equal(coordTagsWithout, 0, 'StandaloneLightBackend must emit 0 CellCoordTag overlays without cell-decorator plugins');

  // 3. Registering a CellDecoratorPlugin enables set_cell_coord_tags(true) & CellCoordTag overlays
  registry.register({
    id: 'test.deco',
    name: 'Cell Deco',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    getLook: () => null,
  });
  assert.equal(hasCellDecorators(registry), true);
  wasmAdapter.attachPluginRegistry(registry);
  assert.equal(tagCalls().at(-1)[1], true, 'cell-decorator plugin must enable set_cell_coord_tags(true)');

  const frameWithDeco = decodeRsf1Frame(light.renderViewportFrame(0, 0, 0, 600, 400, 1));
  let coordTagsWith = 0;
  for (let i = 0; i < frameWithDeco.header.overlayCount; i++) {
    if (frameWithDeco.getOverlay(i).kind === Rsf1OverlayKind.CellCoordTag) coordTagsWith++;
  }
  assert.ok(coordTagsWith > 0, 'cell-decorator plugin must emit CellCoordTag overlays');

  // Unregistering the decorator disables coord tags again
  registry.unregister('test.deco');
  assert.equal(hasCellDecorators(registry), false);
  wasmAdapter.attachPluginRegistry(registry);
  assert.equal(tagCalls().at(-1)[1], false);

  // 4. Memoized getCellSnapshot in WasmBackendAdapter.cache (cleared on mutations)
  const snapCalls = () => wasmAdapter.wasmEngine.calls.filter((c) => c[0] === 'cell_snapshot');
  const s1 = wasmAdapter.getCellSnapshot(0, 2, 3);
  const s2 = wasmAdapter.getCellSnapshot(0, 2, 3);
  const s3 = wasmAdapter.getCellSnapshot(0, 2, 3);
  const s4 = wasmAdapter.getCellSnapshot(0, 2, 3);
  assert.equal(snapCalls().length, 1, '4 identical getCellSnapshot calls must hit cache after 1 FFI parse');
  assert.strictEqual(s1, s2);
  assert.strictEqual(s2, s3);
  assert.strictEqual(s3, s4);

  // Mutation clears cache -> next getCellSnapshot invokes FFI again
  wasmAdapter.setCellInput(0, 2, 3, 'updated');
  const s5 = wasmAdapter.getCellSnapshot(0, 2, 3);
  assert.equal(snapCalls().length, 2, 'setCellInput must invalidate memoized cell_snapshot');
  assert.notEqual(s5.displayText, s1.displayText);

  // Style mutation clears cache
  wasmAdapter.setRangeStyle(0, { startRow: 2, startCol: 3, endRow: 2, endCol: 3 }, { bold: true });
  wasmAdapter.getCellSnapshot(0, 2, 3);
  assert.equal(snapCalls().length, 3, 'setRangeStyle must invalidate memoized cell_snapshot');

  // Undo clears cache
  wasmAdapter.undo();
  wasmAdapter.getCellSnapshot(0, 2, 3);
  assert.equal(snapCalls().length, 4, 'undo must invalidate memoized cell_snapshot');

  // Locale change clears cache
  wasmAdapter.setLocale('en-US');
  wasmAdapter.getCellSnapshot(0, 2, 3);
  assert.equal(snapCalls().length, 5, 'setLocale must invalidate memoized cell_snapshot');

  wasmAdapter.dispose();
});

test('P1: Marching Ants timer pauses on document.hidden / visibilitychange and window blur, resumes on visible + focus, and cleans up on dispose', () => {
  const docListeners = new Map();
  const winListeners = new Map();
  const mockDoc = {
    hidden: false,
    addEventListener(type, fn) {
      if (!docListeners.has(type)) docListeners.set(type, new Set());
      docListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      docListeners.get(type)?.delete(fn);
    },
  };
  const mockWin = {
    addEventListener(type, fn) {
      if (!winListeners.has(type)) winListeners.set(type, new Set());
      winListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      winListeners.get(type)?.delete(fn);
    },
  };
  const fire = (map, type) => {
    for (const fn of [...(map.get(type) ?? [])]) fn();
  };

  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
    extraRanges: [],
    copyRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
    isCut: false,
  });

  const { canvas } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: false,
    doc: mockDoc,
    win: mockWin,
  });

  renderer.renderNow();
  assert.equal(renderer.isMarchingAntsTimerActive, true, 'timer runs while visible & focused with active copy range');

  // Hide document -> pauses timer
  mockDoc.hidden = true;
  fire(docListeners, 'visibilitychange');
  assert.equal(renderer.isMarchingAntsTimerActive, false, 'timer must pause when document.hidden becomes true');

  // Focusing while still hidden must NOT resume timer
  fire(winListeners, 'focus');
  assert.equal(renderer.isMarchingAntsTimerActive, false, 'timer must stay paused while document is hidden');

  // Show document -> resumes timer
  mockDoc.hidden = false;
  fire(docListeners, 'visibilitychange');
  assert.equal(renderer.isMarchingAntsTimerActive, true, 'timer must resume when document becomes visible and focused');

  // Blur window (e.g., native File Open modal dialog) -> pauses timer
  fire(winListeners, 'blur');
  assert.equal(renderer.isMarchingAntsTimerActive, false, 'timer must pause on window blur / modal dialog');

  // Focus window -> resumes timer
  fire(winListeners, 'focus');
  assert.equal(renderer.isMarchingAntsTimerActive, true, 'timer must resume on window focus');

  // Dispose stops timer and removes all host listeners (0 leaks)
  renderer.dispose();
  assert.equal(renderer.isMarchingAntsTimerActive, false);
  assert.equal(docListeners.get('visibilitychange')?.size ?? 0, 0, 'visibilitychange listener must be removed on dispose');
  assert.equal(winListeners.get('blur')?.size ?? 0, 0, 'blur listener must be removed on dispose');
  assert.equal(winListeners.get('focus')?.size ?? 0, 0, 'focus listener must be removed on dispose');
});

test('P1: RSF1 zero-decode geom/style reads, default-bg u32 skip, Pass C coalesced gridlines, Pass D batched borders, and Pass E font/fill/clip batching', () => {
  // 1. readCellGeomInto & readCellStyleInto skip UTF-8 decode completely
  const singleFrame = decodeRsf1Frame(
    encodeRsf1Frame({
      cells: [
        { xPx: 44, yPx: 28, wPx: 120, hPx: 30, bgArgb: 0xffffffff, fgArgb: 0xff22252a, text: 'Tiếng Việt ệộ' },
      ],
    }),
  );
  const geom = createEmptyCellGeom();
  singleFrame.readCellGeomInto(0, geom);
  assert.deepEqual(geom, { xPx: 44, yPx: 28, wPx: 120, hPx: 30 });

  const styled = createEmptyCellCmd();
  styled.text = 'stale';
  singleFrame.readCellStyleInto(0, styled);
  assert.equal(styled.text, '', 'readCellStyleInto must NOT decode UTF-8 text');
  assert.ok(styled.strByteLen > 0, 'strByteLen must still be populated for lazy decode');
  assert.equal(singleFrame.decodeString(styled.strOffset, styled.strByteLen), 'Tiếng Việt ệộ');

  // 2. Build a 12x8 grid with mostly blank default-bg cells, 2 custom-bg cells, 1 merge (2x2),
  //    10 custom borders sharing 2 (color, width, style) groups, short cells + 1 long overflowing cell
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, { bgColor: '#FEF3C7' });
  backend.setCellInput(0, 0, 0, 'Short');
  backend.setCellInput(0, 0, 1, 'Fits');
  backend.setCellInput(0, 0, 2, 'Một chuỗi tiêu đề rất dài vượt quá chiều rộng 120px của ô bảng tính');
  backend.setCellInput(0, 1, 0, 'A2');
  backend.setCellInput(0, 1, 1, 'B2');
  backend.mergeRange(0, { startRow: 2, startCol: 1, endRow: 3, endCol: 2 }); // B3:C4 merged 2x2
  backend.setRangeStyle(
    0,
    { startRow: 0, startCol: 0, endRow: 1, endCol: 2 },
    {
      borders: {
        top: { style: 'thin', color: '#1D6AD0' },
        bottom: { style: 'medium', color: '#BE3B3B' },
      },
    },
  );

  let fontSetCount = 0;
  let measureTextCount = 0;
  const { canvas, ops } = createRecordingCanvas();
  const rawCtx = canvas.getContext('2d');
  let curFont = rawCtx.font;
  Object.defineProperty(rawCtx, 'font', {
    get() {
      return curFont;
    },
    set(v) {
      fontSetCount++;
      curFont = v;
    },
  });
  const origMeasure = rawCtx.measureText.bind(rawCtx);
  rawCtx.measureText = (text) => {
    measureTextCount++;
    return origMeasure(text);
  };

  const renderer = new CanvasViewportRenderer({ canvas, backend, reducedMotion: true });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 400, dpr: 1 }, true);

  // Verify default-bg u32 skip: for ~70 visible cells, only 2 have custom bg -> total cell fillRects on white bg = 0!
  // (1 full-canvas clear + 2 yellow cells + header/selection fills, NEVER 70 per-cell white fillRects!)
  const whiteCellFills = ops.filter(
    (o) => o.op === 'fillRect' && o.fillStyle === 'rgba(255, 255, 255, 1)',
  );
  assert.equal(whiteCellFills.length, 0, 'blank default-bg cells must skip fillRect completely via u32 compare');
  const yellowFills = ops.filter(
    (o) => o.op === 'fillRect' && o.fillStyle === cachedArgbToRgba(cssColorToArgb('#FEF3C7')),
  );
  assert.equal(yellowFills.length, 2, 'only the 2 custom-bg cells should paint custom fillRects');

  // Verify clip-skip: 5 text cells rendered (4 fit inside boxW, 1 overflows) -> only 1 text clip rect!
  const textClipRects = ops.filter(
    (o) => o.op === 'rect' && o.x >= 44 && o.y >= 28 && o.w === 118 && o.h === 28,
  );
  assert.equal(textClipRects.length, 1, 'only the single overflowing text cell should push a per-cell clip rect');

  // Verify Pass D border batching: 6 cells * 2 borders = 12 border segments grouped into strictly 2 strokes!
  const blueBorderStrokes = ops.filter(
    (o) => o.op === 'stroke' && o.strokeStyle === cachedArgbToRgba(cssColorToArgb('#1D6AD0')),
  );
  const redBorderStrokes = ops.filter(
    (o) => o.op === 'stroke' && o.strokeStyle === cachedArgbToRgba(cssColorToArgb('#BE3B3B')),
  );
  assert.equal(blueBorderStrokes.length, 1, 'all thin blue borders must batch into 1 stroke()');
  assert.equal(redBorderStrokes.length, 1, 'all medium red borders must batch into 1 stroke()');

  // Verify Pass C coalesced gridlines: far fewer moveTo segments than 2 * visibleCellCount,
  // AND no vertical line cuts through the interior of merged cell B3:C4 (x = 44 + 240 = 284, y in 88..148)!
  const gridStrokeIdx = ops.findIndex(
    (o) => o.op === 'stroke' && o.strokeStyle === LIGHT_CANVAS_TOKENS.gridLine,
  );
  assert.ok(gridStrokeIdx > 0, 'Pass C gridlines stroke must be emitted');
  let gridBeginIdx = gridStrokeIdx - 1;
  while (gridBeginIdx >= 0 && ops[gridBeginIdx].op !== 'beginPath') gridBeginIdx--;
  const gridMoves = ops.slice(gridBeginIdx, gridStrokeIdx).filter((o) => o.op === 'moveTo');
  const gridLines = ops.slice(gridBeginIdx, gridStrokeIdx).filter((o) => o.op === 'lineTo');
  assert.ok(
    gridMoves.length < 40,
    `coalesced gridlines should emit <40 continuous lines (got ${gridMoves.length}) instead of ~160 per-cell segments`,
  );
  const interiorMergeCut = gridMoves.some((m, idx) => {
    const l = gridLines[idx];
    // Interior vertical line between B and C is at x=284.5; inside merge B3:C4 is y=88..148
    return Math.abs(m.x - 284.5) < 0.2 && Math.abs(l.x - 284.5) < 0.2 && m.y < 118 && l.y > 118;
  });
  assert.equal(interiorMergeCut, false, 'coalesced gridlines must NOT cut through merged cell B3:C4');

  // Verify LRU measureText cache + font tracking: rendering a 2nd frame hits measureText cache (0 new measureText calls!)
  const prevMeasureCount = measureTextCount;
  fontSetCount = 0;
  renderer.renderNow();
  assert.equal(measureTextCount, prevMeasureCount, '2nd frame must hit LRU textWidthCache with 0 measureText calls');
  assert.ok(fontSetCount <= 5, `font state tracking must minimize ctx.font assignments (got ${fontSetCount})`);

  renderer.dispose();
});

test('P1: Two-layer Offscreen Grid Cache skips WASM renderViewportFrame & header FFI on Marching Ants, scrollbar hover & selection moves, and invalidates on edits/scroll/zoom/theme/freeze/renderNow', () => {
  function createBlittableCanvas() {
    const { canvas, ops } = createRecordingCanvas();
    const ctx = canvas.getContext('2d');
    ctx.drawImage = (img, dx, dy) => {
      ops.push({ op: 'drawImage', img, dx, dy });
    };
    return { canvas, ops };
  }

  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setCellInput(0, 0, 0, 'Doanh thu');
  backend.setCellInput(0, 1, 0, '1500000');
  backend.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    extraRanges: [],
    copyRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 0 },
    isCut: false,
  });

  let renderViewportCalls = 0;
  let colWidthCalls = 0;
  const origRender = backend.renderViewportFrame.bind(backend);
  backend.renderViewportFrame = (...args) => {
    renderViewportCalls++;
    return origRender(...args);
  };
  const origColW = backend.getColWidthPx.bind(backend);
  backend.getColWidthPx = (...args) => {
    colWidthCalls++;
    return origColW(...args);
  };

  let nextFrameCb = null;
  const flushRaf = () => {
    const cb = nextFrameCb;
    nextFrameCb = null;
    if (cb) cb(performance.now());
  };

  const { canvas, ops } = createBlittableCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    requestFrame: (cb) => {
      nextFrameCb = cb;
      return 1;
    },
    cancelFrame: () => {
      nextFrameCb = null;
    },
    createOffscreenCanvas: (w, h) => {
      const off = createBlittableCanvas().canvas;
      off.width = w;
      off.height = h;
      return off;
    },
  });

  // 1. Initial full frame builds single opaque ClearType offscreen layer (`alpha: false`)
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  assert.equal(renderer.lastRenderUsedGridCache, false);
  assert.equal(renderViewportCalls, 1);
  assert.equal(ops.filter((o) => o.op === 'drawImage').length, 1, 'full render blits single opaque ClearType base layer');

  // 2. Scrollbar hover -> overlay-only cache HIT (0 renderViewportFrame, 0 header colWidth FFI!)
  ops.length = 0;
  const colWBeforeHover = colWidthCalls;
  renderer.setHoveredScrollbar('y');
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true, 'scrollbar hover must hit grid layer cache');
  assert.equal(renderViewportCalls, 1, 'scrollbar hover must NOT call renderViewportFrame');
  assert.equal(colWidthCalls, colWBeforeHover, 'scrollbar hover must reuse cached header axis layout');
  assert.equal(ops.filter((o) => o.op === 'drawImage').length, 1);

  // 3. Pure selection move -> overlay-only cache HIT via invalidateOverlay() (0 renderViewportFrame!)
  ops.length = 0;
  backend.setSelectionState({
    activeCell: { row: 2, col: 1 },
    primaryRange: { startRow: 2, startCol: 1, endRow: 3, endCol: 2 },
    extraRanges: [],
    copyRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 0 },
    isCut: false,
  });
  renderer.invalidateOverlay();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true, 'pure selection move via invalidateOverlay() must hit grid layer cache');
  assert.equal(renderViewportCalls, 1, 'pure selection move must NOT re-run renderViewportFrame');
  // ActiveCell 2px inner ring must reflect the NEW position (row 2, col 1 -> x=164, y=88)
  const activeRing = ops.find(
    (o) => o.op === 'strokeRect' && o.lineWidth === 2 && o.x === 165 && o.y === 89,
  );
  assert.ok(activeRing, 'overlay-only selection move must paint updated ActiveCell ring at (2, 1)');

  // 4. Data edit -> cache MISS!
  backend.setCellInput(0, 1, 0, '2500000');
  renderer.invalidate();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'cell edit must invalidate grid layer cache');
  assert.equal(renderViewportCalls, 2);

  // 5. Style edit -> cache MISS!
  backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { bold: true });
  renderer.invalidate();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'style edit must invalidate grid layer cache');
  assert.equal(renderViewportCalls, 3);

  // 6. Scroll -> cache MISS!
  renderer.setViewport({ scrollY: 60 }, false);
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'scroll must invalidate grid layer cache');
  assert.equal(renderViewportCalls, 4);

  // 7. Zoom -> cache MISS!
  renderer.setViewport({ zoom: 1.25 }, false);
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'zoom must invalidate grid layer cache');
  assert.equal(renderViewportCalls, 5);

  // 8. Theme change -> cache MISS!
  renderer.setTheme('dark');
  assert.equal(renderer.lastRenderUsedGridCache, false, 'theme change must invalidate grid layer cache');
  assert.equal(renderViewportCalls, 6);

  // 9. Freeze change -> cache MISS!
  backend.setFreezePanes(0, 1, 1);
  renderer.invalidate();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'freeze panes change must invalidate grid layer cache');
  assert.equal(renderViewportCalls, 7);

  // 10. Explicit forced renderNow() -> cache MISS!
  renderer.renderNow();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'explicit renderNow() must always force fresh rebuild');
  assert.equal(renderViewportCalls, 8);

  renderer.dispose();
});

test('P1/P2: HiDPI 125%/150% crispLine, 18px Vietnamese peer pill, 20px top-align padding, unwrapped \\n, CSS tokens & idle mirror caret', () => {
  // 1. HiDPI 125% & 150% crispLine lands on exact physical pixel center (N + 0.5)
  assert.equal(crispLine(120, 1), 120.5);
  assert.equal(crispLine(120, 2), 120.25);
  assert.ok(Math.abs(crispLine(101, 1.5) * 1.5 - 152.5) < 1e-9, '150% DPR odd coord must center on physical pixel 152.5');
  assert.ok(Math.abs(crispLine(101, 1.25) * 1.25 - 126.5) < 1e-9, '125% DPR odd coord must center on physical pixel 126.5');

  // 2. CSS tokens fixed (no undefined --rs-bg-pressed or --rs-selected-header-bg) + idle caret-color: transparent
  const css = buildSpreadsheetShadowCss();
  assert.equal(css.includes('--rs-bg-pressed'), false, 'undefined --rs-bg-pressed must be replaced with --rs-bg-active');
  assert.equal(css.includes('--rs-selected-header-bg'), false, 'undefined --rs-selected-header-bg must be replaced with --rs-accent-soft');
  assert.match(css, /\.rs-filter-color-text-btn:hover\s*\{[^}]*var\(--rs-bg-active\)/);
  assert.match(css, /\.rs-filter-color-text-btn\[aria-pressed='true'\]\s*\{[^}]*var\(--rs-accent-soft\)/);
  assert.match(css, /\.rs-cell-mirror\s*\{[^}]*caret-color:\s*transparent/);

  // 3. Vietnamese 20px top-align padding, unwrapped \n sanitization, and 18px Peer Presence pill
  const frameBuf = encodeRsf1Frame({
    paneCount: 1,
    cells: [
      {
        xPx: 44,
        yPx: 28,
        wPx: 140,
        hPx: 20, // Minimum 20px row, top-aligned Vietnamese stacked diacritics
        bgArgb: 0xffffffff,
        fgArgb: 0xff22252a,
        text: 'ẤỂệộạ',
        style: { hAlign: Rsf1HAlign.Left, vAlign: Rsf1VAlign.Top },
      },
      {
        xPx: 44,
        yPx: 48,
        wPx: 140,
        hPx: 30,
        bgArgb: 0xffffffff,
        fgArgb: 0xff22252a,
        text: 'Dòng 1\r\nDòng 2\nDòng 3',
        style: { hAlign: Rsf1HAlign.Left, vAlign: Rsf1VAlign.Middle, wrap: false },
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
        rawStrOffset: 2,
      },
      {
        kind: Rsf1OverlayKind.PeerPresence,
        pane: Rsf1PaneId.BottomRight,
        flags: 0 | Rsf1PeerOverlayFlags.ShowNameTag,
        xPx: 200,
        yPx: 88,
        wPx: 120,
        hPx: 30,
        label: 'Nguyễn Đức Quý',
        aux: 9,
      },
    ],
  });

  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const { canvas, ops } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend, reducedMotion: true });
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 });
  ops.length = 0;
  renderer.paintDecodedFrame(decodeRsf1Frame(frameBuf), backend.getSheetMetrics(0), 0);

  // 20px top-aligned row: yPx=28, lineHeightPx=18 -> vPad=1 -> startCenterY = 28 + 1 + 9 = 38 (bottom = 47 <= 28 + 19!)
  const viTopOp = ops.find((o) => o.op === 'fillText' && o.text === 'ẤỂệộạ');
  assert.ok(viTopOp, '20px top-aligned Vietnamese cell must render');
  assert.equal(viTopOp.y, 38, 'top-aligned text on 20px row must relax top padding to 1px so bottom dots never clip');

  // Unwrapped cell with embedded \r\n and \n renders clean space-separated single line
  const unwrapOp = ops.find((o) => o.op === 'fillText' && o.text === 'Dòng 1 Dòng 2 Dòng 3');
  assert.ok(unwrapOp, 'unwrapped cell must replace embedded newlines with spaces');

  // Peer pill height must be 18px (docs/DESIGN.md §3.5): cell at yPx=88 with blank cell above -> pill y=70..88
  const peerFillIdx = ops.findIndex(
    (o) => o.op === 'fill' && o.fillStyle === PEER_PRESENCE_PALETTE[0].tagFill,
  );
  assert.ok(peerFillIdx > 0, 'Peer presence pill fill must be painted');
  let pillBeginIdx = peerFillIdx - 1;
  while (pillBeginIdx >= 0 && ops[pillBeginIdx].op !== 'beginPath') pillBeginIdx--;
  const pillYs = ops
    .slice(pillBeginIdx, peerFillIdx)
    .filter((o) => typeof o.y === 'number')
    .map((o) => o.y);
  const pillHeight = Math.max(...pillYs) - Math.min(...pillYs);
  assert.equal(pillHeight, 18, `Peer presence pill height must be 18px (got ${pillHeight}px)`);

  // 4. InputController sets caretColor: 'transparent' when idle and visible color when editing
  const textarea = createMockTextarea();
  const input = new SpreadsheetInputController({ backend, renderer, textarea });
  input.selectCell(0, 0);
  assert.equal(textarea.style.caretColor, 'transparent', 'idle cell mirror must hide caret');
  input.handleKeyDown({ key: 'F2' });
  assert.notEqual(textarea.style.caretColor, 'transparent', 'active cell editor must restore caret');
  input.handleKeyDown({ key: 'Escape' });
  assert.equal(textarea.style.caretColor, 'transparent', 'canceling edit must hide caret again');

  input.dispose();
  renderer.dispose();
});

test('P1/P2 DOM: updateStatusBar preserves Zoom <select> node, renderSheetTabs diffs without teardown, formulaResizer cleans pointercancel/disconnect, DPI matchMedia updates dpr', () => {
  // Minimal DOM environment exercising real RSpreadsheetElement lifecycle & DOM diffing
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevHTMLElement = globalThis.HTMLElement;
  const prevCustomEvent = globalThis.CustomEvent;

  const winListeners = new Map();
  const dprQueries = [];
  let mockDpr = 1;

  class MiniEl {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.ownerDocument = globalThis.document;
      this.className = '';
      this.dataset = {};
      this.style = {
        setProperty(k, v) {
          this[k] = v;
        },
      };
      this.attrs = new Map();
      this.children = [];
      this.parentElement = null;
      this.listeners = new Map();
      this.hidden = false;
      this.disabled = false;
      this.tabIndex = 0;
      this.value = '';
      this.textContent = '';
      this.title = '';
      this.readOnly = false;
      this.offsetHeight = 32;
      this.offsetWidth = 100;
      this._clientWidthReads = 0;
      this._innerHtml = '';
    }
    get clientWidth() {
      this._clientWidthReads++;
      return 800;
    }
    get clientHeight() {
      this._clientWidthReads++;
      return 500;
    }
    get options() {
      return this.children.filter((c) => c.tagName === 'OPTION');
    }
    get innerHTML() {
      return this._innerHtml;
    }
    set innerHTML(v) {
      this._innerHtml = String(v);
      for (const c of this.children) c.parentElement = null;
      this.children = [];
      if (this._innerHtml.includes('rs-swatch-bar')) {
        const bar = new MiniEl('span');
        bar.className = 'rs-swatch-bar';
        this.appendChild(bar);
      }
    }
    get childElementCount() {
      return this.children.length;
    }
    get isConnected() {
      return true;
    }
    setAttribute(k, v) {
      this.attrs.set(k, String(v));
    }
    getAttribute(k) {
      return this.attrs.get(k) ?? null;
    }
    hasAttribute(k) {
      return this.attrs.has(k);
    }
    appendChild(child) {
      if (child && typeof child === 'object') {
        if (child.parentElement) {
          const idx = child.parentElement.children.indexOf(child);
          if (idx >= 0) child.parentElement.children.splice(idx, 1);
        }
        child.parentElement = this;
        this.children.push(child);
      }
      return child;
    }
    append(...nodes) {
      for (const n of nodes) this.appendChild(n);
    }
    prepend(...nodes) {
      for (const n of nodes.reverse()) {
        if (n && typeof n === 'object') {
          if (n.parentElement) {
            const idx = n.parentElement.children.indexOf(n);
            if (idx >= 0) n.parentElement.children.splice(idx, 1);
          }
          n.parentElement = this;
          this.children.unshift(n);
        }
      }
    }
    insertBefore(node, ref) {
      if (!ref) return this.appendChild(node);
      if (node.parentElement) {
        const old = node.parentElement.children.indexOf(node);
        if (old >= 0) node.parentElement.children.splice(old, 1);
      }
      const idx = this.children.indexOf(ref);
      node.parentElement = this;
      if (idx < 0) this.children.push(node);
      else this.children.splice(idx, 0, node);
      return node;
    }
    remove() {
      if (!this.parentElement) return;
      const idx = this.parentElement.children.indexOf(this);
      if (idx >= 0) this.parentElement.children.splice(idx, 1);
      this.parentElement = null;
    }
    contains(target) {
      if (target === this) return true;
      return this.children.some((c) => typeof c.contains === 'function' && c.contains(target));
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      for (const fn of [...(this.listeners.get(ev.type) ?? [])]) fn(ev);
      return true;
    }
    getBoundingClientRect() {
      return { left: 0, top: 0, width: 800, height: 500, right: 800, bottom: 500 };
    }
    getContext() {
      return createRecordingCanvas().canvas.getContext('2d');
    }
    focus() {}
    querySelector(sel) {
      this._querySelectorCalls = (this._querySelectorCalls ?? 0) + 1;
      const cls = sel.startsWith('.') ? sel.slice(1) : null;
      const walk = (node) => {
        for (const c of node.children) {
          if (cls && c.className.split(/\s+/).includes(cls)) return c;
          const nested = walk(c);
          if (nested) return nested;
        }
        return null;
      };
      return walk(this);
    }
    querySelectorAll(sel) {
      const cls = sel.startsWith('.') ? sel.slice(1) : null;
      const out = [];
      const walk = (node) => {
        for (const c of node.children) {
          if (cls && c.className.split(/\s+/).includes(cls)) out.push(c);
          walk(c);
        }
      };
      walk(this);
      return out;
    }
  }

  class MiniHost extends MiniEl {
    constructor() {
      super('r-spreadsheet');
      this.shadowRoot = null;
    }
    attachShadow() {
      this.shadowRoot = new MiniEl('shadow-root');
      return this.shadowRoot;
    }
  }

  globalThis.document = {
    hidden: false,
    defaultView: null,
    createElement: (tag) => new MiniEl(tag),
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.window = {
    get devicePixelRatio() {
      return mockDpr;
    },
    matchMedia(query) {
      const listeners = new Set();
      const mq = {
        media: query,
        matches: false,
        addEventListener(type, fn) {
          if (type === 'change') listeners.add(fn);
        },
        removeEventListener(type, fn) {
          if (type === 'change') listeners.delete(fn);
        },
        _fire() {
          for (const fn of [...listeners]) fn({ matches: false });
        },
        _count: () => listeners.size,
      };
      if (query.includes('dppx')) dprQueries.push(mq);
      return mq;
    },
    addEventListener(type, fn) {
      if (!winListeners.has(type)) winListeners.set(type, new Set());
      winListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      winListeners.get(type)?.delete(fn);
    },
  };
  globalThis.document.defaultView = globalThis.window;
  globalThis.HTMLElement = MiniHost;
  globalThis.CustomEvent = class {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail;
    }
  };

  try {
    // Construct controller + internal fields cleanly via a minimal subclass bound to MiniHost methods
    const el = new (class TestEl extends RSpreadsheetElement {})();
    el.ownerDocument = globalThis.document;
    el.attrs = new Map([['locale', 'vi-VN']]);
    el.listeners = new Map();
    el.shadowRoot = null;
    el.attachShadow = MiniHost.prototype.attachShadow;
    el.setAttribute = MiniHost.prototype.setAttribute;
    el.getAttribute = MiniHost.prototype.getAttribute;
    el.hasAttribute = MiniHost.prototype.hasAttribute;
    el.dispatchEvent = MiniHost.prototype.dispatchEvent;

    el.connectedCallback();

    // 1. Zoom <select> DOM node identity preserved & 0 toolbar querySelector calls across arrow keys/edits/presence!
    const toolbar = el.shadowRoot.querySelector('.rs-toolbar');
    toolbar._querySelectorCalls = 0;
    const zoomBefore = el.shadowRoot.querySelector('.rs-zoom-select');
    assert.ok(zoomBefore, 'Zoom <select> must exist in status bar');
    const tabsBefore = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.equal(tabsBefore.length, 1);
    const firstTabBefore = tabsBefore[0];

    el.backend.setCellInput(0, 0, 0, 'Xin chào');
    el.backend.setSelectionState({
      activeCell: { row: 0, col: 0 },
      primaryRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
      extraRanges: [],
      copyRange: null,
      isCut: false,
    });
    el.controller.backend.setPeerPresences([
      { peerId: 2, displayName: 'An', colorSlot: 1, activeSheetId: 1, cursor: { row: 1, col: 1 } },
    ]);
    el.syncDomChrome();
    assert.equal(toolbar._querySelectorCalls, 0, 'syncToolbarActiveStates must use cached button/select maps with 0 querySelector calls');

    const zoomAfter = el.shadowRoot.querySelector('.rs-zoom-select');
    assert.strictEqual(zoomAfter, zoomBefore, 'updateStatusBar must reuse the exact Zoom <select> DOM node (no innerHTML teardown)');
    const tabsAfter = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.strictEqual(tabsAfter[0], firstTabBefore, 'renderSheetTabs must reuse unchanged .rs-sheet-tab DOM nodes');

    // Adding a sheet creates a new tab; switching active sheet updates aria-selected in-place without recreating tabs!
    el.backend.addSheet('Sheet2');
    el.syncDomChrome();
    const twoTabs = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.equal(twoTabs.length, 2);
    const tab0Ref = twoTabs[0];
    const tab1Ref = twoTabs[1];
    el.backend.setActiveSheetIndex(0);
    el.syncDomChrome();
    const twoTabsAfterSwitch = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.strictEqual(twoTabsAfterSwitch[0], tab0Ref, 'sheet switch must update aria-selected in-place without recreating tabs');
    assert.strictEqual(twoTabsAfterSwitch[1], tab1Ref);
    assert.equal(tab0Ref.getAttribute('aria-selected'), 'true');
    assert.equal(tab1Ref.getAttribute('aria-selected'), 'false');

    // 2. Wheel event does NOT read stage.clientWidth/clientHeight (zero forced synchronous layout reflow!)
    const stage = el.shadowRoot.querySelector('.rs-canvas-stage');
    stage._clientWidthReads = 0;
    stage.dispatchEvent({
      type: 'wheel',
      deltaMode: 0,
      deltaX: 0,
      deltaY: 60,
      shiftKey: false,
      ctrlKey: false,
      preventDefault() {},
    });
    assert.equal(stage._clientWidthReads, 0, 'wheel handler must NOT force layout reflow via stage.clientWidth/clientHeight');

    // 3. formulaResizer cleans up window listeners on pointercancel AND on disconnectedCallback!
    const resizer = el.shadowRoot.querySelector('.rs-formula-resizer');
    assert.ok(resizer);
    resizer.dispatchEvent({ type: 'pointerdown', clientY: 100, preventDefault() {} });
    assert.equal(winListeners.get('pointermove')?.size ?? 0, 1);
    assert.equal(winListeners.get('pointercancel')?.size ?? 0, 1);
    for (const fn of [...(winListeners.get('pointercancel') ?? [])]) fn({ type: 'pointercancel' });
    assert.equal(winListeners.get('pointermove')?.size ?? 0, 0, 'pointercancel must clean up formulaResizer pointermove listener');
    assert.equal(winListeners.get('pointerup')?.size ?? 0, 0);
    assert.equal(winListeners.get('pointercancel')?.size ?? 0, 0);

    // Mid-drag disconnect also cleans up window listeners!
    resizer.dispatchEvent({ type: 'pointerdown', clientY: 100, preventDefault() {} });
    assert.equal(winListeners.get('pointermove')?.size ?? 0, 1);

    // 4. Multi-monitor DPI matchMedia updates renderer.dpr on change and cleans up on disconnect!
    assert.ok(dprQueries.length >= 1, 'setupMediaAndResizeObservers must subscribe to (resolution: ...dppx)');
    mockDpr = 1.5;
    dprQueries.at(-1)._fire();
    assert.equal(el.renderer.viewport.dpr, 1.5, 'DPI matchMedia change must update renderer dpr to 1.5');
    assert.equal(dprQueries.at(-1).media, '(resolution: 1.5dppx)', 'DPI listener must re-arm for new DPR');

    el.disconnectedCallback();
    assert.equal(winListeners.get('pointermove')?.size ?? 0, 0, 'disconnectedCallback must clean up active formulaResizer listeners');
    assert.equal(dprQueries.at(-1)._count(), 0, 'disconnectedCallback must clean up DPI matchMedia listener');
  } finally {
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
    globalThis.HTMLElement = prevHTMLElement;
    globalThis.CustomEvent = prevCustomEvent;
  }
});

test('R2 P0 #24-3: invalidate() busts grid cache on external decorator/volatile updates, input-controller arrows hit invalidateOverlay(), and RemoteHostBackendAdapter loadBytes/getSharedFrameSlice stay fresh', async () => {
  function createBlittableCanvas() {
    const { canvas, ops } = createRecordingCanvas();
    const ctx = canvas.getContext('2d');
    ctx.drawImage = (img, dx, dy) => {
      ops.push({ op: 'drawImage', img, dx, dy });
    };
    return { canvas, ops };
  }

  // 1. CellDecoratorPlugin external state change + renderer.invalidate() MUST bust grid cache!
  let decoColor = '#FEF3C7';
  const registry = new PluginRegistry();
  registry.register({
    id: 'r2-ext-state-deco',
    name: 'External State Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    getLook(ctx) {
      return ctx.row === 0 && ctx.col === 0 ? { backColor: decoColor } : null;
    },
  });

  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.attachPluginRegistry(registry);
  backend.setCellInput(0, 0, 0, 'KPI');

  let renderViewportCalls = 0;
  const origRender = backend.renderViewportFrame.bind(backend);
  backend.renderViewportFrame = (...args) => {
    renderViewportCalls++;
    return origRender(...args);
  };

  let nextFrameCb = null;
  const flushRaf = () => {
    const cb = nextFrameCb;
    nextFrameCb = null;
    if (cb) cb(performance.now());
  };

  const offscreenCanvases = [];
  const { canvas } = createBlittableCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    pluginRegistry: registry,
    reducedMotion: true,
    requestFrame: (cb) => {
      nextFrameCb = cb;
      return 1;
    },
    cancelFrame: () => {
      nextFrameCb = null;
    },
    createOffscreenCanvas: (w, h) => {
      const rec = createBlittableCanvas();
      rec.canvas.width = w;
      rec.canvas.height = h;
      offscreenCanvases.push(rec);
      return rec.canvas;
    },
  });

  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  assert.equal(renderViewportCalls, 1);
  assert.equal(renderer.lastRenderUsedGridCache, false);
  const baseOps = offscreenCanvases[0].ops;
  assert.ok(
    baseOps.some((o) => o.op === 'fillRect' && o.fillStyle === '#FEF3C7'),
    'initial render must paint decorator color #FEF3C7',
  );

  // Arrow-key navigation via SpreadsheetInputController MUST call invalidateOverlay() -> cache HIT!
  const textarea = createMockTextarea();
  const input = new SpreadsheetInputController({ backend, renderer, textarea });
  input.selectCell(0, 0);
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true, 'selectCell must hit grid cache via invalidateOverlay()');
  assert.equal(renderViewportCalls, 1);
  input.handleKeyDown({ key: 'ArrowRight' });
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true, 'ArrowRight must hit grid cache via invalidateOverlay()');
  assert.equal(renderViewportCalls, 1, 'arrow navigation must incur 0 extra renderViewportFrame calls');

  // Mutate decorator external state WITHOUT bumping backend contentVersion, then call renderer.invalidate()!
  baseOps.length = 0;
  decoColor = '#DCFCE7';
  renderer.invalidate();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, false, 'explicit invalidate() MUST bust offscreen grid layer cache');
  assert.equal(renderViewportCalls, 2, 'explicit invalidate() must call renderViewportFrame');
  assert.ok(
    baseOps.some((o) => o.op === 'fillRect' && o.fillStyle === '#DCFCE7'),
    'rebuilt base layer must paint updated decorator color #DCFCE7 (never stale #FEF3C7)',
  );

  input.dispose();
  renderer.dispose();

  // 2. RemoteHostBackendAdapter.loadBytes (invokeBinary early return) bumps contentVersion!
  const remoteBinary = new RemoteHostBackendAdapter({
    postCommand() {},
    async invokeBinary() {
      return new Uint8Array(0);
    },
  });
  const verBefore = remoteBinary.getContentVersion();
  assert.equal(typeof verBefore, 'number');
  await remoteBinary.loadBytes(new Uint8Array([0x50, 0x4b, 0x03, 0x04]), false);
  assert.equal(
    remoteBinary.getContentVersion(),
    verBefore + 1,
    'RemoteHostBackendAdapter.loadBytes with invokeBinary must bump contentVersion',
  );

  // 3. RemoteHostBackendAdapter with getSharedFrameSlice (without attachSharedBuffer) disables grid cache hits!
  let sharedSliceCalls = 0;
  const freshFrame = encodeRsf1Frame({
    cells: [{ xPx: 44, yPx: 28, wPx: 120, hPx: 30, bgArgb: 0xffffffff, fgArgb: 0xff22252a, text: 'Host' }],
  });
  const remoteSlice = new RemoteHostBackendAdapter({
    postCommand() {},
    getSharedFrameSlice() {
      sharedSliceCalls++;
      return { buffer: freshFrame.buffer, byteOffset: freshFrame.byteOffset, byteLength: freshFrame.byteLength };
    },
  });
  assert.equal(
    remoteSlice.getContentVersion(),
    undefined,
    'RemoteHostBackendAdapter with getSharedFrameSlice & no attachSharedBuffer must return undefined contentVersion',
  );

  let sliceRaf = null;
  const sliceCanvas = createBlittableCanvas().canvas;
  const sliceRenderer = new CanvasViewportRenderer({
    canvas: sliceCanvas,
    backend: remoteSlice,
    reducedMotion: true,
    requestFrame: (cb) => {
      sliceRaf = cb;
      return 1;
    },
    cancelFrame: () => {
      sliceRaf = null;
    },
    createOffscreenCanvas: (w, h) => {
      const c = createBlittableCanvas().canvas;
      c.width = w;
      c.height = h;
      return c;
    },
  });
  sliceRenderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  assert.equal(sharedSliceCalls, 1);
  // Even invalidateOverlay() MUST bypass cache when getContentVersion() returns undefined!
  sliceRenderer.invalidateOverlay();
  if (sliceRaf) sliceRaf(performance.now());
  assert.equal(sliceRenderer.lastRenderUsedGridCache, false, 'getSharedFrameSlice without attachSharedBuffer must disable grid cache hits');
  assert.equal(sharedSliceCalls, 2);
  sliceRenderer.dispose();
});

test('R2 P1 #26-2: setExternalPaused & <r-spreadsheet>.setAnimationsPaused(true/false) stop & resume Marching Ants timer cleanly', () => {
  const docListeners = new Map();
  const winListeners = new Map();
  const mockDoc = {
    hidden: false,
    addEventListener(type, fn) {
      if (!docListeners.has(type)) docListeners.set(type, new Set());
      docListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      docListeners.get(type)?.delete(fn);
    },
  };
  const mockWin = {
    addEventListener(type, fn) {
      if (!winListeners.has(type)) winListeners.set(type, new Set());
      winListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      winListeners.get(type)?.delete(fn);
    },
  };
  const fire = (map, type) => {
    for (const fn of [...(map.get(type) ?? [])]) fn();
  };

  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    extraRanges: [],
    copyRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 },
    isCut: false,
  });

  const { canvas } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: false,
    doc: mockDoc,
    win: mockWin,
  });

  renderer.renderNow();
  assert.equal(renderer.isMarchingAntsTimerActive, true);
  assert.equal(renderer.isExternalPaused, false);

  // Pause for native OS modal dialog -> timer stops immediately
  renderer.setExternalPaused(true);
  assert.equal(renderer.isExternalPaused, true);
  assert.equal(renderer.isMarchingAntsTimerActive, false, 'setExternalPaused(true) must immediately stop antsTimer');

  // Window focus, visibilitychange, and renderNow MUST NOT resume timer while externalPaused is true
  fire(winListeners, 'focus');
  fire(docListeners, 'visibilitychange');
  renderer.renderNow();
  assert.equal(renderer.isMarchingAntsTimerActive, false, 'timer must remain stopped while externalPaused is true');

  // If document is hidden when external pause clears, timer must stay stopped until visible
  mockDoc.hidden = true;
  fire(docListeners, 'visibilitychange');
  renderer.setExternalPaused(false);
  assert.equal(renderer.isMarchingAntsTimerActive, false, 'must stay paused if document.hidden is still true');

  // All pause conditions clear -> resumes cleanly!
  mockDoc.hidden = false;
  fire(docListeners, 'visibilitychange');
  assert.equal(renderer.isMarchingAntsTimerActive, true, 'must resume once externalPaused=false, visible, and focused');

  renderer.dispose();
});

test('R2 P1 #26-1, #26-4, #24-8 & #26-2 DOM: hide-app-actions, flat, cancelable rs-print-request, cachedStageWidth=0 fallback, and el.setAnimationsPaused', () => {
  const css = buildSpreadsheetShadowCss();
  assert.match(css, /:host\(\[flat\]\)\s+\.rs-root[\s\S]*border:\s*none[\s\S]*border-radius:\s*0[\s\S]*box-shadow:\s*none/);

  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevHTMLElement = globalThis.HTMLElement;
  const prevCustomEvent = globalThis.CustomEvent;
  const prevResizeObserver = globalThis.ResizeObserver;

  let roCallback = null;
  let stageRectWidth = 0;
  let stageRectHeight = 0;
  let stageClientWidth = 420;
  let stageClientHeight = 300;

  class MiniEl {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.ownerDocument = globalThis.document;
      this.className = '';
      this.dataset = {};
      this.style = {
        setProperty(k, v) {
          this[k] = v;
        },
      };
      this.attrs = new Map();
      this.children = [];
      this.parentElement = null;
      this.listeners = new Map();
      this.hidden = false;
      this.disabled = false;
      this.tabIndex = 0;
      this.value = '';
      this.textContent = '';
      this.title = '';
      this.readOnly = false;
      this.offsetHeight = 32;
      this.offsetWidth = 100;
      this._innerHtml = '';
    }
    get clientWidth() {
      return this.className.includes('rs-canvas-stage') ? stageClientWidth : 420;
    }
    get clientHeight() {
      return this.className.includes('rs-canvas-stage') ? stageClientHeight : 300;
    }
    get options() {
      return this.children.filter((c) => c.tagName === 'OPTION');
    }
    get innerHTML() {
      return this._innerHtml;
    }
    set innerHTML(v) {
      this._innerHtml = String(v);
      for (const c of this.children) c.parentElement = null;
      this.children = [];
      if (this._innerHtml.includes('rs-swatch-bar')) {
        const bar = new MiniEl('span');
        bar.className = 'rs-swatch-bar';
        this.appendChild(bar);
      }
    }
    get childElementCount() {
      return this.children.length;
    }
    get isConnected() {
      return true;
    }
    setAttribute(k, v) {
      const old = this.attrs.has(k) ? this.attrs.get(k) : null;
      const next = String(v);
      this.attrs.set(k, next);
      this.attributeChangedCallback?.(k, old, next);
    }
    removeAttribute(k) {
      const old = this.attrs.has(k) ? this.attrs.get(k) : null;
      if (old !== null) {
        this.attrs.delete(k);
        this.attributeChangedCallback?.(k, old, null);
      }
    }
    getAttribute(k) {
      return this.attrs.get(k) ?? null;
    }
    hasAttribute(k) {
      return this.attrs.has(k);
    }
    appendChild(child) {
      if (child && typeof child === 'object') {
        if (child.parentElement) {
          const idx = child.parentElement.children.indexOf(child);
          if (idx >= 0) child.parentElement.children.splice(idx, 1);
        }
        child.parentElement = this;
        this.children.push(child);
      }
      return child;
    }
    append(...nodes) {
      for (const n of nodes) this.appendChild(n);
    }
    prepend(...nodes) {
      for (const n of nodes.reverse()) {
        if (n && typeof n === 'object') {
          if (n.parentElement) {
            const idx = n.parentElement.children.indexOf(n);
            if (idx >= 0) n.parentElement.children.splice(idx, 1);
          }
          n.parentElement = this;
          this.children.unshift(n);
        }
      }
    }
    insertBefore(node, ref) {
      if (!ref) return this.appendChild(node);
      if (node.parentElement) {
        const old = node.parentElement.children.indexOf(node);
        if (old >= 0) node.parentElement.children.splice(old, 1);
      }
      const idx = this.children.indexOf(ref);
      node.parentElement = this;
      if (idx < 0) this.children.push(node);
      else this.children.splice(idx, 0, node);
      return node;
    }
    remove() {
      if (!this.parentElement) return;
      const idx = this.parentElement.children.indexOf(this);
      if (idx >= 0) this.parentElement.children.splice(idx, 1);
      this.parentElement = null;
    }
    contains(target) {
      if (target === this) return true;
      return this.children.some((c) => typeof c.contains === 'function' && c.contains(target));
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      for (const fn of [...(this.listeners.get(ev.type) ?? [])]) fn(ev);
      return !ev.defaultPrevented;
    }
    getBoundingClientRect() {
      if (this.className.includes('rs-canvas-stage')) {
        return { left: 0, top: 0, width: stageRectWidth, height: stageRectHeight, right: stageRectWidth, bottom: stageRectHeight };
      }
      return { left: 0, top: 0, width: 420, height: 300, right: 420, bottom: 300 };
    }
    getContext() {
      return createRecordingCanvas().canvas.getContext('2d');
    }
    focus() {}
    querySelector(sel) {
      return this.querySelectorAll(sel)[0] ?? null;
    }
    querySelectorAll(sel) {
      const cls = sel.startsWith('.') ? sel.slice(1) : null;
      const cmdMatch = /^\[data-cmd="([^"]+)"\]$/.exec(sel);
      const out = [];
      const walk = (node) => {
        for (const c of node.children) {
          if (cls && c.className.split(/\s+/).includes(cls)) out.push(c);
          else if (cmdMatch && c.dataset['cmd'] === cmdMatch[1]) out.push(c);
          walk(c);
        }
      };
      walk(this);
      return out;
    }
  }

  class MiniHost extends MiniEl {
    constructor() {
      super('r-spreadsheet');
      this.shadowRoot = null;
    }
    attachShadow() {
      this.shadowRoot = new MiniEl('shadow-root');
      return this.shadowRoot;
    }
  }

  globalThis.document = {
    hidden: false,
    defaultView: null,
    createElement: (tag) => new MiniEl(tag),
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.window = {
    devicePixelRatio: 1,
    matchMedia() {
      return { matches: false, addEventListener() {}, removeEventListener() {} };
    },
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.document.defaultView = globalThis.window;
  globalThis.HTMLElement = MiniHost;
  globalThis.CustomEvent = class {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail;
      this.bubbles = Boolean(init.bubbles);
      this.composed = Boolean(init.composed);
      this.cancelable = Boolean(init.cancelable);
      this.defaultPrevented = false;
    }
    preventDefault() {
      if (this.cancelable) this.defaultPrevented = true;
    }
  };
  globalThis.ResizeObserver = class {
    constructor(cb) {
      roCallback = cb;
    }
    observe() {}
    disconnect() {}
  };

  function makeEl() {
    const el = new (class TestEl extends RSpreadsheetElement {})();
    el.ownerDocument = globalThis.document;
    el.attrs = new Map([['locale', 'vi-VN']]);
    el.listeners = new Map();
    el.shadowRoot = null;
    el.attachShadow = MiniHost.prototype.attachShadow;
    el.setAttribute = MiniHost.prototype.setAttribute;
    el.removeAttribute = MiniHost.prototype.removeAttribute;
    el.getAttribute = MiniHost.prototype.getAttribute;
    el.hasAttribute = MiniHost.prototype.hasAttribute;
    el.addEventListener = MiniHost.prototype.addEventListener;
    el.removeEventListener = MiniHost.prototype.removeEventListener;
    el.dispatchEvent = MiniHost.prototype.dispatchEvent;
    return el;
  }

  try {
    // 1. Observed attributes include hide-app-actions & flat
    assert.ok(RSpreadsheetElement.observedAttributes.includes('hide-app-actions'));
    assert.ok(RSpreadsheetElement.observedAttributes.includes('flat'));

    // 2. Desktop / Embedded host mode: hide-app-actions + flat + pre-mount setAnimationsPaused(true)
    const el = makeEl();
    el.setAttribute('hide-app-actions', '');
    el.setAttribute('flat', '');
    el.setAnimationsPaused(true);
    el.connectedCallback();

    assert.equal(el.hideAppActions, true);
    assert.equal(el.flat, true);
    const root = el.shadowRoot.querySelector('.rs-root');
    assert.equal(root.dataset['flat'], 'true');
    assert.equal(root.dataset['hideAppActions'], 'true');
    assert.equal(el.renderer.isExternalPaused, true, 'pre-mount setAnimationsPaused(true) must persist onto renderer');

    // Group 7 is absent and toolbar does NOT end with a dangling separator
    const toolbar = el.shadowRoot.querySelector('.rs-toolbar');
    assert.equal(toolbar.querySelector('[data-cmd="toggle-theme"]'), null, 'hide-app-actions must hide Group 7 buttons');
    assert.notEqual(
      toolbar.children.at(-1)?.className,
      'rs-tb-sep',
      'hiding Group 7 must not leave a trailing dangling separator',
    );

    // Marching Ants stays paused while setAnimationsPaused(true) and resumes on setAnimationsPaused(false)
    el.backend.setSelectionState({
      activeCell: { row: 0, col: 0 },
      primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      extraRanges: [],
      copyRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      isCut: false,
    });
    el.renderer.renderNow();
    assert.equal(el.renderer.isMarchingAntsTimerActive, false);
    el.setAnimationsPaused(false);
    assert.equal(el.renderer.isMarchingAntsTimerActive, true);
    el.setAnimationsPaused(true);
    assert.equal(el.renderer.isMarchingAntsTimerActive, false);

    // Ctrl+P with hide-app-actions + desktop rs-print-request listener -> listener handles it, core modal stays CLOSED!
    const printEvents = [];
    const onPrint = (e) => {
      printEvents.push(e);
      e.preventDefault();
    };
    el.addEventListener('rs-print-request', onPrint);
    let keyPrevented = false;
    let keyStopped = false;
    const handledWithListener = el.inputController.handleKeyDown({
      key: 'p',
      ctrlKey: true,
      preventDefault() {
        keyPrevented = true;
      },
      stopPropagation() {
        keyStopped = true;
      },
    });
    assert.equal(printEvents.length, 1, 'Ctrl+P must emit rs-print-request');
    assert.equal(printEvents[0].cancelable, true);
    assert.equal(printEvents[0].bubbles, true);
    assert.equal(printEvents[0].composed, true);
    assert.equal(handledWithListener, true);
    assert.equal(keyPrevented, true);
    assert.equal(keyStopped, true);
    assert.equal(el.shadowRoot.querySelector('.rs-dialog'), null, 'core internal print modal must NOT open when rs-print-request is prevented');

    // Ctrl+P with hide-app-actions and NO listener -> core modal STILL suppressed & event allowed to bubble to host window!
    el.removeEventListener('rs-print-request', onPrint);
    keyPrevented = false;
    keyStopped = false;
    const handledWithoutListener = el.inputController.handleKeyDown({
      key: 'p',
      ctrlKey: true,
      preventDefault() {
        keyPrevented = true;
      },
      stopPropagation() {
        keyStopped = true;
      },
    });
    assert.equal(handledWithoutListener, false, 'hide-app-actions without listener must let Ctrl+P bubble to host shell');
    assert.equal(keyPrevented, false);
    assert.equal(keyStopped, false);
    assert.equal(el.shadowRoot.querySelector('.rs-dialog'), null, 'hide-app-actions must suppress core internal print modal');

    // 3. Standalone web mode: clearing hide-app-actions & flat restores Group 7 & internal Ctrl+P Print Preview!
    el.hideAppActions = false;
    el.flat = false;
    assert.equal(root.dataset['flat'], 'false');
    assert.equal(root.dataset['hideAppActions'], 'false');
    assert.ok(toolbar.querySelector('[data-cmd="toggle-theme"]'), 'clearing hideAppActions must restore Group 7');

    // Standalone web with cancelable rs-print-request listener still cancels core modal
    el.addEventListener('rs-print-request', onPrint);
    el.inputController.handleKeyDown({ key: 'p', ctrlKey: true, preventDefault() {}, stopPropagation() {} });
    assert.equal(el.shadowRoot.querySelector('.rs-dialog'), null, 'cancelable rs-print-request must suppress core modal in standalone web too');
    el.removeEventListener('rs-print-request', onPrint);

    // Standalone web without listener opens core internal Print Preview modal identically to before!
    el.inputController.handleKeyDown({ key: 'p', ctrlKey: true, preventDefault() {}, stopPropagation() {} });
    assert.ok(el.shadowRoot.querySelector('.rs-dialog'), 'standalone Ctrl+P must open core Print Preview dialog');

    // 4. [P1 #24-8] cachedStageWidth / cachedStageHeight start at 0 -> CellPrompt falls back to stage.clientWidth (420px)!
    assert.equal(el.cachedStageWidth, 0, 'cachedStageWidth must start at 0 when initial getBoundingClientRect is 0x0');
    assert.equal(el.cachedStageHeight, 0);
    assert.equal(el.cellPrompt.host.stageSize, undefined, 'CellPromptHost.stageSize must return undefined when cached dims are 0');

    // Place a list validation on column 3 (offset 44 + 3*120 = 404, right = 524 > 420 -> arrow must clamp to 420 - 20 = 400px, NOT 780px!)
    el.backend.getDataValidationAt = (_s, r, c) =>
      r === 0 && c === 3 ? { kind: 'list', dropdown: true, showInput: false, inputTitle: '', inputMessage: '' } : null;
    el.inputController.selectCell(0, 3);
    el.cellPrompt.update();
    const arrow = el.shadowRoot.querySelector('.rs-list-arrow');
    assert.equal(arrow.hidden, false);
    assert.equal(arrow.style.left, '400px', 'dropdown arrow must clamp using fallback clientWidth=420 (420-20=400px), not stale 800px');

    // ResizeObserver updates cached dims -> then 0x0 hidden container resets them to 0 -> disconnectedCallback resets to 0
    roCallback?.([{ contentRect: { width: 640, height: 360 } }]);
    assert.deepEqual(el.cellPrompt.host.stageSize, { width: 640, height: 360 });
    roCallback?.([{ contentRect: { width: 0, height: 0 } }]);
    assert.equal(el.cellPrompt.host.stageSize, undefined, '0x0 hidden ResizeObserver must reset cachedStageWidth/Height to 0');
    roCallback?.([{ contentRect: { width: 700, height: 400 } }]);
    assert.deepEqual(el.cellPrompt.host.stageSize, { width: 700, height: 400 });

    el.disconnectedCallback();
    assert.equal(el.cachedStageWidth, 0, 'disconnectedCallback must reset cachedStageWidth to 0');
    assert.equal(el.cachedStageHeight, 0, 'disconnectedCallback must reset cachedStageHeight to 0');
    assert.equal(el.cellPrompt.host.stageSize, undefined);
  } finally {
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
    globalThis.HTMLElement = prevHTMLElement;
    globalThis.CustomEvent = prevCustomEvent;
    globalThis.ResizeObserver = prevResizeObserver;
  }
});

test('R2 P1 #24-7: moveSheet peer presence isolation prevents ghost peer on wrong sheet during grid-cache hits and tab dots', () => {
  function createBlittableCanvas() {
    const { canvas, ops } = createRecordingCanvas();
    const ctx = canvas.getContext('2d');
    ctx.drawImage = (img, dx, dy) => {
      ops.push({ op: 'drawImage', img, dx, dy });
    };
    return { canvas, ops };
  }

  // Simulate post-moveSheet(0, 1) exact WASM sheet IDs: tab index 0 has id=1, tab index 1 has id=0!
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN', sheetNames: ['Sheet2', 'Sheet1'] });
  backend.sheets[0].id = 1;
  backend.sheets[1].id = 0;

  let nextFrameCb = null;
  const flushRaf = () => {
    const cb = nextFrameCb;
    nextFrameCb = null;
    if (cb) cb(performance.now());
  };

  const { canvas, ops } = createBlittableCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    requestFrame: (cb) => {
      nextFrameCb = cb;
      return 1;
    },
    cancelFrame: () => {
      nextFrameCb = null;
    },
    createOffscreenCanvas: (w, h) => {
      const c = createBlittableCanvas().canvas;
      c.width = w;
      c.height = h;
      return c;
    },
  });

  // Prime grid cache on sheetIdx=0 (which has id=1!)
  backend.setActiveSheetIndex(0);
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);

  // Add peer on Sheet1 (activeSheetId = 0, which matches sheetIdx=0 numerically but NOT id=1!)
  ops.length = 0;
  backend.setPeerPresences([
    {
      peerId: 7,
      displayName: 'GhostPeer',
      colorSlot: 2,
      activeSheetId: 0,
      cursor: { row: 1, col: 1 },
    },
  ]);
  renderer.invalidateOverlay();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true);
  assert.equal(
    ops.some((o) => o.op === 'fillText' && o.text === 'GhostPeer'),
    false,
    'peer with activeSheetId=0 must NOT ghost-render on tab index 0 whose sheet id is 1',
  );

  // Switch to sheetIdx=1 (whose sheet id IS 0) -> seed occupied boxes with a peer on sheet id=0, then verify cache hit renders GhostPeer!
  backend.setActiveSheetIndex(1);
  backend.setPeerPresences([
    {
      peerId: 7,
      displayName: 'GhostPeer',
      colorSlot: 2,
      activeSheetId: 0,
      cursor: { row: 1, col: 1 },
    },
  ]);
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  // Move GhostPeer on sheetIdx=1 -> overlay-only cache HIT must render GhostPeer!
  ops.length = 0;
  backend.setPeerPresences([
    {
      peerId: 7,
      displayName: 'GhostPeer',
      colorSlot: 2,
      activeSheetId: 0,
      cursor: { row: 2, col: 1 },
    },
  ]);
  renderer.invalidateOverlay();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true, 'moving GhostPeer on tab 1 (id=0) must hit grid cache');
  assert.equal(
    ops.some((o) => o.op === 'fillText' && o.text === 'GhostPeer'),
    true,
    'peer with activeSheetId=0 MUST render on tab index 1 whose sheet id is 0',
  );

  // Also verify with a real peer on tab 0 (id=1) so hasOccupiedBoxes=true, GhostPeer (activeSheetId=0) STILL never ghosts onto tab 0!
  backend.setActiveSheetIndex(0);
  backend.setPeerPresences([
    { peerId: 8, displayName: 'RealPeer', colorSlot: 1, activeSheetId: 1, cursor: { row: 0, col: 0 } },
  ]);
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  ops.length = 0;
  backend.setPeerPresences([
    { peerId: 8, displayName: 'RealPeer', colorSlot: 1, activeSheetId: 1, cursor: { row: 1, col: 0 } },
    { peerId: 7, displayName: 'GhostPeer', colorSlot: 2, activeSheetId: 0, cursor: { row: 2, col: 1 } },
  ]);
  renderer.invalidateOverlay();
  flushRaf();
  assert.equal(renderer.lastRenderUsedGridCache, true, 'overlay move with active peer must hit grid cache');
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'RealPeer'), true, 'RealPeer (id=1) must render on tab 0 (id=1)');
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'GhostPeer'), false, 'GhostPeer (id=0) must NOT ghost onto tab 0 (id=1)');

  renderer.dispose();
});

test('R2 P1 #29-2c: WasmBackendAdapter consumes 1-call batched visible_axis_layout (0 per-axis FFI) with graceful fallback', () => {
  // 1. Engine WITH visible_axis_layout: 1 batched call replaces all per-col/per-row FFI!
  let batchedCalls = 0;
  let perAxisCalls = 0;
  const engine = new EngineStub('vi-VN');
  engine.sheet_metrics = () =>
    new Float64Array([1000, 52, 30, 120, 44, 28, 1, 1, 120, 30, 6240, 30000]);
  engine.render_viewport = () => {
    const frame = encodeRsf1Frame({
      frozenXPx: 44 + 120,
      frozenYPx: 28 + 30,
      cells: [
        { xPx: 44, yPx: 28, wPx: 120, hPx: 30, bgArgb: 0xffffffff, fgArgb: 0xff22252a, text: 'Frozen' },
      ],
    });
    new Uint8Array(EngineStub.memory.buffer).set(frame, 1024);
    return frame.byteLength;
  };
  engine.visible_axis_layout = (_sheet, _sx, _sy, _vw, _vh) => {
    batchedCalls++;
    // frozenC=1 (col 0), scrollC=2 (col 2, col 3), frozenR=1 (row 0), scrollR=2 (row 10, row 11)
    return new Float64Array([
      1, 2, 1, 2,
      0, 0, 120,
      2, 240, 120,
      3, 360, 120,
      0, 0, 30,
      10, 300, 30,
      11, 330, 30,
    ]);
  };
  for (const fn of ['col_at', 'row_at', 'col_offset_px', 'row_offset_px', 'col_width_px', 'row_height_px', 'is_col_hidden', 'is_row_hidden']) {
    engine[fn] = () => {
      perAxisCalls++;
      return 0;
    };
  }

  const adapter = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: {
      memory: EngineStub.memory,
      WorkbookEngine: Object.assign(
        function () {
          return engine;
        },
        { load_bytes: EngineStub.load_bytes },
      ),
    },
  });

  const { canvas, ops } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend: adapter, reducedMotion: true });
  renderer.setViewport({ scrollX: 120, scrollY: 270, viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);

  assert.equal(batchedCalls, 1, 'scroll frame must issue exactly 1 visible_axis_layout FFI call');
  assert.equal(perAxisCalls, 0, 'batched fast path must issue 0 per-row/per-col FFI calls for headers');
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === 'A'), 'frozen col A header must paint');
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === 'C'), 'scrolled col C header must paint');
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === 'D'), 'scrolled col D header must paint');
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === '1'), 'frozen row 1 header must paint');
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === '11'), 'scrolled row 11 header must paint');
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === '12'), 'scrolled row 12 header must paint');

  renderer.dispose();
  adapter.dispose();

  // 2. Graceful fallback when engine lacks visible_axis_layout (returns null -> uses per-axis methods)
  const fallbackEngine = new EngineStub('vi-VN');
  fallbackEngine.sheet_metrics = () =>
    new Float64Array([100, 20, 30, 120, 44, 28, 0, 0, 0, 0, 2400, 3000]);
  let fallbackPerAxisCalls = 0;
  fallbackEngine.col_at = (_s, x) => {
    fallbackPerAxisCalls++;
    return Math.min(19, Math.floor(x / 120));
  };
  fallbackEngine.row_at = (_s, y) => {
    fallbackPerAxisCalls++;
    return Math.min(99, Math.floor(y / 30));
  };
  fallbackEngine.col_offset_px = (_s, c) => c * 120;
  fallbackEngine.row_offset_px = (_s, r) => r * 30;
  fallbackEngine.col_width_px = () => 120;
  fallbackEngine.row_height_px = () => 30;
  fallbackEngine.is_col_hidden = () => false;
  fallbackEngine.is_row_hidden = () => false;

  const fallbackAdapter = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: {
      memory: EngineStub.memory,
      WorkbookEngine: Object.assign(
        function () {
          return fallbackEngine;
        },
        { load_bytes: EngineStub.load_bytes },
      ),
    },
  });
  assert.equal(fallbackAdapter.getVisibleAxisLayout(0, 0, 0, 640, 400), null);
  const fbCanvas = createRecordingCanvas();
  const fbRenderer = new CanvasViewportRenderer({ canvas: fbCanvas.canvas, backend: fallbackAdapter, reducedMotion: true });
  fbRenderer.setViewport({ viewportWidth: 400, viewportHeight: 200, dpr: 1 }, true);
  assert.ok(fallbackPerAxisCalls > 0, 'missing visible_axis_layout must gracefully fall back to per-axis queries');
  assert.ok(fbCanvas.ops.some((o) => o.op === 'fillText' && o.text === 'A'));
  fbRenderer.dispose();
  fallbackAdapter.dispose();
});

test('R2 P2 #26-5, #24-11 & #24-12: HiDPI 1.25x identity clear + header pad, full-col/row highlight at row 500 & col 200, and standalone WasmBackendAdapter plugin registry subscription', () => {
  // 1. [P2 #26-5] HiDPI 1.25x seam: 998 * 1.25 = 1247.5 -> backingW = 1248; clear at identity (0, 0, 1248, 503) + header fills padded +2!
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN', initialRowCount: 1000, initialColCount: 260 });

  function createBlittableCanvas() {
    const { canvas, ops } = createRecordingCanvas();
    const ctx = canvas.getContext('2d');
    ctx.drawImage = (img, dx, dy) => {
      ops.push({ op: 'drawImage', img, dx, dy });
    };
    return { canvas, ops };
  }

  const offscreens = [];
  const mainCached = createBlittableCanvas();
  const cachedRenderer = new CanvasViewportRenderer({
    canvas: mainCached.canvas,
    backend,
    reducedMotion: true,
    createOffscreenCanvas: (w, h) => {
      const rec = createBlittableCanvas();
      rec.canvas.width = w;
      rec.canvas.height = h;
      offscreens.push(rec);
      return rec.canvas;
    },
  });
  cachedRenderer.setViewport({ viewportWidth: 998, viewportHeight: 402, dpr: 1.25 }, true);
  const baseOps = offscreens[0].ops;
  const clearIdx = baseOps.findIndex(
    (o) => o.op === 'fillRect' && o.x === 0 && o.y === 0 && o.w === 1248 && o.h === 503,
  );
  assert.ok(clearIdx > 0, 'cached baseCtx must clear full physical backingW x backingH (1248 x 503)');
  const identityTransformBeforeClear = baseOps
    .slice(0, clearIdx)
    .reverse()
    .find((o) => o.op === 'setTransform');
  assert.deepEqual(
    identityTransformBeforeClear,
    { op: 'setTransform', a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 },
    'baseCtx clear must run at identity transform before setTransform(1.25, ...)',
  );
  // Header background fills padded +2 logical px (vw + 2 = 1000, vh + 2 = 404)
  assert.ok(
    mainCached.ops.some((o) => o.op === 'fillRect' && o.x === 0 && o.y === 0 && o.w === 1000 && o.h === 28),
    'column header background fill must be padded to vw + 2 (1000px)',
  );
  assert.ok(
    mainCached.ops.some((o) => o.op === 'fillRect' && o.x === 0 && o.y === 0 && o.w === 44 && o.h === 404),
    'row header background fill must be padded to vh + 2 (404px)',
  );
  cachedRenderer.dispose();

  // Direct paintFrameDirect path also clears at identity transform!
  const direct = createRecordingCanvas();
  const directRenderer = new CanvasViewportRenderer({ canvas: direct.canvas, backend, reducedMotion: true });
  directRenderer.setViewport({ viewportWidth: 998, viewportHeight: 402, dpr: 1.25 }, true);
  const directClearIdx = direct.ops.findIndex(
    (o) => o.op === 'fillRect' && o.x === 0 && o.y === 0 && o.w === 1248 && o.h === 503,
  );
  assert.ok(directClearIdx > 0, 'direct ctx must clear full physical backing (1248 x 503) at identity transform');
  directRenderer.dispose();

  // 2. [P2 #24-11] Full-column selection highlights row 500 header & full-row selection highlights col 200 header!
  const hiCanvas = createRecordingCanvas();
  const hiRenderer = new CanvasViewportRenderer({ canvas: hiCanvas.canvas, backend, reducedMotion: true });
  // Select full column A (rows 0..999, col 0) and scroll down to row 500 (500 * 30 = 15000px)
  backend.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 999, endCol: 0 },
    extraRanges: [],
    copyRange: null,
    isCut: false,
  });
  hiRenderer.setViewport({ scrollX: 0, scrollY: 500 * 30, viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  const row501Text = hiCanvas.ops.find((o) => o.op === 'fillText' && o.text === '501');
  assert.ok(row501Text, 'row 501 (index 500) header must be painted');
  assert.equal(
    row501Text.fillStyle,
    LIGHT_CANVAS_TOKENS.accentText,
    'row 500 header must be highlighted past old 300-row cap on full-column selection',
  );

  // Select full row 1 (row 0, cols 0..259) and scroll right to col 200 (200 * 120 = 24000px, "GS")
  hiCanvas.ops.length = 0;
  backend.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 259 },
    extraRanges: [],
    copyRange: null,
    isCut: false,
  });
  hiRenderer.setViewport({ scrollX: 200 * 120, scrollY: 0, viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  const col200Text = hiCanvas.ops.find((o) => o.op === 'fillText' && o.text === 'GS');
  assert.ok(col200Text, 'col 200 (GS) header must be painted');
  assert.equal(
    col200Text.fillStyle,
    LIGHT_CANVAS_TOKENS.accentText,
    'col 200 header must be highlighted past old 150-col cap on full-row selection',
  );
  hiRenderer.dispose();

  // 3. [P2 #24-12] Standalone WasmBackendAdapter.attachPluginRegistry subscribes to registered/unregistered!
  const stub = new EngineStub('vi-VN');
  const wasmAdapter = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: {
      memory: EngineStub.memory,
      WorkbookEngine: Object.assign(
        function () {
          return stub;
        },
        { load_bytes: EngineStub.load_bytes },
      ),
    },
  });
  const standaloneReg = new PluginRegistry();
  wasmAdapter.attachPluginRegistry(standaloneReg);
  stub.calls.length = 0;

  // Registering a cell-decorator LATER must dynamically enable set_cell_coord_tags(true) & bump contentVersion!
  const verBeforeReg = wasmAdapter.getContentVersion();
  standaloneReg.register({
    id: 'r2-late-decorator',
    name: 'Late Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    getLook() {
      return null;
    },
  });
  assert.ok(
    stub.calls.some(([name, enabled]) => name === 'set_cell_coord_tags' && enabled === true),
    'dynamic cell-decorator registration on standalone WasmBackendAdapter must call set_cell_coord_tags(true)',
  );
  assert.ok(wasmAdapter.getContentVersion() > verBeforeReg, 'dynamic plugin registration must bump contentVersion');

  // Unregistering it must dynamically disable set_cell_coord_tags(false)!
  stub.calls.length = 0;
  standaloneReg.unregister('r2-late-decorator');
  assert.ok(
    stub.calls.some(([name, enabled]) => name === 'set_cell_coord_tags' && enabled === false),
    'dynamic cell-decorator unregistration must call set_cell_coord_tags(false)',
  );

  // Detaching / disposing cleans up subscription (no further calls into engine)!
  stub.calls.length = 0;
  wasmAdapter.attachPluginRegistry(null);
  stub.calls.length = 0;
  standaloneReg.register({
    id: 'r2-after-detach',
    name: 'After Detach',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    getLook() {
      return null;
    },
  });
  assert.equal(stub.calls.length, 0, 'detaching registry must unsubscribe previous listeners');
  wasmAdapter.dispose();
});

test('R3 P2 #45-1: buildSpreadsheetShadowCss scopes narrow-viewport 16px/36px touch inflation & aggregate hiding to pointer: coarse', () => {
  const shadowCss = buildSpreadsheetShadowCss();
  assert.match(
    shadowCss,
    /@media \(pointer: coarse\) \{\s*\.rs-root input,[^}]*font-size:\s*max\(16px,\s*1rem\);/,
    'touch inflation must be scoped to (pointer: coarse)',
  );
  assert.equal(shadowCss.split('max(16px, 1rem)').length, 2, 'and stand nowhere else');
  assert.match(
    shadowCss,
    /@media\s*\(max-width:\s*768px\)\s+and\s+\(pointer:\s*coarse\)\s*\{\s*\.rs-status-right\s+\.rs-agg-group/,
    'aggregate hiding must be scoped to (pointer: coarse)',
  );
  assert.doesNotMatch(
    shadowCss,
    /@media\s*\(max-width:\s*768px\)\s*\{/,
    'unscoped @media (max-width: 768px) must not inflate fine-pointer narrow desktop windows (680-768px)',
  );
});

test('R3 P2 #45-3: Ctrl+Space (select col), Shift+Space (select row), Ctrl+Shift+Space (select all) & checkbox Space non-regression', () => {
  const backend = new StandaloneLightBackend({
    localeId: 'vi-VN',
    initialRowCount: 500,
    initialColCount: 40,
  });
  backend.setRangeStyle(0, { startRow: 1, startCol: 2, endRow: 1, endCol: 2 }, { checkbox: true });
  backend.setCellInput(0, 1, 2, 'FALSE');

  const textarea = {
    value: '',
    selectionStart: 0,
    selectionEnd: 0,
    style: {},
    focus() {},
    setSelectionRange(s, e) {
      this.selectionStart = s;
      this.selectionEnd = e;
    },
  };
  const selectionEvents = [];
  const input = new SpreadsheetInputController({
    backend,
    textarea,
    callbacks: {
      onSelectionChange: (info) => selectionEvents.push(info),
    },
  });

  // 1. Single cell B2 -> Ctrl+Space selects entire column B (rows 0..499, col 1..1), preserving activeCell
  input.selectCell(1, 1);
  let prevented = false;
  assert.equal(
    input.handleKeyDown({ key: ' ', ctrlKey: true, preventDefault: () => (prevented = true) }),
    true,
  );
  assert.equal(prevented, true);
  assert.equal(input.currentScope, 'whole-cols');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 0,
    startCol: 1,
    endRow: 499,
    endCol: 1,
  });
  assert.deepEqual(input.currentActiveCell, { row: 1, col: 1 });

  // Plain ArrowRight after Ctrl+Space honors ArrowOrigin (moves to C2, NOT C500)
  input.handleKeyDown({ key: 'ArrowRight' });
  assert.deepEqual(input.currentActiveCell, { row: 1, col: 2 });
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 1,
    startCol: 2,
    endRow: 1,
    endCol: 2,
  });

  // 2. Multi-cell B2:D5 (activeCell C4) -> Ctrl+Space preserves startCol..endCol (1..3) and activeCell C4
  input.selectRange({ startRow: 1, startCol: 1, endRow: 4, endCol: 3 }, { row: 3, col: 2 });
  prevented = false;
  assert.equal(
    input.handleKeyDown({ key: ' ', ctrlKey: true, preventDefault: () => (prevented = true) }),
    true,
  );
  assert.equal(prevented, true);
  assert.equal(input.currentScope, 'whole-cols');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 0,
    startCol: 1,
    endRow: 499,
    endCol: 3,
  });
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 });

  // Chaining Shift+Space after Ctrl+Space expands to entire sheet
  assert.equal(input.handleKeyDown({ key: ' ', shiftKey: true }), true);
  assert.equal(input.currentScope, 'all');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 0,
    startCol: 0,
    endRow: 499,
    endCol: 39,
  });

  // 3. Single cell B2 -> Shift+Space selects entire row 2 (row 1..1, cols 0..39), preserving activeCell
  input.selectCell(1, 1);
  prevented = false;
  assert.equal(
    input.handleKeyDown({ key: ' ', shiftKey: true, preventDefault: () => (prevented = true) }),
    true,
  );
  assert.equal(prevented, true);
  assert.equal(input.currentScope, 'whole-rows');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 1,
    startCol: 0,
    endRow: 1,
    endCol: 39,
  });
  assert.deepEqual(input.currentActiveCell, { row: 1, col: 1 });

  // 4. Multi-cell B2:D5 (activeCell C4) -> Shift+Space preserves startRow..endRow (1..4) and activeCell C4
  input.selectRange({ startRow: 1, startCol: 1, endRow: 4, endCol: 3 }, { row: 3, col: 2 });
  prevented = false;
  assert.equal(
    input.handleKeyDown({ key: ' ', shiftKey: true, preventDefault: () => (prevented = true) }),
    true,
  );
  assert.equal(prevented, true);
  assert.equal(input.currentScope, 'whole-rows');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 1,
    startCol: 0,
    endRow: 4,
    endCol: 39,
  });
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 });

  // Chaining Ctrl+Space after Shift+Space expands to entire sheet
  assert.equal(input.handleKeyDown({ key: ' ', ctrlKey: true }), true);
  assert.equal(input.currentScope, 'all');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 0,
    startCol: 0,
    endRow: 499,
    endCol: 39,
  });

  // 5. Ctrl+Shift+Space selects entire sheet directly (and supports code: 'Space')
  input.selectCell(2, 3);
  prevented = false;
  assert.equal(
    input.handleKeyDown({
      key: ' ',
      code: 'Space',
      ctrlKey: true,
      shiftKey: true,
      preventDefault: () => (prevented = true),
    }),
    true,
  );
  assert.equal(prevented, true);
  assert.equal(input.currentScope, 'all');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 0,
    startCol: 0,
    endRow: 499,
    endCol: 39,
  });
  assert.deepEqual(input.currentActiveCell, { row: 2, col: 3 });

  // 6. Checkbox cell C2: plain Space toggles checkbox; Ctrl+Space / Shift+Space select col/row WITHOUT toggling!
  input.selectCell(1, 2);
  assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, false);
  prevented = false;
  assert.equal(
    input.handleKeyDown({ key: ' ', preventDefault: () => (prevented = true) }),
    true,
    'plain Space on checkbox must still toggle it',
  );
  assert.equal(prevented, true);
  assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, true);

  // Shift+Space on checkbox selects row 2 and MUST NOT toggle checkbox
  assert.equal(input.handleKeyDown({ key: ' ', shiftKey: true }), true);
  assert.equal(input.currentScope, 'whole-rows');
  assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, true);

  // Ctrl+Space on checkbox selects col C and MUST NOT toggle checkbox
  input.selectCell(1, 2);
  assert.equal(input.handleKeyDown({ key: ' ', ctrlKey: true }), true);
  assert.equal(input.currentScope, 'whole-cols');
  assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, true);

  // Plain Space toggles back to FALSE
  input.selectCell(1, 2);
  assert.equal(input.handleKeyDown({ key: ' ' }), true);
  assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, false);

  // 7. While actively editing cell text: Ctrl+Space / Shift+Space / Ctrl+Shift+Space are NOT intercepted
  input.selectCell(1, 1);
  input.startEdit({ initialText: 'Đang nhập', byTyping: false });
  assert.equal(input.isEditing, true);
  let editPrevented = false;
  assert.equal(
    input.handleKeyDown({ key: ' ', ctrlKey: true, preventDefault: () => (editPrevented = true) }),
    false,
  );
  assert.equal(
    input.handleKeyDown({ key: ' ', shiftKey: true, preventDefault: () => (editPrevented = true) }),
    false,
  );
  assert.equal(
    input.handleKeyDown({
      key: ' ',
      ctrlKey: true,
      shiftKey: true,
      preventDefault: () => (editPrevented = true),
    }),
    false,
  );
  assert.equal(editPrevented, false);
  assert.equal(input.currentScope, 'cells');
  input.cancelEdit();

  // 8. ClearSelection recovery: startEdit syncs selection; Ctrl+Space / Shift+Space select top-left col/row cleanly
  input.clearSelection();
  selectionEvents.length = 0;
  input.startEdit({ initialText: 'Khôi phục', byTyping: true });
  assert.equal(selectionEvents.at(-1)?.addressLabel, 'A1');
  input.cancelEdit();

  input.clearSelection();
  assert.equal(input.handleKeyDown({ key: ' ', ctrlKey: true }), true);
  assert.equal(input.currentScope, 'whole-cols');
  assert.deepEqual(input.currentPrimaryRange, {
    startRow: 0,
    startCol: 0,
    endRow: 499,
    endCol: 0,
  });

  // 9. Read-only mode still allows Ctrl+Space / Shift+Space / Ctrl+Shift+Space selection, while blocking checkbox toggle
  input.setReadOnly(true);
  input.selectCell(1, 2);
  assert.equal(input.handleKeyDown({ key: ' ' }), false, 'readOnly must block checkbox toggle');
  assert.equal(backend.getCellSnapshot(0, 1, 2).rawValue, false);
  assert.equal(input.handleKeyDown({ key: ' ', ctrlKey: true }), true);
  assert.equal(input.currentScope, 'whole-cols');

  input.dispose();
});

test('R3 P2 #44-9c: RemoteHostBackendAdapter.getContentVersion() returns undefined when getSharedFrameSlice is defined even after attachSharedBuffer()', () => {
  function createBlittableCanvas() {
    const { canvas, ops } = createRecordingCanvas();
    const ctx = canvas.getContext('2d');
    ctx.drawImage = (img, dx, dy) => {
      ops.push({ op: 'drawImage', img, dx, dy });
    };
    return { canvas, ops };
  }

  let sliceCalls = 0;
  let frameText = 'Host v1';
  const makeFrame = (text) =>
    encodeRsf1Frame({
      cells: [{ xPx: 44, yPx: 28, wPx: 120, hPx: 30, bgArgb: 0xffffffff, fgArgb: 0xff22252a, text }],
    });

  const remoteWithSliceAndBuffer = new RemoteHostBackendAdapter({
    postCommand() {},
    getSharedFrameSlice() {
      sliceCalls++;
      const f = makeFrame(frameText);
      return { buffer: f.buffer, byteOffset: f.byteOffset, byteLength: f.byteLength };
    },
  });

  // Before attachSharedBuffer: undefined
  assert.equal(remoteWithSliceAndBuffer.getContentVersion(), undefined);

  // After attachSharedBuffer: STILL undefined because renderViewportFrame prioritizes getSharedFrameSlice!
  const attachedBuf = makeFrame('Attached stale buffer');
  remoteWithSliceAndBuffer.attachSharedBuffer(
    attachedBuf.buffer,
    attachedBuf.byteOffset,
    attachedBuf.byteLength,
  );
  assert.equal(
    remoteWithSliceAndBuffer.getContentVersion(),
    undefined,
    'RemoteHostBackendAdapter.getContentVersion() must stay undefined whenever getSharedFrameSlice is defined, even after attachSharedBuffer()',
  );

  // Verify CanvasViewportRenderer bypasses grid cache and picks up fresh host slice frames on overlay invalidation
  let pendingRaf = null;
  const { canvas } = createBlittableCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend: remoteWithSliceAndBuffer,
    reducedMotion: true,
    requestFrame: (cb) => {
      pendingRaf = cb;
      return 1;
    },
    cancelFrame: () => {
      pendingRaf = null;
    },
    createOffscreenCanvas: (w, h) => {
      const c = createBlittableCanvas().canvas;
      c.width = w;
      c.height = h;
      return c;
    },
  });
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  assert.equal(sliceCalls, 1);
  assert.equal(renderer.lastRenderUsedGridCache, false);

  frameText = 'Host v2';
  renderer.invalidateOverlay();
  if (pendingRaf) pendingRaf(performance.now());
  assert.equal(
    renderer.lastRenderUsedGridCache,
    false,
    'renderer must bypass grid cache when getSharedFrameSlice is present + sharedBuffer attached',
  );
  assert.equal(sliceCalls, 2);
  renderer.dispose();

  // Contrast: RemoteHostBackendAdapter WITHOUT getSharedFrameSlice still returns numeric version & bumps on attachSharedBuffer
  const remoteBufferOnly = new RemoteHostBackendAdapter({ postCommand() {} });
  const v0 = remoteBufferOnly.getContentVersion();
  assert.equal(typeof v0, 'number');
  remoteBufferOnly.attachSharedBuffer(attachedBuf.buffer, attachedBuf.byteOffset, attachedBuf.byteLength);
  assert.equal(remoteBufferOnly.getContentVersion(), v0 + 1);
});

test('R3 #49: <r-spreadsheet> Name Box & Formula Bar sync immediately on pre-populated mount, selectCell, Arrow keys, pointer click, Ctrl/Shift+Space & sheet tab switch', async () => {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevHTMLElement = globalThis.HTMLElement;
  const prevCustomEvent = globalThis.CustomEvent;
  const prevResizeObserver = globalThis.ResizeObserver;

  class MiniEl {
    constructor(tag = 'div') {
      this.tagName = tag.toUpperCase();
      this.ownerDocument = globalThis.document;
      this.className = '';
      this.dataset = {};
      this.style = { setProperty() {} };
      this.children = [];
      this.parentElement = null;
      this.attrs = new Map();
      this.listeners = new Map();
      this.hidden = false;
      this.value = '';
      this.selectionStart = 0;
      this.selectionEnd = 0;
      this.textContent = '';
      this.clientWidth = 640;
      this.clientHeight = 400;
      this.offsetWidth = 100;
      this.offsetHeight = 30;
      this.width = 640;
      this.height = 400;
      this.options = [];
      this.isConnected = true;
      this.classList = {
        add: (...cls) => {
          const set = new Set(this.className.split(/\s+/).filter(Boolean));
          for (const c of cls) set.add(c);
          this.className = [...set].join(' ');
        },
        remove: (...cls) => {
          const set = new Set(this.className.split(/\s+/).filter(Boolean));
          for (const c of cls) set.delete(c);
          this.className = [...set].join(' ');
        },
        contains: (c) => this.className.split(/\s+/).includes(c),
      };
    }
    get childElementCount() {
      return this.children.length;
    }
    set innerHTML(v) {
      const s = String(v);
      for (const c of this.children) c.parentElement = null;
      this.children = [];
      if (s.includes('rs-swatch-bar')) {
        const bar = new MiniEl('span');
        bar.className = 'rs-swatch-bar';
        this.appendChild(bar);
      }
    }
    append(...nodes) {
      for (const n of nodes) {
        if (n && typeof n === 'object') {
          n.parentElement = this;
          this.children.push(n);
          if (this.tagName === 'SELECT' && n.tagName === 'OPTION') this.options.push(n);
        }
      }
    }
    appendChild(n) {
      this.append(n);
      return n;
    }
    prepend(...nodes) {
      for (const n of nodes.reverse()) {
        if (n && typeof n === 'object') {
          n.parentElement = this;
          this.children.unshift(n);
        }
      }
    }
    insertBefore(n, ref) {
      n.parentElement = this;
      const idx = ref ? this.children.indexOf(ref) : -1;
      if (idx >= 0) this.children.splice(idx, 0, n);
      else this.children.push(n);
    }
    remove() {
      if (this.parentElement) {
        this.parentElement.children = this.parentElement.children.filter((c) => c !== this);
        this.parentElement = null;
      }
    }
    replaceWith(...nodes) {
      if (!this.parentElement) return;
      const parent = this.parentElement;
      const idx = parent.children.indexOf(this);
      if (idx < 0) return;
      for (const n of nodes) {
        if (n && typeof n === 'object') n.parentElement = parent;
      }
      parent.children.splice(idx, 1, ...nodes);
      this.parentElement = null;
    }
    contains(n) {
      if (n === this) return true;
      return this.children.some((c) => c.contains?.(n));
    }
    setAttribute(k, v) {
      this.attrs.set(k, String(v));
    }
    removeAttribute(k) {
      this.attrs.delete(k);
    }
    getAttribute(k) {
      return this.attrs.has(k) ? this.attrs.get(k) : null;
    }
    hasAttribute(k) {
      return this.attrs.has(k);
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      for (const fn of [...(this.listeners.get(ev.type) ?? [])]) fn(ev);
      return !ev.defaultPrevented;
    }
    getBoundingClientRect() {
      return { left: 0, top: 0, width: 640, height: 400, right: 640, bottom: 400 };
    }
    getContext() {
      return createRecordingCanvas().canvas.getContext('2d');
    }
    focus() {}
    setSelectionRange(s, e) {
      this.selectionStart = s;
      this.selectionEnd = e;
    }
    querySelector(sel) {
      return this.querySelectorAll(sel)[0] ?? null;
    }
    querySelectorAll(sel) {
      const cls = sel.startsWith('.') ? sel.slice(1) : null;
      const out = [];
      const walk = (node) => {
        for (const c of node.children) {
          if (cls && c.className.split(/\s+/).includes(cls)) out.push(c);
          walk(c);
        }
      };
      walk(this);
      return out;
    }
  }

  class MiniHost extends MiniEl {
    constructor() {
      super('r-spreadsheet');
      this.shadowRoot = null;
    }
    attachShadow() {
      this.shadowRoot = new MiniEl('shadow-root');
      return this.shadowRoot;
    }
  }

  globalThis.document = {
    hidden: false,
    defaultView: null,
    createElement: (tag) => new MiniEl(tag),
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.window = {
    devicePixelRatio: 1,
    matchMedia() {
      return { matches: false, addEventListener() {}, removeEventListener() {} };
    },
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.document.defaultView = globalThis.window;
  globalThis.HTMLElement = MiniHost;
  globalThis.CustomEvent = class {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail;
      this.bubbles = Boolean(init.bubbles);
      this.composed = Boolean(init.composed);
      this.cancelable = Boolean(init.cancelable);
      this.defaultPrevented = false;
    }
    preventDefault() {
      if (this.cancelable) this.defaultPrevented = true;
    }
  };
  globalThis.ResizeObserver = class {
    observe() {}
    disconnect() {}
  };
  globalThis.Option = function Option(text = '', value = text, defaultSelected = false, selected = false) {
    const opt = new Phase2El('option');
    opt.textContent = String(text);
    opt.value = String(value);
    opt.defaultSelected = Boolean(defaultSelected);
    opt.selected = Boolean(selected);
    return opt;
  };

  try {
    const el = new (class TestEl extends RSpreadsheetElement {})();
    el.ownerDocument = globalThis.document;
    el.attrs = new Map([['locale', 'vi-VN']]);
    el.listeners = new Map();
    el.shadowRoot = null;
    el.attachShadow = MiniHost.prototype.attachShadow;
    el.setAttribute = MiniHost.prototype.setAttribute;
    el.removeAttribute = MiniHost.prototype.removeAttribute;
    el.getAttribute = MiniHost.prototype.getAttribute;
    el.hasAttribute = MiniHost.prototype.hasAttribute;
    el.addEventListener = MiniHost.prototype.addEventListener;
    el.removeEventListener = MiniHost.prototype.removeEventListener;
    el.dispatchEvent = MiniHost.prototype.dispatchEvent;

    // Pre-populate backend BEFORE connectedCallback() (tests initial mount Formula Bar sync!)
    el.backend.setCellInput(0, 0, 0, 'Hạng mục chi phí');
    el.backend.setCellInput(0, 1, 0, 'Hạ tầng máy chủ Việt');
    el.backend.setCellInput(0, 2, 0, '=100+250');
    el.backend.addSheet('Trang tính 2');
    el.backend.setCellInput(1, 0, 0, 'Dữ liệu trang 2');
    el.backend.setCellInput(1, 1, 0, 'Ô A2 trang 2');
    el.backend.setActiveSheetIndex(0);

    el.connectedCallback();
    const nameBox = el.shadowRoot.querySelector('.rs-name-box');
    const formulaInput = el.shadowRoot.querySelector('.rs-formula-input');

    // 1. Initial mount immediately reflects A1 in BOTH Name Box and Formula Bar
    assert.equal(nameBox.value, 'A1');
    assert.equal(formulaInput.value, 'Hạng mục chi phí');

    // 2. selectCell(1, 0) immediately updates Name Box to A2 and Formula Bar to A2's text
    el.inputController.selectCell(1, 0);
    assert.equal(nameBox.value, 'A2');
    assert.equal(formulaInput.value, 'Hạ tầng máy chủ Việt');

    // 3. ArrowDown moves to A3 and updates Name Box & Formula Bar (showing raw formula)
    el.inputController.handleKeyDown({ key: 'ArrowDown' });
    assert.equal(nameBox.value, 'A3');
    assert.equal(formulaInput.value, '=100+250');

    // 4. Pointer click on A2 (headerW=44, headerH=28, row0=30px -> row1 is y=58..88) updates Name Box & Formula Bar
    el.inputController.handlePointerDown({ offsetX: 80, offsetY: 70, button: 0 });
    el.inputController.handlePointerUp();
    assert.equal(nameBox.value, 'A2');
    assert.equal(formulaInput.value, 'Hạ tầng máy chủ Việt');

    // 4b. Ctrl+Space & Shift+Space on <r-spreadsheet> update Name Box to full col/row range while keeping Formula Bar synced to activeCell A2
    el.inputController.handleKeyDown({ key: ' ', ctrlKey: true, preventDefault() {} });
    assert.equal(nameBox.value, 'A1:A1000');
    assert.equal(formulaInput.value, 'Hạ tầng máy chủ Việt');
    el.inputController.selectCell(1, 0);
    el.inputController.handleKeyDown({ key: ' ', shiftKey: true, preventDefault() {} });
    assert.equal(nameBox.value, 'A2:AZ2');
    assert.equal(formulaInput.value, 'Hạ tầng máy chủ Việt');
    el.inputController.selectCell(1, 0);

    // 5. Clicking Sheet 2 tab immediately refreshes Name Box & Formula Bar!
    const sheetTabs = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.equal(sheetTabs.length, 2);
    sheetTabs[1].dispatchEvent({ type: 'click', defaultPrevented: false });
    assert.equal(el.backend.getActiveSheetIndex(), 1);
    // Every sheet has a selection of its own, at first its first cell.
    assert.equal(nameBox.value, 'A1');
    el.inputController.selectCell(1, 0);
    assert.equal(formulaInput.value, 'Ô A2 trang 2');

    el.disconnectedCallback();
  } finally {
    await Promise.resolve();
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
    globalThis.HTMLElement = prevHTMLElement;
    globalThis.CustomEvent = prevCustomEvent;
    globalThis.ResizeObserver = prevResizeObserver;
  }
});

/* ============================================================================
 * Phase 2 Smart Excel 365 & Google Sheets UX Tests
 * ============================================================================ */

function installPhase2DomMock(options = {}) {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevHTMLElement = globalThis.HTMLElement;
  const prevCustomEvent = globalThis.CustomEvent;
  const prevResizeObserver = globalThis.ResizeObserver;
  const prevOption = globalThis.Option;
  const prevNavDesc = Object.getOwnPropertyDescriptor(globalThis, 'navigator');

  const execCopyLog = [];
  const execCopyEvents = [];
  const docListeners = new Map();
  let activeFocus = null;
  let execCommandEnabled = options.execCommandResult !== false;

  class Phase2El {
    constructor(tag = 'div') {
      this.tagName = tag.toUpperCase();
      this.ownerDocument = globalThis.document;
      this.className = '';
      this.dataset = {};
      this.style = { setProperty() {} };
      this.children = [];
      this.parentElement = null;
      this.attrs = new Map();
      this.listeners = new Map();
      this.hidden = false;
      this.disabled = false;
      this.checked = false;
      this.selected = false;
      this.type = '';
      this.name = '';
      this.title = '';
      this.placeholder = '';
      this.tabIndex = 0;
      this.value = '';
      this.selectionStart = 0;
      this.selectionEnd = 0;
      this._text = '';
      this.clientWidth = 800;
      this.clientHeight = 600;
      this.offsetWidth = 140;
      this.offsetHeight = 32;
      this.width = 800;
      this.height = 600;
      this.options = [];
      this.isConnected = true;
      this.classList = {
        add: (...cls) => {
          const set = new Set(this.className.split(/\s+/).filter(Boolean));
          for (const c of cls) set.add(c);
          this.className = [...set].join(' ');
        },
        remove: (...cls) => {
          const set = new Set(this.className.split(/\s+/).filter(Boolean));
          for (const c of cls) set.delete(c);
          this.className = [...set].join(' ');
        },
        toggle: (c, force) => {
          const has = this.className.split(/\s+/).includes(c);
          const next = force === undefined ? !has : Boolean(force);
          if (next) this.classList.add(c);
          else this.classList.remove(c);
          return next;
        },
        contains: (c) => this.className.split(/\s+/).includes(c),
      };
    }
    get textContent() {
      if (this.children.length === 0) return this._text;
      return this.children.map((c) => (typeof c === 'string' ? c : c.textContent)).join('');
    }
    set textContent(v) {
      for (const c of this.children) {
        if (c && typeof c === 'object') c.parentElement = null;
      }
      this.children = [];
      this._text = String(v ?? '');
    }
    get childElementCount() {
      return this.children.filter((c) => c && typeof c === 'object').length;
    }
    set innerHTML(v) {
      const s = String(v);
      for (const c of this.children) {
        if (c && typeof c === 'object') c.parentElement = null;
      }
      this.children = [];
      this._text = s.replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
      if (s.includes('rs-swatch-bar')) {
        const bar = new Phase2El('span');
        bar.className = 'rs-swatch-bar';
        this.appendChild(bar);
      }
    }
    append(...nodes) {
      for (const n of nodes) {
        if (typeof n === 'string' || typeof n === 'number') {
          this.children.push(String(n));
        } else if (n && typeof n === 'object') {
          n.parentElement = this;
          this.children.push(n);
          if (this.tagName === 'SELECT' && n.tagName === 'OPTION') {
            this.options.push(n);
            if (!this.value) this.value = n.value;
          }
        }
      }
    }
    appendChild(n) {
      this.append(n);
      return n;
    }
    replaceChildren(...nodes) {
      for (const c of this.children) {
        if (c && typeof c === 'object') c.parentElement = null;
      }
      this.children = [];
      this._text = '';
      this.append(...nodes);
    }
    prepend(...nodes) {
      for (const n of [...nodes].reverse()) {
        if (typeof n === 'string' || typeof n === 'number') {
          this.children.unshift(String(n));
        } else if (n && typeof n === 'object') {
          n.parentElement = this;
          this.children.unshift(n);
        }
      }
    }
    insertBefore(n, ref) {
      if (n && typeof n === 'object') n.parentElement = this;
      const idx = ref ? this.children.indexOf(ref) : -1;
      if (idx >= 0) this.children.splice(idx, 0, n);
      else this.children.push(n);
    }
    remove() {
      if (this.parentElement) {
        this.parentElement.children = this.parentElement.children.filter((c) => c !== this);
        this.parentElement = null;
      }
    }
    replaceWith(...nodes) {
      if (!this.parentElement) return;
      const parent = this.parentElement;
      const idx = parent.children.indexOf(this);
      if (idx < 0) return;
      for (const n of nodes) {
        if (n && typeof n === 'object') n.parentElement = parent;
      }
      parent.children.splice(idx, 1, ...nodes);
      this.parentElement = null;
    }
    contains(n) {
      if (n === this) return true;
      return this.children.some((c) => c && typeof c === 'object' && c.contains?.(n));
    }
    setAttribute(k, v) {
      this.attrs.set(k, String(v));
      if (k === 'data-command') this.dataset.command = String(v);
      if (k === 'data-menu') this.dataset.menu = String(v);
    }
    removeAttribute(k) {
      this.attrs.delete(k);
    }
    getAttribute(k) {
      return this.attrs.has(k) ? this.attrs.get(k) : null;
    }
    hasAttribute(k) {
      return this.attrs.has(k);
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      const eventObj = {
        defaultPrevented: false,
        propagationStopped: false,
        target: ev.target ?? this,
        currentTarget: this,
        preventDefault() {
          this.defaultPrevented = true;
        },
        stopPropagation() {
          this.propagationStopped = true;
        },
        ...ev,
      };
      let node = this;
      while (node) {
        eventObj.currentTarget = node;
        for (const fn of [...(node.listeners?.get(eventObj.type) ?? [])]) {
          fn(eventObj);
        }
        if (eventObj.propagationStopped || eventObj.bubbles === false) break;
        node = node.parentElement;
      }
      return !eventObj.defaultPrevented;
    }
    click() {
      if (this.disabled) return;
      if (this.tagName === 'INPUT' && this.type === 'checkbox') {
        this.checked = !this.checked;
        this.dispatchEvent({ type: 'change', bubbles: true });
      }
      this.dispatchEvent({ type: 'click', bubbles: true });
    }
    getBoundingClientRect() {
      return { left: 0, top: 0, width: 800, height: 600, right: 800, bottom: 600 };
    }
    getContext() {
      return createRecordingCanvas().canvas.getContext('2d');
    }
    focus() {
      activeFocus = this;
    }
    select() {
      activeFocus = this;
      this.selectionStart = 0;
      this.selectionEnd = this.value.length;
    }
    setSelectionRange(s, e) {
      this.selectionStart = s;
      this.selectionEnd = e;
    }
    scrollIntoView() {}
    matches(sel) {
      return String(sel)
        .split(',')
        .some((part) => part.trim().toUpperCase() === this.tagName);
    }
    querySelector(sel) {
      return this.querySelectorAll(sel)[0] ?? null;
    }
    querySelectorAll(sel) {
      const out = [];
      const attrMatch = /^\[([a-zA-Z0-9_-]+)=["']?([^"'\]]+)["']?\]$/.exec(sel);
      const clsMatch = /^\.([a-zA-Z0-9_-]+)$/.exec(sel);
      const tagMatch = /^[a-zA-Z][a-zA-Z0-9_-]*$/.exec(sel);
      const matches = (node) => {
        if (clsMatch) return node.className.split(/\s+/).includes(clsMatch[1]);
        if (attrMatch) return node.getAttribute(attrMatch[1]) === attrMatch[2];
        if (tagMatch) return node.tagName === sel.toUpperCase();
        return false;
      };
      const walk = (node) => {
        for (const c of node.children) {
          if (!c || typeof c !== 'object') continue;
          if (matches(c)) out.push(c);
          walk(c);
        }
      };
      walk(this);
      return out;
    }
  }

  class Phase2Host extends Phase2El {
    constructor() {
      super('r-spreadsheet');
      this.shadowRoot = null;
    }
    attachShadow() {
      const sr = new Phase2El('shadow-root');
      Object.defineProperty(sr, 'activeElement', {
        configurable: true,
        get: () => activeFocus,
      });
      this.shadowRoot = sr;
      return sr;
    }
    setAttribute(k, v) {
      const prev = this.attrs.has(k) ? this.attrs.get(k) : null;
      const next = String(v);
      super.setAttribute(k, next);
      this.attributeChangedCallback?.(k, prev, next);
    }
    removeAttribute(k) {
      const prev = this.attrs.has(k) ? this.attrs.get(k) : null;
      super.removeAttribute(k);
      if (prev !== null) this.attributeChangedCallback?.(k, prev, null);
    }
  }

  const body = new Phase2El('body');
  globalThis.document = {
    hidden: false,
    body,
    defaultView: null,
    createElement: (tag) => new Phase2El(tag),
    addEventListener(type, fn) {
      if (!docListeners.has(type)) docListeners.set(type, new Set());
      docListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      docListeners.get(type)?.delete(fn);
    },
    execCommand(cmd) {
      if (cmd === 'copy') {
        const mountedOnBody = Boolean(activeFocus && body.contains(activeFocus));
        const selectedText = activeFocus?.value ?? '';
        execCopyLog.push(selectedText);
        if (!execCommandEnabled) return false;
        const mimeData = new Map();
        const copyEv = {
          type: 'copy',
          defaultPrevented: false,
          preventDefault() {
            this.defaultPrevented = true;
          },
          stopImmediatePropagation() {},
          clipboardData: {
            setData(type, val) {
              mimeData.set(type, String(val));
            },
            getData(type) {
              return mimeData.get(type) ?? '';
            },
          },
        };
        for (const fn of [...(docListeners.get('copy') ?? [])]) {
          fn(copyEv);
        }
        execCopyEvents.push({
          mountedOnBody,
          selectedText,
          prevented: copyEv.defaultPrevented,
          html: mimeData.get('text/html') ?? '',
          plainText: mimeData.get('text/plain') ?? '',
        });
        return true;
      }
      return false;
    },
  };
  globalThis.window = {
    isSecureContext: options.isSecureContext ?? true,
    devicePixelRatio: 1,
    matchMedia() {
      return { matches: false, addEventListener() {}, removeEventListener() {} };
    },
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.document.defaultView = globalThis.window;
  globalThis.HTMLElement = Phase2Host;
  globalThis.CustomEvent = class {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail;
      this.bubbles = Boolean(init.bubbles);
      this.composed = Boolean(init.composed);
      this.cancelable = Boolean(init.cancelable);
      this.defaultPrevented = false;
    }
    preventDefault() {
      if (this.cancelable) this.defaultPrevented = true;
    }
  };
  globalThis.ResizeObserver = class {
    observe() {}
    disconnect() {}
  };
  globalThis.Option = function Option(text = '', value = text, defaultSelected = false, selected = false) {
    const opt = new Phase2El('option');
    opt.textContent = String(text);
    opt.value = String(value);
    opt.defaultSelected = Boolean(defaultSelected);
    opt.selected = Boolean(selected);
    return opt;
  };

  if (options.clipboard !== undefined) {
    Object.defineProperty(globalThis, 'navigator', {
      configurable: true,
      writable: true,
      value: { clipboard: options.clipboard },
    });
  }

  const mountedElements = [];
  const mountElement = (setup) => {
    const el = new (class TestPhase2El extends RSpreadsheetElement {})();
    el.ownerDocument = globalThis.document;
    el.attrs = new Map([['locale', 'vi-VN']]);
    el.listeners = new Map();
    el.shadowRoot = null;
    el.attachShadow = Phase2Host.prototype.attachShadow;
    el.setAttribute = Phase2Host.prototype.setAttribute;
    el.removeAttribute = Phase2Host.prototype.removeAttribute;
    el.getAttribute = Phase2Host.prototype.getAttribute;
    el.hasAttribute = Phase2Host.prototype.hasAttribute;
    el.addEventListener = Phase2Host.prototype.addEventListener;
    el.removeEventListener = Phase2Host.prototype.removeEventListener;
    el.dispatchEvent = Phase2Host.prototype.dispatchEvent;
    setup?.(el);
    el.connectedCallback();
    mountedElements.push(el);
    return el;
  };

  return {
    Phase2El,
    execCopyLog,
    execCopyEvents,
    getActiveFocus: () => activeFocus,
    setExecCommandEnabled: (v) => {
      execCommandEnabled = Boolean(v);
    },
    getBody: () => body,
    mountElement,
    restore() {
      for (const el of mountedElements) {
        try {
          el.disconnectedCallback();
        } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- dọn dẹp phần tử thử nghiệm khi bài kiểm đã tự gọi disconnectedCallback trước đó
          // Element already disconnected by test case.
        }
      }
      mountedElements.length = 0;
      globalThis.document = prevDoc;
      globalThis.window = prevWin;
      globalThis.HTMLElement = prevHTMLElement;
      globalThis.CustomEvent = prevCustomEvent;
      globalThis.ResizeObserver = prevResizeObserver;
      globalThis.Option = prevOption;
      if (prevNavDesc) {
        Object.defineProperty(globalThis, 'navigator', prevNavDesc);
      } else {
        delete globalThis.navigator;
      }
    },
  };
}

test('Phase 2 G4: 506 Formula Autocomplete catalog parity, bilingual search, plugin merge & live Parameter Hints', () => {
  // 1. Catalog has exact 506 built-ins (strict 1:1 parity with Rust rspreadsheet-calc), zero duplicates, full vi/en
  assert.equal(
    BUILTIN_FORMULA_CATALOG.length,
    506,
    `expected exact 506 built-in functions, got ${BUILTIN_FORMULA_CATALOG.length}`,
  );
  const byName = new Map();
  for (const fn of BUILTIN_FORMULA_CATALOG) {
    assert.equal(byName.has(fn.name), false, `duplicate catalog entry: ${fn.name}`);
    assert.ok(fn.category.length > 0 && fn.syntax.includes('('), `valid metadata for ${fn.name}`);
    assert.ok(fn.summaryVi.length > 0 && fn.summaryEn.length > 0, `bilingual summary for ${fn.name}`);
    byName.set(fn.name, fn);
  }
  assert.equal(byName.has('ROMAN'), true, 'ROMAN is implemented in the 506-function engine');
  assert.equal(byName.has('COUNTUNIQUEIF'), false, 'unimplemented COUNTUNIQUEIF must not be advertised');

  // 2. All Excel 365, Google Sheets, Database, Engineering, Bond, Regression & Matrix additions present
  const requiredNew = [
    'REGEXMATCH',
    'SPLIT',
    'JOIN',
    'FLATTEN',
    'COUNTUNIQUE',
    'COUNTUNIQUEIFS',
    'SORTN',
    'MODE.MULT',
    'FREQUENCY',
    'ARRAYFORMULA',
    'BESSELJ',
    'CONVERT',
    'COMPLEX',
    'DSUM',
    'PRICE',
    'YIELD',
    'LINEST',
    'MDETERM',
    'MINVERSE',
    'CHISQ.DIST',
    'T.DIST',
    'ENCODEURL',
  ];
  for (const name of requiredNew) {
    assert.ok(byName.has(name), `missing required new function in catalog: ${name}`);
  }
  assert.match(byName.get('XLOOKUP').summaryEn, /regex|3/i);
  assert.match(byName.get('XMATCH').summaryEn, /regex|3/i);

  // 3. Prefix extraction mid-formula + bilingual autocomplete + custom plugin merge
  assert.deepEqual(extractFormulaFunctionPrefix('=SUM(A1)+REG', 12), {
    prefix: 'REG',
    tokenStart: 9,
  });
  assert.equal(extractFormulaFunctionPrefix('=SUM("REG', 9), null, 'ignore tokens inside string literals');

  const regVi = queryFormulaAutocomplete('REGEX', 'vi-VN', null, 10);
  assert.ok(regVi.some((e) => e.name === 'REGEXMATCH'));
  assert.ok(regVi.some((e) => e.name === 'REGEXEXTRACT'));
  assert.ok(regVi.some((e) => e.name === 'REGEXREPLACE'));

  const regEn = queryFormulaAutocomplete('SPLIT', 'en-US', null, 10);
  assert.equal(regEn[0].name, 'SPLIT');
  assert.match(regEn[0].summary, /divide|split|delimiter/i);

  const plugins = new PluginRegistry();
  plugins.register({
    id: 'test.custom-fn',
    name: 'Custom FN',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      {
        name: 'VNTAX',
        category: 'Tài chính',
        summary: 'Tính thuế suất nội bộ',
        syntax: 'VNTAX(amount, rate)',
        parameters: [],
        evaluate: () => 0,
      },
    ],
  });
  const merged = queryFormulaAutocomplete('VNTAX', 'vi-VN', plugins, 10);
  assert.equal(merged[0].name, 'VNTAX');

  // 4. Parameter Hints: nested calls, quoted commas, vi decimal comma (0,08), semicolons & variadic clamp
  const nestedFormula = '=IF(REGEXMATCH(A1, "^VN"), SUM(B1:B5), 0)';
  const innerHint = getFormulaParameterHint(nestedFormula, nestedFormula.indexOf('"^VN"') + 2, 'en-US');
  assert.equal(innerHint.name, 'REGEXMATCH');
  assert.equal(innerHint.activeParamIndex, 1);

  const outerHint = getFormulaParameterHint(nestedFormula, nestedFormula.length - 1, 'en-US');
  assert.equal(outerHint.name, 'IF');
  assert.equal(outerHint.activeParamIndex, 2);

  // Comma inside string literal must not increment argument index
  const strComma = '=SPLIT("a,b,c", ",")';
  assert.equal(parseActiveFormulaCall(strComma, strComma.indexOf('a,b') + 3, 'en-US').argIndex, 0);
  assert.equal(parseActiveFormulaCall(strComma, strComma.lastIndexOf('","') + 1, 'en-US').argIndex, 1);

  // Vietnamese decimal comma `0,08` must NOT increment argument index when typing in vi-VN,
  // while cell refs like `=ROUND(A1,2)` and `=ROUND($A$1,2)` MUST advance to arg 1!
  const viFormula = '=ROUND(0,08; 1)';
  assert.equal(parseActiveFormulaCall(viFormula, viFormula.indexOf('0,08') + 4, 'vi-VN').argIndex, 0);
  assert.equal(parseActiveFormulaCall(viFormula, viFormula.length - 1, 'vi-VN').argIndex, 1);
  assert.equal(parseActiveFormulaCall('=ROUND(A1,2)', '=ROUND(A1,2)'.length - 1, 'vi-VN').argIndex, 1);
  assert.equal(parseActiveFormulaCall('=ROUND($A$1,2)', '=ROUND($A$1,2)'.length - 1, 'vi-VN').argIndex, 1);
  assert.equal(parseActiveFormulaCall('=ROUND(A1:A10,2)', '=ROUND(A1:A10,2)'.length - 1, 'vi-VN').argIndex, 1);
  assert.equal(getFormulaParameterHint('=ROUND(A1,2)', 11, 'vi-VN')?.activeParamIndex, 1);

  // Variadic parameter clamping on JOIN(delimiter, value_or_array1, [value_or_array2], ...)
  const variadic = '=JOIN("-", A1, B1, C1, D1, E1)';
  const joinHint = getFormulaParameterHint(variadic, variadic.length - 1, 'vi-VN');
  assert.equal(joinHint.name, 'JOIN');
  assert.equal(joinHint.activeParamIndex, joinHint.params.length - 1);
});

test('Phase 2 G4: Colored Reference Parser, Canvas Overlay (100% grid cache hit) & Point Mode insertion', () => {
  // 1. Parser: single, range, locked $A$1, sheet-qualified, quoted sheet, duplicate reuse, ignores strings/funcs
  const formula = "=SUM(A1:B3) + $C$2 + 'Kho hàng'!D4:E5 + A1:B3 + LOG10(A1) + \"F9:G9\"";
  const refs = parseFormulaReferences(formula);
  assert.equal(refs.length, 5, 'must find 5 real references and skip LOG10 + quoted "F9:G9"');
  assert.equal(refs[0].text, 'A1:B3');
  assert.deepEqual(refs[0].range, { startRow: 0, startCol: 0, endRow: 2, endCol: 1 });
  assert.equal(refs[1].text, '$C$2');
  assert.deepEqual(refs[1].range, { startRow: 1, startCol: 2, endRow: 1, endCol: 2 });
  assert.equal(refs[2].sheetName, 'Kho hàng');
  assert.deepEqual(refs[2].range, { startRow: 3, startCol: 3, endRow: 4, endCol: 4 });
  assert.equal(refs[3].colorIndex, refs[0].colorIndex, 'duplicate A1:B3 must share identical colorIndex');
  assert.equal(refs[4].text, 'A1');
  assert.equal(FORMULA_REF_PALETTE.length, 8);
  assert.equal(formatSheetPrefixForFormula('Kho hàng'), "'Kho hàng'!");
  assert.equal(formatSheetPrefixForFormula('Sheet2'), 'Sheet2!');

  // 2. Point Mode trigger guard & insert/replace helper
  for (const ok of ['=', '=SUM(', '=A1+', '=A1-', '=A1*', '=A1/', '=A1&', '=IF(A1>', '=SUM(A1,', '=SUM(A1;']) {
    assert.equal(canInsertFormulaReferenceAt(ok, ok.length), true, `should allow Point Mode after "${ok}"`);
  }
  for (const no of ['plain', '=A1', '=123', '="abc"']) {
    assert.equal(canInsertFormulaReferenceAt(no, no.length), false, `must not trigger Point Mode after "${no}"`);
  }
  const ins1 = insertOrReplaceFormulaReference('=SUM()', 5, 5, { startRow: 0, startCol: 0, endRow: 1, endCol: 1 });
  assert.equal(ins1.text, '=SUM(A1:B2)');
  const ins2 = insertOrReplaceFormulaReference(ins1.text, ins1.tokenStart, ins1.tokenEnd, {
    startRow: 2,
    startCol: 2,
    endRow: 3,
    endCol: 3,
  });
  assert.equal(ins2.text, '=SUM(C3:D4)');

  // 3. Live SpreadsheetInputController Point Mode (click + drag + replace + Formula Bar sync + non-operator commit)
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setCellInput(0, 0, 0, '10'); // A1
  backend.setCellInput(0, 1, 0, '20'); // A2
  backend.setCellInput(0, 0, 1, '30'); // B1
  backend.setCellInput(0, 1, 1, '40'); // B2
  const { canvas, ops } = createRecordingCanvas();
  const ctx = canvas.getContext('2d');
  ctx.drawImage = (img, dx, dy) => ops.push({ op: 'drawImage', img, dx, dy });
  let pendingRaf = null;
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    requestFrame: (cb) => ((pendingRaf = cb), 1),
    cancelFrame: () => (pendingRaf = null),
    createOffscreenCanvas: (w, h) => {
      const c = createRecordingCanvas().canvas;
      c.width = w;
      c.height = h;
      return c;
    },
  });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1 }, true);

  const textarea = createMockTextarea();
  const drafts = [];
  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    callbacks: {
      onEditDraftChange: (text, editing, caret) => drafts.push({ text, editing, caret }),
    },
  });

  // Start editing C1 (row 0, col 2) with '=SUM('
  input.selectCell(0, 2);
  input.startEdit({ initialText: '=SUM(', byTyping: false });
  assert.equal(input.isEditing, true);

  // Pointer down on A1 (x=60, y=40), drag to B2 (x=200, y=70), release -> inserts A1:B2 without committing!
  input.handlePointerDown({ offsetX: 60, offsetY: 40, button: 0 });
  assert.equal(input.isEditing, true);
  assert.equal(textarea.value, '=SUM(A1');
  input.handlePointerMove({ offsetX: 200, offsetY: 70, buttons: 1 });
  assert.equal(textarea.value, '=SUM(A1:B2');
  input.handlePointerUp();
  assert.equal(input.isEditing, true, 'Point Mode pointerUp must stay in edit mode');

  // Immediate click on A2 replaces the live Point Mode span A1:B2 -> A2
  input.handlePointerDown({ offsetX: 60, offsetY: 70, button: 0 });
  input.handlePointerUp();
  assert.equal(textarea.value, '=SUM(A2');

  // Typing ',' then clicking B1 appends B1
  textarea.value = '=SUM(A2,';
  textarea.selectionStart = textarea.value.length;
  textarea.selectionEnd = textarea.value.length;
  textarea.dispatch('input', {});
  input.handlePointerDown({ offsetX: 200, offsetY: 40, button: 0 });
  input.handlePointerUp();
  assert.equal(textarea.value, '=SUM(A2,B1');

  // Closing ')' then Enter commits `=SUM(A2,B1)` -> 50
  textarea.value = '=SUM(A2,B1)';
  input.handleKeyDown({ key: 'Enter' });
  assert.equal(input.isEditing, false);
  assert.equal(backend.getCellSnapshot(0, 0, 2).rawValue, 50);

  // Clicking a cell when NOT after an operator (`=1+2`) commits normally and selects clicked cell!
  input.selectCell(0, 3);
  input.startEdit({ initialText: '=1+2', byTyping: false });
  input.handlePointerDown({ offsetX: 60, offsetY: 40, button: 0 });
  input.handlePointerUp();
  assert.equal(input.isEditing, false, 'click after complete operand must commit edit normally');
  assert.equal(backend.getCellSnapshot(0, 0, 3).rawValue, 3);
  assert.deepEqual(input.currentActiveCell, { row: 0, col: 0 });

  // 4. Canvas overlay colored ref highlights render in Pass G with 100% grid cache hit!
  renderer.renderNow(); // warm offscreen grid cache
  ops.length = 0;
  renderer.setFormulaRefHighlights([
    { sheetIdx: 0, range: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 }, colorIndex: 0 },
    { sheetIdx: 0, range: { startRow: 0, startCol: 2, endRow: 0, endCol: 2 }, colorIndex: 1 },
  ]);
  if (pendingRaf) pendingRaf(performance.now());
  assert.equal(
    renderer.lastRenderUsedGridCache,
    true,
    'formula reference overlay highlights must NOT bust offscreen grid cache',
  );
  assert.ok(
    ops.some((o) => o.op === 'setLineDash' && o.segments[0] === 4 && o.segments[1] === 2),
    'formula reference overlay must draw dashed [4, 2] highlight outline',
  );

  input.dispose();
  renderer.dispose();
});

test('Phase 2 G3: Searchable Dropdown (Vietnamese NFD), WCAG >= 4.5:1 Colored Chips & Canvas DV pill rendering', () => {
  // 1. Vietnamese NFD matching & exact UTF-16 highlight indices
  assert.equal(normalizeDiacritics('Đà Nẵng'), 'da nang');
  assert.equal(normalizeDiacritics('Hà Nội'), 'ha noi');
  const m1 = findDiacriticInsensitiveMatch('Thành phố Đà Nẵng', 'da nang');
  assert.ok(m1);
  assert.equal('Thành phố Đà Nẵng'.slice(m1.start, m1.end), 'Đà Nẵng');
  const m2 = findDiacriticInsensitiveMatch('Hà Nội', 'ha noi');
  assert.ok(m2);
  assert.equal('Hà Nội'.slice(m2.start, m2.end), 'Hà Nội');
  assert.equal(findDiacriticInsensitiveMatch('TP.HCM', 'ha noi'), null);

  // 2. Every single Light & Dark slot in DV_CHIP_PALETTE meets WCAG AA >= 4.5:1
  assert.equal(DV_CHIP_PALETTE.length, 10);
  for (let i = 0; i < DV_CHIP_PALETTE.length; i++) {
    const slot = DV_CHIP_PALETTE[i];
    for (const mode of ['light', 'dark']) {
      const pair = slot[mode];
      const ratio = wcagContrastRatio(cssColorToArgb(pair.text), cssColorToArgb(pair.bg));
      assert.ok(
        meetsWcagAA(cssColorToArgb(pair.text), cssColorToArgb(pair.bg), 'normal-text'),
        `DV chip slot ${i} (${mode}) contrast ${ratio.toFixed(2)} must be >= 4.5:1`,
      );
    }
  }
  // A value keeps its color between versions, and has the same one in both themes.
  for (const [value, slot] of [['Đà Nẵng', 4], ['Hà Nội', 1], ['TP.HCM', 3]]) {
    assert.equal(resolveDvChipColors(value, 'light'), DV_CHIP_PALETTE[slot].light);
    assert.equal(resolveDvChipColors(value, 'dark'), DV_CHIP_PALETTE[slot].dark);
  }

  // 3. CellPrompt searchable dropdown: NFD filtering, <mark> highlight, Arrow/Enter/Esc & .selectedOptions
  const dom = installPhase2DomMock();
  try {
    const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
    const dvRule = {
      ranges: [{ startRow: 0, startCol: 0, endRow: 4, endCol: 0 }],
      kind: 'list',
      operator: 'between',
      formula1: '"Hà Nội,Đà Nẵng,Cần Thơ,Hải Phòng"',
      formula2: '',
      allowBlank: true,
      dropdown: true,
      alert: 'stop',
      showInput: false,
      inputTitle: '',
      inputMessage: '',
      showError: true,
      errorTitle: '',
      errorMessage: '',
    };
    const dvItems = ['Hà Nội', 'Đà Nẵng', 'Cần Thơ', 'Hải Phòng'].map((s) => ({ input: s, label: s }));
    backend.listDataValidations = () => [dvRule];
    backend.getDataValidationAt = (_s, r, c) => (c === 0 && r >= 0 && r <= 4 ? dvRule : null);
    backend.getValidationList = (_s, r, c) => (c === 0 && r >= 0 && r <= 4 ? dvItems : []);
    backend.setCellInput(0, 0, 0, 'Hà Nội');

    const stage = document.createElement('div');
    let openedPopup = null;
    const entered = [];
    const prompt = new CellPrompt(stage, {
      backend,
      viewport: { scrollX: 0, scrollY: 0, zoom: 1, viewportWidth: 800, viewportHeight: 600, dpr: 1 },
      stageSize: { width: 800, height: 600 },
      activeCell: { row: 0, col: 0 },
      themeMode: 'light',
      texts: {
        openList: 'Chọn từ danh sách',
        emptyList: 'Danh sách trống.',
        searchList: 'Tìm giá trị…',
        noListMatch: 'Không có giá trị khớp.',
      },
      openPopup(p) {
        openedPopup = p;
        stage.append(p);
      },
      closePopup() {
        openedPopup?.remove();
        openedPopup = null;
      },
      enter(cell, value) {
        entered.push({ cell, value });
      },
    });
    prompt.update();
    assert.equal(prompt.openList(), true);
    assert.ok(openedPopup);
    assert.equal(openedPopup.className, 'rs-list-popup');
    const initialOpts = openedPopup.querySelectorAll('[role="option"]');
    assert.equal(initialOpts.length, 4);
    assert.equal(initialOpts[0].tagName, 'DIV', 'must use <div role="option"> so Chromium/Blink never suppresses chip layout');
    assert.equal(openedPopup.selectedOptions[0].textContent, 'Hà Nội');

    // Type "da nang" -> filters down to 1 option "Đà Nẵng" with <mark>Đà Nẵng</mark>
    const search = openedPopup.querySelector('.rs-list-search');
    search.value = 'da nang';
    search.dispatchEvent({ type: 'input', bubbles: true });
    const filteredOpts = openedPopup.querySelectorAll('[role="option"]');
    assert.equal(filteredOpts.length, 1);
    assert.equal(filteredOpts[0].textContent, 'Đà Nẵng');
    assert.equal(openedPopup.querySelector('.rs-list-match')?.textContent, 'Đà Nẵng');

    // Press Enter -> commits 'Đà Nẵng' and closes popup
    search.dispatchEvent({ type: 'keydown', key: 'Enter', bubbles: true });
    assert.equal(openedPopup, null);
    assert.deepEqual(entered, [{ cell: { row: 0, col: 0 }, value: 'Đà Nẵng' }]);

    // Re-open, navigate ArrowDown -> ArrowDown -> Enter selects 3rd item ("Cần Thơ")
    assert.equal(prompt.openList(), true);
    const search2 = openedPopup.querySelector('.rs-list-search');
    search2.dispatchEvent({ type: 'keydown', key: 'ArrowDown', bubbles: true });
    assert.equal(openedPopup.selectedOptions[0].textContent, 'Đà Nẵng');
    search2.dispatchEvent({ type: 'keydown', key: 'ArrowDown', bubbles: true });
    assert.equal(openedPopup.selectedOptions[0].textContent, 'Cần Thơ');
    search2.dispatchEvent({ type: 'keydown', key: 'Enter', bubbles: true });
    assert.equal(entered.at(-1).value, 'Cần Thơ');

    // Re-open, type unmatched query -> empty state, then Escape closes without entering
    assert.equal(prompt.openList(), true);
    const search3 = openedPopup.querySelector('.rs-list-search');
    search3.value = 'không tồn tại xyz';
    search3.dispatchEvent({ type: 'input', bubbles: true });
    assert.equal(openedPopup.querySelectorAll('[role="option"]').length, 0);
    assert.equal(openedPopup.querySelector('.rs-list-empty')?.textContent, 'Không có giá trị khớp.');
    search3.dispatchEvent({ type: 'keydown', key: 'Escape', bubbles: true });
    assert.equal(openedPopup, null);
    assert.equal(entered.length, 2);

    // 4. Canvas DV Colored Chips rendering: paints rounded pill on DV list cell, skips in Show Formulas mode
    const { canvas, ops } = createRecordingCanvas();
    const renderer = new CanvasViewportRenderer({ canvas, backend, themeMode: 'light', reducedMotion: true });
    renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
    const chipColor = resolveDvChipColors('Hà Nội', 'light');
    assert.ok(
      ops.some((o) => o.op === 'fill' && o.fillStyle === chipColor.bg),
      'Canvas must paint rounded DV chip pill background for list-validated cell',
    );
    assert.ok(
      ops.some((o) => o.op === 'fillText' && o.text === 'Hà Nội' && o.fillStyle === chipColor.text),
      'Canvas must paint DV chip label with accessible WCAG chip text ink',
    );

    // Turning on Show Formulas suppresses DV chips cleanly
    backend.setSheetShowFormulas(0, true);
    ops.length = 0;
    renderer.renderNow();
    assert.equal(
      ops.some((o) => o.op === 'fill' && o.fillStyle === chipColor.bg),
      false,
      'Show Formulas mode must not wrap cell text in DV chips',
    );
    renderer.dispose();
  } finally {
    dom.restore();
  }
});

test('Phase 2 Productivity: Focus Crosshair (100% grid cache hit), View Flags (Gridlines & Show Formulas), Multi-cell Space checkbox & Shortcuts', () => {
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  backend.setCellInput(0, 0, 0, '10');
  backend.setCellInput(0, 1, 0, '20');
  backend.setCellInput(0, 2, 0, '=SUM(A1:A2)');
  backend.setRangeStyle(
    0,
    { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    { borders: { bottom: { style: 'medium', color: '#1D6AD0' } } },
  );

  // 1. Focus Crosshair overlay renders row+col bands with 100% grid cache hit!
  const { canvas, ops } = createRecordingCanvas();
  const ctx = canvas.getContext('2d');
  ctx.drawImage = (img, dx, dy) => ops.push({ op: 'drawImage', img, dx, dy });
  let pendingRaf = null;
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    requestFrame: (cb) => ((pendingRaf = cb), 1),
    cancelFrame: () => (pendingRaf = null),
    createOffscreenCanvas: (w, h) => {
      const c = createRecordingCanvas().canvas;
      c.width = w;
      c.height = h;
      return c;
    },
  });
  backend.setSelectionState({
    activeCell: { row: 2, col: 2 },
    primaryRange: { startRow: 2, startCol: 2, endRow: 2, endCol: 2 },
    extraRanges: [],
  });
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  renderer.renderNow(); // warm offscreen grid cache

  ops.length = 0;
  renderer.setFocusCrosshair(true);
  if (pendingRaf) pendingRaf(performance.now());
  assert.equal(renderer.focusCrosshair, true);
  assert.equal(
    renderer.lastRenderUsedGridCache,
    true,
    'Focus Crosshair must render in overlay pass with 100% grid layer cache hit',
  );
  const crosshairBands = ops.filter(
    (o) => o.op === 'fillRect' && typeof o.fillStyle === 'string' && o.fillStyle.startsWith('rgba(66, 149, 245,'),
  );
  assert.ok(crosshairBands.length >= 2, 'Focus Crosshair must draw both horizontal row band and vertical col band');

  // 2. View Flags: showGridlines === false skips ambient Pass C gridlines while preserving Pass D explicit borders!
  const countAmbientGridStrokes = (recordOps) =>
    recordOps.filter(
      (o) => o.op === 'stroke' && o.strokeStyle === LIGHT_CANVAS_TOKENS.gridLine && o.lineWidth === 1,
    ).length;

  ops.length = 0;
  renderer.setFocusCrosshair(false);
  // Direct paint to inspect grid layer ops
  const directRec = createRecordingCanvas();
  const directRenderer = new CanvasViewportRenderer({
    canvas: directRec.canvas,
    backend,
    reducedMotion: true,
  });
  directRenderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  assert.ok(countAmbientGridStrokes(directRec.ops) > 0, 'gridlines visible by default');

  assert.equal(backend.setSheetShowGridlines(0, false), true);
  assert.deepEqual(backend.getSheetViewFlags(0), { showGridlines: false, showFormulas: false });
  const encodedHidden = decodeRsf1Frame(backend.renderViewportFrame(0, 0, 0, 640, 400, 1));
  assert.equal(encodedHidden.header.hideGridlines, true, 'RSF1 HideGridlines bit must be set');

  directRec.ops.length = 0;
  directRenderer.renderNow();
  assert.equal(countAmbientGridStrokes(directRec.ops), 0, 'Pass C must skip ambient gridlines when showGridlines=false');
  const expectedBorderCss = cachedArgbToRgba(cssColorToArgb('#1D6AD0'));
  assert.ok(
    directRec.ops.some((o) => o.op === 'stroke' && o.strokeStyle === expectedBorderCss),
    `Pass D explicit cell border (${expectedBorderCss}) must still render when showGridlines=false`,
  );

  // 3. View Flags: showFormulas === true displays raw formula string instead of evaluated 30
  assert.equal(backend.setSheetShowFormulas(0, true), true);
  directRec.ops.length = 0;
  directRenderer.renderNow();
  assert.ok(
    directRec.ops.some((o) => o.op === 'fillText' && o.text === '=SUM(A1:A2)'),
    'Show Formulas mode must render raw formula text',
  );
  backend.setSheetShowFormulas(0, false);
  backend.setSheetShowGridlines(0, true);

  // 4. Multi-cell Space atomic checkbox toggle (if any unchecked -> check all; if all checked -> uncheck all; 1 Undo)
  backend.setRangeStyle(0, { startRow: 0, startCol: 3, endRow: 2, endCol: 3 }, { checkbox: true });
  backend.setCellInput(0, 0, 3, 'TRUE');
  backend.setCellInput(0, 1, 3, 'FALSE');
  backend.setCellInput(0, 2, 3, 'FALSE');
  backend.setCellInput(0, 0, 4, 'Giữ nguyên'); // non-checkbox neighbor

  const commands = [];
  const input = new SpreadsheetInputController({
    backend,
    renderer: directRenderer,
    textarea: createMockTextarea(),
    callbacks: { onRequestCommand: (id) => commands.push(id) },
  });

  input.selectRange({ startRow: 0, startCol: 3, endRow: 2, endCol: 4 }, { row: 0, col: 3 });
  assert.equal(input.handleKeyDown({ key: ' ', preventDefault() {} }), true);
  assert.deepEqual(
    [0, 1, 2].map((r) => backend.getCellSnapshot(0, r, 3).rawValue),
    [true, true, true],
    'Space across mixed checkboxes must check ALL checkboxes atomically',
  );
  assert.equal(backend.getCellSnapshot(0, 0, 4).displayText, 'Giữ nguyên', 'non-checkbox cell untouched');

  // Press Space again -> all checked -> uncheck all
  assert.equal(input.handleKeyDown({ key: ' ', preventDefault() {} }), true);
  assert.deepEqual(
    [0, 1, 2].map((r) => backend.getCellSnapshot(0, r, 3).rawValue),
    [false, false, false],
    'Space across all-checked checkboxes must uncheck ALL atomically',
  );

  // Single Undo restores all-checked, second Undo restores original mixed state
  assert.equal(backend.undo(Date.now()), true);
  assert.deepEqual(
    [0, 1, 2].map((r) => backend.getCellSnapshot(0, r, 3).rawValue),
    [true, true, true],
  );
  assert.equal(backend.undo(Date.now()), true);
  assert.deepEqual(
    [0, 1, 2].map((r) => backend.getCellSnapshot(0, r, 3).rawValue),
    [true, false, false],
  );

  // 5. Keyboard shortcuts: Ctrl+E, Ctrl+D, Ctrl+R, Ctrl+` (both key='`' and code='Backquote') + readOnly block
  input.selectCell(0, 0);
  commands.length = 0;
  assert.equal(input.handleKeyDown({ key: 'e', ctrlKey: true, preventDefault() {} }), true);
  assert.equal(input.handleKeyDown({ key: 'd', ctrlKey: true, preventDefault() {} }), true);
  assert.equal(input.handleKeyDown({ key: 'r', ctrlKey: true, preventDefault() {} }), true);
  assert.equal(input.handleKeyDown({ key: '`', ctrlKey: true, preventDefault() {} }), true);
  assert.equal(input.handleKeyDown({ key: 'Dead', code: 'Backquote', ctrlKey: true, preventDefault() {} }), true);
  assert.deepEqual(commands, ['flash-fill', 'fill-down', 'fill-right', 'toggle-show-formulas', 'toggle-show-formulas']);

  input.setReadOnly(true);
  commands.length = 0;
  assert.equal(input.handleKeyDown({ key: 'e', ctrlKey: true }), false, 'readOnly must block edit shortcut Ctrl+E');
  assert.equal(input.handleKeyDown({ key: '`', ctrlKey: true, preventDefault() {} }), true, 'readOnly must allow local view shortcut Ctrl+`');
  assert.deepEqual(commands, ['toggle-show-formulas']);

  input.dispose();
  directRenderer.dispose();
  renderer.dispose();
});

test('Phase 2 Status Bar: all 6 click-to-copy aggregates (vi-VN & en-US), HTTP copy fallback & Zoom <select> DOM node preservation', async () => {
  const clipboardWrites = [];
  const dom = installPhase2DomMock({
    clipboard: {
      async writeText(text) {
        clipboardWrites.push(text);
      },
    },
  });

  try {
    // 1. vi-VN: 6 stats + persistent Zoom <select> + navigator.clipboard click-to-copy + toast
    const elVi = dom.mountElement((el) => {
      el.backend.setCellInput(0, 0, 0, '10');
      el.backend.setCellInput(0, 1, 0, '20');
      el.backend.setCellInput(0, 2, 0, '30');
      el.backend.setCellInput(0, 3, 0, 'Văn bản');
    });

    const zoomBefore = elVi.shadowRoot.querySelector('.rs-zoom-select');
    assert.ok(zoomBefore, 'Zoom <select> must exist');

    elVi.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 3, endCol: 0 }, { row: 0, col: 0 });
    const zoomAfter = elVi.shadowRoot.querySelector('.rs-zoom-select');
    assert.equal(zoomAfter, zoomBefore, 'Status Bar aggregate update must preserve Zoom <select> DOM node identity');

    const statBtnsVi = elVi.shadowRoot.querySelectorAll('.rs-agg-item');
    assert.equal(statBtnsVi.length, 6, 'multi-cell selection must show all 6 aggregates');
    const labelsVi = statBtnsVi.map((b) => b.textContent);
    assert.ok(labelsVi[0].includes('Đếm: 4'), labelsVi[0]);
    assert.ok(labelsVi[1].includes('Đếm số: 3'), labelsVi[1]);
    assert.ok(labelsVi[2].includes('Tổng: 60'), labelsVi[2]);
    assert.ok(labelsVi[3].includes('TB: 20'), labelsVi[3]);
    assert.ok(labelsVi[4].includes('Min: 10'), labelsVi[4]);
    assert.ok(labelsVi[5].includes('Max: 30'), labelsVi[5]);

    // Click Tổng button -> copies "60" via clipboard API & shows notice toast
    statBtnsVi[2].click();
    await new Promise((r) => setTimeout(r, 0));
    assert.deepEqual(clipboardWrites, ['60']);
    const noticeVi = elVi.shadowRoot.querySelector('.rs-notice');
    assert.ok(noticeVi && noticeVi.hidden === false && noticeVi.textContent.includes('60'));
    elVi.disconnectedCallback();

    // 2. en-US + HTTP fallback (no navigator.clipboard -> falls back to document.execCommand('copy'))
    Object.defineProperty(globalThis, 'navigator', {
      configurable: true,
      writable: true,
      value: {},
    });
    const elEn = dom.mountElement((el) => {
      el.setAttribute('locale', 'en-US');
      el.backend.setLocale('en-US');
      el.backend.setCellInput(0, 0, 0, '100');
      el.backend.setCellInput(0, 1, 0, '250.5');
      el.backend.setCellInput(0, 2, 0, 'Label');
    });
    elEn.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 2, endCol: 0 }, { row: 0, col: 0 });
    const statBtnsEn = elEn.shadowRoot.querySelectorAll('.rs-agg-item');
    assert.equal(statBtnsEn.length, 6);
    assert.ok(statBtnsEn[0].textContent.includes('Count: 3'));
    assert.ok(statBtnsEn[1].textContent.includes('Count numbers: 2'));
    assert.ok(statBtnsEn[2].textContent.includes('Sum: 350.5'));
    assert.ok(statBtnsEn[3].textContent.includes('Avg: 175.25'));
    assert.ok(statBtnsEn[4].textContent.includes('Min: 100'));
    assert.ok(statBtnsEn[5].textContent.includes('Max: 250.5'));

    statBtnsEn[2].click();
    await new Promise((r) => setTimeout(r, 0));
    assert.equal(dom.execCopyLog.at(-1), '350.5', 'HTTP fallback must copy formatted stat via execCommand');
    elEn.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Phase 2 Backend Wiring: WasmBackendAdapter routes all 18 WASM contracts with clean cache/version invalidation & graceful fallback', () => {
  class SmartWasmEngineStub extends EngineStub {
    showGridlines = true;
    showFormulas = false;
    views = [];
    activeViewId = null;

    get_sheet_view_flags(sheet) {
      this.calls.push(['get_sheet_view_flags', sheet]);
      return JSON.stringify({ showGridlines: this.showGridlines, showFormulas: this.showFormulas });
    }
    set_sheet_show_gridlines(sheet, show) {
      this.calls.push(['set_sheet_show_gridlines', sheet, show]);
      this.showGridlines = show;
      return true;
    }
    set_sheet_show_formulas(sheet, show) {
      this.calls.push(['set_sheet_show_formulas', sheet, show]);
      this.showFormulas = show;
      return true;
    }
    flash_fill(sheet, r1, c1, r2, c2) {
      this.calls.push(['flash_fill', sheet, r1, c1, r2, c2]);
      return JSON.stringify({
        filled: 3,
        pattern: 'extract-email-user',
        appliedRange: { startRow: r1 + 1, startCol: c1, endRow: r2, endCol: c2 },
      });
    }
    trim_whitespace(sheet, r1, c1, r2, c2) {
      this.calls.push(['trim_whitespace', sheet, r1, c1, r2, c2]);
      return JSON.stringify({ trimmedCells: 4 });
    }
    change_case(sheet, r1, c1, r2, c2, mode) {
      this.calls.push(['change_case', sheet, r1, c1, r2, c2, mode]);
      return JSON.stringify({ changedCells: 5 });
    }
    convert_text_to_numbers(sheet, r1, c1, r2, c2) {
      this.calls.push(['convert_text_to_numbers', sheet, r1, c1, r2, c2]);
      return JSON.stringify({ convertedCells: 2 });
    }
    remove_blank_rows(sheet, r1, c1, r2, c2) {
      this.calls.push(['remove_blank_rows', sheet, r1, c1, r2, c2]);
      return JSON.stringify({ removedRows: 1 });
    }
    randomize_range(sheet, r1, c1, r2, c2, seed) {
      this.calls.push(['randomize_range', sheet, r1, c1, r2, c2, seed]);
      return JSON.stringify({ shuffledRows: 6 });
    }
    inspect_cleanup_suggestions(sheet, r1, c1, r2, c2) {
      this.calls.push(['inspect_cleanup_suggestions', sheet, r1, c1, r2, c2]);
      return JSON.stringify({
        duplicateRows: 1,
        whitespaceCells: 2,
        textNumberCells: 3,
        blankRows: 1,
        inconsistentCaseCols: 1,
        scannedRows: 10,
        scannedCols: 3,
      });
    }
    column_stats(sheet, col, r1, r2) {
      this.calls.push(['column_stats', sheet, col, r1, r2]);
      return JSON.stringify({
        totalRows: 5,
        nonEmpty: 4,
        empty: 1,
        uniqueCount: 3,
        numericCount: 4,
        textCount: 0,
        boolCount: 0,
        errorCount: 0,
        sum: 100,
        average: 25,
        median: 20,
        min: 10,
        max: 50,
        topValues: [{ value: '20', count: 2, pct: 50 }],
      });
    }
    fill_down(sheet, r1, c1, r2, c2) {
      this.calls.push(['fill_down', sheet, r1, c1, r2, c2]);
      return 3;
    }
    fill_right(sheet, r1, c1, r2, c2) {
      this.calls.push(['fill_right', sheet, r1, c1, r2, c2]);
      return 2;
    }
    list_filter_views(sheet) {
      this.calls.push(['list_filter_views', sheet]);
      return JSON.stringify(this.views.map((v) => ({ ...v, active: v.id === this.activeViewId })));
    }
    save_local_filter_view(sheet, name, r1, c1, r2, c2, criteriaJson) {
      this.calls.push(['save_local_filter_view', sheet, name, r1, c1, r2, c2, criteriaJson]);
      const view = { id: 'fv-1', name, active: false, criteriaCount: 1, hiddenCount: 2 };
      this.views.push(view);
      return JSON.stringify(view);
    }
    apply_local_filter_view(sheet, viewId) {
      this.calls.push(['apply_local_filter_view', sheet, viewId]);
      this.activeViewId = viewId;
      return true;
    }
    exit_local_filter_view(sheet) {
      this.calls.push(['exit_local_filter_view', sheet]);
      this.activeViewId = null;
      return true;
    }
    delete_local_filter_view(sheet, viewId) {
      this.calls.push(['delete_local_filter_view', sheet, viewId]);
      this.views = this.views.filter((v) => v.id !== viewId);
      if (this.activeViewId === viewId) this.activeViewId = null;
      return true;
    }
  }

  const stub = new SmartWasmEngineStub('vi-VN');
  const adapter = new WasmBackendAdapter({
    wasmModule: {
      memory: EngineStub.memory,
      WorkbookEngine: Object.assign(
        function () {
          return stub;
        },
        { load_bytes: EngineStub.load_bytes },
      ),
    },
  });

  const rect = { startRow: 0, startCol: 0, endRow: 4, endCol: 1 };
  // Warm snapshot cache to verify mutations invalidate it cleanly
  const snapBefore = adapter.getCellSnapshot(0, 0, 0).displayText;
  const v0 = adapter.getContentVersion();

  assert.deepEqual(adapter.getSheetViewFlags(0), { showGridlines: true, showFormulas: false });
  assert.equal(adapter.setSheetShowGridlines(0, false), true);
  assert.equal(adapter.setSheetShowFormulas(0, true), true);
  assert.deepEqual(adapter.getSheetViewFlags(0), { showGridlines: false, showFormulas: true });
  assert.ok(adapter.getContentVersion() > v0);

  const v1 = adapter.getContentVersion();
  const ff = adapter.flashFill(0, rect);
  assert.equal(ff.filled, 3);
  assert.equal(ff.pattern, 'extract-email-user');
  assert.ok(adapter.getContentVersion() > v1);
  assert.notEqual(
    adapter.getCellSnapshot(0, 0, 0).displayText,
    snapBefore,
    'flashFill must clear cellSnapshot cache so fresh values are read',
  );

  assert.deepEqual(adapter.trimWhitespace(0, rect), { trimmedCells: 4 });
  assert.deepEqual(adapter.changeCase(0, rect, 'title'), { changedCells: 5 });
  assert.deepEqual(adapter.convertTextToNumbers(0, rect), { convertedCells: 2 });
  assert.deepEqual(adapter.removeBlankRows(0, rect), { removedRows: 1 });
  assert.deepEqual(adapter.randomizeRange(0, rect, 42), { shuffledRows: 6 });
  assert.equal(adapter.inspectCleanupSuggestions(0, rect).duplicateRows, 1);
  assert.equal(adapter.columnStats(0, 0, 0, 4).median, 20);
  assert.equal(adapter.fillDown(0, rect), 3);
  assert.equal(adapter.fillRight(0, rect), 2);

  // Filter Views lifecycle (never enters EDIT_METHODS collab broadcast; bumps contentVersion locally)
  const vBeforeFv = adapter.getContentVersion();
  const saved = adapter.saveLocalFilterView(0, 'Ưu tiên cao', rect, '[{"col":0,"op":"contains","value":"VIP"}]');
  assert.equal(saved.id, 'fv-1');
  assert.equal(adapter.applyLocalFilterView(0, 'fv-1'), true);
  assert.equal(adapter.listFilterViews(0)[0].active, true);
  assert.equal(adapter.exitLocalFilterView(0), true);
  assert.equal(adapter.listFilterViews(0)[0].active, false);
  assert.equal(adapter.deleteLocalFilterView(0, 'fv-1'), true);
  assert.equal(adapter.listFilterViews(0).length, 0);
  assert.ok(adapter.getContentVersion() > vBeforeFv);

  // Graceful fallback when running against minimal EngineStub without Phase 2 WASM exports
  const minimalAdapter = new WasmBackendAdapter({
    wasmModule: { memory: EngineStub.memory, WorkbookEngine: EngineStub },
  });
  assert.deepEqual(minimalAdapter.getSheetViewFlags(0), { showGridlines: true, showFormulas: false });
  assert.equal(minimalAdapter.setSheetShowGridlines(0, false), true);
  assert.deepEqual(minimalAdapter.getSheetViewFlags(0), { showGridlines: false, showFormulas: false });
  assert.equal(minimalAdapter.listFilterViews(0).length, 0);

  adapter.dispose();
  minimalAdapter.dispose();
});

test('Phase 2 Smart Data Features & View Menu (vi-VN & en-US): Flash Fill, Cleanup Suggestions, Case, Column Stats, Filter Views & View toggles', () => {
  const dom = installPhase2DomMock();
  try {
    // 1. vi-VN end-to-end Smart Data & View workflow on <r-spreadsheet>
    const el = dom.mountElement((elem) => {
      // Table for Flash Fill (col A full emails -> col B first example)
      elem.backend.setCellInput(0, 0, 0, 'an.nguyen@company.vn');
      elem.backend.setCellInput(0, 1, 0, 'binh.tran@company.vn');
      elem.backend.setCellInput(0, 2, 0, 'chi.le@company.vn');
      elem.backend.setCellInput(0, 0, 1, 'an.nguyen');
    });

    // 1a. Flash Fill via Ctrl+E shortcut
    el.inputController.selectCell(1, 1);
    el.inputController.handleKeyDown({ key: 'e', ctrlKey: true, preventDefault() {} });
    assert.equal(el.backend.getCellSnapshot(0, 1, 1).displayText, 'binh.tran');
    assert.equal(el.backend.getCellSnapshot(0, 2, 1).displayText, 'chi.le');

    // 1b. Cleanup Suggestions dialog: live counts + 1-click Clean + live recount
    el.backend.addSheet('Dọn dữ liệu');
    el.backend.setActiveSheetIndex(1);
    el.backend.setCellInput(1, 0, 0, 'Tên');
    el.backend.setCellInput(1, 0, 1, 'Số tiền');
    el.backend.setCellInput(1, 1, 0, '  nguyễn văn đệ  ');
    el.backend.setCellInput(1, 1, 1, "'1250");
    el.backend.setCellInput(1, 2, 0, 'TRẦN THỊ HOA');
    el.backend.setCellInput(1, 2, 1, "'2500");
    el.backend.setCellInput(1, 3, 0, '');
    el.backend.setCellInput(1, 3, 1, '');
    el.backend.setCellInput(1, 4, 0, 'TRẦN THỊ HOA');
    el.backend.setCellInput(1, 4, 1, "'2500");
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 4, endCol: 1 }, { row: 0, col: 0 });

    const beforeStats = el.backend.inspectCleanupSuggestions(1, { startRow: 0, startCol: 0, endRow: 4, endCol: 1 });
    assert.equal(beforeStats.whitespaceCells, 1);
    assert.equal(beforeStats.textNumberCells, 3);
    assert.equal(beforeStats.blankRows, 1);
    assert.equal(beforeStats.duplicateRows, 1);
    assert.ok(beforeStats.inconsistentCaseCols >= 1);

    // Open Cleanup Suggestions dialog through Data menu
    const dataMenuBtn = el.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('Dữ liệu'));
    assert.ok(dataMenuBtn, 'Data menu button must exist');
    dataMenuBtn.click();
    const cleanupItem = el.shadowRoot.querySelectorAll('.rs-menu-item').find((b) => b.textContent.includes('Làm sạch dữ liệu'));
    assert.ok(cleanupItem, 'Cleanup suggestions menu item must exist in vi-VN');
    cleanupItem.click();

    const cleanupRows = el.shadowRoot.querySelectorAll('.rs-cleanup-row');
    assert.equal(cleanupRows.length, 5, 'Cleanup suggestions dialog must display all 5 categories');
    // Click 1-click Clean for Extra Whitespace (2nd row)
    cleanupRows[1].querySelector('.rs-btn').click();
    assert.equal(el.backend.getCellSnapshot(1, 1, 0).displayText, 'nguyễn văn đệ');
    // Click 1-click Clean for Text as Numbers (3rd row)
    el.shadowRoot.querySelectorAll('.rs-cleanup-row')[2].querySelector('.rs-btn').click();
    assert.equal(el.backend.getCellSnapshot(1, 1, 1).valueKind, 'number');
    assert.equal(el.backend.getCellSnapshot(1, 1, 1).rawValue, 1250);
    // Click 1-click Clean for Blank Rows (4th row)
    el.shadowRoot.querySelectorAll('.rs-cleanup-row')[3].querySelector('.rs-btn').click();
    assert.equal(el.backend.getCellSnapshot(1, 3, 0).displayText, 'TRẦN THỊ HOA');
    // Close dialog
    el.shadowRoot.querySelector('.rs-dialog-foot')?.querySelector('.rs-btn')?.click();

    // 1c. Vietnamese Change Case (upper, lower, title, sentence) & Randomize Range (deterministic)
    const caseRes = el.backend.changeCase(1, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, 'title');
    assert.equal(caseRes.changedCells, 1);
    assert.equal(el.backend.getCellSnapshot(1, 1, 0).displayText, 'Nguyễn Văn Đệ');
    el.backend.changeCase(1, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, 'upper');
    assert.equal(el.backend.getCellSnapshot(1, 1, 0).displayText, 'NGUYỄN VĂN ĐỆ');
    el.backend.changeCase(1, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, 'sentence');
    assert.equal(el.backend.getCellSnapshot(1, 1, 0).displayText, 'Nguyễn văn đệ');

    const randRes = el.backend.randomizeRange(1, { startRow: 1, startCol: 0, endRow: 3, endCol: 1 }, 12345);
    assert.equal(randRes.shuffledRows, 3);

    // 1d. Column Stats dialog: KPI grid + Top 10 horizontal frequency bar chart
    el.inputController.selectRange({ startRow: 0, startCol: 1, endRow: 3, endCol: 1 }, { row: 0, col: 1 });
    dataMenuBtn.click();
    const colStatsItem = el.shadowRoot.querySelectorAll('.rs-menu-item').find((b) => b.textContent.includes('Thống kê cột'));
    assert.ok(colStatsItem, 'Column stats menu item must exist in vi-VN');
    colStatsItem.click();
    const statCards = el.shadowRoot.querySelectorAll('.rs-stats-card');
    assert.equal(statCards.length, 9, 'numeric column stats must display all 9 KPI cards (4 count + 5 numeric)');
    const statBars = el.shadowRoot.querySelectorAll('.rs-stats-bar-row');
    assert.ok(statBars.length >= 2, 'Column stats must render proportional horizontal frequency bars');
    el.shadowRoot.querySelector('.rs-dialog-foot')?.querySelector('.rs-btn')?.click();

    // 1e. Filter Views dialog + local active top indicator bar + 1-click Exit view (including Rust-ABI blank/notBlank!)
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 3, endCol: 1 }, { row: 0, col: 0 });
    dataMenuBtn.click();
    const fvItem = el.shadowRoot.querySelectorAll('.rs-menu-item').find((b) => b.textContent.includes('Chế độ xem bộ lọc'));
    assert.ok(fvItem, 'Filter views menu item must exist in vi-VN');
    fvItem.click();

    const fvInputs = el.shadowRoot.querySelectorAll('.rs-fv-create-box')[0].querySelectorAll('input');
    fvInputs[0].value = 'Chỉ Trần Thị Hoa';
    fvInputs[1].value = 'TRẦN THỊ HOA';
    const saveApplyBtn = el.shadowRoot.querySelectorAll('.rs-fv-create-box')[0].querySelectorAll('button')[0];
    saveApplyBtn.click();

    const fvBar = el.shadowRoot.querySelector('.rs-filter-view-bar');
    assert.equal(fvBar.hidden, false, 'Active local Filter View must show top indicator bar');
    assert.ok(fvBar.textContent.includes('Chỉ Trần Thị Hoa'));
    assert.equal(el.backend.listFilterViews(1).length, 1);
    assert.equal(el.backend.listFilterViews(1)[0].active, true);
    assert.equal(el.backend.listFilterViews(1)[0].hiddenCount, 1);

    // Close dialog, then click 1-click Exit button on top indicator bar
    el.shadowRoot.querySelector('.rs-dialog-foot')?.querySelector('.rs-btn')?.click();
    fvBar.querySelector('.rs-filter-view-exit').click();
    assert.equal(fvBar.hidden, true, 'Exit view button must deactivate Filter View and hide indicator bar');
    assert.equal(el.backend.listFilterViews(1)[0].active, false);

    // Verify Rust-ABI blank & notBlank criteria parity on StandaloneLightBackend
    el.backend.setCellInput(1, 4, 0, '');
    const blankView = el.backend.saveLocalFilterView(
      1,
      'Chỉ dòng trống',
      { startRow: 0, startCol: 0, endRow: 4, endCol: 1 },
      JSON.stringify([{ col: 0, values: [], includeBlanks: true }]),
    );
    assert.equal(blankView.hiddenCount, 3, 'blank-only filter hides the 3 non-empty rows');
    const nonBlankView = el.backend.saveLocalFilterView(
      1,
      'Không trống',
      { startRow: 0, startCol: 0, endRow: 4, endCol: 1 },
      JSON.stringify([{ col: 0, op: 'notEqual', value: '' }]),
    );
    assert.equal(nonBlankView.hiddenCount, 1, 'notBlank filter hides only the 1 blank row');

    // 1f. View menu toggles (Focus crosshair, Gridlines, Show formulas) with aria-checked
    const viewMenuBtn = el.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('Hiển thị'));
    assert.ok(viewMenuBtn, 'View menu button must exist in vi-VN');
    viewMenuBtn.click();
    const viewItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    assert.equal(viewItems.length, 3);
    assert.equal(viewItems[0].getAttribute('role'), 'menuitemcheckbox');
    assert.equal(viewItems[0].getAttribute('aria-checked'), 'false');
    viewItems[0].click();
    assert.equal(el.focusCrosshair, true, 'clicking Focus crosshair menu item toggles crosshair on');

    viewMenuBtn.click();
    const viewItems2 = el.shadowRoot.querySelectorAll('.rs-menu-item');
    assert.equal(viewItems2[0].getAttribute('aria-checked'), 'true');
    assert.equal(viewItems2[1].getAttribute('aria-checked'), 'true'); // Gridlines default on
    viewItems2[1].click();
    assert.equal(el.backend.getSheetViewFlags(1).showGridlines, false);

    el.disconnectedCallback();

    // 2. en-US copy verification for Data & View menus
    const elEn = dom.mountElement((elem) => {
      elem.setAttribute('locale', 'en-US');
      elem.backend.setLocale('en-US');
    });
    const enDataBtn = elEn.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('Data'));
    const enViewBtn = elEn.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('View'));
    assert.ok(enDataBtn && enViewBtn, 'en-US Data and View menu buttons must exist');
    enDataBtn.click();
    const enDataLabels = elEn.shadowRoot.querySelectorAll('.rs-menu-item').map((b) => b.textContent);
    for (const expected of [
      'Flash Fill',
      'Data Cleanup…',
      'Trim whitespace',
      'Convert text to numbers',
      'Change case…',
      'Remove blank rows',
      'Column stats…',
      'Randomize range',
      'Filter views…',
    ]) {
      assert.ok(
        enDataLabels.some((lbl) => lbl.includes(expected)),
        `en-US Data menu missing "${expected}" (got: ${enDataLabels.join(', ')})`,
      );
    }
    enViewBtn.click();
    const enViewLabels = elEn.shadowRoot.querySelectorAll('.rs-menu-item').map((b) => b.textContent);
    assert.ok(enViewLabels.some((l) => l.includes('Focus crosshair')));
    assert.ok(enViewLabels.some((l) => l.includes('Gridlines')));
    assert.ok(enViewLabels.some((l) => l.includes('Show formulas')));
    elEn.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Phase 3 Frontend Fixes: inline autocomplete Tab/Arrow, cross-sheet Point Mode, floating refs overlay, stale assist clear, readOnly unlocks & F4 guard', () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => {
      elem.backend.setCellInput(0, 0, 0, '10');
      elem.backend.setCellInput(0, 1, 0, '20');
      elem.backend.setCellInput(0, 2, 0, '=SUM(A1:A2)');
      elem.backend.addSheet('Kho hàng');
      elem.backend.setCellInput(1, 0, 0, '500');
      elem.backend.setActiveSheetIndex(0);
    });

    // 1. Floating `.rs-formula-refs-bar` lives inside `.rs-formula-bar` (never pushes `.rs-workspace`)
    const formulaBar = el.shadowRoot.querySelector('.rs-formula-bar');
    const refsBar = el.shadowRoot.querySelector('.rs-formula-refs-bar');
    assert.equal(refsBar.parentElement, formulaBar, '.rs-formula-refs-bar must be anchored inside .rs-formula-bar as an overlay');
    const css = buildSpreadsheetShadowCss();
    assert.match(css, /\.rs-formula-refs-bar\s*\{[^}]*position:\s*absolute/s);
    assert.match(css, /\.rs-tabs-strip\s*\{[^}]*min-width:\s*160px/s);
    assert.match(css, /\.rs-status-right\s*\{[^}]*flex:\s*0 1 auto;[^}]*min-width:\s*0/s);
    assert.match(css, /\.rs-menu-popup\s*\{[^}]*max-height:/s);

    // 2. Inline cell editor intercepts ArrowDown + Tab for formula autocomplete
    el.inputController.selectCell(0, 1);
    el.inputController.startEdit({ initialText: '=REG', byTyping: false });
    const acBox = el.shadowRoot.querySelector('.rs-autocomplete');
    assert.equal(acBox.hidden, false, 'inline =REG must open autocomplete popup');
    const acItems = acBox.querySelectorAll('.rs-ac-item');
    assert.ok(acItems.length >= 2);
    assert.equal(acItems[0].getAttribute('aria-selected'), 'true');
    const secondFn = queryFormulaAutocomplete('REG', 'vi-VN')[1].name;
    assert.ok(acItems[1].textContent.startsWith(secondFn), `expected ${secondFn} in autocomplete item: ${acItems[1].textContent}`);

    assert.equal(el.inputController.handleKeyDown({ key: 'ArrowDown', preventDefault() {} }), true);
    assert.equal(acItems[1].getAttribute('aria-selected'), 'true', 'ArrowDown must advance inline autocomplete selection');
    assert.equal(el.inputController.handleKeyDown({ key: 'Tab', preventDefault() {} }), true);
    assert.equal(el.inputController.isEditing, true, 'Tab accepting autocomplete must stay in edit mode');
    assert.equal(el.cellMirrorElement.value, `=${secondFn}(`, 'Tab must insert chosen function into inline mirror');
    assert.equal(el.shadowRoot.querySelector('.rs-formula-input').value, `=${secondFn}(`);
    el.inputController.cancelEdit();

    // 3. Cross-sheet Point Mode via sheet tab click AND Ctrl+PageDown + return to origin sheet on commit/cancel
    el.inputController.selectCell(0, 2);
    el.inputController.startEdit({ initialText: '=SUM(', byTyping: false });
    const tabs = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.equal(tabs.length, 2);
    tabs[1].click();
    assert.equal(el.backend.getActiveSheetIndex(), 1, 'clicking sheet tab in Point Mode must switch viewed sheet');
    assert.equal(el.inputController.isEditing, true, 'Point Mode sheet switch must NOT commit/exit edit mode');
    assert.equal(el.inputController.currentEditSheetIndex, 0, 'origin editSheetIdx must remain pinned to Sheet 0');
    assert.equal(el.cellMirrorElement.style.pointerEvents, 'none', 'mirror on origin sheet must not block target sheet clicks');

    // Click cell A1 (x=60, y=40) on Sheet 1 -> inserts `'Kho hàng'!A1`
    el.inputController.handlePointerDown({ offsetX: 60, offsetY: 40, button: 0 });
    el.inputController.handlePointerUp();
    assert.equal(el.cellMirrorElement.value, "=SUM('Kho hàng'!A1");
    // `.rs-param-hint` must offset below visible `.rs-formula-refs-bar`
    assert.equal(refsBar.hidden, false);
    const paramHint = el.shadowRoot.querySelector('.rs-param-hint');
    assert.equal(paramHint.hidden, false);
    assert.equal(paramHint.style.top, '', 'the style sheet places the hint, below the formula bar');
    assert.match(css, /\.rs-param-hint\s*\{[^}]*top:\s*calc\(100% \+ 4px\)/s);

    // Close ')' and commit with Enter -> writes formula onto Sheet 0 and switches back to Sheet 0!
    el.cellMirrorElement.value = "=SUM('Kho hàng'!A1)";
    el.inputController.handleKeyDown({ key: 'Enter', preventDefault() {} });
    assert.equal(el.inputController.isEditing, false);
    assert.equal(el.backend.getActiveSheetIndex(), 0, 'commit must return to origin editSheetIdx');
    assert.equal(el.backend.getCellSnapshot(0, 0, 2).formula, "=SUM('Kho hàng'!A1)");

    // Also test Ctrl+PageDown in Point Mode + Escape cancel returns to origin sheet
    el.inputController.selectCell(1, 2);
    el.inputController.startEdit({ initialText: '=SUM(', byTyping: false });
    assert.equal(el.inputController.handleKeyDown({ key: 'PageDown', ctrlKey: true, preventDefault() {}, stopPropagation() {} }), true);
    assert.equal(el.backend.getActiveSheetIndex(), 1);
    assert.equal(el.inputController.isEditing, true);
    el.inputController.handleKeyDown({ key: 'Escape', preventDefault() {} });
    assert.equal(el.inputController.isEditing, false);
    assert.equal(el.backend.getActiveSheetIndex(), 0, 'Escape cancel must return to origin editSheetIdx');

    // 4. Stale formula assist clears when moving away from Formula Bar click without editing
    el.inputController.selectCell(2, 0); // C1 = =SUM(A1:A2)
    const formulaInput = el.shadowRoot.querySelector('.rs-formula-input');
    formulaInput.click();
    assert.equal(refsBar.hidden, false, 'clicking Formula Bar on formula cell shows ref chips');
    el.inputController.selectCell(4, 4); // move to empty E5
    assert.equal(refsBar.hidden, true, 'moving selection must clear stale .rs-formula-refs-bar');
    assert.equal(paramHint.hidden, true, 'moving selection must clear stale .rs-param-hint');

    // 5. Status Bar skips getSelectionAggregates on 1x1 single-cell selections
    let aggCalls = 0;
    const origAgg = el.backend.getSelectionAggregates.bind(el.backend);
    el.backend.getSelectionAggregates = (s, ranges) => {
      aggCalls++;
      return origAgg(s, ranges);
    };
    el.inputController.selectCell(0, 0);
    assert.equal(aggCalls, 0, '1x1 single-cell selection must NOT call getSelectionAggregates');
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, { row: 0, col: 0 });
    assert.equal(aggCalls, 1, 'multi-cell selection calls getSelectionAggregates');

    // 6. Toolbar menu Escape returns focus cleanly to mirrorEl (not toolbar button)
    const viewMenuBtn = el.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('Hiển thị'));
    viewMenuBtn.click();
    const openMenu = el.shadowRoot.querySelector('.rs-menu-popup');
    assert.ok(openMenu, 'toolbar dropdown must carry .rs-menu-popup class');
    assert.ok(openMenu.style.maxHeight.endsWith('px'), 'toolbar dropdown must compute viewport-safe maxHeight');
    openMenu.dispatchEvent({ type: 'keydown', key: 'Escape', bubbles: true });
    assert.equal(dom.getActiveFocus(), el.cellMirrorElement, 'Escape on toolbar menu must return focus to mirrorEl');

    // 7. readOnly unlocks Column Stats, Filter Views, View toggles & Ctrl+`, while guarding F4 in Formula Bar
    // Also verify local view toggles do NOT fire onEdit!
    let editEvents = 0;
    const unsubEdit = el.backend.subscribeEdits(() => {
      editEvents++;
    });
    el.backend.setSheetShowGridlines(0, false);
    el.backend.setSheetShowFormulas(0, true);
    assert.equal(editEvents, 0, 'local view flags must not fire subscribeEdits / collab broadcast');
    el.backend.setSheetShowGridlines(0, true);
    el.backend.setSheetShowFormulas(0, false);
    unsubEdit();

    el.setAttribute('readonly', '');
    assert.equal(el.controller.readOnly, true, 'readonly attribute must engage readOnly controller state');
    const dataMenuBtn = el.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('Dữ liệu'));
    assert.equal(dataMenuBtn.disabled, false, 'Data menu must remain enabled in readOnly for local tools');
    dataMenuBtn.click();
    const roDataLabels = el.shadowRoot.querySelectorAll('.rs-menu-item').map((b) => b.textContent);
    assert.ok(roDataLabels.some((l) => l.includes('Thống kê cột')), 'Column stats available in readOnly');
    assert.ok(roDataLabels.some((l) => l.includes('Chế độ xem bộ lọc')), 'Filter views available in readOnly');
    assert.equal(roDataLabels.some((l) => l.includes('Xác thực dữ liệu')), false, 'Data validation hidden in readOnly');
    assert.equal(roDataLabels.some((l) => l.includes('Điền nhanh')), false, 'Flash Fill hidden in readOnly');
    el.shadowRoot.querySelector('.rs-menu-popup').dispatchEvent({ type: 'keydown', key: 'Escape', bubbles: true });

    // Ctrl+` toggles Show Formulas in readOnly mode
    assert.equal(el.backend.getSheetViewFlags(0).showFormulas, false);
    el.inputController.handleKeyDown({ key: '`', ctrlKey: true, preventDefault() {} });
    assert.equal(el.backend.getSheetViewFlags(0).showFormulas, true, 'Ctrl+` must toggle Show Formulas in readOnly');

    // F4 inside Formula Bar must NOT mutate formulaInput.value in readOnly mode
    el.inputController.selectCell(2, 0);
    formulaInput.value = '=SUM(A1:A2)';
    formulaInput.setSelectionRange(5, 10);
    formulaInput.dispatchEvent({ type: 'keydown', key: 'F4', bubbles: true });
    assert.equal(formulaInput.value, '=SUM(A1:A2)', 'F4 must be blocked in readOnly mode');

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Phase 3 Canvas & Smart Data Fixes: DV chip narrow/error fallback & batching, Ctrl+Space clamp, LightBackend parity, checkbox drag-select & UX polish', () => {
  // 1. DV Colored Chips: narrow fallback, error guard, batched 0-clip fast path & scroll cache preservation
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const dvRule = {
    ranges: [{ startRow: 0, startCol: 0, endRow: 5, endCol: 1 }],
    kind: 'list',
    operator: 'between',
    formula1: '"Hoàn thành,Đang làm,#N/A"',
    formula2: '',
    allowBlank: true,
    dropdown: true,
    alert: 'stop',
    showInput: false,
    inputTitle: '',
    inputMessage: '',
    showError: true,
    errorTitle: '',
    errorMessage: '',
  };
  let listDvCalls = 0;
  backend.listDataValidations = () => {
    listDvCalls++;
    return [dvRule];
  };
  backend.setCellInput(0, 0, 0, 'Hoàn thành');
  backend.setCellInput(0, 1, 0, 'Đang làm');
  backend.setCellInput(0, 2, 0, '=1/0'); // evaluates to #DIV/0!
  backend.setCellInput(0, 0, 1, 'Hoàn thành');
  backend.setColWidth(0, 1, 18); // narrow col -> availW <= 12 -> must fall back to text, never blank!

  const { canvas, ops } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend, themeMode: 'light', reducedMotion: true });
  renderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);

  // Error cell #DIV/0! must NOT be wrapped in a DV chip
  const errChipColor = resolveDvChipColors('#DIV/0!', 'light');
  assert.equal(
    ops.some((o) => o.op === 'fill' && o.fillStyle === errChipColor.bg),
    false,
    // hygiene-ignore: HYG-COPY-EXCLAMATION -- mã lỗi công thức chuẩn Excel #DIV/0!
    'formula error #DIV/0! must not render as a DV colored chip',
  );
  assert.ok(
    ops.some((o) => o.op === 'fillText' && o.text === '#DIV/0!'),
    // hygiene-ignore: HYG-COPY-EXCLAMATION -- mã lỗi công thức chuẩn Excel #DIV/0!
    'formula error #DIV/0! must still render plain error text',
  );
  // Narrow col 1 (18px) must fall back to clipped text (at least 2 fillText calls for "Hoàn thành" / ellipsized)
  const col1TextOps = ops.filter((o) => o.op === 'fillText' && o.x >= 44 + 100);
  assert.ok(col1TextOps.length >= 1, 'narrow DV column must fall through to paintClippedCellText instead of blank');

  // Batched DV chip fast path: 20 normal-width DV chips in col 0 emit 0 per-chip clip() calls!
  const batchBackend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const batchRule = {
    ...dvRule,
    ranges: [{ startRow: 0, startCol: 0, endRow: 19, endCol: 0 }],
  };
  batchBackend.listDataValidations = () => [batchRule];
  for (let r = 0; r < 20; r++) {
    batchBackend.setCellInput(0, r, 0, r % 2 === 0 ? 'Hoàn thành' : 'Đang làm');
  }
  const batchRec = createRecordingCanvas();
  const batchCtx = batchRec.canvas.getContext('2d');
  let fontSets = 0;
  let curFont = batchCtx.font;
  Object.defineProperty(batchCtx, 'font', {
    configurable: true,
    get: () => curFont,
    set: (v) => {
      fontSets++;
      curFont = v;
    },
  });
  const batchRenderer = new CanvasViewportRenderer({
    canvas: batchRec.canvas,
    backend: batchBackend,
    themeMode: 'light',
    reducedMotion: true,
  });
  batchRenderer.setViewport({ viewportWidth: 640, viewportHeight: 700, dpr: 1 }, true);
  const clipCount = batchRec.ops.filter((o) => o.op === 'clip').length;
  assert.ok(clipCount <= 6, `20 batched DV chips must skip per-chip clip(), got clipCount=${clipCount}`);
  assert.ok(fontSets <= 6, `20 batched DV chips must preserve state.lastFont, got fontSets=${fontSets}`);
  batchRenderer.dispose();

  // Scroll must NOT clear listDvCache
  const dvCallsBeforeScroll = listDvCalls;
  renderer.setViewport({ scrollY: 30 }, true);
  renderer.setViewport({ scrollY: 60 }, true);
  assert.equal(listDvCalls, dvCallsBeforeScroll, 'scrolling must reuse listDvCache keyed by contentVersion|sheetIdx');

  // WASM memory.grow() detachment safety: prefetch listDataValidations/getSheetViewFlags/getSheetMetrics BEFORE renderViewportFrame()
  const orderBackend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  orderBackend.setCellInput(0, 0, 0, 'Hoàn thành');
  const callOrder = [];
  const origRender = orderBackend.renderViewportFrame.bind(orderBackend);
  const origFlags = orderBackend.getSheetViewFlags.bind(orderBackend);
  orderBackend.getSheetViewFlags = (s) => {
    callOrder.push('getSheetViewFlags');
    return origFlags(s);
  };
  orderBackend.listDataValidations = () => {
    callOrder.push('listDataValidations');
    return [dvRule];
  };
  orderBackend.renderViewportFrame = (...args) => {
    callOrder.push('renderViewportFrame');
    return origRender(...args);
  };
  const orderRenderer = new CanvasViewportRenderer({
    canvas: createRecordingCanvas().canvas,
    backend: orderBackend,
    reducedMotion: true,
  });
  orderRenderer.setViewport({ viewportWidth: 400, viewportHeight: 300, dpr: 1 }, true);
  const renderIdx = callOrder.indexOf('renderViewportFrame');
  assert.ok(renderIdx > 0, 'renderViewportFrame must be preceded by metadata prefetch');
  assert.ok(
    callOrder.indexOf('listDataValidations') < renderIdx &&
      callOrder.indexOf('getSheetViewFlags') < renderIdx,
    `listDataValidations & getSheetViewFlags must run BEFORE renderViewportFrame to prevent WASM memory.grow() detachment: ${callOrder.join(',')}`,
  );
  assert.equal(
    callOrder.slice(renderIdx + 1).includes('listDataValidations'),
    false,
    'no listDataValidations FFI call after renderViewportFrame while zero-copy frame is live',
  );
  orderRenderer.dispose();

  // Show Formulas error ink guard in StandaloneLightBackend: #DIV/0! formula shows normal ink (not red) when showFormulas=true
  backend.setSheetShowFormulas(0, true);
  const sfFrame = decodeRsf1Frame(backend.renderViewportFrame(0, 0, 0, 640, 400, 1));
  let formulaCellFg = 0;
  for (let i = 0; i < sfFrame.header.cellCount; i++) {
    const c = sfFrame.getCell(i);
    if (c.text === '=1/0') {
      formulaCellFg = c.fgArgb >>> 0;
      break;
    }
  }
  assert.notEqual(
    formulaCellFg,
    cssColorToArgb(LIGHT_CANVAS_TOKENS.error) >>> 0,
    'Show Formulas mode must not paint raw formula text in red error ink',
  );
  backend.setSheetShowFormulas(0, false);

  // 2. Checkbox drag-select vs single click (<4px travel)
  const cbBackend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  cbBackend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 3, endCol: 0 }, { checkbox: true });
  cbBackend.setCellInput(0, 0, 0, 'FALSE');
  cbBackend.setCellInput(0, 1, 0, 'FALSE');
  cbBackend.setCellInput(0, 2, 0, 'FALSE');
  const cbRenderer = new CanvasViewportRenderer({
    canvas: createRecordingCanvas().canvas,
    backend: cbBackend,
    reducedMotion: true,
  });
  cbRenderer.setViewport({ viewportWidth: 640, viewportHeight: 400, dpr: 1 }, true);
  const cbInput = new SpreadsheetInputController({
    backend: cbBackend,
    renderer: cbRenderer,
    textarea: createMockTextarea(),
  });
  // Drag across checkboxes A1 -> A3 (center of A1 is x=44+50=94, y=28+15=43; center of A3 is x=94, y=28+75=103)
  cbInput.handlePointerDown({ offsetX: 94, offsetY: 43, button: 0 });
  cbInput.handlePointerMove({ offsetX: 94, offsetY: 103, buttons: 1 });
  cbInput.handlePointerUp();
  assert.equal(cbBackend.getCellSnapshot(0, 0, 0).rawValue, false, 'drag-selecting from checkbox center must NOT toggle it');
  assert.deepEqual(cbInput.currentPrimaryRange, { startRow: 0, startCol: 0, endRow: 2, endCol: 0 });
  // Plain click (<4px travel) on A1 toggles cleanly on pointerup
  cbInput.handlePointerDown({ offsetX: 94, offsetY: 43, button: 0 });
  cbInput.handlePointerMove({ offsetX: 95, offsetY: 44, buttons: 1 });
  cbInput.handlePointerUp();
  assert.equal(cbBackend.getCellSnapshot(0, 0, 0).rawValue, true, 'plain click (<4px travel) must toggle checkbox on pointerup');

  // 3. Ctrl+Space unclamped range safety + LightBackend parity (styles, formula shift, sparse aggregates, Flash Fill sparser col, live filter view recompute)
  const light = new StandaloneLightBackend({ localeId: 'vi-VN' });
  light.setCellInput(0, 0, 0, '10');
  light.setCellInput(0, 1, 0, '20');
  light.setCellInput(0, 2, 0, '');
  light.setCellInput(0, 3, 0, '30');
  light.setCellInput(0, 3, 1, '=A4*2');
  light.setRangeStyle(0, { startRow: 3, startCol: 0, endRow: 3, endCol: 1 }, { bold: true, bgColor: '#FEF3C7' });

  // Remove blank row 2 -> row 3 moves to row 2 with style preserved & formula shifted (=A4*2 -> =A3*2)
  const rem = light.removeBlankRows(0, { startRow: 0, startCol: 0, endRow: 1048575, endCol: 1 });
  assert.equal(rem.removedRows, 1);
  assert.equal(light.getCellSnapshot(0, 2, 0).style.bold, true, 'removeBlankRows must preserve cell style');
  assert.equal(light.getCellSnapshot(0, 2, 0).style.bgColor, '#FEF3C7');
  assert.equal(light.getCellSnapshot(0, 2, 1).formula, '=A3*2', 'removeBlankRows must shift relative formulas');

  // Randomize range on full column (Ctrl+Space) clamps to used bounds & preserves styles + shifts formulas
  const rand = light.randomizeRange(0, { startRow: 0, startCol: 0, endRow: 1048575, endCol: 1 }, 99);
  assert.equal(rand.shuffledRows, 3, 'randomizeRange on full col must clamp to 3 used rows, never scatter into 1M rows');
  const boldRows = [0, 1, 2].filter((r) => light.getCellSnapshot(0, r, 0).style.bold);
  assert.equal(boldRows.length, 1, 'randomizeRange must preserve bold style on the moved row');
  const movedRow = boldRows[0];
  assert.equal(light.getCellSnapshot(0, movedRow, 1).formula, `=A${movedRow + 1}*2`, 'randomizeRange must shift formulas to their new row');

  // Fill Down on Ctrl+Space clamps to used rows
  const filledDown = light.fillDown(0, { startRow: 0, startCol: 0, endRow: 1048575, endCol: 0 });
  assert.equal(filledDown, 2, 'fillDown on Ctrl+Space must clamp to used rows');

  // Flash Fill multi-column selection (A1:B3) detects sparser column B as target!
  const ffLight = new StandaloneLightBackend({ localeId: 'vi-VN' });
  ffLight.setCellInput(0, 0, 0, 'Nguyễn An');
  ffLight.setCellInput(0, 1, 0, 'Trần Bình');
  ffLight.setCellInput(0, 2, 0, 'Lê Chi');
  ffLight.setCellInput(0, 0, 1, 'An');
  const ffRes = ffLight.flashFill(0, { startRow: 0, startCol: 0, endRow: 1048575, endCol: 1 });
  assert.equal(ffRes.filled, 2, 'multi-col Flash Fill must detect sparser col B and clamp 1M rows');
  assert.equal(ffLight.getCellSnapshot(0, 1, 1).displayText, 'Bình');
  assert.equal(ffLight.getCellSnapshot(0, 2, 1).displayText, 'Chi');

  // Flash Fill overwrite mode on populated column ("0001") + interior slice ("SO26113000375" -> "261130") + date reformat
  const ffOverwrite = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const ovRows = [
    ['2026-11-30', 'SO26113000375', '261130'],
    ['2026-11-25', 'SO26112500489', '261125'],
    ['2026-11-27', 'SO26112700159', '261127'],
    ['2026-11-16', 'SO26111600183', "'0001"],
    ['2026-11-30', 'SO26113000297', "'0001"],
    ['2026-11-19', 'SO26111900773', "'0001"],
  ];
  ovRows.forEach(([dt, so, tgt], r) => {
    ffOverwrite.setCellInput(0, r, 0, dt);
    ffOverwrite.setCellInput(0, r, 1, so);
    ffOverwrite.setCellInput(0, r, 2, tgt);
  });
  const ovRes = ffOverwrite.flashFill(0, { startRow: 0, startCol: 2, endRow: 4, endCol: 2 });
  assert.equal(ovRes.filled, 2, 'fallbackFlashFill must overwrite H5:H6 inside selection and stop at endRow=4');
  assert.equal(ffOverwrite.getCellSnapshot(0, 3, 2).displayText, '261116');
  assert.equal(ffOverwrite.getCellSnapshot(0, 4, 2).displayText, '261130');
  assert.equal(ffOverwrite.getCellSnapshot(0, 5, 2).displayText, '0001', 'row outside selection must remain untouched');

  // Sparse getSelectionAggregates on far-tail 2-cell sheet completes instantaneously
  const sparseLight = new StandaloneLightBackend({ localeId: 'vi-VN' });
  sparseLight.setCellInput(0, 0, 0, '10');
  sparseLight.setCellInput(0, 5000, 50, '90');
  const t0 = performance.now();
  const sparseAgg = sparseLight.getSelectionAggregates(0, [
    { startRow: 0, startCol: 0, endRow: 1048575, endCol: 16383 },
  ]);
  const elapsedMs = performance.now() - t0;
  assert.equal(sparseAgg.count, 2);
  assert.equal(sparseAgg.sum, 100);
  assert.ok(elapsedMs < 25, `sparse aggregates must be instant, took ${elapsedMs.toFixed(2)}ms`);

  // StandaloneLightBackend active local filter view recomputes hiddenRows after setCellInput
  const fvLight = new StandaloneLightBackend({ localeId: 'vi-VN' });
  fvLight.setCellInput(0, 0, 0, 'Trạng thái');
  fvLight.setCellInput(0, 1, 0, 'Mở');
  fvLight.setCellInput(0, 2, 0, 'Đóng');
  const fv = fvLight.saveLocalFilterView(
    0,
    'Chỉ Mở',
    { startRow: 0, startCol: 0, endRow: 2, endCol: 0 },
    JSON.stringify([{ col: 0, op: 'equal', value: 'Mở' }]),
  );
  fvLight.applyLocalFilterView(0, fv.id);
  assert.equal(fvLight.isRowHidden(0, 2), true);
  fvLight.setCellInput(0, 2, 0, 'Mở');
  assert.equal(fvLight.isRowHidden(0, 2), false, 'editing a cell under an active Filter View must recompute hiddenRows');

  // 4. UX Polish: Cleanup inconsistent case targets ONLY flagged cols & skips styled header; Column Stats 3x3 + formatted numeric bars; Flash Fill toast never leaks raw DSL
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => {
      elem.backend.setCellInput(0, 0, 0, 'TÊN SP');
      elem.backend.setCellInput(0, 0, 1, 'MÃ SKU');
      elem.backend.setCellInput(0, 0, 2, 'GIÁ');
      elem.backend.setRangeStyle(0, { startRow: 0, startCol: 0, endRow: 0, endCol: 2 }, { bold: true, bgColor: '#EFECE6' });
      elem.backend.setCellInput(0, 1, 0, 'áo thun');
      elem.backend.setCellInput(0, 1, 1, 'SKU-01');
      elem.backend.setCellInput(0, 1, 2, '1200000');
      elem.backend.setCellInput(0, 2, 0, 'QUẦN JEAN');
      elem.backend.setCellInput(0, 2, 1, 'SKU-02');
      elem.backend.setCellInput(0, 2, 2, '1200000');
    });

    const cleanRange = { startRow: 0, startCol: 0, endRow: 2, endCol: 2 };
    const sugg = el.backend.inspectCleanupSuggestions(0, cleanRange);
    assert.deepEqual(sugg.inconsistentCaseColIndices, [0], 'only col 0 should be flagged (not SKU codes)');

    el.inputController.selectRange(cleanRange, { row: 0, col: 0 });
    const dataBtn = el.shadowRoot.querySelectorAll('.rs-menu-btn').find((b) => b.textContent.includes('Dữ liệu'));
    dataBtn.click();
    el.shadowRoot.querySelectorAll('.rs-menu-item').find((b) => b.textContent.includes('Làm sạch dữ liệu')).click();
    const caseRow = el.shadowRoot.querySelectorAll('.rs-cleanup-row')[4];
    assert.equal(caseRow.querySelector('.rs-cleanup-count').textContent, '1 cột', 'case badge must include unit label');
    caseRow.querySelector('.rs-btn').click();
    assert.equal(el.backend.getCellSnapshot(0, 0, 0).displayText, 'TÊN SP', 'styled header must be preserved');
    assert.equal(el.backend.getCellSnapshot(0, 1, 1).displayText, 'SKU-01', 'clean code column must remain untouched');
    assert.equal(el.backend.getCellSnapshot(0, 1, 0).displayText, 'Áo Thun');
    assert.equal(el.backend.getCellSnapshot(0, 2, 0).displayText, 'Quần Jean');
    el.shadowRoot.querySelector('.rs-dialog-foot')?.querySelector('.rs-btn')?.click();

    // Column Stats balanced 3x3 KPI grid + locale-formatted numeric bar labels
    el.inputController.selectRange({ startRow: 0, startCol: 2, endRow: 2, endCol: 2 }, { row: 0, col: 2 });
    dataBtn.click();
    el.shadowRoot.querySelectorAll('.rs-menu-item').find((b) => b.textContent.includes('Thống kê cột')).click();
    assert.ok(
      el.shadowRoot.querySelector('.rs-stats-grid').className.includes('rs-stats-grid-3col'),
      'numeric Column Stats must use balanced 3x3 grid with zero orphan 9th card',
    );
    assert.equal(
      el.shadowRoot.querySelector('.rs-stats-bar-label').textContent,
      '1.200.000',
      'numeric Top-10 bar label must match locale formatting of KPI cards',
    );
    el.shadowRoot.querySelector('.rs-dialog-foot')?.querySelector('.rs-btn')?.click();

    // Flash Fill toast never leaks raw Rust DSL
    el.backend.flashFill = () => ({ filled: 4, pattern: "token(col 1, ' ', -1)", appliedRange: null });
    el.inputController.handleKeyDown({ key: 'e', ctrlKey: true, preventDefault() {} });
    const notice = el.shadowRoot.querySelector('.rs-notice').textContent;
    assert.equal(notice.includes('token('), false, `Flash Fill toast must never leak raw DSL: ${notice}`);
    assert.ok(notice.includes('tách từ'), `Flash Fill toast should localize pattern cleanly: ${notice}`);

    // It says which filled cells to check and how many rows were left.
    const applied = { startRow: 1, startCol: 1, endRow: 8, endCol: 1 };
    el.backend.flashFill = () => ({ filled: 7, pattern: 'conditional', appliedRange: applied, skipped: 1, uncertain: 2, checkRow: 4 });
    el.inputController.handleKeyDown({ key: 'e', ctrlKey: true, preventDefault() {} });
    const doubts = el.shadowRoot.querySelector('.rs-notice').textContent;
    assert.match(doubts, /7 ô \(theo điều kiện\)\. 2 ô chưa chắc, bắt đầu từ B5: .* Bỏ qua 1 dòng/);
    el.backend.flashFill = () => ({
      filled: 7,
      pattern: 'split',
      appliedRange: applied,
      skipped: 0,
      uncertain: 3,
      uncertainRows: [2, 4, 7],
      checkRow: 2,
    });
    el.inputController.handleKeyDown({ key: 'e', ctrlKey: true, preventDefault() {} });
    assert.match(el.shadowRoot.querySelector('.rs-notice').textContent, /3 ô chưa chắc \(B3, B5, B8\):/);
    el.backend.flashFill = () => ({ filled: 7, pattern: 'split', appliedRange: applied, skipped: 0, uncertain: 0, checkRow: null });
    el.inputController.handleKeyDown({ key: 'e', ctrlKey: true, preventDefault() {} });
    assert.equal(el.shadowRoot.querySelector('.rs-notice').textContent, 'Đã điền tự động 7 ô (tách từ).');

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }

  cbInput.dispose();
  cbRenderer.dispose();
  renderer.dispose();
});

test('Phase 4 Part C: HTTP clipboard execCommand fallback writes HTML+TSV with Vietnamese/CJK, restores mirror focus, surfaces copy failure, and shows Paste Ctrl+V notice', async () => {
  // 1. Non-secure HTTP (`isSecureContext = false`): context menu Copy runs synchronous execCommand('copy')
  //    using a temporary textarea on document.body, sets BOTH text/html & text/plain, cleans up node, and restores mirrorEl focus.
  const dom = installPhase2DomMock({ isSecureContext: false, clipboard: null });
  try {
    const el = dom.mountElement((elem) => {
      elem.backend.setCellInput(0, 0, 0, 'Đơn hàng');
      elem.backend.setCellInput(0, 0, 1, '订单数量');
      elem.backend.setCellInput(0, 1, 0, 'Nguyễn Văn Ánh');
      elem.backend.setCellInput(0, 1, 1, '1250');
    });

    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }, { row: 0, col: 0 });
    el.showContextMenu('cell', 80, 80, 0, 0);
    const copyItem = el.shadowRoot
      .querySelectorAll('.rs-menu-item')
      .find((b) => b.textContent.includes(VI_VN_MESSAGES.copy));
    assert.ok(copyItem, 'context menu must include Copy item');
    copyItem.click();

    assert.equal(dom.execCopyEvents.length, 1, 'HTTP copy must invoke document.execCommand("copy") synchronously');
    const ev = dom.execCopyEvents[0];
    assert.equal(ev.mountedOnBody, true, 'offscreen textarea must be mounted on document.body outside ShadowRoot');
    assert.equal(ev.prevented, true, 'capture copy listener must call preventDefault()');
    assert.ok(ev.plainText.includes('Đơn hàng\t订单数量'), `TSV must preserve row/col + Vietnamese & CJK: ${ev.plainText}`);
    assert.ok(ev.plainText.includes('Nguyễn Văn Ánh\t1250'), `TSV must preserve second row: ${ev.plainText}`);
    assert.ok(ev.html.includes('<table') && ev.html.includes('Đơn hàng') && ev.html.includes('订单数量'), 'HTML mime must carry full table + Vietnamese/CJK');
    assert.equal(dom.getBody().children.length, 0, 'temporary offscreen textarea must be removed from document.body');
    assert.strictEqual(dom.getActiveFocus(), el.cellMirrorElement, 'focus must be restored to mirrorEl after fallback copy');

    // Empty cell selection on HTTP still populates non-empty selection on temp textarea so Chromium fires copy event
    el.inputController.selectRange({ startRow: 5, startCol: 5, endRow: 5, endCol: 5 }, { row: 5, col: 5 });
    el.inputController.copySelection(false);
    assert.equal(dom.execCopyEvents.length, 2);
    assert.equal(dom.execCopyEvents[1].selectedText.length > 0, true, 'temp textarea must have non-empty selection for Chromium copy event');
    assert.equal(dom.execCopyEvents[1].plainText, '', 'written clipboard plainText must remain empty string');

    // 2. Native Ctrl+V (`paste` event on .rs-root) pastes Excel HTML + TSV with Vietnamese & CJK cleanly on HTTP!
    el.inputController.selectCell(3, 0);
    el.cellMirrorElement.focus();
    const pasteHtml = '<table><tr><td>Kế hoạch</td><td>生产计划</td></tr><tr><td>Phòng A</td><td>420</td></tr></table>';
    let pastePrevented = false;
    el.shadowRoot.querySelector('.rs-root').dispatchEvent({
      type: 'paste',
      bubbles: true,
      preventDefault() {
        pastePrevented = true;
      },
      clipboardData: {
        getData(type) {
          return type === 'text/html' ? pasteHtml : 'Kế hoạch\t生产计划\nPhòng A\t420';
        },
      },
    });
    assert.equal(pastePrevented, true, 'native Ctrl+V paste handler must consume Excel HTML + TSV');
    assert.equal(el.backend.getCellSnapshot(0, 3, 0).displayText, 'Kế hoạch');
    assert.equal(el.backend.getCellSnapshot(0, 3, 1).displayText, '生产计划');
    assert.equal(el.backend.getCellSnapshot(0, 4, 0).displayText, 'Phòng A');
    assert.equal(el.backend.getCellSnapshot(0, 4, 1).displayText, '420');

    // 3. Menu Paste blocked on HTTP shows clear localized Ctrl+V notice in vi-VN, en-US, zh-CN —
    //    BOTH on a fresh element AND when `lastInternalClipboard` is already populated from an earlier in-grid Copy!
    const pasteEl = dom.mountElement();
    const expectedPasteNotices = [
      ['vi-VN', VI_VN_MESSAGES.pasteBlockedHttp],
      ['en-US', EN_US_MESSAGES.pasteBlockedHttp],
      ['zh-CN', ZH_CN_MESSAGES.pasteBlockedHttp],
    ];
    for (const [loc, expectedMsg] of expectedPasteNotices) {
      pasteEl.setAttribute('locale', loc);
      const pasted = await pasteEl.pasteFromMenu();
      assert.equal(pasted, false);
      const notice = pasteEl.shadowRoot.querySelector('.rs-notice');
      assert.ok(notice, `paste blocked notice must render for ${loc}`);
      assert.equal(notice.textContent, expectedMsg);
      assert.ok(notice.textContent.includes('Ctrl+V'), `paste notice must instruct Ctrl+V (${loc})`);
    }
    pasteEl.disconnectedCallback();

    // 3b. P0-8: When `lastInternalClipboard` HAS in-grid copied data on LAN HTTP, menu Paste
    //     immediately pastes the internal payload without showing `pasteBlockedHttp`!
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, { row: 0, col: 0 });
    el.inputController.copySelection(false);
    assert.ok(el.inputController.lastInternalClipboard?.plainText, 'precondition: lastInternalClipboard must be populated');
    el.inputController.selectCell(6, 0);
    const pastedInternal = await el.pasteFromMenu();
    assert.equal(pastedInternal, true, 'HTTP menu Paste must succeed immediately when lastInternalClipboard is available');
    assert.equal(el.backend.getCellSnapshot(0, 6, 0).displayText, 'Đơn hàng');
    assert.equal(el.backend.getCellSnapshot(0, 6, 1).displayText, '订单数量');

    // 4. Copy failure (both navigator.clipboard absent AND execCommand fails) NEVER swallows error -> shows localized error toast!
    dom.setExecCommandEnabled(false);
    for (const [loc, expectedErr] of [
      ['vi-VN', VI_VN_MESSAGES.copyFailed],
      ['en-US', EN_US_MESSAGES.copyFailed],
      ['zh-CN', ZH_CN_MESSAGES.copyFailed],
    ]) {
      el.setAttribute('locale', loc);
      el.inputController.copySelection(false);
      const notice = el.shadowRoot.querySelector('.rs-notice');
      assert.ok(notice, `copyFailed error toast must render for ${loc}`);
      assert.equal(notice.textContent, expectedErr);
      assert.equal(notice.dataset['tone'], 'error');
      assert.equal(notice.getAttribute('role'), 'alert');
    }

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }

  // 5. Secure context where navigator.clipboard.write rejects -> falls back to execCommand('copy') writing both HTML+TSV!
  const prevClipboardItem = globalThis.ClipboardItem;
  const domSec = installPhase2DomMock({
    isSecureContext: true,
    clipboard: {
      write() {
        return Promise.reject(new Error('NotAllowedError'));
      },
      writeText() {
        return Promise.reject(new Error('NotAllowedError'));
      },
    },
  });
  globalThis.ClipboardItem = class MockClipboardItem {
    constructor(items) {
      this.items = items;
    }
  };
  try {
    const el = domSec.mountElement((elem) => {
      elem.backend.setCellInput(0, 0, 0, 'Việt Nam');
      elem.backend.setCellInput(0, 0, 1, '简体中文');
    });
    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, { row: 0, col: 0 });
    el.inputController.copySelection(false);
    await new Promise((r) => setTimeout(r, 10));

    assert.equal(domSec.execCopyEvents.length, 1, 'rejected navigator.clipboard.write must fall back to execCommand("copy")');
    assert.ok(domSec.execCopyEvents[0].plainText.includes('Việt Nam\t简体中文'));
    assert.ok(domSec.execCopyEvents[0].html.includes('简体中文'));

    // 6. Secure context where navigator.clipboard.readText rejects (permission denied) with populated
    //    `lastInternalClipboard` MUST also show `pasteBlockedHttp` and NEVER silently paste stale data!
    assert.ok(el.inputController.lastInternalClipboard?.plainText);
    el.inputController.selectCell(4, 0);
    el.setAttribute('locale', 'en-US');
    const secBlocked = await el.pasteFromMenu();
    assert.equal(secBlocked, false);
    assert.equal(el.backend.getCellSnapshot(0, 4, 0).displayText, '');
    assert.equal(el.shadowRoot.querySelector('.rs-notice')?.textContent, EN_US_MESSAGES.pasteBlockedHttp);

    el.disconnectedCallback();
  } finally {
    globalThis.ClipboardItem = prevClipboardItem;
    domSec.restore();
  }
});

test('Phase 4 Step 3: <r-spreadsheet>.loadBytes() resets viewport scrollX/scrollY, active cell/selection, open edits & formula bar cleanly', async () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement();
    const enc = new TextEncoder();

    // Load large workbook A (200 rows x 10 cols), scroll deep to row ~145 / col ~8, and open an edit
    const rowsA = ['ID,Name,C3,C4,C5,C6,C7,C8,C9,C10'];
    for (let r = 1; r <= 200; r++) {
      rowsA.push(`${r},Row-${r},v3,v4,v5,v6,v7,v8,v9,v10`);
    }
    await el.loadBytes(enc.encode(rowsA.join('\n')));
    el.renderer.setViewport({ scrollX: 420, scrollY: 3600 }, true);
    el.inputController.selectCell(145, 5);
    assert.ok(el.renderer.viewport.scrollX > 0, 'precondition: workbook A must be scrolled horizontally');
    assert.ok(el.renderer.viewport.scrollY > 1000, 'precondition: workbook A must be scrolled vertically');
    assert.deepEqual(el.inputController.currentActiveCell, { row: 145, col: 5 });

    // Start an uncommitted edit on workbook A to verify loadBytes cancels it cleanly without leaking into workbook B
    el.inputController.handleKeyDown({ key: 'F2', preventDefault() {} });
    assert.equal(el.inputController.isEditing, true);

    // Load smaller workbook B on the SAME <r-spreadsheet> element
    await el.loadBytes(enc.encode('Sản phẩm,Số lượng\nThép cuộn,500\nNhôm tấm,250\n'));

    assert.equal(el.inputController.isEditing, false, 'loadBytes must cancel any active edit from previous workbook');
    assert.equal(el.renderer.viewport.scrollX, 0, 'loadBytes must reset viewport scrollX to 0');
    assert.equal(el.renderer.viewport.scrollY, 0, 'loadBytes must reset viewport scrollY to 0');
    assert.deepEqual(el.inputController.currentActiveCell, { row: 0, col: 0 }, 'loadBytes must reset active cell to A1');
    assert.deepEqual(
      el.inputController.currentPrimaryRange,
      { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      'loadBytes must reset selection range to A1',
    );
    assert.equal(el.backend.getCellSnapshot(0, 0, 0).displayText, 'Sản phẩm');
    assert.equal(el.shadowRoot.querySelector('.rs-formula-input')?.value, 'Sản phẩm');

    // Even when column A is wider than viewportWidth (where ensureCellVisible alone would nudge scrollX > 0),
    // loadBytes MUST still keep scrollX === 0 and scrollY === 0!
    el.renderer.setViewport({ scrollX: 300, scrollY: 900, viewportWidth: 400, viewportHeight: 300 }, true);
    const origGetColW = el.backend.getColWidthPx.bind(el.backend);
    el.backend.getColWidthPx = (s, c) => (c === 0 ? 600 : origGetColW(s, c));
    await el.loadBytes(enc.encode('WideColHeader,Next\nAlpha,1\n'));
    assert.equal(el.renderer.viewport.scrollX, 0, 'loadBytes must keep scrollX === 0 even with wide column A');
    assert.equal(el.renderer.viewport.scrollY, 0, 'loadBytes must keep scrollY === 0');
    assert.deepEqual(el.inputController.currentActiveCell, { row: 0, col: 0 });

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Phase 4 Part D1: Viewer-only mode (<r-spreadsheet viewer> & mode="viewer") hides toolbar/formula bar, blocks edits, keeps Copy/Find/Zoom/Sheet switch & backward compat', () => {
  const css = buildSpreadsheetShadowCss();
  assert.match(css, /:host\(\[viewer\]\)\s+\.rs-toolbar/);
  assert.match(css, /:host\(\[mode="viewer"\]\)\s+\.rs-formula-bar/);
  assert.match(css, /\.rs-root\[data-viewer="true"\]\s+\.rs-toolbar/);

  const dom = installPhase2DomMock({ isSecureContext: false, clipboard: null });
  try {
    // 1. `<r-spreadsheet viewer>` boolean attribute
    const el = dom.mountElement((elem) => {
      elem.setAttribute('viewer', '');
      elem.backend.setCellInput(0, 0, 0, 'Mã lô');
      elem.backend.setCellInput(0, 0, 1, 'LOT-2026');
      elem.backend.addSheet('Báo cáo 2');
      elem.backend.setCellInput(1, 0, 0, 'Trang hai');
      elem.backend.setActiveSheetIndex(0);
    });

    assert.ok(RSpreadsheetElement.observedAttributes.includes('viewer'));
    assert.equal(el.viewer, true);
    assert.equal(el.controller.readOnly, true, 'viewer mode must imply readOnly = true');
    assert.equal(el.shadowRoot.querySelector('.rs-root').dataset['viewer'], 'true');
    assert.equal(el.shadowRoot.querySelector('.rs-toolbar').hidden, true, 'viewer mode must hide toolbar');
    assert.equal(el.shadowRoot.querySelector('.rs-formula-bar').hidden, true, 'viewer mode must hide formula bar');

    // Editing & deletion MUST be blocked
    el.inputController.selectCell(0, 0);
    el.inputController.handleKeyDown({ key: 'Delete', preventDefault() {} });
    assert.equal(el.backend.getCellSnapshot(0, 0, 0).displayText, 'Mã lô', 'Delete must be blocked in viewer mode');
    el.inputController.handleKeyDown({ key: 'X', preventDefault() {} });
    assert.equal(el.inputController.isEditing, false, 'typing must not start cell edit in viewer mode');

    // Right-click context menu shows ONLY viewer-safe items (Copy + Find, zero edit/insert/delete/paste/format items)
    el.showContextMenu('cell', 60, 60, 0, 0);
    const menuItems = el.shadowRoot.querySelectorAll('.rs-menu-item');
    assert.equal(menuItems.length, 2, `viewer context menu must contain strictly 2 items (Copy, Find), got ${menuItems.length}`);
    assert.ok(menuItems[0].textContent.includes(VI_VN_MESSAGES.copy));
    assert.ok(menuItems[1].textContent.includes(VI_VN_MESSAGES.findOnly));

    // Copy from viewer context menu works cleanly
    menuItems[0].click();
    assert.equal(dom.execCopyEvents.length, 1);
    assert.equal(dom.execCopyEvents[0].plainText, 'Mã lô');

    // Ctrl+F Find works (find-only bar with NO replace controls)
    el.inputController.handleKeyDown({ key: 'f', ctrlKey: true, preventDefault() {} });
    const findBar = el.shadowRoot.querySelector('.rs-find-bar');
    assert.ok(findBar, 'Ctrl+F must open Find bar in viewer mode');
    assert.equal(findBar.querySelector('[data-replace-only]'), null, 'Find bar in viewer mode must have no replace controls');
    const findInput = findBar.querySelector('input');
    findInput.value = 'LOT-2026';
    findInput.dispatchEvent({ type: 'input' });
    assert.deepEqual(el.inputController.currentActiveCell, { row: 0, col: 1 }, 'Find must jump to matching cell');

    // Zoom selector still works in viewer mode
    const zoomSel = el.shadowRoot.querySelector('.rs-zoom-select');
    assert.ok(zoomSel, 'Zoom control must remain available in viewer mode');
    zoomSel.value = '125';
    zoomSel.dispatchEvent({ type: 'change' });
    assert.equal(el.renderer.viewport.zoom, 1.25);

    // Sheet switching still works and `+` add-sheet button is absent
    const sheetTabs = el.shadowRoot.querySelectorAll('.rs-sheet-tab');
    assert.equal(sheetTabs.length, 2);
    sheetTabs[1].click();
    assert.equal(el.backend.getActiveSheetIndex(), 1, 'sheet switching must work in viewer mode');
    const stripBtns = el.shadowRoot.querySelector('.rs-tabs-strip').querySelectorAll('button');
    assert.equal(
      stripBtns.some((b) => b.getAttribute('aria-label') === VI_VN_MESSAGES.addSheet),
      false,
      'Add Sheet button must be hidden in viewer mode',
    );

    // 2. `<r-spreadsheet mode="viewer">` attribute also activates viewer mode, and switching back to `mode="sheet"` restores chrome & editing!
    el.viewer = false;
    assert.equal(el.shadowRoot.querySelector('.rs-toolbar').hidden, false, 'clearing viewer restores toolbar');
    assert.equal(el.shadowRoot.querySelector('.rs-formula-bar').hidden, false, 'clearing viewer restores formula bar');
    assert.equal(el.controller.readOnly, false);

    el.setAttribute('mode', 'viewer');
    assert.equal(el.shadowRoot.querySelector('.rs-root').dataset['viewer'], 'true');
    assert.equal(el.shadowRoot.querySelector('.rs-toolbar').hidden, true, 'mode="viewer" must hide toolbar');
    assert.equal(el.shadowRoot.querySelector('.rs-formula-bar').hidden, true, 'mode="viewer" must hide formula bar');
    assert.equal(el.controller.readOnly, true, 'mode="viewer" must imply readOnly');

    // Backward compatibility: switching back to mode="table" + readonly + compact-toolbar + hide-app-actions + flat
    el.setAttribute('mode', 'table');
    el.setAttribute('readonly', '');
    el.setAttribute('compact-toolbar', '');
    el.setAttribute('hide-app-actions', '');
    el.setAttribute('flat', '');
    assert.equal(el.controller.mode, 'table');
    assert.equal(el.controller.readOnly, true);
    assert.equal(el.shadowRoot.querySelector('.rs-toolbar').hidden, false);
    assert.equal(el.shadowRoot.querySelector('.rs-formula-bar').hidden, false);
    assert.equal(el.shadowRoot.querySelector('.rs-root').dataset['compact'], 'true');
    assert.equal(el.shadowRoot.querySelector('.rs-root').dataset['hideAppActions'], 'true');
    assert.equal(el.shadowRoot.querySelector('.rs-root').dataset['flat'], 'true');

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Phase 4 Part D2: Complete zh-CN locale audit across chrome, status aggregates, 506 formulas, clipboard, ARIA & features (default falls back to en-US)', () => {
  // 1. Default locale without browser navigator MUST fall back to en-US
  const defaultCtrl = new RSpreadsheetController();
  assert.equal(defaultCtrl.locale, 'en-US');
  assert.equal(getChromeMessages('vi-VN'), VI_VN_MESSAGES);
  assert.equal(getChromeMessages('zh-CN'), ZH_CN_MESSAGES);
  assert.equal(getChromeMessages('zh-Hans'), ZH_CN_MESSAGES);

  // 2. Every key in VI_VN_MESSAGES & EN_US_MESSAGES exists in ZH_CN_MESSAGES, non-empty, with CJK text (0 leaked vi/en strings)
  const viKeys = Object.keys(VI_VN_MESSAGES).sort();
  const enKeys = Object.keys(EN_US_MESSAGES).sort();
  const zhKeys = Object.keys(ZH_CN_MESSAGES).sort();
  assert.deepEqual(zhKeys, viKeys, 'ZH_CN_MESSAGES key set must match VI_VN_MESSAGES 1:1');
  assert.deepEqual(zhKeys, enKeys, 'ZH_CN_MESSAGES key set must match EN_US_MESSAGES 1:1');

  const allowedUniversal = new Set(['PDF', 'CSV', 'XLSX', 'HTML', 'Ctrl+C', 'Ctrl+V']);
  const cjkRe = /[\u4E00-\u9FFF]/;
  const vietDiacriticRe = /[ăâđêôơưĂÂĐÊÔƠƯàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ]/;
  for (const key of zhKeys) {
    const zhVal = ZH_CN_MESSAGES[key];
    assert.equal(typeof zhVal, 'string', `ZH_CN_MESSAGES.${key} must be a string`);
    assert.ok(zhVal.trim().length > 0, `ZH_CN_MESSAGES.${key} must not be empty`);
    assert.equal(vietDiacriticRe.test(zhVal), false, `ZH_CN_MESSAGES.${key} leaked Vietnamese: "${zhVal}"`);
    if (!allowedUniversal.has(zhVal)) {
      assert.ok(cjkRe.test(zhVal), `ZH_CN_MESSAGES.${key} must contain Chinese copy (no leaked English): "${zhVal}"`);
    }
  }

  // Required Chinese status bar aggregates
  assert.equal(ZH_CN_MESSAGES.statusCount, '计数');
  assert.equal(ZH_CN_MESSAGES.statusNumericCount, '数值计数');
  assert.equal(ZH_CN_MESSAGES.statusSum, '求和');
  assert.equal(ZH_CN_MESSAGES.statusAvgShort, '平均值');
  assert.equal(ZH_CN_MESSAGES.statusMin, '最小值');
  assert.equal(ZH_CN_MESSAGES.statusMax, '最大值');

  // 3. Number culture & clipboard helpers in zh-CN
  const zhCulture = getNumberCulture('zh-CN');
  assert.equal(zhCulture, ZH_CN_NUMBER_CULTURE);
  assert.equal(zhCulture.decimalSep, '.');
  assert.equal(zhCulture.groupSep, ',');
  assert.equal(zhCulture.listSep, ',');
  assert.deepEqual(tryParseLocaleNumber('1,234.56', 'zh-CN'), { value: 1234.56, isPercent: false });
  const parsedYen = parseClipboardData({ plainText: '¥1,234.56\t￥88,500.25' }, { targetLocale: 'zh-CN' });
  assert.equal(parsedYen.cells[0][0].value, 1234.56);
  assert.equal(parsedYen.cells[0][1].value, 88500.25);
  assert.equal(formatCellAddress(-1, -1, false, false, 'zh-CN'), '空');
  assert.equal(formatRangeAddress({ startRow: -1, startCol: -1, endRow: -1, endCol: -1 }, 'zh-CN'), '空');

  // 4. All 506 built-in formulas have Chinese summaries and localized categories
  assert.equal(BUILTIN_FORMULA_CATALOG.length, 506);
  for (const fn of BUILTIN_FORMULA_CATALOG) {
    assert.ok(
      typeof fn.summaryZh === 'string' && cjkRe.test(fn.summaryZh) && !vietDiacriticRe.test(fn.summaryZh),
      `Formula ${fn.name} must have valid Chinese summaryZh, got "${fn.summaryZh}"`,
    );
  }
  const acSum = queryFormulaAutocomplete('SUM', 'zh-CN');
  const sumDoc = acSum.find((e) => e.name === 'SUM');
  assert.ok(sumDoc && cjkRe.test(sumDoc.summary) && sumDoc.category === '数学与三角');
  const paramHint = getFormulaParameterHint('=VLOOKUP(A1,B1:C10,', 19, 'zh-CN');
  assert.ok(paramHint && cjkRe.test(paramHint.summary) && paramHint.category === '查找与引用');

  // 5. InputController ARIA live announcements under zh-CN
  const backend = new StandaloneLightBackend({ localeId: 'zh-CN' });
  backend.setCellInput(0, 0, 0, '42');
  backend.setCellInput(0, 0, 1, '=A1*2');
  const { canvas } = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({ canvas, backend, reducedMotion: true });
  const textarea = createMockTextarea();
  const ariaLog = [];
  const ariaLiveRegion = {
    set textContent(v) {
      if (v) ariaLog.push(String(v));
    },
    get textContent() {
      return ariaLog.at(-1) ?? '';
    },
  };
  const input = new SpreadsheetInputController({
    backend,
    renderer,
    textarea,
    ariaLiveRegion,
  });
  input.selectCell(0, 0);
  input.selectCell(0, 1);
  input.selectCell(0, 2);
  assert.ok(ariaLog.at(-3).includes('单元格 A1') && ariaLog.at(-3).includes('42'), `zh-CN ARIA value: ${ariaLog.at(-3)}`);
  assert.ok(ariaLog.at(-2).includes('单元格 B1') && ariaLog.at(-2).includes('含公式'), `zh-CN ARIA formula: ${ariaLog.at(-2)}`);
  assert.ok(ariaLog.at(-1).includes('单元格 C1') && ariaLog.at(-1).includes('空白'), `zh-CN ARIA blank: ${ariaLog.at(-1)}`);
  input.dispose();
  renderer.dispose();

  // 6. Mounted <r-spreadsheet locale="zh-CN"> emits Chinese toolbar menus, context menu, and status bar aggregates
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => {
      elem.setAttribute('locale', 'zh-CN');
      elem.backend.setCellInput(0, 0, 0, '10');
      elem.backend.setCellInput(0, 1, 0, '20');
    });
    const menuBtns = el.shadowRoot.querySelectorAll('.rs-menu-btn');
    assert.ok(menuBtns.length >= 3, 'zh-CN toolbar menus must render');
    for (const btn of menuBtns) {
      assert.ok(cjkRe.test(btn.textContent), `zh-CN toolbar menu must be Chinese, got "${btn.textContent}"`);
      assert.equal(vietDiacriticRe.test(btn.textContent), false, `zh-CN toolbar menu leaked Vietnamese: "${btn.textContent}"`);
      btn.click();
      const items = el.shadowRoot.querySelectorAll('.rs-menu-item');
      for (const item of items) {
        const label = item.textContent.replace(/Ctrl\+[^\s]+|Shift\+[^\s]+|Alt\+[^\s]+|F\d+|Del/g, '').trim();
        assert.ok(cjkRe.test(label), `zh-CN menu item must be Chinese, got "${label}"`);
        assert.equal(vietDiacriticRe.test(label), false, `zh-CN menu item leaked Vietnamese: "${label}"`);
      }
    }

    el.inputController.selectRange({ startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, { row: 0, col: 0 });
    el.syncDomChrome();
    const aggText = el.shadowRoot.querySelector('.rs-agg-text')?.textContent ?? '';
    assert.ok(aggText.includes('求和'), `zh-CN status bar must show 求和: "${aggText}"`);
    assert.ok(aggText.includes('平均值'), `zh-CN status bar must show 平均值: "${aggText}"`);
    assert.ok(aggText.includes('计数'), `zh-CN status bar must show 计数: "${aggText}"`);
    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Bug 3: server SAVE_FAILED (4001) notification displays localized vi/en/zh-CN banner and keeps session connected', async () => {
  const cases = [
    { locale: 'vi-VN', expected: 'Máy chủ không lưu được tệp .xlsx' },
    { locale: 'en-US', expected: 'The server failed to save the .xlsx file' },
    { locale: 'zh-CN', expected: '服务器无法保存 .xlsx 文件' },
  ];

  for (const { locale, expected } of cases) {
    const dom = installPhase2DomMock();
    try {
      const el = dom.mountElement((elem) => {
        elem.setAttribute('locale', locale);
      });
      const rsErrors = [];
      el.addEventListener('rs-error', (ev) => rsErrors.push(ev.detail));

      let callbacks;
      let disconnected = 0;
      const detach = el.attachCollabSession({
        state: 'connected',
        subscribe: (cb) => ((callbacks = cb), () => {}),
        connect: async () => {},
        disconnect: async () => void (disconnected += 1),
        sendDelta: async () => {},
        sendPresence() {},
      });

      callbacks.onWelcome({
        assignedPeerId: 3,
        colorSlot: 0,
        missingDelta: new Uint8Array(0),
        activePeers: [],
      });
      await new Promise((done) => setTimeout(done, 0));

      callbacks.onError({
        code: 4001,
        message: 'Failed to save workbook .xlsx for room "budget": disk full',
        retryable: false,
      });

      const banner = el.shadowRoot.querySelector('.rs-error-banner');
      const bannerText = el.shadowRoot.querySelector('.rs-error-banner-text')?.textContent ?? '';
      assert.equal(banner?.hidden, false, `${locale}: save failure banner must be visible`);
      assert.ok(
        bannerText.includes(expected),
        `${locale}: banner must include localized save-failure notice "${expected}", got "${bannerText}"`,
      );
      assert.equal(rsErrors.length, 1);
      assert.equal(rsErrors[0].source, 'collab');
      assert.equal(rsErrors[0].code, 4001);
      assert.equal(disconnected, 0, `${locale}: save failure must not disconnect session`);

      detach();
      el.disconnectedCallback();
    } finally {
      dom.restore();
    }
  }
});

test('Bug 5: loading progress overlay only appears after >300ms and oversized errors localize across vi/en/zh-CN', async () => {
  const dom = installPhase2DomMock();
  const prevDelay = RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS;
  try {
    // Use real 300ms threshold for fast-file test (<=300ms MUST NEVER show overlay).
    RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS = 300;
    const el = dom.mountElement((elem) => {
      elem.setAttribute('locale', 'vi-VN');
    });
    const overlay = el.shadowRoot.querySelector('.rs-loading-overlay');
    const pctEl = el.shadowRoot.querySelector('.rs-loading-pct');
    assert.ok(overlay, 'loading overlay must exist in Shadow DOM');
    assert.equal(overlay.hidden, true, 'overlay starts hidden');

    // 1. Fast load (20ms <= 300ms): overlay MUST stay hidden throughout and after load!
    let sawOverlayDuringFast = false;
    el.backend.loadBytes = async (_bytes, _recalc, opts) => {
      opts?.onProgress?.({ progress: 0.5, processedBytes: 50, totalBytes: 100, phase: 'worksheets' });
      await new Promise((r) => setTimeout(r, 20));
      if (!overlay.hidden) sawOverlayDuringFast = true;
    };
    await el.loadBytes(new Uint8Array([1, 2, 3]), false);
    assert.equal(sawOverlayDuringFast, false, 'fast load (<=300ms) must never show progress box');
    assert.equal(overlay.hidden, true, 'overlay must remain hidden after fast load');

    // 2. Slow load (>300ms): overlay MUST appear after 300ms with live progress %, then hide on finish!
    let sawOverlayDuringSlow = false;
    let pctDuringSlow = '';
    el.backend.loadBytes = async (_bytes, _recalc, opts) => {
      opts?.onProgress?.({ progress: 0.42, processedBytes: 42, totalBytes: 100, phase: 'worksheets' });
      await new Promise((r) => setTimeout(r, 360));
      sawOverlayDuringSlow = overlay.hidden === false;
      pctDuringSlow = pctEl?.textContent?.trim() ?? '';
      opts?.onProgress?.({ progress: 0.88, processedBytes: 88, totalBytes: 100, phase: 'finalizing' });
    };
    await el.loadBytes(new Uint8Array([1, 2, 3]), false);
    assert.equal(sawOverlayDuringSlow, true, 'slow load (>300ms) must display progress overlay');
    assert.equal(pctDuringSlow, '42%', 'progress overlay must display real percentage');
    assert.equal(overlay.hidden, true, 'overlay must hide cleanly after load finishes');

    // 3. Localized oversized & decompression-limit error messages across vi-VN, en-US, zh-CN (0 raw English).
    const locales = [
      { locale: 'vi-VN', sizeToken: '640.5 MiB', limitToken: '512 MiB', decompToken: '8192 MiB', forbid: /ZIP decompression limit|File is too large/i },
      { locale: 'en-US', sizeToken: '640.5 MiB', limitToken: '512 MiB', decompToken: '8192 MiB', forbid: /ZIP decompression limit/i },
      { locale: 'zh-CN', sizeToken: '640.5 MiB', limitToken: '512 MiB', decompToken: '8192 MiB', forbid: /ZIP decompression limit|File is too large/i },
    ];
    for (const cfg of locales) {
      el.setAttribute('locale', cfg.locale);
      const sizeErr = Object.assign(new Error('[WASM_INPUT_TOO_LARGE] raw english'), {
        code: 'WASM_INPUT_TOO_LARGE',
        actualBytes: Math.round(640.5 * 1024 * 1024),
        maxBytes: 512 * 1024 * 1024,
      });
      el.backend.loadBytes = async () => {
        throw sizeErr;
      };
      let caught = null;
      try {
        await el.loadBytes(new Uint8Array([1]), false);
      } catch (e) {
        caught = e;
      }
      assert.ok(caught);
      // Verify core's formatUiErrorMessage via reportUiError path (fileInput / error banner).
      el.showErrorMessage(
        el['formatUiErrorMessage'](sizeErr, el.controller.messages.importError),
      );
      const text1 = el.shadowRoot.querySelector('.rs-error-banner-text')?.textContent ?? '';
      assert.ok(text1.includes(cfg.sizeToken) && text1.includes(cfg.limitToken), `${cfg.locale} size error: ${text1}`);
      assert.equal(cfg.forbid.test(text1), false, `${cfg.locale} leaked raw English: ${text1}`);

      const decompErr = Object.assign(
        new Error('[WASM_DECOMPRESSION_LIMIT] ZIP decompression limit (1610612736 bytes) exceeded'),
        { code: 'WASM_DECOMPRESSION_LIMIT', maxBytes: 8192 * 1024 * 1024 },
      );
      const text2 = el['formatUiErrorMessage'](decompErr, el.controller.messages.importError);
      assert.ok(text2.includes(cfg.decompToken), `${cfg.locale} decomp error: ${text2}`);
      assert.equal(cfg.forbid.test(text2), false, `${cfg.locale} decomp leaked raw English: ${text2}`);
    }

    el.disconnectedCallback();
  } finally {
    RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS = prevDelay;
    dom.restore();
  }
});

test('Bug 6: overwrite save warning emits cancelable rs-save-warning and renders 3-locale dialog with Save As / Continue / Cancel', async () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => {
      elem.setAttribute('locale', 'vi-VN');
    });

    // 1. Clean workbook -> immediate 'continue', no event, no dialog
    let eventCount = 0;
    el.addEventListener('rs-save-warning', () => {
      eventCount += 1;
    });
    assert.equal(el.getUnsupportedContent().hasUnsupported, false);
    assert.equal(await el.confirmOverwriteSave(), 'continue');
    assert.equal(eventCount, 0);

    // 2. Workbook with all 4 unsupported features
    let activeReport = {
      hasUnsupported: true,
      protectedSheets: ['DonHang', 'TongHop'],
      externalFormulaCount: 14,
      externalFormulaSheets: ['DonHang'],
      controlCount: 2,
      controlSheets: ['BieuMau'],
      oleObjectCount: 1,
      oleObjectSheets: ['DinhKem'],
    };
    el.backend.getUnsupportedContent = () => activeReport;
    el.backend.clearUnsupportedContent = () => {
      activeReport = {
        hasUnsupported: false,
        protectedSheets: [],
        externalFormulaCount: 0,
        externalFormulaSheets: [],
        controlCount: 0,
        controlSheets: [],
        oleObjectCount: 0,
        oleObjectSheets: [],
      };
    };

    // 2a. Cancelable event intercepted by host -> returns 'cancel' without opening built-in dialog
    let capturedDetail = null;
    const intercept = (ev) => {
      capturedDetail = ev.detail;
      ev.preventDefault();
    };
    el.addEventListener('rs-save-warning', intercept);
    assert.equal(await el.confirmOverwriteSave(), 'cancel');
    assert.equal(capturedDetail?.format, 'xlsx');
    assert.equal(capturedDetail?.report?.externalFormulaCount, 14);
    assert.equal(el.shadowRoot.querySelector('.rs-save-warning-dialog'), null);
    el.removeEventListener('rs-save-warning', intercept);

    const collectByTag = (root, tagUpper) => {
      const out = [];
      const walk = (n) => {
        if (!n) return;
        if (n.tagName === tagUpper) out.push(n);
        for (const c of n.children ?? []) walk(c);
      };
      walk(root);
      return out;
    };

    // 2b. Built-in localized dialog across vi-VN, en-US, zh-CN
    const localeChecks = [
      { locale: 'vi-VN', saveAs: 'Lưu bản khác', cont: 'Tiếp tục', expect: ['Bảo vệ trang tính', '14 công thức', '2 điều khiển', '1 đối tượng', 'xóa'] },
      { locale: 'en-US', saveAs: 'Save As', cont: 'Continue', expect: ['Sheet protection', '14 formula(s)', '2 control(s)', '1 object(s)'] },
      { locale: 'zh-CN', saveAs: '另存为', cont: '继续', expect: ['工作表保护', '14 个公式', '2 个控件', '1 个对象'] },
    ];
    for (const cfg of localeChecks) {
      el.setAttribute('locale', cfg.locale);
      const pending = el.confirmOverwriteSave();
      const dialog = el.shadowRoot.querySelector('.rs-save-warning-dialog');
      assert.ok(dialog, `${cfg.locale}: save-warning dialog must mount`);
      const listItems = collectByTag(dialog, 'LI').map((li) => li.textContent ?? '');
      assert.equal(listItems.length, 4, `${cfg.locale}: expected 4 bullet items`);
      const joined = listItems.join(' | ');
      for (const token of cfg.expect) {
        assert.ok(joined.includes(token), `${cfg.locale}: missing "${token}" in "${joined}"`);
      }
      const buttons = collectByTag(dialog, 'BUTTON');
      const saveAsBtn = buttons.find((b) => b.dataset?.saveWarningChoice === 'save-as');
      const continueBtn = buttons.find((b) => b.dataset?.saveWarningChoice === 'continue');
      assert.equal(saveAsBtn?.textContent, cfg.saveAs);
      assert.equal(continueBtn?.textContent, cfg.cont);
      saveAsBtn.dispatchEvent(new globalThis.CustomEvent('click'));
      assert.equal(await pending, 'save-as');
    }

    // 2c. showSaveAs: false hides Save As button and uses overwrite-only hint across locales
    el.setAttribute('locale', 'zh-CN');
    const pendingNoSaveAs = el.confirmOverwriteSave({ showSaveAs: false });
    const noSaveAsDialog = el.shadowRoot.querySelector('.rs-save-warning-dialog');
    const noSaveAsButtons = collectByTag(noSaveAsDialog, 'BUTTON');
    assert.equal(
      noSaveAsButtons.find((b) => b.dataset?.saveWarningChoice === 'save-as'),
      undefined,
      'showSaveAs: false must hide Save As button',
    );
    const noSaveAsCancel = noSaveAsButtons.find((b) => b.dataset?.saveWarningChoice === 'cancel');
    assert.ok(noSaveAsCancel);
    noSaveAsCancel.dispatchEvent(new globalThis.CustomEvent('click'));
    assert.equal(await pendingNoSaveAs, 'cancel');

    // 2d. Clicking Continue resolves 'continue' and clearUnsupportedContent clears future warnings
    const pendingCont = el.confirmOverwriteSave();
    const contDialog = el.shadowRoot.querySelector('.rs-save-warning-dialog');
    const contBtn = collectByTag(contDialog, 'BUTTON')
      .find((b) => b.dataset?.saveWarningChoice === 'continue');
    contBtn.dispatchEvent(new globalThis.CustomEvent('click'));
    assert.equal(await pendingCont, 'continue');
    el.clearUnsupportedContent();
    assert.equal(el.getUnsupportedContent().hasUnsupported, false);
    assert.equal(await el.confirmOverwriteSave(), 'continue');

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Bug #2: WasmBackendAdapter applies local TZ (HCM/Shanghai/NY EST->EDT DST), UTC in collab rooms, and restores local TZ on leave', async () => {
  const tzCalls = [];
  const clockCalls = [];
  let activeOffset = 420; // Asia/Ho_Chi_Minh UTC+7
  let activeNowMs = Date.UTC(2026, 11, 27, 22, 0, 0); // 2026-12-28 05:00 local in UTC+7!

  function makeFakeEngine() {
    let tz = 0;
    let clock = 0;
    let recalcCount = 0;
    return {
      set_timezone_offset_minutes(off) {
        tz = off;
        tzCalls.push(off);
      },
      get_timezone_offset_minutes() {
        return tz;
      },
      set_clock_unix_ms(ms) {
        clock = ms;
        clockCalls.push(ms);
      },
      set_locale() {},
      set_table_mode() {},
      set_theme_tokens() {},
      set_cell_coord_tags() {},
      set_selection() {},
      set_peers() {},
      set_collab_peer_id() {},
      sheet_names() {
        return ['Sheet1'];
      },
      sheet_tab_colors() {
        return new Uint32Array([0]);
      },
      sheet_hidden_flags() {
        return new Uint8Array([0]);
      },
      sheet_ids() {
        return new Uint32Array([1]);
      },
      used_bounds() {
        return new Uint32Array([0, 0, 0, 0]);
      },
      ensure_grid() {},
      active_sheet() {
        return 0;
      },
      set_cell_input() {},
      recalculate() {
        recalcCount += 1;
        return recalcCount;
      },
      free() {},
      _clock: () => clock,
    };
  }

  const fakeModule = {
    WorkbookEngine: Object.assign(
      function FakeWorkbookEngine() {
        return makeFakeEngine();
      },
      {
        load_bytes() {
          return makeFakeEngine();
        },
        join_room() {
          return makeFakeEngine();
        },
      },
    ),
    memory: new WebAssembly.Memory({ initial: 1 }),
  };

  // 1. Asia/Ho_Chi_Minh (UTC+7 = +420) at 05:00 local (22:00 UTC prev day)
  const adapter = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: fakeModule,
    timezoneOffsetMinutes: () => activeOffset,
    clockUnixMs: () => activeNowMs,
  });
  assert.equal(adapter.getTimezoneOffsetMinutes(), 420);
  assert.equal(tzCalls.at(-1), 420);
  assert.equal(clockCalls.at(-1), activeNowMs);

  // 2. Asia/Shanghai (UTC+8 = +480) at 05:00 local (21:00 UTC prev day)
  activeOffset = 480;
  activeNowMs = Date.UTC(2026, 11, 27, 21, 0, 0);
  adapter.setCellInput(0, 0, 0, '=TODAY()', activeNowMs);
  assert.equal(adapter.getTimezoneOffsetMinutes(), 480);

  // 3. America/New_York winter EST (-300) at 05:00 local -> summer EDT (-240) DST transition
  activeOffset = -300;
  activeNowMs = Date.UTC(2026, 0, 15, 10, 0, 0); // 05:00 EST
  adapter.syncTimezoneOffset(activeNowMs);
  assert.equal(adapter.getTimezoneOffsetMinutes(), -300);

  activeOffset = -240;
  activeNowMs = Date.UTC(2026, 6, 15, 9, 0, 0); // 05:00 EDT
  adapter.recalculate();
  assert.equal(adapter.getTimezoneOffsetMinutes(), -240);

  // 4. Collab room enforces canonical UTC (0) regardless of peer's local TZ, and collabLeave restores local TZ!
  adapter.collabJoin(7, null, activeNowMs);
  assert.equal(adapter.getTimezoneOffsetMinutes(), 0, 'Collab room must force UTC (0)');
  adapter.setCellInput(0, 0, 1, '=NOW()', activeNowMs);
  assert.equal(adapter.getTimezoneOffsetMinutes(), 0, 'Edits inside collab room must stay UTC (0)');
  adapter.collabLeave();
  assert.equal(adapter.getTimezoneOffsetMinutes(), -240, 'Leaving collab room must restore local TZ');

  adapter.dispose();
});

test('Bugs #1/#4/#6 UI: unshifted formulas warning, invalid [n] error, cross-workbook paste-as-values, and stale external badge', async () => {
  const { hasExternalWorkbookRef, stripCrossWorkbookExternalFormulas, shiftFormula, serializeClipboardData, parseClipboardData } =
    await import('../dist/index.js');

  // shiftFormula must shift local refs (incl. after numeric table column) while leaving external workbook refs untouched
  assert.equal(
    shiftFormula("=SUM(A1:A5)+[1]Sheet1!B2+'[2]Price List'!C3:D4+[Book1]Sheet1!E5", 2, 1),
    "=SUM(B3:B7)+[1]Sheet1!B2+'[2]Price List'!C3:D4+[Book1]Sheet1!E5",
  );
  assert.equal(
    shiftFormula('=SUM(Table[2025])+Sheet2!A1', 1, 0),
    '=SUM(Table[2025])+Sheet2!A2',
  );
  assert.equal(hasExternalWorkbookRef('=[1]Sheet1!A1+B2'), true);
  assert.equal(hasExternalWorkbookRef('=[Book1]Sheet1!A1'), true);
  assert.equal(hasExternalWorkbookRef("='[Book1]Sheet1'!A1"), true);
  assert.equal(hasExternalWorkbookRef("=SUM('[9]Q1-2026'!Bang[Gia])"), true);
  assert.equal(hasExternalWorkbookRef('=SUM(Table[2025])+Sheet2!A1'), false);
  assert.equal(hasExternalWorkbookRef('="literal [1]Sheet1!A1"'), false);
  assert.equal(hasExternalWorkbookRef('=SUM(Bang1[Gia])'), false);

  // Cross-workbook HTML clipboard downgrades foreign [n] formula to cached display value
  const serialized = serializeClipboardData(
    {
      rowCount: 1,
      colCount: 2,
      origin: { row: 0, col: 0 },
      workbookId: 'wb-source-A',
      cells: [[
        { kind: 'number', rawValue: 42, displayText: '42', formula: '=[1]Sheet1!A1' },
        { kind: 'number', rawValue: 10, displayText: '10', formula: '=A1+5' },
      ]],
    },
    { sheetLocale: 'en-US' },
  );
  const parsed = parseClipboardData(serialized, { sourceLocale: 'en-US', targetLocale: 'en-US' });
  assert.equal(parsed.sourceWorkbookId, 'wb-source-A');
  const stripped = stripCrossWorkbookExternalFormulas(parsed);
  assert.equal(stripped.downgradedCount, 1);
  assert.equal(stripped.grid.cells[0][0].inputText, '42');
  assert.equal(stripped.grid.cells[0][1].inputText, '=A1+5');

  // L1-6 TS parity: downgraded cached text starting with '=' must be apostrophe-quoted so it never runs as a live formula
  const eqParsed = parseClipboardData(
    { html: '<table><tr><td data-rs-formula="=[1]Sheet1!A1">=1+1</td></tr></table>' },
    { sourceLocale: 'en-US', targetLocale: 'en-US' },
  );
  const eqStripped = stripCrossWorkbookExternalFormulas(eqParsed);
  assert.equal(eqStripped.downgradedCount, 1);
  assert.equal(eqStripped.grid.cells[0][0].inputText, "'=1+1");

  // Element UI: Bug #1 unshifted formula warning + Bug #4 invalid [n] error + Bug #6 stale badge across 3 locales
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => {
      elem.setAttribute('locale', 'vi-VN');
    });

    // Bug #4: WASM_INVALID_EXTERNAL_LINK formats cleanly across vi-VN / en-US / zh-CN
    el.backend.getExternalLinkCount = () => 1;
    for (const [loc, expectedSub] of [
      ['vi-VN', 'liên kết tệp ngoài [9]'],
      ['en-US', 'External workbook link [9]'],
      ['zh-CN', '外部链接 [9]'],
    ]) {
      el.setAttribute('locale', loc);
      const errMsg = el.formatUiErrorMessage(
        Object.assign(new Error('[WASM_INVALID_EXTERNAL_LINK] Invalid external link [9]'), { code: 'WASM_INVALID_EXTERNAL_LINK' }),
        'fallback',
      );
      assert.ok(errMsg.includes(expectedSub), `${loc}: expected "${expectedSub}" in "${errMsg}"`);
    }

    // Bug #6 & #1: Formula bar status badge for staleExternalFormula, unparseableFormula, unshiftedFormula
    const origGetSnap = el.backend.getCellSnapshot.bind(el.backend);
    let snapFlags = { staleExternalFormula: true };
    el.backend.getCellSnapshot = (s, r, c) => ({
      ...origGetSnap(s, r, c),
      formula: '=[1]Sheet1!A1+C1',
      ...snapFlags,
    });
    el.setAttribute('locale', 'zh-CN');
    el.refreshFormulaBar({ row: 0, col: 0 });
    const badge = el.shadowRoot.querySelector('.rs-formula-status-badge');
    assert.ok(badge && !badge.hidden, 'staleExternalFormula badge must be visible');
    assert.equal(badge.dataset.kind, 'stale-external');
    assert.ok(badge.textContent.includes('外部缓存'));

    snapFlags = { unshiftedFormula: true, unparseableFormula: true };
    el.setAttribute('locale', 'vi-VN');
    el.refreshFormulaBar({ row: 0, col: 0 });
    assert.equal(badge.dataset.kind, 'unshifted');
    assert.ok(badge.textContent.includes('dòng'));

    // Bug #1: save-warning bullets include unshiftedFormulaCount across all 3 locales
    el.backend.getUnsupportedContent = () => ({
      hasUnsupported: true,
      protectedSheets: [],
      externalFormulaCount: 0,
      externalFormulaSheets: [],
      controlCount: 0,
      controlSheets: [],
      oleObjectCount: 0,
      oleObjectSheets: [],
      unshiftedFormulaCount: 3,
      unshiftedFormulaSheets: ['Sheet1'],
    });
    const collectByTag = (root, tagUpper) => {
      const out = [];
      const walk = (n) => {
        if (!n) return;
        if (n.tagName === tagUpper) out.push(n);
        for (const c of n.children ?? []) walk(c);
      };
      walk(root);
      return out;
    };
    const pending = el.confirmOverwriteSave();
    const dialog = el.shadowRoot.querySelector('.rs-save-warning-dialog');
    assert.ok(dialog);
    const items = collectByTag(dialog, 'LI').map((li) => li.textContent ?? '');
    assert.equal(items.length, 1);
    assert.ok(items[0].includes('3 công thức') && items[0].includes('dòng'));
    const cancelBtn = collectByTag(dialog, 'BUTTON').find((b) => b.dataset?.saveWarningChoice === 'cancel');
    assert.ok(cancelBtn);
    cancelBtn.dispatchEvent(new globalThis.CustomEvent('click'));
    assert.equal(await pending, 'cancel');

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('L2-10: RSpreadsheetController.attachCollabSession restores local TZ via collabLeave() on external disconnect and fatal error', async () => {
  let activeOffset = 420; // UTC+7 (Asia/Ho_Chi_Minh)
  const makeFakeEngine = () => {
    let tz = 0;
    return {
      set_timezone_offset_minutes(off) {
        tz = off;
      },
      get_timezone_offset_minutes() {
        return tz;
      },
      set_clock_unix_ms() {},
      set_locale() {},
      set_table_mode() {},
      set_theme_tokens() {},
      set_cell_coord_tags() {},
      set_selection() {},
      set_peers() {},
      set_collab_peer_id() {},
      collab_state_vector() {
        return new Uint8Array([1]);
      },
      collab_export_delta() {
        return new Uint8Array(0);
      },
      collab_import_delta() {
        return 0;
      },
      sheet_names() {
        return ['Sheet1'];
      },
      sheet_tab_colors() {
        return new Uint32Array([0]);
      },
      sheet_hidden_flags() {
        return new Uint8Array([0]);
      },
      sheet_ids() {
        return new Uint32Array([1]);
      },
      used_bounds() {
        return new Uint32Array([0, 0, 0, 0]);
      },
      ensure_grid() {},
      active_sheet() {
        return 0;
      },
      free() {},
    };
  };
  const fakeModule = {
    WorkbookEngine: Object.assign(
      function FakeWorkbookEngine() {
        return makeFakeEngine();
      },
      {
        load_bytes() {
          return makeFakeEngine();
        },
        join_room() {
          return makeFakeEngine();
        },
      },
    ),
    memory: new WebAssembly.Memory({ initial: 1 }),
  };

  const backend = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: fakeModule,
    timezoneOffsetMinutes: () => activeOffset,
    clockUnixMs: () => Date.UTC(2026, 11, 27, 22, 0, 0),
  });
  const controller = new RSpreadsheetController({ backend });
  assert.equal(backend.getTimezoneOffsetMinutes(), 420);

  let callbacks = null;
  const externalSession = {
    state: 'disconnected',
    subscribe(cb) {
      callbacks = cb;
      return () => {
        callbacks = null;
      };
    },
    async connect() {
      this.state = 'connected';
      callbacks?.onStateChange?.('connected');
      callbacks?.onWelcome?.({
        assignedPeerId: 7,
        colorSlot: 1,
        activePeers: [{ peerId: 2, displayName: 'Peer', colorSlot: 2, activeSheetId: 1 }],
      });
    },
    async disconnect() {
      this.state = 'disconnected';
      callbacks?.onStateChange?.('disconnected');
    },
    async sendDelta() {},
    sendPresence() {},
    updateLocalStateVector() {},
  };

  const detach = controller.attachCollabSession(externalSession, { ownsSession: false });

  // 1. Connecting switches workbook timezone to canonical room UTC (0).
  await externalSession.connect();
  await backend.whenReady?.();
  await Promise.resolve();
  assert.equal(backend.getTimezoneOffsetMinutes(), 0, 'Connected collab session must enforce UTC (0)');
  assert.equal(controller.activePeers.length, 1);

  // 2. Transient reconnecting MUST keep UTC (0) until session actually disconnects or fails.
  externalSession.state = 'reconnecting';
  callbacks?.onStateChange?.('reconnecting');
  assert.equal(backend.getTimezoneOffsetMinutes(), 0, 'Transient reconnecting must keep room UTC (0)');

  // 3. External session.disconnect() MUST call collabLeave() and restore local TZ (420).
  await externalSession.disconnect();
  assert.equal(
    backend.getTimezoneOffsetMinutes(),
    420,
    'External disconnect() must restore local timezone offset (420)',
  );
  assert.equal(controller.activePeers.length, 0);

  // 4. Re-connecting the same external session re-enters UTC (0), and fatal error restores local TZ (420).
  await externalSession.connect();
  await Promise.resolve();
  assert.equal(backend.getTimezoneOffsetMinutes(), 0, 'Re-joining room must enforce UTC (0) again');
  externalSession.state = 'error';
  callbacks?.onStateChange?.('error');
  assert.equal(
    backend.getTimezoneOffsetMinutes(),
    420,
    'Fatal session error must restore local timezone offset (420)',
  );
  assert.equal(controller.activePeers.length, 0);

  detach();
  backend.dispose();
});

test('L3-1a/1b/5/6/7/9 (Core): disposed reject, save-warning modal cancel, stale-WASM recovery, Escape stopPropagation, overlapping loadBytes guard, and view-flag edits', async () => {
  // 1. L3-1a: Disposed WasmBackendAdapter permanently rejects init() and saveXlsx() without resurrecting engine
  {
    let ctorCalls = 0;
    const makeFakeEng = () => ({
      set_timezone_offset_minutes() {},
      get_timezone_offset_minutes() { return 0; },
      set_clock_unix_ms() {},
      set_locale() {},
      set_table_mode() {},
      set_theme_tokens() {},
      set_cell_coord_tags() {},
      set_selection() {},
      set_peers() {},
      set_active_sheet() {},
      save_xlsx() { return new Uint8Array([0x50, 0x4b, 0x03, 0x04]); },
      sheet_names() { return ['Sheet1']; },
      sheet_tab_colors() { return new Uint32Array([0]); },
      sheet_hidden_flags() { return new Uint8Array([0]); },
      sheet_ids() { return new Uint32Array([1]); },
      used_bounds() { return new Uint32Array([0, 0, 0, 0]); },
      ensure_grid() {},
      active_sheet() { return 0; },
      free() {},
    });
    const fakeMod = {
      WorkbookEngine: Object.assign(
        function FakeEng() { ctorCalls += 1; return makeFakeEng(); },
        { load_bytes() { return makeFakeEng(); }, join_room() { return makeFakeEng(); } },
      ),
      memory: new WebAssembly.Memory({ initial: 1 }),
    };
    const adapter = new WasmBackendAdapter({ wasmModule: async () => fakeMod });
    await adapter.init();
    assert.equal(ctorCalls, 1);
    adapter.dispose();
    await assert.rejects(() => adapter.init(), /disposed/i);
    await assert.rejects(() => adapter.saveXlsx(), /disposed/i);
    assert.equal(ctorCalls, 1, 'disposed adapter must NEVER allocate a new WASM engine');
  }

  // 2. L3-1b: Built-in save-warning modal settles with 'cancel' on concurrent call and disconnectedCallback()
  {
    const dom = installPhase2DomMock();
    try {
      const el = dom.mountElement((elem) => { elem.setAttribute('locale', 'zh-CN'); });
      el.backend.getUnsupportedContent = () => ({
        hasUnsupported: true,
        protectedSheets: [],
        externalFormulaCount: 0,
        externalFormulaSheets: [],
        controlCount: 1,
        controlSheets: ['Sheet1'],
        oleObjectCount: 0,
        oleObjectSheets: [],
      });

      // Concurrent confirmOverwriteSave: p1 MUST settle with 'cancel' when p2 opens
      const p1 = el.confirmOverwriteSave({ showSaveAs: false });
      const p2 = el.confirmOverwriteSave({ showSaveAs: false });
      const r1 = await Promise.race([
        p1,
        new Promise((res) => setTimeout(() => res('HUNG'), 80)),
      ]);
      assert.equal(r1, 'cancel', 'Superseded save-warning modal must settle with cancel, never hang');

      // Disconnecting element while p2 is open MUST settle p2 with 'cancel'
      el.disconnectedCallback();
      const r2 = await Promise.race([
        p2,
        new Promise((res) => setTimeout(() => res('HUNG'), 80)),
      ]);
      assert.equal(r2, 'cancel', 'disconnectedCallback() must cancel pending save-warning modal');
    } finally {
      dom.restore();
    }
  }

  // 3. L3-5: Multi-instance stale WASM binding recovery on resize/render and loadBytes()
  {
    let generation = 0;
    let loadModuleCalls = 0;
    const makeBinding = () => {
      const myGen = generation;
      loadModuleCalls += 1;
      const guard = () => {
        if (myGen !== generation) {
          throw Object.assign(new Error('WASM engine was reset or freed.'), {
            code: 'WASM_NOT_INITIALIZED',
          });
        }
      };
      const makeEng = () => ({
        set_timezone_offset_minutes() { guard(); },
        get_timezone_offset_minutes() { guard(); return 0; },
        set_clock_unix_ms() { guard(); },
        set_locale() { guard(); },
        set_table_mode() { guard(); },
        set_theme_tokens() { guard(); },
        set_cell_coord_tags() { guard(); },
        set_selection() { guard(); },
        set_peers() { guard(); },
        render_viewport() { guard(); return 0; },
        render_buffer_ptr() { guard(); return 0; },
        sheet_names() { guard(); return ['Sheet1']; },
        sheet_tab_colors() { guard(); return new Uint32Array([0]); },
        sheet_hidden_flags() { guard(); return new Uint8Array([0]); },
        sheet_ids() { guard(); return new Uint32Array([1]); },
        used_bounds() { guard(); return new Uint32Array([0, 0, 0, 0]); },
        ensure_grid() { guard(); },
        active_sheet() { guard(); return 0; },
        free() {},
      });
      return {
        isStale: () => myGen !== generation,
        WorkbookEngine: Object.assign(
          function GenEng() { guard(); return makeEng(); },
          {
            load_bytes() { guard(); return makeEng(); },
            join_room() { guard(); return makeEng(); },
          },
        ),
        memory: new WebAssembly.Memory({ initial: 1 }),
      };
    };

    const sibling = new WasmBackendAdapter({ wasmModule: async () => makeBinding() });
    await sibling.init();
    assert.equal(loadModuleCalls, 1);

    // Simulate another tab triggering WASM trap reset!
    generation += 1;

    // Sibling renderViewportFrame (as called by resize()) MUST NOT throw uncaught!
    const fallbackFrame = sibling.renderViewportFrame(0, 0, 0, 400, 300, 1);
    assert.ok(fallbackFrame instanceof Uint8Array);

    // Sibling loadBytes() MUST detect stale generation and succeed on the FIRST call!
    await sibling.loadBytes(new Uint8Array([0x50, 0x4b, 0x03, 0x04]), false);
    assert.equal(loadModuleCalls, 2);
    sibling.dispose();
  }

  // 4. L3-6: InputController stops Escape propagation ONLY when consumed by active state
  {
    const backend = new StandaloneLightBackend();
    const ta = createMockTextarea();
    const input = new SpreadsheetInputController({ backend, textarea: ta });
    input.selectCell(0, 0);

    // Idle Escape (nothing active) -> does NOT stopPropagation so host modal can still close if idle
    let stoppedIdle = false;
    const handledIdle = input.handleKeyDown({
      key: 'Escape',
      preventDefault() {},
      stopPropagation() { stoppedIdle = true; },
    });
    assert.equal(handledIdle, false);
    assert.equal(stoppedIdle, false);

    // Active inline edit Escape -> MUST call stopPropagation()
    input.startEdit({ byTyping: false });
    let stoppedEdit = false;
    const handledEdit = input.handleKeyDown({
      key: 'Escape',
      preventDefault() {},
      stopPropagation() { stoppedEdit = true; },
    });
    assert.equal(handledEdit, true);
    assert.equal(stoppedEdit, true, 'Escape cancelling inline edit must stopPropagation for Bootstrap modal');
    assert.equal(input.isEditing, false);

    // Active copy marching-ants Escape -> MUST call stopPropagation()
    input.copySelection();
    let stoppedCopy = false;
    const handledCopy = input.handleKeyDown({
      key: 'Escape',
      preventDefault() {},
      stopPropagation() { stoppedCopy = true; },
    });
    assert.equal(handledCopy, true);
    assert.equal(stoppedCopy, true, 'Escape clearing marching ants must stopPropagation for Bootstrap modal');

    input.dispose();
  }

  // 5. L3-7: Superseded slow loadBytes() MUST NOT clobber newer load's edit, selection, scroll, or emit 'load'
  {
    // 5a. WasmBackendAdapter + reportEdits: superseded slow .xls loadBytes emits 0 extra { kind: 'load' }
    let resolveSlowXls;
    const slowXlsPromise = new Promise((res) => { resolveSlowXls = res; });
    const wasmBackend = new WasmBackendAdapter({
      wasmModule: { WorkbookEngine: EngineStub, memory: EngineStub.memory },
      xlsLazyLoader: async () => ({ kind: 'xlsx-bytes', bytes: await slowXlsPromise }),
    });
    const loadEdits = [];
    wasmBackend.subscribeEdits((e) => { if (e.kind === 'load') loadEdits.push(e); });
    const ole2Bytes = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    const fastXlsxBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x02]);
    const pSlowWasm = wasmBackend.loadBytes(ole2Bytes, false);
    await wasmBackend.loadBytes(fastXlsxBytes, false);
    assert.equal(loadEdits.length, 1);
    resolveSlowXls(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x01]));
    await pSlowWasm;
    assert.equal(loadEdits.length, 1, 'Superseded WasmBackendAdapter.loadBytes must NOT emit a second { kind: "load" } edit');
    wasmBackend.dispose();

    // 5b. RSpreadsheetElement.loadBytes: superseded slow load MUST NOT cancel edit or reset selection/scroll
    const dom = installPhase2DomMock();
    try {
      const el = dom.mountElement();
      const origLoad = el.backend.loadBytes.bind(el.backend);
      let resolveSlowEl;
      let loadCalls = 0;
      el.backend.loadBytes = async (bytes, recalc, opts) => {
        loadCalls += 1;
        if (loadCalls === 1) {
          await new Promise((res) => { resolveSlowEl = res; });
          return;
        }
        return origLoad(bytes, recalc, opts);
      };

      const pSlowEl = el.loadBytes(ole2Bytes, false);
      await el.loadBytes(new TextEncoder().encode('A,B\n1,2\n'), false);

      // User moves to D4, scrolls to 120, and begins typing '8'
      el.inputController.selectCell(3, 3);
      el.renderer.setViewport({ scrollY: 120 }, false);
      el.inputController.startEdit({ byTyping: true, initialChar: '8' });
      assert.equal(el.inputController.isEditing, true);

      // Now stale slow load finishes!
      resolveSlowEl();
      await pSlowEl;

      assert.equal(el.inputController.isEditing, true, 'Superseded loadBytes must NOT cancel/commit in-progress edit');
      assert.deepEqual(el.inputController.currentActiveCell, { row: 3, col: 3 }, 'Superseded loadBytes must NOT reset selection to A1');
      assert.equal(el.renderer.viewport.scrollY, 120, 'Superseded loadBytes must NOT reset scrollY to 0');

      el.disconnectedCallback();
    } finally {
      dom.restore();
    }
  }

  // 6. L3-8 (TS): same-workbook fallback paste routes to paste_cells_same_workbook (not paste_cells_with_values)
  {
    const calls = [];
    class PasteSpyEngine extends EngineStub {
      sheet_metrics() { return [100, 26, 22, 100, 44, 24, 0, 0, 0, 0, 2600, 2200]; }
      merges() { return new Uint32Array(0); }
      row_offset_px(_s, r) { return r * 22; }
      col_offset_px(_s, c) { return c * 100; }
      row_height_px() { return 22; }
      col_width_px() { return 100; }
      cell_snapshot() { return JSON.stringify({ displayText: '', valueKind: 'empty', style: {} }); }
      paste() { return new Uint32Array(0); }
      paste_cells_same_workbook(_s, _t, _o, tsv) {
        calls.push({ fn: 'paste_cells_same_workbook', tsv });
        return new Uint32Array([2, 2, 2, 2]);
      }
      paste_cells_with_values(_s, _t, _o, tsv) {
        calls.push({ fn: 'paste_cells_with_values', tsv });
        return new Uint32Array([2, 2, 2, 2]);
      }
      paste_cells(_s, _t, _o, tsv) {
        calls.push({ fn: 'paste_cells', tsv });
        return new Uint32Array([2, 2, 2, 2]);
      }
    }
    const backend = new WasmBackendAdapter({
      localeId: 'en-US',
      wasmModule: { WorkbookEngine: PasteSpyEngine, memory: EngineStub.memory },
    });
    const ta = createMockTextarea();
    const input = new SpreadsheetInputController({ backend, textarea: ta });
    input.selectCell(2, 2);
    const wbId = backend.getWorkbookInstanceId();

    // Same-workbook paste when native self.clip is empty -> MUST call paste_cells_same_workbook preserving =[1]PriceList!B2
    input.pasteClipboardData({
      html: `<table data-rs-wb="${wbId}"><tr><td data-rs-formula="=[1]PriceList!B2">128.5</td></tr></table>`,
      plainText: '128.5',
    });
    assert.equal(calls.length, 1);
    assert.equal(calls[0].fn, 'paste_cells_same_workbook');
    assert.equal(calls[0].tsv, '=[1]PriceList!B2');

    // Cross-workbook paste -> MUST strip formula and route to paste_cells_with_values
    input.pasteClipboardData({
      html: '<table data-rs-wb="wb-other"><tr><td data-rs-formula="=[1]PriceList!B2">128.5</td></tr></table>',
      plainText: '128.5',
    });
    assert.equal(calls.length, 2);
    assert.equal(calls[1].fn, 'paste_cells_with_values');
    assert.equal(calls[1].tsv, '128.5');

    input.dispose();
    backend.dispose();
  }

  // 7. #171 & #179: Fast init/auto-init -> dispose() before wasmModule resolves never logs
  //    console.error, never allocates WorkbookEngine, never rejects in-flight init() (React StrictMode),
  //    while concurrent/subsequent saveXlsx()/saveCsv() and subsequent init() still reject BACKEND_DISPOSED
  {
    let resolveMod;
    let ctorCalls = 0;
    const errors = [];
    const origConsoleError = console.error;
    console.error = (...args) => errors.push(args);
    try {
      const makeCountingMod = () => ({
        WorkbookEngine: Object.assign(
          function CountingEng() { ctorCalls += 1; return new EngineStub(); },
          { load_bytes() { return new EngineStub(); }, join_room() { return new EngineStub(); } },
        ),
        memory: EngineStub.memory,
      });

      // 7a. Auto-init via renderViewportFrame -> immediate dispose()
      const autoAdapter = new WasmBackendAdapter({
        wasmModule: () => new Promise((res) => { resolveMod = res; }),
      });
      autoAdapter.renderViewportFrame(0, 0, 0, 200, 120, 1);
      autoAdapter.dispose();
      resolveMod?.(makeCountingMod());
      await new Promise((r) => setTimeout(r, 15));
      assert.equal(errors.length, 0, 'Fast init->dispose must not log console.error for BACKEND_DISPOSED');
      assert.equal(ctorCalls, 0, 'Disposed adapter must never construct WorkbookEngine when wasmModule resolves');

      // 7b. Explicit init() + concurrent saveXlsx() -> dispose() mid-load (React StrictMode unmount pattern)
      let resolveReactMod;
      const reactAdapter = new WasmBackendAdapter({
        wasmModule: () => new Promise((res) => { resolveReactMod = res; }),
      });
      const inFlightInit = reactAdapter.init();
      const inFlightSave = reactAdapter.saveXlsx();
      reactAdapter.dispose();
      resolveReactMod?.(makeCountingMod());
      await assert.doesNotReject(() => inFlightInit, 'In-flight init() interrupted by dispose() must resolve quietly');
      await assert.rejects(() => inFlightSave, (err) => err?.code === 'BACKEND_DISPOSED');
      await assert.rejects(() => reactAdapter.init(), (err) => err?.code === 'BACKEND_DISPOSED');
      await assert.rejects(() => reactAdapter.saveXlsx(), (err) => err?.code === 'BACKEND_DISPOSED');
      await assert.rejects(() => reactAdapter.saveCsv(0), (err) => err?.code === 'BACKEND_DISPOSED');
      assert.equal(ctorCalls, 0, 'In-flight init() interrupted by dispose() must not allocate WorkbookEngine');
    } finally {
      console.error = origConsoleError;
    }
  }

  // 8. #172 #1/#2/#4/#5: Sheet-tab rename Escape stopPropagation, overlapping loadBytes indicator
  //    balance (both orders), stale-WASM view flags via liveEngine(), and rs-view-change event
  {
    // 8a. #172 #4: setSheetShowGridlines / setSheetShowFormulas tolerate stale WASM binding cleanly
    let staleGen = 0;
    const makeStaleMod = () => {
      const myGen = staleGen;
      const guard = () => {
        if (myGen !== staleGen) {
          throw Object.assign(new Error('WASM engine was reset or freed.'), { code: 'WASM_NOT_INITIALIZED' });
        }
      };
      const eng = Object.assign(new EngineStub(), {
        get_sheet_view_flags() { guard(); return JSON.stringify({ showGridlines: true, showFormulas: false }); },
        set_sheet_show_gridlines() { guard(); return true; },
        set_sheet_show_formulas() { guard(); return true; },
      });
      return {
        isStale: () => myGen !== staleGen,
        WorkbookEngine: Object.assign(
          function GenViewEng() { guard(); return eng; },
          { load_bytes() { guard(); return eng; }, join_room() { guard(); return eng; } },
        ),
        memory: EngineStub.memory,
      };
    };
    const staleAdapter = new WasmBackendAdapter({ wasmModule: async () => makeStaleMod() });
    await staleAdapter.init();
    staleGen += 1;
    assert.doesNotThrow(() => staleAdapter.setSheetShowGridlines(0, false));
    assert.doesNotThrow(() => staleAdapter.setSheetShowFormulas(0, true));
    staleAdapter.dispose();

    // 8b. #172 #1: Inline sheet-tab rename Escape stops propagation
    const dom = installPhase2DomMock();
    try {
      const el = dom.mountElement();
      const firstTab = el.shadowRoot.querySelector('.rs-sheet-tab');
      assert.ok(firstTab, 'Expected initial sheet tab');
      firstTab.dispatchEvent({ type: 'dblclick', preventDefault() {}, stopPropagation() {} });
      const renameInput = el.shadowRoot.querySelector('.rs-tab-rename-input');
      assert.ok(renameInput, 'Double-clicking sheet tab must open inline rename input');
      let tabEscStopped = false;
      renameInput.dispatchEvent({
        type: 'keydown',
        key: 'Escape',
        preventDefault() {},
        stopPropagation() { tabEscStopped = true; },
      });
      assert.equal(tabEscStopped, true, 'Inline sheet-tab rename Escape must call stopPropagation()');

      // 8c. #172 #2: Overlapping loadBytes balances loading indicator in BOTH completion orders
      const prevDelay = RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS;
      RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS = 0;
      try {
        const origLoad = el.backend.loadBytes.bind(el.backend);
        let loadSeq = 0;
        let res1;
        let res2;
        el.backend.loadBytes = async (bytes, recalc, opts) => {
          loadSeq += 1;
          const idx = loadSeq;
          if (idx === 1) {
            await new Promise((r) => { res1 = r; });
            return;
          }
          if (idx === 2) {
            await new Promise((r) => { res2 = r; });
            return origLoad(bytes, recalc, opts);
          }
          if (idx === 3) {
            await new Promise((r) => { res1 = r; });
            return;
          }
          return origLoad(bytes, recalc, opts);
        };
        const sampleCsv = new TextEncoder().encode('H\n1\n');

        // Order A: Load 1 superseded & finishes BEFORE Load 2 -> overlay must stay active until Load 2 completes
        const pA1 = el.loadBytes(sampleCsv, false);
        const pA2 = el.loadBytes(sampleCsv, false);
        await new Promise((r) => setTimeout(r, 10));
        assert.equal(el.shadowRoot.querySelector('.rs-loading-overlay').hidden, false);
        res1();
        await pA1;
        assert.equal(
          el.shadowRoot.querySelector('.rs-loading-overlay').hidden,
          false,
          'Superseded Load 1 finishing early must NOT hide Load 2 loading overlay',
        );
        res2();
        await pA2;
        assert.equal(
          el.shadowRoot.querySelector('.rs-loading-overlay').hidden,
          true,
          'Loading overlay must hide once latest Load 2 finishes',
        );

        // Order B: Fast Load 4 finishes BEFORE slow Load 3 -> overlay must hide immediately (never stuck)
        const pB3 = el.loadBytes(sampleCsv, false);
        const pB4 = el.loadBytes(sampleCsv, false);
        await pB4;
        assert.equal(
          el.shadowRoot.querySelector('.rs-loading-overlay').hidden,
          true,
          'Fast latest load finishing before slow superseded load must clear loading overlay immediately',
        );
        res1();
        await pB3;
        assert.equal(el.shadowRoot.querySelector('.rs-loading-overlay').hidden, true);
      } finally {
        RSpreadsheetElement.LOADING_OVERLAY_DELAY_MS = prevDelay;
      }

      // 8d. #172 #5: syncViewState & Ctrl+` dispatch rs-view-change without firing subscribeEdits
      const viewEvents = [];
      let editCount = 0;
      el.addEventListener('rs-view-change', (ev) => viewEvents.push(ev.detail));
      const unsub = el.backend.subscribeEdits(() => { editCount += 1; });
      const host = el.featureHost();
      el.backend.setSheetShowGridlines(0, false);
      host.syncViewState();
      el.inputController.handleKeyDown({ key: '`', code: 'Backquote', ctrlKey: true, preventDefault() {} });
      assert.equal(editCount, 0, 'Local view flag toggles must NOT fire subscribeEdits / collab broadcast');
      assert.equal(viewEvents.length, 2, 'syncViewState and Ctrl+` must dispatch rs-view-change');
      assert.equal(viewEvents[0].sheetIndex, 0);
      assert.equal(el.backend.getSheetViewFlags(0).showFormulas, true);
      unsub();

      el.disconnectedCallback();
    } finally {
      dom.restore();
    }
  }
});

test('Loop 4 (L4-6, L4-7, L4-10): confirmOverwriteSave respondWith, all 28 [WASM_*] zh-CN errors + vi-VN dòng + locale print footer, and dark-theme CSS tokens', async () => {
  // 1. L4-10: Dark-theme selector on .rs-formula-status-badge and defined loading-overlay backdrop token
  const css = buildSpreadsheetShadowCss();
  assert.match(
    css,
    /\.rs-stale-chip \{[^}]*background: var\(--rs-warning-soft\);[^}]*color: var\(--rs-warning\);/,
    'Formula badge must take both themes from the warning tokens',
  );
  assert.equal(
    css.includes('.rs-root[data-theme="dark"] .rs-formula-status-badge'),
    false,
    'Typo selector [data-theme="dark"] must be removed',
  );
  assert.equal(css.includes('--rs-bg-canvas'), false, 'Undefined token --rs-bg-canvas must not appear in shadow CSS');
  assert.ok(
    css.includes('var(--rs-grid-bg, var(--rs-surface))'),
    'Loading overlay must use defined grid/surface background token',
  );

  // 2. L4-7 + Hạng mục 1: Empty default print header/footer (100% margin-flush) + locale-aware preset helpers
  assert.equal(defaultPrintFooterTemplate('vi-VN'), 'Trang &P / &N');
  assert.equal(defaultPrintFooterTemplate('en-US'), 'Page &P / &N');
  assert.equal(defaultPrintFooterTemplate('zh-CN'), '第 &P / &N 页');

  const ctrlEn = new RSpreadsheetController({ locale: 'en-US' });
  assert.equal(ctrlEn.printSetup.headerTemplate, '');
  assert.equal(ctrlEn.printSetup.footerTemplate, '');
  const htmlDefaultFlush = ctrlEn.generatePrintHtml('Budget');
  assert.equal(htmlDefaultFlush.includes('<header'), false, 'Default print HTML must omit header');
  assert.equal(htmlDefaultFlush.includes('<footer'), false, 'Default print HTML must omit footer');

  ctrlEn.updatePrintSetup({ footerTemplate: defaultPrintFooterTemplate('en-US') });
  const htmlEn = ctrlEn.generatePrintHtml('Budget');
  assert.ok(htmlEn.includes('Page 1 / 1'), 'en-US preset print HTML must use English page footer');
  assert.equal(htmlEn.includes('Trang 1 / 1'), false, 'en-US print HTML must not leak Vietnamese footer');

  ctrlEn.setLocale('zh-CN');
  ctrlEn.updatePrintSetup({ footerTemplate: defaultPrintFooterTemplate('zh-CN') });
  const htmlZh = ctrlEn.generatePrintHtml('预算表');
  assert.ok(htmlZh.includes('第 1 / 1 页'), 'zh-CN preset print HTML must use Chinese page footer');
  assert.equal(htmlZh.includes('Trang 1 / 1'), false, 'zh-CN print HTML must not leak Vietnamese footer');

  ctrlEn.setLocale('vi-VN');
  ctrlEn.updatePrintSetup({ footerTemplate: defaultPrintFooterTemplate('vi-VN') });
  const htmlVi = ctrlEn.generatePrintHtml('Báo cáo');
  assert.ok(htmlVi.includes('Trang 1 / 1'), 'vi-VN preset print HTML must use Vietnamese page footer');

  ctrlEn.updatePrintSetup({ footerTemplate: 'CONFIDENTIAL &P/&N' });
  ctrlEn.setLocale('en-US');
  assert.ok(ctrlEn.generatePrintHtml('Report').includes('CONFIDENTIAL 1/1'), 'Custom footerTemplate must persist across locale switch');

  // Direct generatePrintDocumentHtml(..., undefined, { locale }) defaults to clean margin-flush '' and honors explicit preset templates
  const snapDirect = ctrlEn.backend.getPrintSheetSnapshot(0, 'Direct');
  const directDefaultEmpty = generatePrintDocumentHtml(snapDirect, undefined, { locale: 'en-US' });
  assert.equal(directDefaultEmpty.includes('<footer'), false, 'Default generatePrintDocumentHtml must suppress footer');
  const directEn = generatePrintDocumentHtml(
    snapDirect,
    { ...ctrlEn.printSetup, footerTemplate: defaultPrintFooterTemplate('en-US') },
    { locale: 'en-US' },
  );
  assert.ok(directEn.includes('Page 1 / 1'), 'Explicit en-US footer preset must emit English footer');
  const directZh = generatePrintDocumentHtml(
    snapDirect,
    { ...ctrlEn.printSetup, footerTemplate: defaultPrintFooterTemplate('zh-CN') },
    { locale: 'zh-CN' },
  );
  assert.ok(directZh.includes('第 1 / 1 页'), 'Explicit zh-CN footer preset must emit Chinese footer');

  // 3. L4-7: All 28 [WASM_*] error codes localize cleanly in zh-CN (0 leaked English sentences) and vi-VN uses "dòng"
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => elem.setAttribute('locale', 'zh-CN'));
    const allWasmSamples = [
      '[WASM_EMPTY_INPUT] Dữ liệu đầu vào rỗng (0 byte) / Input buffer is empty (0 bytes).',
      '[WASM_INPUT_TOO_LARGE] Kích thước tệp (150000000 byte) vượt giới hạn (134217728 byte) / Input size (150000000 bytes) exceeds safe WASM memory limit (134217728 bytes).',
      '[WASM_DECOMPRESSION_LIMIT] Vượt quá 1536 MiB / Unpacked spreadsheet data exceeds the safe memory limit (1536 MiB).',
      '[WASM_LEGACY_XLS] Tệp .xls cổ điển / Legacy OLE2 .xls detected; route through @rspreadsheet/wasm-xls.',
      '[WASM_ENCRYPTED] Bảng tính mã hóa / Workbook is password-protected; remove encryption before opening.',
      '[WASM_SHEET_OUT_OF_RANGE] Chỉ số 5 / Sheet index 5 is out of range (0..2).',
      '[WASM_CELL_OUT_OF_BOUNDS] Tọa độ ô (1048576, 0) vượt giới hạn lưới Excel (1048576 hàng × 16384 cột) / Cell (1048576, 0) exceeds Excel grid bounds.',
      '[WASM_SORT_MERGED_CELLS] Ô gộp / The merged cells in the range differ in size; unmerge them, then sort again.',
      '[WASM_MERGED_CELLS] Ô gộp / The range contains merged cells; unmerge them, then try again.',
      '[WASM_FILTER_COUNT] Nhập số / Enter a number from 1 up.',
      '[WASM_TOO_MANY_GROUPS] Quá nhiều tổng phụ / The grouping column gives too many subtotals.',
      '[WASM_FILTER_VALUE] Nhập số / Enter a valid number or date to filter this column.',
      '[WASM_INVALID_RULE_VALUE] Giá trị “abc” không hợp lệ / “abc” is not a valid value; enter a number, a date or a formula starting with =.',
      '[WASM_LIST_ITEM_COMMA] Mục “a,b” chứa dấu phẩy / “a,b” contains a comma; put the list in cells.',
      '[WASM_LIST_TOO_LONG] Danh sách dài quá 255 / The list is longer than 255 characters.',
      '[WASM_INVALID_NAME] Tên “1Bad” không hợp lệ / “1Bad” is not a valid name.',
      '[WASM_INVALID_RULE] Quy tắc không hợp lệ (missing min) / Invalid rule (missing min).',
      '[WASM_LAST_VISIBLE_SHEET] Trang tính cuối / A workbook must contain at least one visible sheet; unhide another sheet, then hide this one.',
      '[WASM_PASTE_DOES_NOT_FIT] Vùng dán vượt quá hàng hoặc cột cuối cùng / The pasted area reaches past the last row or column; select another starting cell, then paste again.',
      '[WASM_CUT_CELLS_GONE] Đã cắt / The cut cells are no longer in the workbook; cut again, then paste.',
      '[WASM_SERIES_START] Ô đầu tiên / The first selected cell must contain a number or a date.',
      '[WASM_SERIES_STOP] Điểm kết thúc / The selection has no end.',
      '[WASM_SERIES_NUMBER] Bước nhảy / The step and stop values must be numbers or dates.',
      '[WASM_FORMULA_ERROR] Công thức lỗi tại vị trí byte 3: unexpected / Invalid formula syntax at byte 3: unexpected.',
      '[WASM_INVALID_EXTERNAL_LINK] Không có liên kết [2] / This workbook has no external workbook links; external reference [2] is not allowed.',
      '[WASM_IO_ERROR] Lỗi IO (invalid zip archive) / Spreadsheet I/O error (invalid zip archive).',
      '[WASM_WORKBOOK_ERROR] Thao tác lỗi (duplicate worksheet name: "Sheet1") / Workbook constraint error (duplicate worksheet name: "Sheet1").',
      '[WASM_COLLAB_ERROR] Lỗi đồng bộ (bad frame) / CRDT synchronization error (bad frame).',
      '[WASM_CUT_FILTERED_ROWS] Không thể cắt hoặc di chuyển vùng ô chứa dòng đang ẩn bởi bộ lọc / Cannot cut or move a range across rows hidden by a filter; clear the filter or select contiguous visible rows, then try again.',
    ];
    const cjkRe = /[\u4E00-\u9FFF]/;
    const leakedEnRe = /(The merged cells|The range contains|A workbook must|The pasted area|The cut cells|Cannot cut or move|Input buffer is empty|Workbook is password-protected|Sheet index|exceeds Excel grid bounds|Spreadsheet I\/O error|Workbook constraint error|CRDT synchronization error)/i;
    for (const sample of allWasmSamples) {
      const zh = el.localizeEngineMessage(sample);
      assert.ok(cjkRe.test(zh), `zh-CN error must contain Chinese for ${sample}, got: ${zh}`);
      assert.equal(leakedEnRe.test(zh), false, `zh-CN error must not leak English for ${sample}, got: ${zh}`);
    }

    el.setAttribute('locale', 'vi-VN');
    const viBounds = el.localizeEngineMessage(allWasmSamples[6]);
    const viPaste = el.localizeEngineMessage(allWasmSamples[18]);
    assert.equal(/\bhàng\b/i.test(viBounds), false, `vi-VN bounds must use dòng, got: ${viBounds}`);
    assert.ok(viBounds.includes('dòng'));
    assert.equal(/\bhàng\b/i.test(viPaste), false, `vi-VN paste must use dòng, got: ${viPaste}`);
    assert.ok(viPaste.includes('dòng'));

    // 4. L4-6: confirmOverwriteSave() honors ev.detail.respondWith('continue' | 'save-as' | 'cancel' | 'prompt')
    el.backend.getUnsupportedContent = () => ({
      hasUnsupported: true,
      protectedSheets: [],
      externalFormulaCount: 0,
      externalFormulaSheets: [],
      controlCount: 1,
      controlSheets: ['Sheet1'],
      oleObjectCount: 0,
      oleObjectSheets: [],
      unshiftedFormulaCount: 0,
      unshiftedFormulaSheets: [],
    });

    for (const expected of ['continue', 'save-as', 'cancel']) {
      const handler = (ev) => {
        ev.preventDefault();
        ev.detail.respondWith(Promise.resolve(expected));
      };
      el.addEventListener('rs-save-warning', handler);
      const got = await el.confirmOverwriteSave({ format: 'xlsx' });
      el.removeEventListener('rs-save-warning', handler);
      assert.equal(got, expected, `respondWith(${expected}) must resolve to ${expected}`);
    }

    // Legacy preventDefault()-only (no respondWith) still returns 'cancel'
    const legacyHandler = (ev) => ev.preventDefault();
    el.addEventListener('rs-save-warning', legacyHandler);
    assert.equal(await el.confirmOverwriteSave({ format: 'xlsx' }), 'cancel');
    el.removeEventListener('rs-save-warning', legacyHandler);

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('Loop 4 Desktop Bridge (L4-2, L4-3, L4-4, L4-5, L4-7, L4-8): save-warning tab-switch lock, unshifted survival, rs-view-change dirty, fromAsyncOpen balance & 3-locale i18n', async () => {
  const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..', '..');
  const bridgeSrc = joinBridge(path.join(repoRoot, 'apps', 'desktop', 'ui'));
  const indexHtml = fs.readFileSync(path.join(repoRoot, 'apps', 'desktop', 'ui', 'index.html'), 'utf8');

  // Verify index.html declares all close-dialog / region IDs localized via applyLocale()
  for (const id of [
    'rs-desktop-actions',
    'btn-lan-inactive-close',
    'btn-lan-active-collapse',
    'rs-print-preview-pane',
    'btn-print-cancel',
  ]) {
    assert.ok(indexHtml.includes(`id="${id}"`), `index.html must include id="${id}"`);
  }

  // Strip ESM imports from desktop-bridge.js and run in an isolated VM with mock Desktop DOM & IPC host
  const runnableSrc = bridgeSrc
    .replace(/import\s*\{[\s\S]*?\}\s*from\s*'@rspreadsheet\/core';\s*/, '')
    .replace(/import\s*\{[\s\S]*?\}\s*from\s*'@rspreadsheet\/collab';\s*/, '');

  const listeners = { win: new Map(), webview: new Map() };
  const makeNode = (tag, id = '', attrs = {}) => {
    const node = {
      tagName: tag.toUpperCase(),
      id,
      attrs: new Map(Object.entries(attrs)),
      dataset: {},
      classList: {
        _set: new Set((attrs.class || '').split(/\s+/).filter(Boolean)),
        add(c) { this._set.add(c); },
        remove(c) { this._set.delete(c); },
        contains(c) { return this._set.has(c); },
      },
      children: [],
      parentElement: null,
      textContent: '',
      innerHTML: '',
      value: attrs.value || '',
      title: '',
      hidden: false,
      disabled: false,
      checked: Boolean(attrs.checked),
      open: false,
      _listeners: new Map(),
      addEventListener(type, fn) {
        if (!this._listeners.has(type)) this._listeners.set(type, new Set());
        this._listeners.get(type).add(fn);
      },
      removeEventListener(type, fn) {
        this._listeners.get(type)?.delete(fn);
      },
      dispatchEvent(ev) {
        for (const fn of [...(this._listeners.get(ev.type) ?? [])]) fn(ev);
      },
      setAttribute(k, v) { this.attrs.set(k, String(v)); },
      getAttribute(k) { return this.attrs.has(k) ? this.attrs.get(k) : null; },
      removeAttribute(k) { this.attrs.delete(k); },
      appendChild(c) { c.parentElement = this; this.children.push(c); return c; },
      append(...cs) { for (const c of cs) this.appendChild(c); },
      querySelector(sel) { return this.querySelectorAll(sel)[0] ?? null; },
      querySelectorAll(sel) {
        const out = [];
        const walk = (n) => {
          for (const c of n.children || []) {
            if (
              (sel.startsWith('.') && c.classList?.contains(sel.slice(1))) ||
              (sel === 'span' && c.tagName === 'SPAN') ||
              (sel === 'strong' && c.tagName === 'STRONG') ||
              (sel.startsWith('option[value="') &&
                c.tagName === 'OPTION' &&
                c.value === sel.slice(14, -2))
            ) {
              out.push(c);
            }
            walk(c);
          }
        };
        walk(this);
        return out;
      },
      showModal() { this.open = true; },
      close() { this.open = false; },
      focus() {},
      scrollIntoView() {},
    };
    return node;
  };

  const nodesById = new Map();
  const reg = (tag, id, attrs = {}) => {
    const n = makeNode(tag, id, attrs);
    if (id) nodesById.set(id, n);
    return n;
  };

  // Build key DOM nodes matching apps/desktop/ui/index.html
  let mockContentVersion = 1;
  let mockShowGridlines = true;
  let mockLoadedBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x01]);
  let mockUnsupported = { hasUnsupported: false };
  let loadingIndicatorDepth = 0;
  const shownErrors = [];

  const rsHost = reg('r-spreadsheet', 'rs-host', { locale: 'vi-VN', theme: 'light' });
  rsHost.backend = {
    getContentVersion: () => mockContentVersion,
    getActiveSheetIndex: () => 0,
    listSheets: () => [{ id: 1, index: 0, name: 'Sheet1' }],
    getSheetViewFlags: () => ({ showGridlines: mockShowGridlines, showFormulas: false }),
  };
  rsHost.controller = {
    generatePrintHtml: (_t, setup) => `<html><body>${setup.footerTemplate || ''}</body></html>`,
  };
  rsHost.loadBytes = async (bytes) => {
    mockLoadedBytes = new Uint8Array(bytes);
    mockContentVersion += 1;
    mockUnsupported = { hasUnsupported: false };
  };
  rsHost.saveXlsx = async () => mockLoadedBytes;
  rsHost.getUnsupportedContent = () => mockUnsupported;
  rsHost.clearUnsupportedContent = () => { mockUnsupported = { hasUnsupported: false }; };
  rsHost.beginLoadingIndicator = () => { loadingIndicatorDepth += 1; };
  rsHost.endLoadingIndicator = (force) => { loadingIndicatorDepth = force ? 0 : Math.max(0, loadingIndicatorDepth - 1); };
  rsHost.showErrorMessage = (msg) => { shownErrors.push(msg); };
  rsHost.setAnimationsPaused = () => {};

  reg('div', 'rs-print-host');
  const tabListEl = reg('div', 'rs-doc-tabs');
  const toastEl = reg('div', 'rs-toast');
  const recoveryBanner = reg('div', 'rs-recovery-banner');
  recoveryBanner.appendChild(makeNode('strong'));
  reg('span', 'rs-recovery-summary');
  reg('button', 'btn-recovery-restore');
  reg('button', 'btn-recovery-discard');
  reg('nav', 'rs-desktop-actions');
  reg('button', 'btn-new-tab');
  reg('button', 'btn-toggle-theme');
  reg('svg', 'icon-theme-sun');
  reg('svg', 'icon-theme-moon');
  reg('select', 'rs-locale-select', { value: 'vi-VN' });

  const lanDialog = reg('dialog', 'rs-lan-dialog');
  reg('h2', 'lan-dialog-title');
  const lanInactivePanel = reg('div', 'lan-inactive-panel');
  lanInactivePanel.appendChild(makeNode('p', '', { class: 'rs-dialog-desc' }));
  reg('button', 'btn-lan-inactive-close', { 'data-close-dialog': 'rs-lan-dialog' });
  reg('button', 'btn-lan-start');
  reg('div', 'lan-active-panel');
  reg('div', 'lan-qr-box');
  reg('input', 'lan-url-input');
  reg('code', 'lan-pin-display');
  reg('span', 'lan-peer-summary');
  reg('button', 'btn-copy-lan-url');
  reg('button', 'btn-copy-lan-pin');
  reg('button', 'btn-lan-active-collapse', { 'data-close-dialog': 'rs-lan-dialog' });
  reg('button', 'btn-lan-stop');

  const printDialog = reg('dialog', 'rs-print-dialog');
  reg('h2', 'print-dialog-title');
  const paperSel = reg('select', 'print-paper-size', { value: 'A4' });
  for (const v of ['A4', 'Letter', 'A3', 'Legal']) {
    paperSel.appendChild(makeNode('option', '', { value: v }));
  }
  const orientSel = reg('select', 'print-orientation', { value: 'portrait' });
  orientSel.appendChild(makeNode('option', '', { value: 'portrait' }));
  orientSel.appendChild(makeNode('option', '', { value: 'landscape' }));
  const fitSel = reg('select', 'print-fit-mode', { value: 'fit-columns' });
  for (const v of ['fit-columns', 'fit-sheet', 'actual']) fitSel.appendChild(makeNode('option', '', { value: v }));
  reg('input', 'print-repeat-rows', { value: '0' });
  reg('input', 'print-gridlines', { checked: true });
  reg('input', 'print-headings', { checked: false });
  reg('section', 'rs-print-preview-pane');
  reg('iframe', 'rs-print-preview-frame');
  reg('button', 'btn-print-cancel', { 'data-close-dialog': 'rs-print-dialog' });
  reg('button', 'btn-system-print');
  reg('button', 'btn-export-pdf');
  const closeIconBtn = makeNode('button', '', { class: 'rs-icon-btn', 'data-close-dialog': 'rs-print-dialog' });

  const saveWarningDialog = reg('dialog', 'rs-save-warning-dialog');
  reg('h2', 'save-warning-title');
  reg('p', 'save-warning-lead');
  reg('ul', 'save-warning-list');
  reg('p', 'save-warning-hint');
  reg('button', 'btn-save-warning-close');
  reg('button', 'btn-save-warning-cancel');
  reg('button', 'btn-save-warning-continue');
  reg('button', 'btn-save-warning-save-as');

  const rpcLog = [];
  let mockSaveAsSucceeds = true;
  const hostTabs = [
    { tabId: 1, title: 'Tab1.xlsx', filePath: 'C:\\Tab1.xlsx', formatBadge: 'XLSX', dirty: false },
    { tabId: 2, title: 'Tab2.xlsx', filePath: 'C:\\Tab2.xlsx', formatBadge: 'XLSX', dirty: false },
  ];
  const tab1Bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x11]);
  const tab2Bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x22]);

  const sandbox = {
    WasmBackendAdapter,
    LanCollabClient,
    defineSpreadsheetElement: () => {},
    console,
    setTimeout,
    clearTimeout,
    performance,
    setInterval: () => 0,
    clearInterval: () => {},
    requestAnimationFrame: (cb) => { cb(); return 1; },
    Uint8Array,
    Map,
    Set,
    Promise,
    Error,
    Number,
    String,
    Boolean,
    Array,
    Object,
    Math,
    Date,
    JSON,
    RegExp,
    btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
    atob: (s) => Buffer.from(s, 'base64').toString('binary'),
    DOMParser: class {
      parseFromString(html) {
        return { querySelectorAll: () => [], body: { innerHTML: html } };
      }
    },
    document: {
      documentElement: makeNode('html'),
      hidden: false,
      getElementById: (id) => nodesById.get(id) || null,
      createElement: (tag) => makeNode(tag),
      querySelector: () => null,
      querySelectorAll: (sel) => (sel === '[data-close-dialog]' ? [closeIconBtn] : []),
      addEventListener: () => {},
    },
    window: null,
    navigator: { clipboard: { writeText: async () => {} } },
  };
  sandbox.window = {
    location: { protocol: 'file:', pathname: '/', search: '' },
    addEventListener: (type, fn) => {
      if (!listeners.win.has(type)) listeners.win.set(type, new Set());
      listeners.win.get(type).add(fn);
    },
    ipc: {
      postMessage(raw) {
        const req = JSON.parse(raw);
        rpcLog.push(req);
        let result = { ok: true };
        if (req.method === 'app.getEnv') {
          result = { locale: 'vi-VN', theme: 'light', tabs: hostTabs, activeTabId: 1, recoverableSessions: [], lanStatus: { active: false } };
        } else if (req.method === 'tab.switch') {
          const target = req.params.tabId;
          const bytes = target === 1 ? tab1Bytes : tab2Bytes;
          result = {
            tabs: hostTabs,
            activeTabId: target,
            delivery: 'inline-base64',
            xlsxBase64: Buffer.from(bytes).toString('base64'),
          };
        } else if (req.method === 'file.save' || req.method === 'file.saveAs') {
          if (req.method === 'file.saveAs' && !mockSaveAsSucceeds) {
            result = { saved: false, cancelled: true };
          } else {
            result = { saved: true, tabs: hostTabs, activeTabId: req.params.tabId, tab: hostTabs.find((t) => t.tabId === req.params.tabId) };
          }
        } else if (req.method === 'lan.start') {
          result = { active: true, tabId: req.params.tabId, roomId: 'room-1', pin: '123456', activePeers: 0 };
        } else if (req.method === 'print.exportPdf') {
          result = { exported: true, path: 'C:\\out.pdf' };
        }
        queueMicrotask(() => {
          sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
            type: 'response',
            requestId: req.requestId,
            ok: true,
            result,
          });
        });
      },
    },
    chrome: {
      webview: {
        addEventListener: (type, fn) => {
          if (!listeners.webview.has(type)) listeners.webview.set(type, new Set());
          listeners.webview.get(type).add(fn);
        },
        releaseBuffer: () => {},
      },
    },
  };
  Object.assign(sandbox, { normalizeSupportedLocale, detectBrowserLocale, formatRangeAddress, shortcutText, shortcutTexts });
  sandbox.globalThis = sandbox;

  vm.runInNewContext(runnableSrc, sandbox, { filename: 'desktop-bridge.js' });
  await new Promise((r) => setTimeout(r, 25));

  // Initial load of Tab 1 into grid
  sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-tab-bytes',
    payload: { tabId: 1, xlsxBase64: Buffer.from(tab1Bytes).toString('base64'), fromAsyncOpen: false },
  });
  await new Promise((r) => setTimeout(r, 15));

  // 1. L4-3: unshiftedFormulaCount on Tab 1 survives Tab 1 -> Tab 2 -> Tab 1 switch and still opens warning on Ctrl+S
  mockUnsupported = {
    hasUnsupported: true,
    protectedSheets: [],
    externalFormulaCount: 0,
    externalFormulaSheets: [],
    controlCount: 0,
    controlSheets: [],
    oleObjectCount: 0,
    oleObjectSheets: [],
    unshiftedFormulaCount: 2,
    unshiftedFormulaSheets: ['Sheet1'],
  };
  // Switch to Tab 2 via Ctrl+Tab
  for (const fn of listeners.win.get('keydown') || []) {
    fn({ ctrlKey: true, key: 'Tab', shiftKey: false, preventDefault() {} });
  }
  await new Promise((r) => setTimeout(r, 20));
  // Switch back to Tab 1 via Ctrl+Tab
  for (const fn of listeners.win.get('keydown') || []) {
    fn({ ctrlKey: true, key: 'Tab', shiftKey: false, preventDefault() {} });
  }
  await new Promise((r) => setTimeout(r, 20));
  // mockUnsupported was reset to false by loadBytes, yet Ctrl+S MUST open #rs-save-warning-dialog!
  assert.equal(mockUnsupported.hasUnsupported, false);
  for (const fn of listeners.win.get('keydown') || []) {
    fn({ ctrlKey: true, key: 's', shiftKey: false, preventDefault() {} });
  }
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(saveWarningDialog.open, true, 'L4-3: unshiftedFormulaCount must survive tab switches and open warning dialog');

  // 2. L4-2: While #rs-save-warning-dialog is open, Ctrl+Tab, Ctrl+N, Ctrl+W and tab-bar clicks MUST be blocked!
  const switchCountBefore = rpcLog.filter((r) => r.method === 'tab.switch' || r.method === 'tab.new' || r.method === 'tab.close').length;
  for (const key of ['Tab', 'n', 'w']) {
    for (const fn of listeners.win.get('keydown') || []) {
      fn({ ctrlKey: true, key, shiftKey: false, preventDefault() {} });
    }
  }
  for (const btn of tabListEl.children) {
    btn.dispatchEvent({ type: 'click', stopPropagation() {} });
  }
  await new Promise((r) => setTimeout(r, 15));
  const switchCountAfter = rpcLog.filter((r) => r.method === 'tab.switch' || r.method === 'tab.new' || r.method === 'tab.close').length;
  assert.equal(switchCountAfter, switchCountBefore, 'L4-2: Tab switch/new/close MUST be blocked while save-warning dialog is open');

  // Cancel the open warning dialog via simulated external SingleInstanceWake (`desktop-tabs-changed` -> `SharedBuffer` on Tab 2)
  sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-tabs-changed',
    payload: { tabs: hostTabs, activeTabId: 2 },
  });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(
    saveWarningDialog.open,
    false,
    'L4-2 (#194): External desktop-tabs-changed switching activeTabId must immediately cancel & close Tab 1 save-warning dialog',
  );
  // Restore Tab 1 active for subsequent assertions
  sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-tabs-changed',
    payload: { tabs: hostTabs, activeTabId: 1 },
  });
  await new Promise((r) => setTimeout(r, 10));

  // 3. L4-4: rs-view-change after toggling showGridlines marks Tab 1 dirty and sends tab.markDirty
  hostTabs[0].dirty = false;
  mockShowGridlines = false;
  mockContentVersion += 1;
  rsHost.dispatchEvent({ type: 'rs-view-change', detail: { sheetIndex: 0 } });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(hostTabs[0].dirty, true, 'L4-4: rs-view-change must mark active tab dirty');
  assert.ok(rpcLog.some((r) => r.method === 'tab.markDirty' && r.params.tabId === 1), 'L4-4: must send tab.markDirty');

  // 4. L4-5: hostLoadingDepth ignores non-async SharedBuffer and balances strictly on fromAsyncOpen: true / desktop-load-end
  loadingIndicatorDepth = 0;
  sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-load-start',
    payload: { fileName: 'Big.xlsx' },
  });
  assert.equal(loadingIndicatorDepth, 1);
  // Non-async SharedBuffer (e.g. tab.switch) MUST NOT decrement loadingIndicatorDepth!
  for (const fn of listeners.webview.get('sharedbufferreceived') || []) {
    await fn({
      additionalData: JSON.stringify({ transferId: 't1', tabId: 1, byteLength: tab1Bytes.byteLength }),
      getBuffer: () => tab1Bytes.buffer.slice(tab1Bytes.byteOffset, tab1Bytes.byteOffset + tab1Bytes.byteLength),
    });
  }
  assert.equal(loadingIndicatorDepth, 1, 'L4-5: Non-async SharedBuffer must NOT prematurely release loading indicator');
  // Paired async SharedBuffer (fromAsyncOpen: true) releases loadingIndicatorDepth back to 0!
  for (const fn of listeners.webview.get('sharedbufferreceived') || []) {
    await fn({
      additionalData: JSON.stringify({ transferId: 't2', tabId: 1, byteLength: tab1Bytes.byteLength, fromAsyncOpen: true }),
      getBuffer: () => tab1Bytes.buffer.slice(tab1Bytes.byteOffset, tab1Bytes.byteOffset + tab1Bytes.byteLength),
    });
  }
  assert.equal(loadingIndicatorDepth, 0, 'L4-5: Paired fromAsyncOpen SharedBuffer must balance loading indicator to 0');

  // 5. L4-8 & L4-7: Switching locale to en-US and zh-CN updates ALL close buttons, paper labels, ARIA, error codes, and print footer
  nodesById.get('rs-locale-select').value = 'en-US';
  nodesById.get('rs-locale-select').dispatchEvent({ type: 'change', target: { value: 'en-US' } });
  assert.equal(nodesById.get('btn-lan-inactive-close').textContent, 'Close');
  assert.equal(nodesById.get('btn-lan-active-collapse').textContent, 'Minimize');
  assert.equal(nodesById.get('btn-print-cancel').textContent, 'Cancel');
  assert.equal(closeIconBtn.getAttribute('aria-label'), 'Close dialog');
  assert.equal(paperSel.querySelector('option[value="Letter"]').textContent, 'Letter (215.9 × 279.4 mm)');

  // Encrypted error in en-US must be pure English (no Vietnamese)
  shownErrors.length = 0;
  sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-error',
    payload: {
      code: 'SPREADSHEET_FORMAT_ERROR',
      message: 'Không đọc được nội dung bảng tính: workbook is password-protected',
      details: { reason: 'encrypted' },
    },
  });
  assert.equal(shownErrors.length, 1);
  assert.ok(/password-protected/i.test(shownErrors[0]));
  assert.equal(/Không đọc/.test(shownErrors[0]), false, 'en-US error must not leak Vietnamese');

  // Switch to zh-CN and verify close buttons + encrypted error + PDF export footerTemplate
  nodesById.get('rs-locale-select').value = 'zh-CN';
  nodesById.get('rs-locale-select').dispatchEvent({ type: 'change', target: { value: 'zh-CN' } });
  assert.equal(nodesById.get('btn-lan-inactive-close').textContent, '关闭');
  assert.equal(nodesById.get('btn-lan-active-collapse').textContent, '收起');
  assert.equal(nodesById.get('btn-print-cancel').textContent, '取消');
  assert.equal(closeIconBtn.getAttribute('aria-label'), '关闭对话框');

  shownErrors.length = 0;
  sandbox.window.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-error',
    payload: {
      code: 'SPREADSHEET_FORMAT_ERROR',
      message: 'Không đọc được: password-protected',
      details: { reason: 'encrypted' },
    },
  });
  assert.equal(shownErrors.length, 1);
  assert.ok(/密码保护/.test(shownErrors[0]), `zh-CN encrypted error must be Chinese, got: ${shownErrors[0]}`);

  // Trigger Export PDF in zh-CN: default footerTemplate is '' (Không in), and 'page-total' preset resolves Chinese '第 &P / &N 页'
  nodesById.get('btn-export-pdf').dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 20));
  const pdfRpc = rpcLog.find((r) => r.method === 'print.exportPdf');
  assert.ok(pdfRpc, 'Expected print.exportPdf RPC');
  assert.equal(pdfRpc.params.setup.footerTemplate, '', 'Hạng mục 1: Desktop PDF export defaults to empty footerTemplate');
  const printFooterSel = nodesById.get('print-footer');
  if (printFooterSel) {
    printFooterSel.value = 'page-total';
    printFooterSel.dispatchEvent({ type: 'change', target: { value: 'page-total' } });
    nodesById.get('btn-export-pdf').dispatchEvent({ type: 'click' });
    await new Promise((r) => setTimeout(r, 20));
    const pdfRpcPreset = rpcLog.filter((r) => r.method === 'print.exportPdf').at(-1);
    assert.equal(pdfRpcPreset.params.setup.footerTemplate, '第 &P / &N 页', 'L4-7: Desktop zh-CN page-total preset must use Chinese footer');
  }

  // 6. L5-5: Share LAN (`#btn-lan-start`) gates on #rs-save-warning-dialog for existing .xlsx with unsupported content
  const lanStartBtn = nodesById.get('btn-lan-start');
  const setTab1Lossy = () => {
    mockUnsupported = {
      hasUnsupported: true,
      protectedSheets: [],
      externalFormulaCount: 0,
      externalFormulaSheets: [],
      controlCount: 2,
      controlSheets: ['Sheet1'],
      oleObjectCount: 1,
      oleObjectSheets: ['Sheet1'],
      unshiftedFormulaCount: 0,
      unshiftedFormulaSheets: [],
    };
  };

  // 6a. Cancel aborts LAN share (0 lan.start RPCs)
  setTab1Lossy();
  const lanCountBeforeCancel = rpcLog.filter((r) => r.method === 'lan.start').length;
  lanStartBtn.dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(saveWarningDialog.open, true, 'L5-5: Share LAN must open save-warning dialog on lossy existing .xlsx');
  nodesById.get('btn-save-warning-cancel').dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 15));
  assert.equal(saveWarningDialog.open, false);
  assert.equal(rpcLog.filter((r) => r.method === 'lan.start').length, lanCountBeforeCancel, 'L5-5: Cancel must abort lan.start');

  // 6b. Save As cancelled by user aborts LAN share (file.saveAs called, 0 lan.start RPCs)
  setTab1Lossy();
  mockSaveAsSucceeds = false;
  const saveAsBeforeAbort = rpcLog.filter((r) => r.method === 'file.saveAs').length;
  lanStartBtn.dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(saveWarningDialog.open, true);
  nodesById.get('btn-save-warning-save-as').dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(rpcLog.filter((r) => r.method === 'file.saveAs').length, saveAsBeforeAbort + 1, 'L5-5: Save As choice must invoke file.saveAs');
  assert.equal(rpcLog.filter((r) => r.method === 'lan.start').length, lanCountBeforeCancel, 'L5-5: Aborted Save As must abort lan.start');

  // 6c. Save As succeeding proceeds to lan.start on the newly saved copy
  setTab1Lossy();
  mockSaveAsSucceeds = true;
  lanStartBtn.dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(saveWarningDialog.open, true);
  nodesById.get('btn-save-warning-save-as').dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 25));
  assert.equal(rpcLog.filter((r) => r.method === 'file.saveAs').length, saveAsBeforeAbort + 2);
  assert.equal(rpcLog.filter((r) => r.method === 'lan.start').length, lanCountBeforeCancel + 1, 'L5-5: Successful Save As must start LAN share');

  // 6d. Continue clears unsupported warning and starts LAN share directly without Save As
  setTab1Lossy();
  const saveAsBeforeContinue = rpcLog.filter((r) => r.method === 'file.saveAs').length;
  const lanBeforeContinue = rpcLog.filter((r) => r.method === 'lan.start').length;
  lanStartBtn.dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(saveWarningDialog.open, true);
  nodesById.get('btn-save-warning-continue').dispatchEvent({ type: 'click' });
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(rpcLog.filter((r) => r.method === 'file.saveAs').length, saveAsBeforeContinue, 'L5-5: Continue must not call file.saveAs');
  assert.equal(rpcLog.filter((r) => r.method === 'lan.start').length, lanBeforeContinue + 1, 'L5-5: Continue must start LAN share');
  assert.equal(mockUnsupported.hasUnsupported, false, 'L5-5: Continue must clear acknowledged unsupported report');
});

test('status bar shows workbook-level outdated cached value indicator across all 3 locales', () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((elem) => {
      elem.setAttribute('locale', 'vi-VN');
    });
    let staleCount = 3;
    el.backend.getStaleExternalFormulaCount = () => staleCount;

    for (const [loc, expectedSub] of [
      ['vi-VN', '3 ô dùng giá trị cũ'],
      ['en-US', '3 outdated cached value(s)'],
      ['zh-CN', '3 个单元格使用过时缓存值'],
    ]) {
      el.setAttribute('locale', loc);
      el.updateStatusBar();
      const chip = el.shadowRoot.querySelector('.rs-stale-chip');
      assert.ok(chip && !chip.hidden, `${loc}: stale status chip must be visible`);
      assert.equal(chip.textContent, expectedSub);
    }

    staleCount = 0;
    el.updateStatusBar();
    const chip = el.shadowRoot.querySelector('.rs-stale-chip');
    assert.ok(chip && chip.hidden, 'stale status chip must hide once stale count reaches 0');
    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('protocol version mismatch surfaces localized client/server update guidance before welcome in all 3 locales', async () => {
  const dom = installPhase2DomMock();
  try {
    for (const [locale, expectedClientHint, expectedServerHint, forbiddenClockHint] of [
      ['vi-VN', 'cập nhật ứng dụng', 'cập nhật máy chủ', 'ngày giờ'],
      ['en-US', 'update the application', 'Update the collaboration server', 'date and time'],
      ['zh-CN', '更新应用程序', '更新协作服务器', '日期时间'],
    ]) {
      const el = dom.mountElement((elem) => {
        elem.setAttribute('locale', locale);
      });

      // Pre-welcome INVALID_PROTOCOL (1001) on attachCollabSession must NOT be swallowed while joined=false
      let callbacks;
      const detach = el.attachCollabSession({
        state: 'connecting',
        subscribe: (cb) => ((callbacks = cb), () => {}),
        connect: async () => {},
        disconnect: async () => {},
        sendDelta: async () => {},
        sendPresence() {},
      });

      callbacks.onError({
        code: 1001,
        message: 'Unsupported RSWS protocol version 2; expected 3 (client update required).',
        retryable: false,
        clientProtocolVersion: 2,
        serverProtocolVersion: 3,
        upgradeTarget: 'client',
      });
      const banner = el.shadowRoot.querySelector('.rs-error-banner');
      const bannerText = el.shadowRoot.querySelector('.rs-error-banner-text');
      assert.ok(banner && !banner.hidden, `${locale}: version mismatch banner must appear before welcome`);
      assert.ok(
        bannerText.textContent.includes(expectedClientHint),
        `${locale}: expected client update hint (${expectedClientHint}), got ${bannerText.textContent}`,
      );
      assert.ok(
        !bannerText.textContent.includes(forbiddenClockHint),
        `${locale}: must never blame system clock (${bannerText.textContent})`,
      );

      // Server outdated (client v2 -> server v1)
      callbacks.onError({
        code: 1001,
        message: 'Unsupported RSWS protocol version 2; expected 1.',
        retryable: false,
        clientProtocolVersion: 2,
        serverProtocolVersion: 1,
        upgradeTarget: 'server',
      });
      assert.ok(
        bannerText.textContent.toLowerCase().includes(expectedServerHint.toLowerCase()),
        `${locale}: expected server update hint (${expectedServerHint}), got ${bannerText.textContent}`,
      );
      assert.ok(
        !bannerText.textContent.includes(forbiddenClockHint),
        `${locale}: must never blame system clock (${bannerText.textContent})`,
      );

      detach();
      el.disconnectedCallback();
    }
  } finally {
    dom.restore();
  }
});

test('rejected collaboration edits show distinct localized save-copy guidance and unsynced status in all 3 locales', () => {
  const dom = installPhase2DomMock();
  try {
    for (const [locale, forbiddenSub, tooLargeSub, malformedSub, unsyncedSub, forbiddenClock] of [
      ['vi-VN', 'bản sao .xlsx', '16 MiB', 'bản sao .xlsx', '2 thay đổi chưa đồng bộ', 'ngày giờ'],
      ['en-US', '.xlsx copy', '16 MiB', '.xlsx copy', '2 unsynced change(s)', 'date and time'],
      ['zh-CN', '.xlsx 副本', '16 MiB', '.xlsx 副本', '2 项更改未同步', '日期时间'],
    ]) {
      const el = dom.mountElement((elem) => {
        elem.setAttribute('locale', locale);
      });
      const rsErrors = [];
      el.addEventListener('rs-error', (ev) => rsErrors.push(ev.detail));

      let callbacks;
      const detach = el.attachCollabSession({
        state: 'connected',
        subscribe: (cb) => ((callbacks = cb), () => {}),
        connect: async () => {},
        disconnect: async () => {},
        sendDelta: async () => {},
        sendPresence() {},
      });
      callbacks.onWelcome({
        assignedPeerId: 1,
        colorSlot: 0,
        missingDelta: new Uint8Array(0),
        activePeers: [],
      });

      const bannerText = el.shadowRoot.querySelector('.rs-error-banner-text');

      callbacks.onError({
        code: 2004,
        message: 'Read-only session is not permitted to modify the workbook.',
        retryable: false,
        rejectedSeq: 1,
        rejectedCount: 1,
        localChangeUnsynced: true,
      });
      assert.ok(bannerText.textContent.includes(forbiddenSub), `${locale} 2004: ${bannerText.textContent}`);
      assert.ok(!bannerText.textContent.includes(forbiddenClock), `${locale} 2004 clock leak`);

      callbacks.onError({
        code: 1003,
        message: 'RSWS frame exceeds 16 MiB.',
        retryable: false,
        rejectedSeq: 2,
        rejectedCount: 2,
        localChangeUnsynced: true,
      });
      assert.ok(bannerText.textContent.includes(tooLargeSub), `${locale} 1003: ${bannerText.textContent}`);
      assert.ok(!bannerText.textContent.includes(forbiddenClock), `${locale} 1003 clock leak`);

      el.updateStatusBar();
      const syncChip = el.shadowRoot.querySelector('.rs-sync-chip');
      assert.ok(
        syncChip && syncChip.textContent.includes(unsyncedSub),
        `${locale}: sync chip should display unsynced count (${unsyncedSub}), got ${syncChip?.textContent}`,
      );

      callbacks.onError({
        code: 1002,
        message: 'Invalid RSOP delta payload.',
        retryable: false,
        rejectedSeq: 3,
        rejectedCount: 3,
        localChangeUnsynced: true,
      });
      assert.ok(bannerText.textContent.includes(malformedSub), `${locale} 1002: ${bannerText.textContent}`);
      assert.ok(!bannerText.textContent.includes(forbiddenClock), `${locale} 1002 clock leak`);

      assert.equal(rsErrors.at(-1).rejectedCount, 3);
      assert.equal(rsErrors.at(-1).localChangeUnsynced, true);

      detach();
      el.disconnectedCallback();
    }
  } finally {
    dom.restore();
  }
});

test('WasmBackendAdapter adopts room timezone from SERVER_WELCOME and restores local timezone on collabLeave', async () => {
  const FIXED_UNIX_MS = Date.UTC(2026, 11, 27, 23, 30, 0); // 2026-12-27T23:30:00Z
  const localTz = -300; // Host machine is in UTC-5 (2026-12-27 18:30)

  const makeMockEngine = () => {
    let tz = 0;
    let clock = FIXED_UNIX_MS;
    return {
      get tz() {
        return tz;
      },
      set_timezone_offset_minutes(v) {
        tz = v;
      },
      get_timezone_offset_minutes() {
        return tz;
      },
      set_clock_unix_ms(ms) {
        clock = ms;
      },
      set_locale() {},
      set_table_mode() {},
      set_theme_tokens() {},
      set_cell_coord_tags() {},
      set_selection() {},
      set_peers() {},
      set_collab_peer_id() {},
      sheet_names() {
        return ['Sheet1'];
      },
      sheet_tab_colors() {
        return new Uint32Array([0]);
      },
      sheet_hidden_flags() {
        return new Uint8Array([0]);
      },
      sheet_ids() {
        return new Uint32Array([1]);
      },
      active_sheet() {
        return 0;
      },
      used_bounds() {
        return new Uint32Array([0, 0, 0, 0]);
      },
      sheet_metrics() {
        return new Float64Array([100, 26, 22, 100, 44, 24, 0, 0, 0, 0, 2600, 2200]);
      },
      set_grid_dimensions() {},
      ensure_grid() {},
      set_active_sheet() {},
      recalculate() {
        return 1;
      },
      collab_state_vector() {
        return new Uint8Array(0);
      },
      collab_apply_remote_delta() {
        return true;
      },
      free() {},
    };
  };

  let lastEngine = makeMockEngine();
  const fakeModule = {
    WorkbookEngine: class {
      constructor() {
        lastEngine = makeMockEngine();
        return lastEngine;
      }
      static join_room(_loc, _peer, _delta, _now) {
        lastEngine = makeMockEngine();
        return lastEngine;
      }
    },
    memory: new WebAssembly.Memory({ initial: 1 }),
  };

  const backend = new WasmBackendAdapter({
    localeId: 'en-US',
    clockUnixMs: () => FIXED_UNIX_MS,
    timezoneOffsetMinutes: () => localTz,
    wasmModule: fakeModule,
  });
  await backend.whenReady();
  assert.equal(lastEngine.tz, -300, 'standalone workbook starts in host local timezone (-300)');
  assert.equal(backend.getTimezoneOffsetMinutes(), -300);

  // Joining a room configured with UTC+7 (+420) applies +420 even though host is UTC-5
  backend.collabJoin(1, null, FIXED_UNIX_MS, 420);
  assert.equal(lastEngine.tz, 420, 'collab room must apply server room timezone (+420)');
  assert.equal(backend.getTimezoneOffsetMinutes(), 420);

  // Leaving the room restores the host local timezone (-300)
  backend.collabLeave();
  assert.equal(lastEngine.tz, -300, 'leaving collab room must restore host local timezone (-300)');
  assert.equal(backend.getTimezoneOffsetMinutes(), -300);

  // Default room (omitted offset) uses UTC (0)
  backend.collabJoin(2, null, FIXED_UNIX_MS);
  assert.equal(lastEngine.tz, 0, 'default collab room without explicit offset uses UTC (0)');

  backend.dispose();
});

test('toolbar export XLSX preserves unsupportedContent until host confirms save succeeded', async () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement();
    let clearCalls = 0;
    let activeReport = {
      hasUnsupported: true,
      protectedSheets: [],
      externalFormulaCount: 0,
      externalFormulaSheets: [],
      controlCount: 1,
      controlSheets: ['Sheet1'],
      oleObjectCount: 0,
      oleObjectSheets: [],
      unshiftedFormulaCount: 0,
      unshiftedFormulaSheets: [],
    };
    el.backend.getUnsupportedContent = () => activeReport;
    el.backend.clearUnsupportedContent = () => {
      clearCalls += 1;
      activeReport = { ...activeReport, hasUnsupported: false, controlCount: 0, controlSheets: [] };
    };
    el.saveXlsx = async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04]);

    // Host intercepts save warning and chooses 'continue'
    el.addEventListener('rs-save-warning', (ev) => {
      ev.preventDefault();
      ev.detail.respondWith('continue');
    });

    let exportDetail = null;
    let stillUnsupportedAtExportDispatch = false;
    el.addEventListener('rs-export', (ev) => {
      exportDetail = ev.detail;
      stillUnsupportedAtExportDispatch = el.getUnsupportedContent().hasUnsupported;
    });

    // Trigger export menu and click XLSX export item
    const allButtons = [];
    const walkBtns = (node) => {
      if (!node) return;
      if (node.tagName === 'BUTTON') allButtons.push(node);
      for (const ch of node.children ?? []) walkBtns(ch);
    };
    walkBtns(el.shadowRoot);
    const exportBtn = allButtons.find(
      (b) => b.getAttribute?.('aria-label') === el.controller.messages.exportXlsx,
    );
    assert.ok(exportBtn, 'export menu button must exist');
    exportBtn.dispatchEvent(new globalThis.CustomEvent('click'));
    const postClickButtons = [];
    const walkPost = (node) => {
      if (!node) return;
      if (node.tagName === 'BUTTON') postClickButtons.push(node);
      for (const ch of node.children ?? []) walkPost(ch);
    };
    walkPost(el.shadowRoot);
    const menuItems = postClickButtons.filter((b) => !allButtons.includes(b));
    assert.ok(menuItems.length > 0, 'export popover menu must contain XLSX export item');
    menuItems[0].dispatchEvent(new globalThis.CustomEvent('click'));

    // Wait for async confirmOverwriteSave + saveXlsx
    await new Promise((resolve) => setTimeout(resolve, 20));

    assert.ok(exportDetail, 'rs-export event must be dispatched');
    assert.equal(exportDetail.format, 'xlsx');
    assert.equal(
      stillUnsupportedAtExportDispatch,
      true,
      'unsupportedContent must NOT be cleared before host confirms save succeeded',
    );
    assert.equal(clearCalls, 0, 'element must not prematurely clear unsupportedContent');

    // Once host confirms save succeeded, host explicitly calls clearUnsupportedContent()
    el.clearUnsupportedContent();
    assert.equal(clearCalls, 1);
    assert.equal(el.getUnsupportedContent().hasUnsupported, false);

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('ATTACHMENTS_OMITTED (4002) shows localized banner in vi/en/zh-CN without disconnecting, including before async whenReady resolves', async () => {
  const dom = installPhase2DomMock();
  try {
    for (const [locale, expectedFragment] of [
      ['vi-VN', 'tệp đính kèm'],
      ['en-US', 'oversized attachments'],
      ['zh-CN', '过大的附件'],
    ]) {
      const el = dom.mountElement((host) => host.setAttribute('locale', locale));
      let resolveReady = null;
      const readyPromise = new Promise((resolve) => {
        resolveReady = resolve;
      });
      // Simulate WasmBackendAdapter whose whenReady() resolves asynchronously AFTER SERVER_WELCOME + 4002 arrive.
      el.backend.whenReady = () => readyPromise;
      let cbs = null;
      const fakeSession = {
        state: 'connected',
        activePeers: [],
        subscribe(callbacks) {
          cbs = callbacks;
          return () => {};
        },
        async sendDelta() {},
        sendPresence() {},
        async disconnect() {},
      };
      el.attachCollabSession(fakeSession);
      cbs.onWelcome?.({
        assignedPeerId: 2,
        colorSlot: 0,
        activePeers: [],
        roomTimezoneOffsetMinutes: 0,
      });
      cbs.onError({
        code: 4002,
        message: 'One or more oversized attachments were omitted from live sync; server saves still preserve them.',
        retryable: false,
      });

      const banner = el.shadowRoot.querySelector('.rs-error-banner');
      assert.equal(banner.hidden, false, `${locale}: error banner must be visible for 4002 before whenReady settles`);
      assert.ok(
        banner.textContent.toLowerCase().includes(expectedFragment.toLowerCase()),
        `${locale}: expected '${expectedFragment}' in '${banner.textContent}'`,
      );
      if (locale !== 'en-US') {
        assert.ok(
          !banner.textContent.includes('One or more oversized'),
          `${locale}: must not leak raw English server reason string`,
        );
      }

      resolveReady?.();
      await readyPromise;
      el.disconnectedCallback();
    }
  } finally {
    dom.restore();
  }
});

test('readOnly view toggles keep local preview without mutating persisted .xlsx or firing rs-view-change and disable share-lan', async () => {
  const dom = installPhase2DomMock();
  try {
    let viewChangeCount = 0;
    const el = dom.mountElement((host) => {
      host.setAttribute('readonly', '');
      host.setAttribute('is-share-lan', '');
      host.addEventListener('rs-view-change', () => {
        viewChangeCount += 1;
      });
    });

    // 1. the File menu's share-lan entry must be disabled in readOnly mode
    el.shadowRoot.querySelectorAll('button').find((b) => b.dataset?.['cmd'] === 'file-menu').click();
    const shareLanBtn = el.shadowRoot
      .querySelectorAll('button')
      .find((b) => b.className === 'rs-menu-item' && b.textContent.includes(el.controller.messages.shareLan));
    assert.ok(shareLanBtn, 'share-lan entry must exist when is-share-lan is set');
    assert.equal(shareLanBtn.disabled, true, 'share-lan button must be disabled in readOnly mode');

    // 2. Ctrl+` in readOnly mode toggles local view override without mutating persisted sheet flags or firing rs-view-change
    const contentBefore = el.backend.getContentVersion();
    assert.equal(el.backend.getSheetViewFlags(0).showFormulas, false);
    el.inputController.handleKeyDown({ key: '`', ctrlKey: true, preventDefault() {} });
    assert.equal(el.backend.getSheetViewFlags(0).showFormulas, true);
    assert.equal(viewChangeCount, 0, 'readOnly local view toggle must not emit rs-view-change');
    assert.equal(
      el.backend.getContentVersion(),
      contentBefore,
      'readOnly local view toggle must not bump persisted workbook contentVersion',
    );

    // Exported workbook state must NOT persist readOnly showFormulas=true!
    const persisted = el.backend.getPersistedSheetViewFlags?.(0);
    assert.deepEqual(
      persisted,
      { showGridlines: true, showFormulas: false },
      'persisted workbook view flags must remain unchanged after readOnly Ctrl+` toggle',
    );

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('saveWarning messages accurately reflect preserved sheetProtection and externalFormulas across vi-VN, en-US, zh-CN', () => {
  assert.equal(VI_VN_MESSAGES.saveWarningSheetProtection.includes('sẽ bị gỡ bỏ'), false);
  assert.equal(VI_VN_MESSAGES.saveWarningExternalFormulas.includes('chuyển thành giá trị tĩnh'), false);
  assert.equal(EN_US_MESSAGES.saveWarningSheetProtection.toLowerCase().includes('will be removed'), false);
  assert.equal(EN_US_MESSAGES.saveWarningExternalFormulas.toLowerCase().includes('converted to static'), false);
  assert.equal(ZH_CN_MESSAGES.saveWarningSheetProtection.includes('将被移除'), false);
  assert.equal(ZH_CN_MESSAGES.saveWarningExternalFormulas.includes('将转为静态值'), false);
});

test('zh-CN WASM_FORMULA_ERROR localizes parser diagnostics without leaking raw English words', () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((host) => host.setAttribute('locale', 'zh-CN'));
    const zhMsg = el.localizeEngineMessage(
      '[WASM_FORMULA_ERROR] Công thức không hợp lệ tại vị trí byte 5: unexpected token ")" / Invalid formula syntax at byte 5: unexpected token ")".',
    );
    assert.ok(/[\u4E00-\u9FFF]/.test(zhMsg), `expected Chinese formula error, got: ${zhMsg}`);
    assert.equal(
      /\b(unexpected|token|syntax|expected|invalid|missing)\b/i.test(zhMsg),
      false,
      `zh-CN WASM_FORMULA_ERROR must not leak English parser text: ${zhMsg}`,
    );
    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('WasmBackendAdapter.loadBytes re-fetches binding after xlsLoader reset and frees unadopted engine on failure', async () => {
  let gen = 0;
  let freedEngines = 0;
  let staleConstructorCalled = false;

  const makeBinding = (myGen) => ({
    isStale: () => myGen !== gen,
    WorkbookEngine: class {
      static load_bytes() {
        if (myGen !== gen) staleConstructorCalled = true;
        return {
          set_locale() {},
          set_timezone_offset_minutes() {},
          set_clock_unix_ms() {},
          recalculate() {
            throw new Error('simulated non-trap recalc failure');
          },
          free() {
            freedEngines += 1;
          },
        };
      }
      constructor() {}
      set_table_mode() {}
      set_timezone_offset_minutes() {}
      set_clock_unix_ms() {}
      set_cell_coord_tags() {}
      set_sheet_metrics() {}
      sheet_names() {
        return ['Sheet1'];
      }
      sheet_tab_colors() {
        return new Uint32Array([0]);
      }
      sheet_hidden_flags() {
        return new Uint8Array([0]);
      }
      sheet_ids() {
        return new Uint32Array([0]);
      }
      sheet_metrics() {
        return new Float64Array([100, 26, 24, 100, 44, 28, 0, 0, 2600, 2400]);
      }
      list_sheets() {
        return JSON.stringify([{ index: 0, name: 'Sheet1', hidden: false }]);
      }
      active_sheet() {
        return 0;
      }
      used_bounds() {
        return new Uint32Array([0, 0]);
      }
      ensure_grid() {}
      set_selection() {}
      set_peers() {}
      set_peer_presence() {}
      free() {}
    },
  });

  const ole2Dummy = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
  const backend = new WasmBackendAdapter({
    wasmModule: async () => {
      gen += 1;
      return makeBinding(gen);
    },
    xlsLazyLoader: async () => {
      // Simulate a trap reset invalidating gen 1 while async .xls conversion is in flight!
      gen += 1;
      return { kind: 'xlsx-bytes', bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04]) };
    },
  });

  await assert.rejects(
    () => backend.loadBytes(ole2Dummy, true),
    /simulated non-trap recalc failure/,
  );
  assert.equal(staleConstructorCalled, false, 'loadBytes must refresh stale binding after await xlsLoader()');
  assert.equal(freedEngines, 1, 'loadBytes must free unadopted WorkbookEngine when recalculate() throws');
  backend.dispose();
});

test('stale cached formula hints separate unparseable internal formulas from external cache errors, non-version 1001 avoids mismatch text, reconnect syncs timezone, and rejected_deltas restore with actions', async () => {
  const dom = installPhase2DomMock();
  try {
    const el = dom.mountElement((host) => host.setAttribute('locale', 'en-US'));
    const origGetSnap = el.backend.getCellSnapshot.bind(el.backend);
    let mode = 'unparseable';
    el.backend.getCellSnapshot = (sheet, row, col) => {
      const base = origGetSnap(sheet, row, col);
      if (mode === 'unparseable') {
        return { ...base, unparseableFormula: true, staleCachedFormula: true, staleExternalFormula: false };
      }
      if (mode === 'downstream') {
        return { ...base, staleCachedFormula: true, staleExternalFormula: false };
      }
      return { ...base, staleExternalFormula: true, staleCachedFormula: true };
    };

    el.refreshFormulaBar({ row: 0, col: 0 });
    const badge = el.shadowRoot.querySelector('.rs-formula-status-badge');
    assert.equal(badge.dataset.kind, 'unparseable');
    assert.equal(badge.textContent, el.controller.messages.unparseableFormulaHint);

    mode = 'downstream';
    el.refreshFormulaBar({ row: 0, col: 1 });
    assert.equal(badge.dataset.kind, 'stale-cached');
    assert.equal(badge.textContent, el.controller.messages.staleCachedFormulaHint);

    mode = 'external';
    el.refreshFormulaBar({ row: 0, col: 2 });
    assert.equal(badge.dataset.kind, 'stale-external');
    assert.equal(badge.textContent, el.controller.messages.staleExternalFormulaHint);
    assert.ok(
      el.controller.messages.staleCachedCellsBadge.toLowerCase().includes('outdated'),
      'en-US staleCachedCellsBadge must include outdated',
    );

    // Non-version 1001 protocol error must NOT claim protocol version mismatch!
    let cbs = null;
    let storedRejected = 2;
    let lastTz = null;
    el.backend.setRoomTimezoneOffsetMinutes = (tz) => {
      lastTz = tz;
    };
    const fakeSession = {
      state: 'connected',
      subscribe(callbacks) {
        cbs = callbacks;
        return () => {};
      },
      async connect() {},
      async disconnect() {},
      async sendDelta() {},
      sendPresence() {},
      async getRejectedCount() {
        return storedRejected;
      },
      async discardRejectedDeltas() {
        const n = storedRejected;
        storedRejected = 0;
        return n;
      },
      async requeueRejectedDeltas() {
        return 0;
      },
    };
    el.attachCollabSession(fakeSession);
    await new Promise((r) => setTimeout(r, 0));
    assert.equal(el.controller.unsyncedRejectedCount, 2, 'persisted rejected count must be restored on attach');

    // Non-version 1001 error (e.g. Invalid roomId) must use syncFailed, not syncVersionMismatchUnknown.
    cbs.onError({ code: 1001, message: 'Invalid roomId', retryable: false });
    const banner = el.shadowRoot.querySelector('.rs-error-banner');
    assert.equal(banner.hidden, false);
    assert.ok(
      !banner.textContent.toLowerCase().includes('protocol version'),
      `non-version 1001 must not say protocol version mismatch: ${banner.textContent}`,
    );

    // Reconnect SERVER_WELCOME updates roomTimezoneOffsetMinutes even when already joined!
    cbs.onWelcome({ assignedPeerId: 2, colorSlot: 0, activePeers: [], roomTimezoneOffsetMinutes: 420 });
    cbs.onWelcome({ assignedPeerId: 2, colorSlot: 0, activePeers: [], roomTimezoneOffsetMinutes: -300 });
    assert.equal(lastTz, -300, 'reconnect onWelcome must propagate updated roomTimezoneOffsetMinutes');

    // Rejected-deltas banner keeps buttons attached ONLY for collab unsynced state,
    // translates BOTH message & button labels on live locale changes, and detaches on local errors.
    el.setAttribute('locale', 'vi-VN');
    cbs.onError({ code: 'UNSYNCED_REJECTED_DELTAS', rejectedCount: 2, message: 'unsynced', retryable: false });
    const actionsVi = banner.querySelector('.rs-error-banner-actions');
    assert.ok(actionsVi && actionsVi.hidden === false, 'collab unsynced banner must mount visible action buttons');
    assert.ok(banner.textContent.includes('2 thay đổi cục bộ'), `expected vi-VN unsynced text: ${banner.textContent}`);
    assert.equal(actionsVi.children[0].textContent, 'Gửi lại');

    el.setAttribute('locale', 'en-US');
    assert.ok(
      banner.textContent.includes('2 previously rejected local change(s)'),
      `locale switch to en-US must translate unsynced banner body: ${banner.textContent}`,
    );
    assert.equal(actionsVi.children[0].textContent, 'Retry');

    el.setAttribute('locale', 'zh-CN');
    assert.ok(
      banner.textContent.includes('2 项此前被服务器拒绝的本地更改'),
      `locale switch to zh-CN must translate unsynced banner body: ${banner.textContent}`,
    );
    assert.equal(actionsVi.children[0].textContent, '重试');

    // Local showErrorMessage must detach .rs-error-banner-actions so non-collab banners have 0 stray buttons.
    el.showErrorMessage('Local validation failure');
    assert.equal(banner.querySelector('.rs-error-banner-actions'), null, 'showErrorMessage must detach collab action buttons');

    // Discarding rejected deltas via controller clears count back to 0.
    const removed = await el.controller.discardRejectedCollabChanges();
    assert.equal(removed, 2);
    assert.equal(el.controller.unsyncedRejectedCount, 0);

    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});
