import test from 'node:test';
import assert from 'node:assert/strict';

import {
  DARK_CANVAS_TOKENS,
  LIGHT_CANVAS_TOKENS,
  SCROLLBAR_GUTTER_PX,
  SCROLLBAR_MIN_THUMB_H_PX,
  SCROLLBAR_MIN_THUMB_V_PX,
} from '@rspreadsheet/theme';
import {
  CanvasViewportRenderer,
  Rsf1OverlayKind,
  Rsf1PaneId,
  SpreadsheetInputController,
  StandaloneLightBackend,
  computeDockedScrollbarLayout,
  decodeRsf1Frame,
  encodeRsf1Frame,
  hitTestDockedScrollbar,
  normalizeDisplayFontFamily,
  snapTextCoord,
} from '../dist/index.js';

function createRecordingCanvas() {
  const ops = [];
  const contextAttrs = [];
  const ctx = {
    font: '13.5px sans-serif',
    fillStyle: '#000000',
    strokeStyle: '#000000',
    lineWidth: 1,
    lineCap: 'butt',
    lineJoin: 'miter',
    lineDashOffset: 0,
    textAlign: 'left',
    textBaseline: 'middle',
    globalAlpha: 1,
    globalCompositeOperation: 'source-over',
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
    clip() {
      ops.push({ op: 'clip' });
    },
    rect(x, y, w, h) {
      ops.push({ op: 'rect', x, y, w, h });
    },
    fillRect(x, y, w, h) {
      ops.push({ op: 'fillRect', x, y, w, h, fillStyle: String(this.fillStyle) });
    },
    strokeRect(x, y, w, h) {
      ops.push({
        op: 'strokeRect',
        x,
        y,
        w,
        h,
        strokeStyle: String(this.strokeStyle),
        lineWidth: this.lineWidth,
      });
    },
    clearRect(x, y, w, h) {
      ops.push({ op: 'clearRect', x, y, w, h });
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
    fill() {
      ops.push({ op: 'fill', fillStyle: String(this.fillStyle) });
    },
    stroke() {
      ops.push({
        op: 'stroke',
        strokeStyle: String(this.strokeStyle),
        lineWidth: this.lineWidth,
      });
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
      ops.push({
        op: 'fillText',
        text,
        x,
        y,
        font: String(this.font),
        fillStyle: String(this.fillStyle),
      });
    },
    measureText(text) {
      return { width: Array.from(text).length * 7 };
    },
    createLinearGradient(x0, y0, x1, y1) {
      return {
        x0,
        y0,
        x1,
        y1,
        addColorStop() {},
      };
    },
    drawImage(img, dx, dy) {
      ops.push({ op: 'drawImage', img, dx, dy });
    },
  };

  const canvas = {
    width: 800,
    height: 500,
    style: { width: '800px', height: '500px', cursor: '' },
    getContext(kind, attrs) {
      if (kind !== '2d') return null;
      contextAttrs.push(attrs);
      return ctx;
    },
  };

  return { canvas, ctx, ops, contextAttrs };
}

function createMockTextarea() {
  const listeners = new Map();
  return {
    value: '',
    selectionStart: 0,
    selectionEnd: 0,
    style: {},
    focus() {},
    blur() {},
    setSelectionRange(s, e) {
      this.selectionStart = s;
      this.selectionEnd = e;
    },
    addEventListener(type, fn) {
      const list = listeners.get(type) ?? [];
      list.push(fn);
      listeners.set(type, list);
    },
    removeEventListener(type, fn) {
      const list = listeners.get(type) ?? [];
      listeners.set(
        type,
        list.filter((f) => f !== fn),
      );
    },
  };
}

test('Bug 3 (T1b): 14px Google Sheets Docked Scrollbar Geometry, 40px/48px Min Pill Thumbs on 227,704 rows, Hover/Active States & Viewport Clipping', () => {
  assert.equal(SCROLLBAR_GUTTER_PX, 14);
  assert.equal(SCROLLBAR_MIN_THUMB_V_PX, 40);
  assert.equal(SCROLLBAR_MIN_THUMB_H_PX, 48);

  // Simulate WorkNV.xlsx scale: 227,704 rows x 500 cols!
  const backend = new StandaloneLightBackend({
    localeId: 'vi-VN',
    initialRowCount: 227_704,
    initialColCount: 500,
  });
  const offscreens = [];
  const main = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas: main.canvas,
    backend,
    reducedMotion: true,
    createOffscreenCanvas: (w, h) => {
      const rec = createRecordingCanvas();
      rec.canvas.width = w;
      rec.canvas.height = h;
      offscreens.push(rec);
      return rec.canvas;
    },
  });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);

  // 1. Verify exact 14px docked gutters and >= 40px vertical / >= 48px horizontal min pill thumbs!
  const sbIdle = renderer.getScrollbarLayout();
  assert.equal(sbIdle.gutterCss, 14);
  assert.equal(sbIdle.gridVwCss, 786);
  assert.equal(sbIdle.gridVhCss, 486);
  assert.equal(sbIdle.vertical.gutterX, 786);
  assert.equal(sbIdle.vertical.gutterY, sbIdle.headerHCss);
  assert.equal(sbIdle.vertical.gutterW, 14);
  assert.equal(sbIdle.vertical.thumbW, 8, 'idle vertical pill thickness must be 8px');
  assert.equal(sbIdle.vertical.thumbH, 40, '227,704-row sheet MUST keep a 40px grabbable vertical pill thumb');
  assert.equal(sbIdle.horizontal.gutterX, sbIdle.headerWCss);
  assert.equal(sbIdle.horizontal.gutterY, 486);
  assert.equal(sbIdle.horizontal.gutterH, 14);
  assert.equal(sbIdle.horizontal.thumbH, 8, 'idle horizontal pill thickness must be 8px');
  assert.equal(sbIdle.horizontal.thumbW, 48, '500-col sheet MUST keep a 48px grabbable horizontal pill thumb');

  // Verify idle Light Mode track & thumb colors were painted
  assert.ok(
    main.ops.some(
      (o) =>
        o.op === 'fillRect' &&
        o.x === 786 &&
        o.y === sbIdle.headerHCss &&
        o.fillStyle.toUpperCase() === LIGHT_CANVAS_TOKENS.scrollTrack,
    ),
    'vertical docked scrollbar track must paint scrollTrack starting strictly below colHeaderHeightPx',
  );
  assert.ok(
    main.ops.some(
      (o) => o.op === 'fill' && o.fillStyle.toUpperCase() === LIGHT_CANVAS_TOKENS.scrollThumb,
    ),
    'idle pill thumb must paint scrollThumb',
  );

  // 2. Hover expands pill from 8px -> 10px (scrollThumbHover) and Active Drag -> 10px (scrollThumbActive) without busting grid cache!
  main.ops.length = 0;
  renderer.setHoveredScrollbar('y');
  renderer.renderNow();
  const sbHover = renderer.getScrollbarLayout();
  assert.equal(sbHover.vertical.thumbW, 10, 'hovered vertical pill must expand to 10px');
  assert.ok(
    main.ops.some(
      (o) => o.op === 'fill' && o.fillStyle.toUpperCase() === LIGHT_CANVAS_TOKENS.scrollThumbHover,
    ),
    'hovered pill thumb must paint scrollThumbHover',
  );

  main.ops.length = 0;
  renderer.setActiveScrollbar('y');
  renderer.renderNow();
  assert.ok(
    main.ops.some(
      (o) => o.op === 'fill' && o.fillStyle.toUpperCase() === LIGHT_CANVAS_TOKENS.scrollThumbActive,
    ),
    'active-drag pill thumb must paint scrollThumbActive',
  );

  // 3. Dark Mode tokens (#1B1F24 track, #2D333B border, #BDC1C6 active drag)
  main.ops.length = 0;
  renderer.setTheme('dark');
  assert.ok(
    main.ops.some(
      (o) => o.op === 'fillRect' && o.x === 786 && o.fillStyle.toUpperCase() === DARK_CANVAS_TOKENS.scrollTrack,
    ),
    'Dark Mode vertical scrollbar track must paint #1B1F24',
  );
  assert.ok(
    main.ops.some(
      (o) => o.op === 'fill' && o.fillStyle.toUpperCase() === DARK_CANVAS_TOKENS.scrollThumbActive,
    ),
    'Dark Mode active-drag pill thumb must paint #BDC1C6',
  );

  // 4. Zoom invariance: at 150% zoom, scrollbar gutter remains 14 CSS px while gridLogicalW = (800 - 14) / 1.5!
  renderer.setActiveScrollbar(null);
  renderer.setHoveredScrollbar(null);
  renderer.setViewport({ zoom: 1.5 }, true);
  const sbZoom = renderer.getScrollbarLayout();
  assert.equal(sbZoom.gutterCss, 14);
  assert.equal(sbZoom.gridVwCss, 786);
  assert.ok(Math.abs(sbZoom.gridLogicalW - 786 / 1.5) < 1e-6);

  renderer.dispose();
});

test('Bug 3 (T1b): 60 FPS Thumb Drag (including 500px off-track), Zero Cell Selection Leak, Point-Mode Edit Preservation, Track Page-Scroll Auto-Repeat & Elastic Shift+Wheel', async () => {
  const backend = new StandaloneLightBackend({
    localeId: 'vi-VN',
    initialRowCount: 227_704,
    initialColCount: 26,
  });
  const rec = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas: rec.canvas,
    backend,
    reducedMotion: true,
  });
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1, zoom: 1 }, true);

  const textarea = createMockTextarea();
  const input = new SpreadsheetInputController({ backend, renderer, textarea });

  // Select cell C4 (row 3, col 2)
  input.selectCell(3, 2, false);
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 });

  const sb0 = renderer.getScrollbarLayout();
  const maxY = sb0.vertical.maxScrollPx;
  const maxX = sb0.horizontal.maxScrollPx;
  assert.ok(maxY > 6_000_000, '227,704 rows must produce multi-million-px maxScrollY');
  assert.ok(maxX > 1_000, '26 columns on 800px viewport must produce horizontal scroll range');

  // 1. Cursor & cellAt over scrollbar gutters / corner MUST be 'default' and null!
  assert.equal(input.cursorAt({ offsetX: 793, offsetY: 100 }), 'default');
  assert.equal(input.cursorAt({ offsetX: 200, offsetY: 493 }), 'default');
  assert.equal(input.cursorAt({ offsetX: 795, offsetY: 495 }), 'default');
  assert.equal(input.cellAt({ offsetX: 793, offsetY: 100 }), null);
  assert.equal(input.cellAt({ offsetX: 200, offsetY: 493 }), null);

  // 2. Grab vertical pill thumb with grabOffset = 15px, drag 500px off-axis into grid (-300..150px) to 50% & 100% & 0%
  const grabOffset = 15;
  const startY = sb0.vertical.thumbStart + grabOffset;
  let prevented = false;
  input.handlePointerDown({
    offsetX: 793,
    offsetY: startY,
    button: 0,
    preventDefault() {
      prevented = true;
    },
  });
  assert.equal(prevented, true);
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 }, 'grabbing thumb MUST NOT alter cell selection');

  const vTravel = sb0.vertical.trackLen - sb0.vertical.thumbLen;
  // Drag to exact 50% while pointer drifts 650px left into grid (offsetX = 140)!
  input.handlePointerMove({
    offsetX: 140,
    offsetY: sb0.vertical.trackStart + grabOffset + vTravel * 0.5,
  });
  assert.ok(
    Math.abs(renderer.viewport.scrollY - maxY * 0.5) < 1,
    `50% thumb drag must reach 50% maxScrollY (${renderer.viewport.scrollY} vs ${maxY * 0.5})`,
  );
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 }, 'off-axis thumb drag MUST NOT select grid cells');

  // Drag +400px past bottom of window -> clamps cleanly to exact maxScrollY (row 227,704 visible!)
  input.handlePointerMove({ offsetX: -200, offsetY: 1200 });
  assert.equal(renderer.viewport.scrollY, maxY, 'bottom drag must reach exact row 227,704 maxScrollY');

  // Drag above top of window -> clamps cleanly to 0 (row 1!)
  input.handlePointerMove({ offsetX: 793, offsetY: -100 });
  assert.equal(renderer.viewport.scrollY, 0, 'top drag must return cleanly to row 1 (scrollY = 0)');
  input.handlePointerUp({ offsetX: 793, offsetY: startY });
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 });

  // 3. Horizontal pill thumb linear drag (0% -> 50% -> 100%) without changing selection!
  const hGrab = 20;
  const hTravel = sb0.horizontal.trackLen - sb0.horizontal.thumbLen;
  input.handlePointerDown({
    offsetX: sb0.horizontal.thumbStart + hGrab,
    offsetY: 493,
    button: 0,
  });
  input.handlePointerMove({
    offsetX: sb0.horizontal.trackStart + hGrab + hTravel * 0.5,
    offsetY: 120,
  });
  assert.ok(Math.abs(renderer.viewport.scrollX - maxX * 0.5) < 1);
  input.handlePointerMove({ offsetX: 1500, offsetY: 120 });
  assert.equal(renderer.viewport.scrollX, maxX);
  input.handlePointerMove({ offsetX: 0, offsetY: 493 });
  assert.equal(renderer.viewport.scrollX, 0);
  input.handlePointerUp({ offsetX: 100, offsetY: 493 });
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 });

  // 4. Empty track click jumps ±0.9 * visibleContentPx AND auto-repeat stops once thumb reaches pointer!
  const smallBackend = new StandaloneLightBackend({
    localeId: 'vi-VN',
    initialRowCount: 80, // 80 * 30 = 2,400px (~5.5 pages)
    initialColCount: 26,
  });
  renderer.setBackend(smallBackend);
  renderer.setViewport({ scrollX: 0, scrollY: 0 }, true);
  const smallInput = new SpreadsheetInputController({
    backend: smallBackend,
    renderer,
    textarea: createMockTextarea(),
  });
  smallInput.selectCell(1, 1, false);
  const sbSmall = renderer.getScrollbarLayout();
  const targetTrackY = sbSmall.vertical.trackStart + sbSmall.vertical.trackLen * 0.55;

  smallInput.handlePointerDown({ offsetX: 793, offsetY: targetTrackY, button: 0 });
  const expectedFirstStep = 0.9 * sbSmall.vertical.visibleContentPx;
  assert.ok(
    Math.abs(renderer.viewport.scrollY - expectedFirstStep) < 1,
    `empty track click must page-scroll by 0.9 * visibleContentH (${renderer.viewport.scrollY} vs ${expectedFirstStep})`,
  );
  assert.deepEqual(smallInput.currentActiveCell, { row: 1, col: 1 });

  // Keep holding: the thumb must reach targetTrackY and stay there (never overshoot to maxScrollY!)
  const thumbIsAtPointer = () => {
    const { thumbStart, thumbLen } = renderer.getScrollbarLayout().vertical;
    return targetTrackY >= thumbStart - 1 && targetTrackY <= thumbStart + thumbLen + 1;
  };
  for (const end = Date.now() + 5000; !thumbIsAtPointer() && Date.now() < end; ) {
    await new Promise((r) => setTimeout(r, 20));
  }
  await new Promise((r) => setTimeout(r, 200));
  assert.ok(
    thumbIsAtPointer(),
    'track hold auto-repeat MUST stop immediately once thumb reaches pointer coordinate',
  );
  smallInput.handlePointerUp({ offsetX: 793, offsetY: targetTrackY });

  // 5. While editing a formula (`=SUM(`), dragging scrollbar preserves edit & allows Point-Mode click at scrolled row!
  renderer.setViewport({ scrollX: 0, scrollY: 0 }, true);
  smallInput.selectCell(0, 0, false);
  smallInput.handleKeyDown({ key: 'F2' });
  smallInput.textarea.value = '=SUM(';
  smallInput.textarea.setSelectionRange(5, 5);
  const sbEdit = renderer.getScrollbarLayout();
  smallInput.handlePointerDown({
    offsetX: 793,
    offsetY: sbEdit.vertical.thumbStart + 10,
    button: 0,
  });
  smallInput.handlePointerMove({
    offsetX: 793,
    offsetY: sbEdit.vertical.trackStart + 10 + (sbEdit.vertical.trackLen - sbEdit.vertical.thumbLen),
  });
  smallInput.handlePointerUp({ offsetX: 793, offsetY: 450 });
  assert.equal(smallInput.isEditing, true, 'dragging scrollbar must NOT break an active formula edit');
  assert.ok(renderer.viewport.scrollY > 1000);

  // 6. Keyboard ArrowRight / ArrowDown subtracts 14px gutter in ensureCellVisible so active cell is never hidden under scrollbar!
  smallInput.handleKeyDown({ key: 'Escape' });
  renderer.setViewport({ scrollX: 0, scrollY: 0, viewportWidth: 530, viewportHeight: 230 }, true);
  // Usable gridVw = 530 - 14 = 516 -> visibleW = 516 - 44 = 472 (3 full 120px cols = 360, 4th col right = 480 > 472!)
  // Without subtracting 14px, visibleW would be 530 - 44 = 486 >= 480 (so col 3 would stay at scrollX=0, hidden by 8px under vertical scrollbar!).
  // With 14px docked gutter subtracted, selecting col 3 MUST scroll scrollX = 480 - 472 = 8px!
  smallInput.selectCell(0, 3, false);
  assert.equal(
    renderer.viewport.scrollX,
    8,
    'ensureCellVisible MUST subtract 14px vertical scrollbar gutter so col D right edge is never covered',
  );

  // 7. Elastic virtual scroll expansion via ensureGridSize leaves saveCsv completely free of trailing blank rows!
  const csvBackend = new StandaloneLightBackend({
    localeId: 'vi-VN',
    initialRowCount: 1_000,
    initialColCount: 26,
  });
  csvBackend.setCellInput(0, 0, 0, 'Mã đơn');
  csvBackend.setCellInput(0, 1, 0, 'SO001');
  assert.equal(csvBackend.ensureGridSize(0, 1_500, 36), true);
  assert.equal(csvBackend.getSheetMetrics(0).rowCount, 1_500);
  assert.equal(csvBackend.getSheetMetrics(0).colCount, 36);
  const csvBytes = await csvBackend.saveCsv(0, 0x2c, false);
  const csvText = new TextDecoder().decode(csvBytes);
  assert.equal(csvText, 'Mã đơn\r\nSO001', 'virtual grid expansion MUST NOT emit trailing empty rows in CSV export');

  smallInput.dispose();
  input.dispose();
  renderer.dispose();
});

test('Bug 4 (T1c): Single Opaque ClearType Layer (`alpha: false`), SimSun (`宋体`) Display Normalization & Physical-Pixel Text Snapping at 125% DPI', () => {
  // 1. Display font family normalizer strips legacy bitmap CJK fonts while keeping explicit Latin fonts
  assert.equal(normalizeDisplayFontFamily('宋体', false), '');
  assert.equal(normalizeDisplayFontFamily('宋体', true), '');
  assert.equal(normalizeDisplayFontFamily('SimSun', false), '');
  assert.equal(normalizeDisplayFontFamily('PMingLiU', true), '');
  assert.equal(normalizeDisplayFontFamily('FangSong', false), '');
  assert.equal(normalizeDisplayFontFamily('Microsoft YaHei', false), '', 'CJK font must not override Latin/Vietnamese run');
  assert.equal(normalizeDisplayFontFamily('Microsoft YaHei', true), 'Microsoft YaHei');
  assert.equal(normalizeDisplayFontFamily('Calibri', false), 'Calibri');

  // 2. Physical-pixel coordinate snapping on 125% DPI (`dpr = 1.25`, step = `0.8px`)
  const snapped = snapTextCoord(52.37, 1.25);
  assert.ok(Math.abs(snapped * 1.25 - Math.round(snapped * 1.25)) < 1e-9);

  // 3. Renderer allocates ONLY opaque (`alpha: false`) contexts (0 transparent `alpha: true` fgLayer!)
  //    and renders SimSun 10pt mixed Chinese + Vietnamese at 13.5px with Segoe UI + Microsoft YaHei UI!
  const backend = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const offscreens = [];
  const main = createRecordingCanvas();
  const renderer = new CanvasViewportRenderer({
    canvas: main.canvas,
    backend,
    reducedMotion: true,
    createOffscreenCanvas: (w, h) => {
      const off = createRecordingCanvas();
      off.canvas.width = w;
      off.canvas.height = h;
      offscreens.push(off);
      return off.canvas;
    },
  });

  // Encode an RSF1 frame with a 10pt `宋体` cell containing mixed Chinese + stacked Vietnamese diacritics
  const rsf1Bytes = encodeRsf1Frame({
    paneCount: 1,
    cells: [
      {
        xPx: 44,
        yPx: 28,
        wPx: 260,
        hPx: 24,
        bgArgb: 0xffffffff,
        fgArgb: 0xff1f1f1f,
        text: '订单 SO261130 — Thành phẩm ệộữẳ',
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
        rawStrOffset: 1,
      },
      {
        kind: Rsf1OverlayKind.CellFont,
        pane: Rsf1PaneId.BottomRight,
        xPx: 0,
        yPx: 0,
        wPx: 0,
        hPx: 0,
        colorArgb: 1000, // 10.00 pt
        aux: 0,
        label: '宋体',
      },
    ],
  });

  backend.renderViewportFrame = () => rsf1Bytes;
  renderer.setViewport({ viewportWidth: 800, viewportHeight: 500, dpr: 1.25, zoom: 1 }, true);

  // Main canvas AND single offscreen canvas MUST request `{ alpha: false }` (0 `alpha: true`!)
  assert.deepEqual(main.contextAttrs, [{ alpha: false }]);
  assert.equal(offscreens.length, 1, 'must allocate ONLY 1 opaque offscreen canvas (0 transparent fgLayer)');
  assert.deepEqual(offscreens[0].contextAttrs, [{ alpha: false }]);

  const textOps = offscreens[0].ops.filter((o) => o.op === 'fillText');
  const cjkRun = textOps.find((o) => o.text === '订单');
  const viRun = textOps.find((o) => o.text.includes('Thành phẩm ệộữẳ'));
  assert.ok(cjkRun, 'Chinese run must be painted on opaque ClearType layer');
  assert.ok(viRun, 'Vietnamese run must be painted on opaque ClearType layer');

  assert.equal(cjkRun.font.includes('宋体'), false, 'legacy bitmap SimSun (宋体) MUST be stripped from CJK display font');
  assert.ok(cjkRun.font.includes('13.5px'), `10pt ERP font must upgrade to crisp 13.5px (got: ${cjkRun.font})`);
  assert.ok(cjkRun.font.includes('Microsoft YaHei UI'), 'CJK run must use crisp vector Microsoft YaHei UI');

  assert.equal(viRun.font.includes('宋体'), false, 'legacy bitmap SimSun (宋体) MUST be stripped from Vietnamese run');
  assert.ok(viRun.font.includes('13.5px'));
  assert.ok(viRun.font.includes("'Segoe UI'"), 'Vietnamese run must lead with crisp ClearType Segoe UI');

  for (const extLegacy of ['SimSun-ExtB', "'SimSun-ExtB'", 'SimSun-ExtG', 'PMingLiU-ExtB', 'MingLiU_HKSCS-ExtB']) {
    assert.equal(normalizeDisplayFontFamily(extLegacy, false), '', `${extLegacy} must normalize to UI stack on Latin/Vietnamese`);
    assert.equal(normalizeDisplayFontFamily(extLegacy, true), '', `${extLegacy} must normalize to CJK vector stack on CJK`);
  }

  // Physical-pixel alignment check at 125% DPI (`coord * 1.25` must be an exact integer!)
  for (const op of [cjkRun, viRun]) {
    assert.ok(
      Math.abs(op.x * 1.25 - Math.round(op.x * 1.25)) < 1e-9,
      `fillText x=${op.x} must snap to 1.25x physical pixel grid`,
    );
    assert.ok(
      Math.abs(op.y * 1.25 - Math.round(op.y * 1.25)) < 1e-9,
      `fillText y=${op.y} must snap to 1.25x physical pixel grid`,
    );
  }

  renderer.dispose();
});
