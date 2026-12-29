/**
 * @rspreadsheet/core — Comprehensive Drawing Layer, Canvas Integration & Print Tests (`node --test`)
 *
 * Verifies:
 * 1. Z-order sorting & render-pass ordering (AFTER fgLayer, BEFORE Pass G selection & headers)
 * 2. Viewport culling + 1.5x prefetch margin + max concurrent decode throttling
 * 3. Bounded LRU eviction (entry count & decoded byte budget) + bitmap.close() on eviction,
 *    off-window completion, sheet switch & dispose()
 * 4. Zero-WASM overlay-only repaint (`invalidateOverlay` -> `lastRenderUsedGridCache === true`)
 * 5. Exact `srcRect` crop (positive & negative inset), rotation (`rotDeg`), flip (`flipH`/`flipV`),
 *    Zoom (50%..200%) & HiDPI (1x..2x)
 * 6. 4-viewport freeze-pane clipping (TopLeft, TopRight, BottomLeft, BottomRight) & empty-cell sheets
 * 7. Industrial placeholders for EMF, WMF, Chart, magic-byte sniffed extensionless media & decode failure
 *    (Light & Dark theme)
 * 8. Preset OOXML shapes, textboxes (Vietnamese + CJK word-wrap, non-mirrored text on flipH) & connectors
 * 9. Vector HTML/SVG Print & PDF output (`print.ts`) with crop/rotate/flip, SVG shapes/connectors,
 *    Light-paper override in Dark UI mode, multi-page & repeated-header placement
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import { DARK_CANVAS_TOKENS, LIGHT_CANVAS_TOKENS } from '@rspreadsheet/theme';
import {
  CanvasViewportRenderer,
  Rsf1PaneId,
  StandaloneLightBackend,
  generatePrintDocumentHtml,
  paginateSheetForPrint,
} from '../dist/index.js';
import {
  DrawingLayer,
  computePictureCropRect,
  computeRotatedAabb,
  isBrowserSupportedImageMime,
  resolvePlaceholderBadge,
  sniffImageMime,
  sortDrawingsByZOrder,
} from '../dist/drawing-layer.js';

/* ============================================================================
 * Mock Recording Canvas & Offscreen Factory (Supports drawImage 3/5/9-arg, rotate, ellipse)
 * ============================================================================ */

function createRecordingCanvas(width = 800, height = 500) {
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
    imageSmoothingEnabled: true,
    imageSmoothingQuality: 'low',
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
    ellipse(x, y, rx, ry, rot, sa, ea) {
      ops.push({ op: 'ellipse', x, y, rx, ry, rot, sa, ea });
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
    rotate(angle) {
      ops.push({ op: 'rotate', angle });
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
        fillStyle: this.fillStyle,
        font: this.font,
        textAlign: this.textAlign,
      });
    },
    measureText(text) {
      return { width: Array.from(text).length * 7 };
    },
    createLinearGradient(x0, y0, x1, y1) {
      const stops = [];
      const grad = {
        x0,
        y0,
        x1,
        y1,
        stops,
        addColorStop(offset, color) {
          stops.push({ offset, color });
        },
      };
      ops.push({ op: 'createLinearGradient', x0, y0, x1, y1 });
      return grad;
    },
    drawImage(...args) {
      ops.push({ op: 'drawImage', args });
    },
  };

  const canvas = {
    width,
    height,
    style: { width: `${width}px`, height: `${height}px` },
    getContext(id) {
      return id === '2d' ? ctx : null;
    },
  };

  return { canvas, ctx, ops };
}

function createFakePngBytes(tag = 1) {
  return new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, tag & 0xff, 0x00, 0x01, 0x02]);
}

function createFakeEmfBytes() {
  const buf = new Uint8Array(48);
  buf[0] = 0x01;
  buf[40] = 0x20;
  buf[41] = 0x45;
  buf[42] = 0x4d;
  buf[43] = 0x46;
  return buf;
}

function createFakeWmfBytes() {
  return new Uint8Array([0xd7, 0xcd, 0xc6, 0x9a, 0x00, 0x00, 0x00, 0x00]);
}

function createFakeBmpBytes() {
  return new Uint8Array([0x42, 0x4d, 0x36, 0x00, 0x00, 0x00, 0x00, 0x00]);
}

function createFakeJpegBytes() {
  return new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10]);
}

function flushMicrotasks() {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function createDrawingBackend(drawingsBySheet, mediaMap) {
  const base = new StandaloneLightBackend({ localeId: 'vi-VN' });
  const mediaFetchLog = [];
  let renderViewportCalls = 0;

  const origRender = base.renderViewportFrame.bind(base);
  base.renderViewportFrame = (...args) => {
    renderViewportCalls++;
    return origRender(...args);
  };
  base.getSheetDrawings = (sheetIdx) => drawingsBySheet.get(sheetIdx) ?? [];
  base.getMediaAsset = (mediaId) => {
    mediaFetchLog.push(mediaId);
    return mediaMap.get(mediaId) ?? null;
  };

  return {
    backend: base,
    mediaFetchLog,
    getRenderViewportCalls: () => renderViewportCalls,
  };
}

/* ============================================================================
 * 1. Pure Helpers: MIME Sniffing, Badges, Z-Order, Crop & Rotated AABB
 * ============================================================================ */

test('drawing-layer helpers: magic-byte MIME sniffing, placeholder badges, z-order & crop math', () => {
  assert.equal(sniffImageMime(createFakePngBytes()), 'image/png');
  assert.equal(sniffImageMime(createFakeJpegBytes()), 'image/jpeg');
  assert.equal(sniffImageMime(createFakeBmpBytes()), 'image/bmp');
  assert.equal(sniffImageMime(createFakeEmfBytes()), 'image/x-emf');
  assert.equal(sniffImageMime(createFakeWmfBytes()), 'image/x-wmf');

  assert.equal(isBrowserSupportedImageMime('image/png'), true);
  assert.equal(isBrowserSupportedImageMime('image/bmp'), true);
  assert.equal(isBrowserSupportedImageMime('image/x-emf'), false);
  assert.equal(isBrowserSupportedImageMime('image/x-wmf'), false);

  assert.deepEqual(resolvePlaceholderBadge('image/x-emf', 'Barcode.emf'), {
    badge: 'EMF',
    title: 'Barcode.emf',
  });
  assert.deepEqual(resolvePlaceholderBadge('image/x-wmf', 'WMF'), {
    badge: 'WMF',
    title: null,
  });
  assert.deepEqual(resolvePlaceholderBadge(null, 'Chart: Q4 Revenue'), {
    badge: 'Chart',
    title: 'Q4 Revenue',
  });
  assert.deepEqual(resolvePlaceholderBadge(null, 'Biểu đồ doanh thu'), {
    badge: 'Chart',
    title: 'Biểu đồ doanh thu',
  });

  const sorted = sortDrawingsByZOrder([
    { id: 3, zOrder: 30, kind: 'shape', xPx: 0, yPx: 0, wPx: 10, hPx: 10, hidden: false, fromRow: 0, fromCol: 0 },
    { id: 1, zOrder: 10, kind: 'shape', xPx: 0, yPx: 0, wPx: 10, hPx: 10, hidden: false, fromRow: 0, fromCol: 0 },
    { id: 2, zOrder: 20, kind: 'shape', xPx: 0, yPx: 0, wPx: 10, hPx: 10, hidden: false, fromRow: 0, fromCol: 0 },
  ]);
  assert.deepEqual(
    sorted.map((d) => d.id),
    [1, 2, 3],
  );

  // Positive crop
  const posCrop = computePictureCropRect(
    1000,
    500,
    { left: 0.1, top: 0.2, right: 0.3, bottom: 0.1 },
    20,
    40,
    200,
    100,
  );
  assert.ok(posCrop);
  assert.equal(posCrop.hasCrop, true);
  assert.equal(posCrop.sx, 100);
  assert.equal(posCrop.sy, 100);
  assert.equal(Math.round(posCrop.sw), 600);
  assert.equal(Math.round(posCrop.sh), 350);
  assert.equal(posCrop.dx, 20);
  assert.equal(posCrop.dy, 40);
  assert.equal(posCrop.dw, 200);
  assert.equal(posCrop.dh, 100);

  // Negative crop (Excel outward inset padding)
  const negCrop = computePictureCropRect(
    400,
    200,
    { left: -0.25, top: 0, right: -0.25, bottom: 0 },
    0,
    0,
    150,
    100,
  );
  assert.ok(negCrop);
  assert.equal(negCrop.hasCrop, true);
  assert.equal(negCrop.sx, 0);
  assert.equal(negCrop.sw, 400);
  assert.equal(Math.round(negCrop.dx), 25);
  assert.equal(Math.round(negCrop.dw), 100);

  // 90-degree rotated AABB swaps width and height around center
  const rotBox = computeRotatedAabb(100, 50, 200, 100, 90);
  assert.ok(Math.abs(rotBox.x1 - 150) < 0.01);
  assert.ok(Math.abs(rotBox.x2 - 250) < 0.01);
  assert.ok(Math.abs(rotBox.y1 - 0) < 0.01);
  assert.ok(Math.abs(rotBox.y2 - 200) < 0.01);
});

/* ============================================================================
 * 2. Viewport Culling, 1.5x Prefetch Margin, Concurrency Limit & LRU .close()
 * ============================================================================ */

test('DrawingLayer: viewport culling + 1.5x prefetch margin + concurrency cap + LRU bitmap.close() eviction', async () => {
  const pendingResolvers = new Map();
  const closedIds = [];
  let maxObservedInFlight = 0;
  let currentInFlight = 0;
  const decodedOrder = [];

  const drawings = [];
  const mediaMap = new Map();
  // Create 50 vertical images, each 100px tall stacked every 120px (y = 0, 120, 240, ..., 5880)
  for (let i = 0; i < 50; i++) {
    drawings.push({
      id: i + 1,
      zOrder: i,
      kind: 'picture',
      xPx: 10,
      yPx: i * 120,
      wPx: 100,
      hPx: 100,
      hidden: false,
      fromRow: i * 4,
      fromCol: 0,
      mediaId: i,
      mime: 'image/png',
    });
    mediaMap.set(i, { bytes: createFakePngBytes(i), mime: 'image/png' });
  }

  let decodeCallbacks = 0;
  const layer = new DrawingLayer({
    onImageDecoded: () => {
      decodeCallbacks++;
    },
    maxCacheEntries: 4,
    maxCacheBytes: 1024 * 1024,
    maxConcurrentDecodes: 2,
    prefetchSpanMultiplier: 1.5,
    decodeImage: (bytes) => {
      const id = bytes[8];
      decodedOrder.push(id);
      currentInFlight++;
      if (currentInFlight > maxObservedInFlight) maxObservedInFlight = currentInFlight;
      return new Promise((resolve) => {
        pendingResolvers.set(id, () => {
          currentInFlight--;
          resolve({
            image: { kind: 'mock-bitmap', id },
            width: 100,
            height: 100,
            approxBytes: 100 * 100 * 4,
            close() {
              closedIds.push(id);
            },
          });
        });
      });
    },
  });

  const fetchedIds = [];
  const getAsset = (id) => {
    fetchedIds.push(id);
    return mediaMap.get(id) ?? null;
  };

  // Viewport height = 400 (clipY=28, clipH=400).
  // Visible contentY: [0, 400] -> images 0 (0..100), 1 (120..220), 2 (240..340), 3 (360..460).
  // 1.5x prefetch adds 0.25*400 = 100px below -> contentY up to 500 -> image 4 (480..580).
  // Images 5..49 MUST NOT be fetched or decoded!
  const { ctx } = createRecordingCanvas(800, 428);
  const frameAtTop = {
    drawings,
    panes: [
      {
        pane: Rsf1PaneId.BottomRight,
        clipX: 44,
        clipY: 28,
        clipW: 756,
        clipH: 400,
        offX: 0,
        offY: 0,
        isFrozenX: false,
        isFrozenY: false,
      },
    ],
    headerW: 44,
    headerH: 28,
    frozenWidthPx: 0,
    frozenHeightPx: 0,
    frozenRows: 0,
    frozenCols: 0,
  };

  layer.paintPanes(ctx, frameAtTop, LIGHT_CANVAS_TOKENS, 1, getAsset);

  // Max concurrent decodes strictly capped at 2!
  assert.equal(layer.inFlightDecodeCount, 2);
  assert.equal(maxObservedInFlight, 2);
  assert.deepEqual(fetchedIds, [0, 1], 'only 2 highest-priority visible items should start immediately');

  // Drain all 5 items in window (0,1,2,3 visible + 4 prefetch)
  while (pendingResolvers.size > 0) {
    const [id, finish] = pendingResolvers.entries().next().value;
    pendingResolvers.delete(id);
    finish();
    await flushMicrotasks();
  }

  assert.equal(maxObservedInFlight, 2, 'in-flight concurrency must never exceed maxConcurrentDecodes');
  assert.deepEqual(
    decodedOrder,
    [0, 1, 2, 3, 4],
    'ONLY visible (0..3) + 1.5x prefetch (4) decoded; offscreen 5..49 completely untouched',
  );
  assert.equal(decodeCallbacks, 5);
  // maxCacheEntries = 4 -> 5th decoded item must have evicted LRU entry #0 and called bitmap.close()!
  assert.equal(layer.cachedBitmapCount, 4);
  assert.deepEqual(closedIds, [0], 'LRU eviction must call bitmap.close() immediately');
  assert.equal(layer.hasDecodedMedia(0), false);
  assert.equal(layer.hasDecodedMedia(4), true);

  // Now scroll far down to y = 3600 (images 30..33 visible) while starting decode of image 30,
  // then immediately jump to y = 5400 BEFORE image 30 finishes decoding -> stale image 30 must auto-close!
  const frameAtMid = {
    ...frameAtTop,
    panes: [{ ...frameAtTop.panes[0], offY: 3600 }],
  };
  layer.paintPanes(ctx, frameAtMid, LIGHT_CANVAS_TOKENS, 1, getAsset);
  assert.ok(pendingResolvers.has(30), 'image 30 should be in flight');

  const frameAtBottom = {
    ...frameAtTop,
    panes: [{ ...frameAtTop.panes[0], offY: 5400 }],
  };
  layer.paintPanes(ctx, frameAtBottom, LIGHT_CANVAS_TOKENS, 1, getAsset);
  // Complete stale image 30 (now outside bottom viewport window!)
  const finish30 = pendingResolvers.get(30);
  pendingResolvers.delete(30);
  finish30();
  await flushMicrotasks();
  assert.ok(closedIds.includes(30), 'in-flight decode completing after scrolling away must auto-close immediately');
  assert.equal(layer.hasDecodedMedia(30), false);

  // Dispose must close all remaining cached bitmaps!
  const beforeDisposeCount = closedIds.length;
  const cachedBeforeDispose = layer.cachedBitmapCount;
  layer.dispose();
  assert.equal(layer.cachedBitmapCount, 0);
  assert.equal(layer.cachedDecodedBytes, 0);
  assert.equal(closedIds.length, beforeDisposeCount + cachedBeforeDispose);
});

test('DrawingLayer: byte-budget LRU eviction + global createImageBitmap fallback path', async () => {
  const closed = [];
  const origCreateImageBitmap = globalThis.createImageBitmap;
  let createCalls = 0;

  // Mock globalThis.createImageBitmap (verifying defaultDecodeImage path!)
  globalThis.createImageBitmap = async (blob) => {
    const id = ++createCalls;
    assert.ok(blob instanceof Blob);
    return {
      id,
      width: 100,
      height: 100, // 100*100*4 = 40,000 bytes per bitmap
      close() {
        closed.push(id);
      },
    };
  };

  try {
    const layer = new DrawingLayer({
      onImageDecoded: () => {},
      maxCacheEntries: 32,
      maxCacheBytes: 85_000, // Fits at most TWO 40,000-byte bitmaps!
      maxConcurrentDecodes: 4,
    });

    const drawings = [0, 1, 2].map((i) => ({
      id: i + 1,
      zOrder: i,
      kind: 'picture',
      xPx: i * 50,
      yPx: 0,
      wPx: 40,
      hPx: 40,
      hidden: false,
      fromRow: 0,
      fromCol: i,
      mediaId: i,
      mime: 'image/png',
    }));

    const { ctx } = createRecordingCanvas(600, 400);
    layer.paintPanes(
      ctx,
      {
        drawings,
        panes: [
          {
            pane: Rsf1PaneId.BottomRight,
            clipX: 44,
            clipY: 28,
            clipW: 556,
            clipH: 372,
            offX: 0,
            offY: 0,
            isFrozenX: false,
            isFrozenY: false,
          },
        ],
        headerW: 44,
        headerH: 28,
        frozenWidthPx: 0,
        frozenHeightPx: 0,
        frozenRows: 0,
        frozenCols: 0,
      },
      LIGHT_CANVAS_TOKENS,
      1,
      (id) => ({ bytes: createFakePngBytes(id), mime: 'image/png' }),
    );

    await flushMicrotasks();
    await flushMicrotasks();

    assert.equal(createCalls, 3);
    assert.equal(layer.cachedBitmapCount, 2, 'byte budget (85 KB) must cap cache to 2 × 40 KB bitmaps');
    assert.equal(layer.cachedDecodedBytes, 80_000);
    assert.deepEqual(closed, [1], 'oldest bitmap must be .close()d when byte budget exceeded');

    layer.dispose();
    assert.equal(closed.length, 3, 'dispose must close remaining 2 bitmaps');
  } finally {
    globalThis.createImageBitmap = origCreateImageBitmap;
  }
});

/* ============================================================================
 * 3. CanvasViewportRenderer Integration: Layer Order, Zero-WASM Repaint,
 *    Crop, Rotation/Flip, Freeze Panes & Sheet-Switch Cache Eviction
 * ============================================================================ */

test('CanvasViewportRenderer: paints drawings AFTER fgLayer and BEFORE Pass G + zero-WASM overlay repaint on decode', async () => {
  const drawingsBySheet = new Map([
    [
      0,
      [
        {
          id: 20,
          zOrder: 20,
          kind: 'picture',
          xPx: 10,
          yPx: 10,
          wPx: 100,
          hPx: 50,
          hidden: false,
          fromRow: 0,
          fromCol: 0,
          mediaId: 7,
          mime: 'image/png',
          crop: { left: 0.25, top: 0.1, right: 0.25, bottom: 0.4 },
          rotDeg: 90,
          flipH: true,
          flipV: false,
        },
        {
          id: 10,
          zOrder: 10,
          kind: 'shape',
          xPx: 140,
          yPx: 10,
          wPx: 110,
          hPx: 40,
          hidden: false,
          fromRow: 0,
          fromCol: 1,
          shape: {
            prstGeom: 'roundRect',
            text: 'Z10 Shape',
            fillCss: '#EAF3FE',
            strokeCss: '#1D6AD0',
            strokeWidthPx: 2,
            fontCss: '#22252A',
            fontSizePt: 11,
            bold: true,
            hAlign: 'center',
            vAlign: 'middle',
          },
        },
      ],
    ],
  ]);

  const mediaMap = new Map([[7, { bytes: createFakePngBytes(7), mime: 'image/png' }]]);
  const { backend, getRenderViewportCalls } = createDrawingBackend(drawingsBySheet, mediaMap);
  backend.setCellInput(0, 0, 0, 'Cell Text');
  backend.setSelectionState({
    activeCell: { row: 0, col: 0 },
    primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 1 },
    extraRanges: [],
    copyRange: null,
    isCut: false,
  });

  const { canvas, ops } = createRecordingCanvas(600, 400);
  const offscreens = [];
  const closedBitmaps = [];
  const scheduledRafs = [];
  let decodeResolve = null;

  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    requestFrame: (cb) => {
      scheduledRafs.push(cb);
      return scheduledRafs.length;
    },
    cancelFrame: () => {},
    createOffscreenCanvas: (w, h) => {
      const rec = createRecordingCanvas(w, h);
      offscreens.push(rec);
      return rec.canvas;
    },
    drawingLayerOptions: {
      decodeImage: () =>
        new Promise((resolve) => {
          decodeResolve = () =>
            resolve({
              image: { kind: 'decoded-pic-7' },
              width: 400,
              height: 200,
              approxBytes: 400 * 200 * 4,
              close() {
                closedBitmaps.push(7);
              },
            });
        }),
    },
  });

  // Frame 1: Full render builds baseLayer & fgLayer, paints neutral loading frame for pic 7 + Z10 shape
  renderer.setViewport({ viewportWidth: 600, viewportHeight: 400, dpr: 2, zoom: 1 }, true);
  assert.equal(getRenderViewportCalls(), 1);
  assert.equal(renderer.lastRenderUsedGridCache, false);
  assert.ok(decodeResolve, 'pic 7 decode should have started');

  // Verify loading frame was drawn (neutral fillRect, no blank flash) & shape text rendered
  assert.ok(ops.some((o) => o.op === 'fillText' && o.text === 'Z10 Shape'));

  // Now resolve async image decode -> triggers invalidateOverlay() -> zero-WASM cached composite!
  ops.length = 0;
  decodeResolve();
  await flushMicrotasks();
  assert.equal(scheduledRafs.length, 1, 'onImageDecoded must schedule an overlay repaint');
  scheduledRafs.shift()(16);

  assert.equal(
    getRenderViewportCalls(),
    1,
    'overlay repaint after image decode MUST NOT re-run WASM renderViewportFrame',
  );
  assert.equal(renderer.lastRenderUsedGridCache, true);
  assert.equal(renderer.drawingCacheCount, 1);

  // Verify exact composite paint order:
  // single opaque baseLayer blit -> Z10 Shape -> Z20 Picture (cropped + rotated + flipped) -> ActiveCell 2px inner ring!
  const baseBlitIdx = ops.findIndex((o) => o.op === 'drawImage' && o.args[0] === offscreens[0].canvas);
  const shapeIdx = ops.findIndex((o) => o.op === 'fillText' && o.text === 'Z10 Shape');
  const picDrawIdx = ops.findIndex((o) => o.op === 'drawImage' && o.args[0]?.kind === 'decoded-pic-7');
  const activeRingIdx = ops.findIndex(
    (o) =>
      o.op === 'strokeRect' &&
      o.lineWidth === 2 &&
      o.strokeStyle === LIGHT_CANVAS_TOKENS.accent,
  );

  assert.ok(baseBlitIdx >= 0, 'opaque baseLayer must blit first');
  assert.ok(shapeIdx > baseBlitIdx, 'drawings must paint AFTER baseLayer');
  assert.ok(picDrawIdx > shapeIdx, 'zOrder=20 picture must paint AFTER zOrder=10 shape');
  assert.ok(activeRingIdx > picDrawIdx, 'Pass G ActiveCell selection ring must paint ON TOP of drawings');

  // Verify exact 9-arg srcRect crop coordinates on 400x200 bitmap with crop {0.25, 0.1, 0.25, 0.4}:
  // sx=100, sy=20, sw=200, sh=100, drawn at local (-dw/2, -dh/2, dw, dh) = (-50, -25, 100, 50)
  const picOp = ops[picDrawIdx];
  assert.equal(picOp.args.length, 9, 'cropped picture must call 9-arg drawImage');
  assert.equal(picOp.args[1], 100);
  assert.equal(picOp.args[2], 20);
  assert.equal(picOp.args[3], 200);
  assert.equal(picOp.args[4], 100);
  assert.equal(picOp.args[5], -50);
  assert.equal(picOp.args[6], -25);
  assert.equal(picOp.args[7], 100);
  assert.equal(picOp.args[8], 50);

  // Verify rotation (90 deg = PI/2) and flipH (-1, 1) around center preceded drawImage
  const rotateOp = ops.slice(shapeIdx, picDrawIdx).find((o) => o.op === 'rotate');
  const scaleOp = ops.slice(shapeIdx, picDrawIdx).find((o) => o.op === 'scale');
  assert.ok(rotateOp && Math.abs(rotateOp.angle - Math.PI / 2) < 1e-6);
  assert.ok(scaleOp && scaleOp.x === -1 && scaleOp.y === 1);

  // Switching to Sheet 2 must immediately close cached bitmaps from Sheet 1!
  backend.addSheet('Sheet2');
  backend.setActiveSheetIndex(1);
  renderer.renderNow();
  assert.deepEqual(closedBitmaps, [7], 'sheet switch must immediately close bitmaps from previous sheet');
  assert.equal(renderer.drawingCacheCount, 0);

  renderer.dispose();
});

test('CanvasViewportRenderer: 4-viewport freeze-pane clipping, empty-cell sheet & Zoom 50%/200%', async () => {
  const drawingsBySheet = new Map([
    [
      0,
      [
        // TopLeft frozen (inside row 0, col 0 -> xPx=10, yPx=5)
        {
          id: 1,
          zOrder: 1,
          kind: 'shape',
          xPx: 10,
          yPx: 5,
          wPx: 80,
          hPx: 20,
          hidden: false,
          fromRow: 0,
          fromCol: 0,
          shape: { prstGeom: 'rect', text: 'FrozenTL', fillCss: '#FFFFFF', strokeCss: '#22252A' },
        },
        // BottomRight scrollable (row 10, col 5 -> xPx=600, yPx=300)
        {
          id: 2,
          zOrder: 2,
          kind: 'shape',
          xPx: 600,
          yPx: 300,
          wPx: 100,
          hPx: 30,
          hidden: false,
          fromRow: 10,
          fromCol: 5,
          shape: { prstGeom: 'rect', text: 'ScrollBR', fillCss: '#FFFFFF', strokeCss: '#22252A' },
        },
        // Hidden drawing (must NEVER draw!)
        {
          id: 3,
          zOrder: 3,
          kind: 'shape',
          xPx: 10,
          yPx: 5,
          wPx: 80,
          hPx: 20,
          hidden: true,
          fromRow: 0,
          fromCol: 0,
          shape: { prstGeom: 'rect', text: 'HiddenNever', fillCss: '#FFFFFF', strokeCss: '#22252A' },
        },
      ],
    ],
  ]);

  const { backend } = createDrawingBackend(drawingsBySheet, new Map());
  // Empty sheet (0 cell values!) with freeze panes at row 1, col 1
  backend.setFreezePanes(0, 1, 1);

  const { canvas, ops } = createRecordingCanvas(500, 300);
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    // Force direct single-canvas path too to verify empty-cell pane rendering!
    createOffscreenCanvas: () => null,
  });

  // At scroll=(0,0), viewport 500x300 at 100% zoom: FrozenTL visible, ScrollBR (x=600, y=300) offscreen!
  renderer.setViewport({ scrollX: 0, scrollY: 0, viewportWidth: 500, viewportHeight: 300, zoom: 1, dpr: 1 }, true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'FrozenTL'), true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'ScrollBR'), false);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'HiddenNever'), false);

  // Scroll to (400, 200): BOTH FrozenTL (pinned!) AND ScrollBR (scrolled into view!) must render!
  ops.length = 0;
  renderer.setViewport({ scrollX: 400, scrollY: 200 }, true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'FrozenTL'), true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'ScrollBR'), true);

  // Zoom out to 50% at scroll=(0,0) -> logical viewport becomes 1000x600 -> ScrollBR becomes visible without scrolling!
  ops.length = 0;
  renderer.setViewport({ scrollX: 0, scrollY: 0, zoom: 0.5, dpr: 2 }, true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'ScrollBR'), true);
  assert.ok(
    ops.some((o) => o.op === 'setTransform' && o.a === 1 && o.d === 1),
    'effScale = dpr(2) * zoom(0.5) = 1.0',
  );

  // Zoom in to 200% at scroll=(0,0), dpr=2 -> effScale = 4.0, logical viewport = 250x150 -> ScrollBR culled!
  ops.length = 0;
  renderer.setViewport({ scrollX: 0, scrollY: 0, zoom: 2.0, dpr: 2 }, true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'FrozenTL'), true);
  assert.equal(ops.some((o) => o.op === 'fillText' && o.text === 'ScrollBR'), false);
  assert.ok(ops.some((o) => o.op === 'setTransform' && o.a === 4 && o.d === 4));

  renderer.dispose();
});

/* ============================================================================
 * 4. EMF / WMF / Chart / Decode-Failure Industrial Placeholders (Light & Dark)
 * ============================================================================ */

test('DrawingLayer: EMF, WMF, Chart & decode-failure render dashed placeholders in Light & Dark themes (zero blank)', async () => {
  const drawings = [
    {
      id: 1,
      zOrder: 1,
      kind: 'picture',
      xPx: 0,
      yPx: 0,
      wPx: 140,
      hPx: 70,
      hidden: false,
      fromRow: 0,
      fromCol: 0,
      mediaId: 101,
      mime: 'image/x-emf',
      label: 'VectorLogo.emf',
    },
    {
      id: 2,
      zOrder: 2,
      kind: 'picture',
      xPx: 150,
      yPx: 0,
      wPx: 140,
      hPx: 70,
      hidden: false,
      fromRow: 0,
      fromCol: 1,
      mediaId: 102,
      mime: 'image/x-wmf',
      label: 'LabelStamp.wmf',
    },
    {
      id: 3,
      zOrder: 3,
      kind: 'placeholder',
      xPx: 300,
      yPx: 0,
      wPx: 180,
      hPx: 90,
      hidden: false,
      fromRow: 0,
      fromCol: 2,
      label: 'Chart: Doanh số Quý 4',
    },
    {
      id: 4,
      zOrder: 4,
      kind: 'picture',
      xPx: 0,
      yPx: 100,
      wPx: 140,
      hPx: 70,
      hidden: false,
      fromRow: 3,
      fromCol: 0,
      mediaId: 104,
      mime: 'image/png',
      label: 'Corrupt.png',
    },
  ];

  const fetchedIds = [];
  let decodedPings = 0;
  const layer = new DrawingLayer({
    onImageDecoded: () => {
      decodedPings++;
    },
    decodeImage: async () => {
      throw new Error('Corrupt PNG stream');
    },
  });

  const frameCtx = {
    drawings,
    panes: [
      {
        pane: Rsf1PaneId.BottomRight,
        clipX: 44,
        clipY: 28,
        clipW: 700,
        clipH: 400,
        offX: 0,
        offY: 0,
        isFrozenX: false,
        isFrozenY: false,
      },
    ],
    headerW: 44,
    headerH: 28,
    frozenWidthPx: 0,
    frozenHeightPx: 0,
    frozenRows: 0,
    frozenCols: 0,
  };

  const getAsset = (id) => {
    fetchedIds.push(id);
    if (id === 104) return { bytes: createFakePngBytes(4), mime: 'image/png' };
    return null;
  };

  // Frame 1 (Light Mode)
  const lightRec = createRecordingCanvas(800, 450);
  layer.paintPanes(lightRec.ctx, frameCtx, LIGHT_CANVAS_TOKENS, 1, getAsset);

  // EMF (101) and WMF (102) must NOT fetch bytes or invoke createImageBitmap!
  assert.deepEqual(fetchedIds, [104]);
  assert.ok(lightRec.ops.some((o) => o.op === 'setLineDash' && o.segments[0] === 4 && o.segments[1] === 3));
  assert.ok(lightRec.ops.some((o) => o.op === 'fillText' && o.text === 'EMF'));
  assert.ok(lightRec.ops.some((o) => o.op === 'fillText' && o.text === 'WMF'));
  assert.ok(lightRec.ops.some((o) => o.op === 'fillText' && o.text === 'Chart'));
  assert.ok(lightRec.ops.some((o) => o.op === 'fillText' && o.text === 'Doanh số Quý 4'));

  // Wait for corrupt PNG decode rejection -> Frame 2 (Dark Mode) must show PNG placeholder + dark palette!
  await flushMicrotasks();
  assert.equal(decodedPings, 1);

  const darkRec = createRecordingCanvas(800, 450);
  layer.paintPanes(darkRec.ctx, frameCtx, DARK_CANVAS_TOKENS, 1, getAsset);
  assert.ok(darkRec.ops.some((o) => o.op === 'fillText' && o.text === 'PNG'));
  assert.ok(
    darkRec.ops.some((o) => o.op === 'fillRect' && o.fillStyle === 'rgba(50, 46, 41, 0.88)'),
    'Dark mode placeholder must use dark Warm Stone fill',
  );
  // Corrupt media 104 must NOT retry fetching on subsequent frames!
  assert.deepEqual(fetchedIds, [104]);

  layer.dispose();
});

/* ============================================================================
 * 5. Shapes, TextBoxes (Vietnamese + CJK Wrap, Non-Mirrored Flip) & Connectors
 * ============================================================================ */

test('DrawingLayer: renders all preset shapes, CJK/Vietnamese wrapped textbox & straight/elbow/curved connectors', () => {
  const drawings = [
    {
      id: 1,
      zOrder: 1,
      kind: 'shape',
      xPx: 0,
      yPx: 0,
      wPx: 120,
      hPx: 80,
      hidden: false,
      fromRow: 0,
      fromCol: 0,
      flipH: true,
      shape: {
        prstGeom: 'rightArrow',
        text: 'Đơn hàng 塑胶袋标签',
        fillCss: '#EAF3FE',
        strokeCss: '#1D6AD0',
        strokeWidthPx: 2,
        fontCss: '#22252A',
        fontSizePt: 10,
        bold: true,
        hAlign: 'center',
        vAlign: 'middle',
      },
    },
    {
      id: 2,
      zOrder: 2,
      kind: 'shape',
      xPx: 140,
      yPx: 0,
      wPx: 90,
      hPx: 60,
      hidden: false,
      fromRow: 0,
      fromCol: 1,
      shape: { prstGeom: 'ellipse', text: 'Oval', fillCss: '#E3F3E9', strokeCss: '#1F7A48' },
    },
    {
      id: 3,
      zOrder: 3,
      kind: 'shape',
      xPx: 250,
      yPx: 0,
      wPx: 80,
      hPx: 60,
      hidden: false,
      fromRow: 0,
      fromCol: 2,
      shape: { prstGeom: 'diamond', text: 'OK?', fillCss: '#F9F0DB', strokeCss: '#8C5E08' },
    },
    {
      id: 4,
      zOrder: 4,
      kind: 'shape',
      xPx: 350,
      yPx: 0,
      wPx: 80,
      hPx: 60,
      hidden: false,
      fromRow: 0,
      fromCol: 3,
      shape: { prstGeom: 'triangle', text: '', fillCss: '#FAE8E8', strokeCss: '#BE3B3B' },
    },
    {
      id: 5,
      zOrder: 5,
      kind: 'shape',
      xPx: 450,
      yPx: 0,
      wPx: 110,
      hPx: 70,
      hidden: false,
      fromRow: 0,
      fromCol: 4,
      shape: {
        prstGeom: 'textBox',
        text: 'Ghi chú kiểm tra nhãn mác nhiều dòng',
        fillCss: null,
        strokeCss: '#8F8980',
        hAlign: 'left',
        vAlign: 'top',
      },
    },
    // Horizontal 0-height connector (must NOT be culled!)
    {
      id: 6,
      zOrder: 6,
      kind: 'connector',
      xPx: 10,
      yPx: 120,
      wPx: 200,
      hPx: 0,
      hidden: false,
      fromRow: 4,
      fromCol: 0,
      shape: { prstGeom: 'straightConnector1', text: '', strokeCss: '#22252A', strokeWidthPx: 2 },
    },
    // Bent elbow connector
    {
      id: 7,
      zOrder: 7,
      kind: 'connector',
      xPx: 240,
      yPx: 100,
      wPx: 120,
      hPx: 60,
      hidden: false,
      fromRow: 3,
      fromCol: 2,
      flipV: true,
      shape: { prstGeom: 'bentConnector3', text: '', strokeCss: '#1D6AD0', strokeWidthPx: 1.5 },
    },
    // Curved connector
    {
      id: 8,
      zOrder: 8,
      kind: 'connector',
      xPx: 380,
      yPx: 100,
      wPx: 100,
      hPx: 60,
      hidden: false,
      fromRow: 3,
      fromCol: 3,
      shape: { prstGeom: 'curvedConnector3', text: '', strokeCss: '#1F7A48', strokeWidthPx: 1.5 },
    },
  ];

  const layer = new DrawingLayer({ onImageDecoded: () => {} });
  const { ctx, ops } = createRecordingCanvas(800, 400);
  layer.paintPanes(
    ctx,
    {
      drawings,
      panes: [
        {
          pane: Rsf1PaneId.BottomRight,
          clipX: 44,
          clipY: 28,
          clipW: 756,
          clipH: 372,
          offX: 0,
          offY: 0,
          isFrozenX: false,
          isFrozenY: false,
        },
      ],
      headerW: 44,
      headerH: 28,
      frozenWidthPx: 0,
      frozenHeightPx: 0,
      frozenRows: 0,
      frozenCols: 0,
    },
    LIGHT_CANVAS_TOKENS,
    1,
    null,
  );

  // Ellipse primitive used
  assert.ok(ops.some((o) => o.op === 'ellipse'));

  // Flipped arrow flips geometry (scale -1, 1) BEFORE restore, then paints text UN-MIRRORED!
  const flipScaleIdx = ops.findIndex((o) => o.op === 'scale' && o.x === -1 && o.y === 1);
  const arrowTextIdx = ops.findIndex((o) => o.op === 'fillText' && o.text.includes('Đơn'));
  assert.ok(flipScaleIdx >= 0 && arrowTextIdx > flipScaleIdx);
  const restoreBetween = ops.slice(flipScaleIdx, arrowTextIdx).some((o) => o.op === 'restore');
  assert.equal(restoreBetween, true, 'shape geometry flip must restore before drawing shape text');

  // CJK text run rendered inside arrow
  assert.ok(
    ops.some((o) => o.op === 'fillText' && o.text.includes('塑')),
    'CJK characters in shape must render',
  );

  // Multi-line textbox wrapped into multiple fillText lines
  const textboxTexts = ops.filter(
    (o) => o.op === 'fillText' && (o.text.includes('Ghi chú') || o.text.includes('nhãn') || o.text.includes('dòng')),
  );
  assert.ok(textboxTexts.length >= 2, 'long textbox text must wrap into multiple lines');

  // 0-height horizontal connector stroked with #22252A
  assert.ok(
    ops.some((o) => o.op === 'stroke' && o.strokeStyle === '#22252A' && o.lineWidth === 2),
    '0-height horizontal connector must render',
  );
  // Bent connector drew 3-segment polyline (1 moveTo + 3 lineTo) and curved connector used quadraticCurveTo
  assert.ok(ops.some((o) => o.op === 'stroke' && o.strokeStyle === '#1D6AD0' && o.lineWidth === 1.5));
  assert.ok(ops.some((o) => o.op === 'quadraticCurveTo'));

  layer.dispose();
});

/* ============================================================================
 * 6. Print & PDF Vector HTML Output (`packages/core/src/print.ts`)
 * ============================================================================ */

test('print.ts: renders pictures (data-URI + crop + rotate/flip), SVG shapes/connectors, EMF/WMF/Chart placeholders & pagination', () => {
  const pngBytes = createFakePngBytes(42);
  const rowHeights = Array.from({ length: 45 }, () => 30);
  const colWidths = Array.from({ length: 6 }, () => 120);

  const drawings = [
    // Header logo in row 0 (repeated across every page when repeatHeaderRows=1!)
    {
      id: 1,
      zOrder: 1,
      kind: 'picture',
      xPx: 4,
      yPx: 2,
      wPx: 80,
      hPx: 24,
      hidden: false,
      fromRow: 0,
      fromCol: 0,
      toRow: 0,
      toCol: 0,
      mediaId: 1,
      mime: 'image/png',
      crop: { left: 0.25, top: 0.1, right: 0.25, bottom: 0.4 },
      rotDeg: 15,
      flipH: true,
      label: 'HeaderLogo',
    },
    // Shape with Vietnamese + XSS payload in body rows (Page 1)
    {
      id: 2,
      zOrder: 2,
      kind: 'shape',
      xPx: 120,
      yPx: 60,
      wPx: 180,
      hPx: 60,
      hidden: false,
      fromRow: 2,
      fromCol: 1,
      toRow: 3,
      toCol: 2,
      rotDeg: -10,
      flipH: true,
      shape: {
        prstGeom: 'rightArrow',
        text: 'Duyệt <script>alert(1)</script> nhãn',
        fillCss: '#EAF3FE',
        strokeCss: '#1D6AD0',
        strokeWidthPx: 2,
        fontCss: '#22252A',
        fontSizePt: 11,
        bold: true,
        hAlign: 'center',
        vAlign: 'middle',
      },
    },
    // Horizontal 0-height connector on Page 1
    {
      id: 3,
      zOrder: 3,
      kind: 'connector',
      xPx: 10,
      yPx: 150,
      wPx: 220,
      hPx: 0,
      hidden: false,
      fromRow: 5,
      fromCol: 0,
      toRow: 5,
      toCol: 2,
      shape: { prstGeom: 'straightConnector1', text: '', strokeCss: '#1F7A48', strokeWidthPx: 2 },
    },
    // EMF & Chart placeholders on Page 1
    {
      id: 4,
      zOrder: 4,
      kind: 'picture',
      xPx: 320,
      yPx: 60,
      wPx: 120,
      hPx: 60,
      hidden: false,
      fromRow: 2,
      fromCol: 2,
      toRow: 3,
      toCol: 3,
      mediaId: 2,
      mime: 'image/x-emf',
      label: 'Barcode.emf',
    },
    {
      id: 5,
      zOrder: 5,
      kind: 'placeholder',
      xPx: 320,
      yPx: 140,
      wPx: 140,
      hPx: 70,
      hidden: false,
      fromRow: 4,
      fromCol: 2,
      toRow: 6,
      toCol: 3,
      label: 'Chart: Biểu đồ sản lượng',
    },
    // Deep drawing at row 42 (beyond usedEndRow=5 -> forces pagination to include Page 2!)
    {
      id: 6,
      zOrder: 6,
      kind: 'shape',
      xPx: 20,
      yPx: 42 * 30,
      wPx: 140,
      hPx: 50,
      hidden: false,
      fromRow: 42,
      fromCol: 0,
      toRow: 43,
      toCol: 1,
      shape: { prstGeom: 'ellipse', text: 'Page2FooterStamp', fillCss: '#F9F0DB', strokeCss: '#8C5E08' },
    },
  ];

  const snapshot = {
    workbookTitle: 'DonHang',
    sheetName: 'Sheet1',
    usedEndRow: 5, // Intentionally smaller than drawing #6 at row 42!
    usedEndCol: 3,
    rowHeightsPx: rowHeights,
    colWidthsPx: colWidths,
    hiddenRows: new Set(),
    hiddenCols: new Set(),
    merges: [],
    drawings,
    getMediaAsset: (id) => (id === 1 ? { bytes: pngBytes, mime: 'image/png' } : null),
    getCell: (row, col) => ({
      row,
      col,
      displayText: row === 0 && col === 0 ? 'Tiêu đề' : '',
      valueKind: row === 0 && col === 0 ? 'text' : 'empty',
      rawValue: row === 0 && col === 0 ? 'Tiêu đề' : null,
      style: {},
    }),
  };

  const setup = {
    paperSize: 'A4',
    orientation: 'portrait',
    fitMode: 'fit-columns',
    scalePercent: 100,
    marginsMm: { top: 19.05, right: 17.78, bottom: 19.05, left: 17.78, header: 7.62, footer: 7.62 },
    repeatHeaderRows: 1,
    repeatHeaderCols: 0,
    showGridlines: true,
    showHeadings: false,
    headerTemplate: '&F — &A',
    footerTemplate: 'Trang &P / &N',
  };

  const pagination = paginateSheetForPrint(snapshot, setup);
  assert.ok(
    pagination.pages.length >= 2,
    'paginateSheetForPrint must expand area to include drawings below usedEndRow',
  );

  // Even with activeUiTheme='dark', print HTML MUST stay pure Light Paper!
  const html = generatePrintDocumentHtml(snapshot, setup, {
    activeUiTheme: 'dark',
    printDateText: '2026-12-27',
  });

  // 1. Base64 data-URI PNG embedded with exact CSS crop math (visW=0.5 -> width:200.0000%, left:-50.0000%)
  const expectedB64 = Buffer.from(pngBytes).toString('base64');
  assert.ok(html.includes(`data:image/png;base64,${expectedB64}`));
  assert.ok(html.includes('width:200.0000%;height:200.0000%;left:-50.0000%;top:-20.0000%'));
  assert.ok(html.includes('transform:rotate(15deg) scaleX(-1)'));

  // 2. Header logo repeated on EVERY printed page!
  const headerLogoMatches = html.match(/data-drawing-id="1"/g) ?? [];
  assert.equal(headerLogoMatches.length, pagination.pages.length);

  // 3. Shape SVG polygon + escaped XSS text + non-mirrored text overlay
  assert.ok(html.includes('data-drawing-id="2"'));
  assert.ok(html.includes('<polygon '));
  assert.ok(html.includes('Duyệt &lt;script&gt;alert(1)&lt;/script&gt; nhãn'));
  assert.equal(html.includes('<script>alert(1)</script>'), false);

  // 4. Horizontal connector rendered as SVG <line>
  assert.ok(html.includes('data-drawing-id="3"'));
  assert.ok(html.includes('<line '));

  // 5. EMF & Chart placeholders rendered with Light Paper palette (#F6F3EF, dashed #8F8980)
  assert.ok(html.includes('data-drawing-id="4"'));
  assert.ok(html.includes('>EMF<'));
  assert.ok(html.includes('data-drawing-id="5"'));
  assert.ok(html.includes('>Chart<'));
  assert.ok(html.includes('Biểu đồ sản lượng'));
  assert.ok(html.includes('border:1px dashed #8F8980'));

  // 6. Deep drawing #6 appears on Page 2 (and NOT Page 1)
  const pageSections = html.split('<section class="rs-print-page"').slice(1);
  assert.equal(pageSections[0].includes('Page2FooterStamp'), false);
  assert.equal(pageSections[pageSections.length - 1].includes('Page2FooterStamp'), true);
  assert.ok(html.includes('<ellipse '));

  // 7. Zero-drawing sheet emits ZERO .rs-print-drawings wrapper (zero overhead!)
  const emptySnapshot = { ...snapshot, drawings: [] };
  const emptyHtml = generatePrintDocumentHtml(emptySnapshot, setup, { printDateText: '2026-12-27' });
  assert.equal(emptyHtml.includes('rs-print-drawings'), false);
  assert.equal(emptyHtml.includes('rs-print-sheet-wrap'), false);
});

/* ============================================================================
 * 7. Extensionless Media Sniffing, HTMLImageElement Fallback, Shared Media Dedup,
 *    All 4 Freeze Panes & Same-Sheet Workbook Reload Invalidation
 * ============================================================================ */

test('DrawingLayer & print.ts: extensionless octet-stream media sniffed by magic bytes (PNG decodes, EMF shows badge) + shared mediaId dedup', async () => {
  const pngBytes = createFakePngBytes(99);
  const emfBytes = createFakeEmfBytes();
  const assetCalls = new Map();
  let decodeCalls = 0;

  // 4 picture instances sharing mediaId=50 (extensionless PNG) + 1 instance of mediaId=51 (extensionless EMF)
  const drawings = [
    ...[0, 1, 2, 3].map((idx) => ({
      id: idx + 1,
      zOrder: idx + 1,
      kind: 'picture',
      xPx: idx * 60,
      yPx: 0,
      wPx: 50,
      hPx: 40,
      hidden: false,
      fromRow: 0,
      fromCol: idx,
      mediaId: 50,
      mime: 'application/octet-stream', // Extensionless media!
    })),
    {
      id: 5,
      zOrder: 5,
      kind: 'picture',
      xPx: 260,
      yPx: 0,
      wPx: 100,
      hPx: 50,
      hidden: false,
      fromRow: 0,
      fromCol: 4,
      mediaId: 51,
      mime: '', // Missing MIME -> sniffed as EMF!
      label: 'LegacyGraphic',
    },
  ];

  const getAsset = (id) => {
    assetCalls.set(id, (assetCalls.get(id) ?? 0) + 1);
    if (id === 50) return { bytes: pngBytes, mime: 'application/octet-stream' };
    if (id === 51) return { bytes: emfBytes, mime: '' };
    return null;
  };

  let decodedPings = 0;
  const layer = new DrawingLayer({
    onImageDecoded: () => {
      decodedPings++;
    },
    decodeImage: async (_bytes, mime) => {
      decodeCalls++;
      assert.equal(mime, 'image/png', 'extensionless PNG must be sniffed to image/png before decode');
      return {
        image: { kind: 'shared-png-50' },
        width: 50,
        height: 40,
        approxBytes: 50 * 40 * 4,
        close() {},
      };
    },
  });

  const frameCtx = {
    drawings,
    panes: [
      {
        pane: Rsf1PaneId.BottomRight,
        clipX: 44,
        clipY: 28,
        clipW: 700,
        clipH: 400,
        offX: 0,
        offY: 0,
        isFrozenX: false,
        isFrozenY: false,
      },
    ],
    headerW: 44,
    headerH: 28,
    frozenWidthPx: 0,
    frozenHeightPx: 0,
    frozenRows: 0,
    frozenCols: 0,
  };

  const rec1 = createRecordingCanvas(800, 450);
  layer.paintPanes(rec1.ctx, frameCtx, LIGHT_CANVAS_TOKENS, 1, getAsset);
  await flushMicrotasks();

  // Shared mediaId=50 fetched & decoded STRICTLY ONCE despite 4 <xdr:pic> instances!
  assert.equal(assetCalls.get(50), 1);
  assert.equal(assetCalls.get(51), 1);
  assert.equal(decodeCalls, 1);
  assert.ok(decodedPings >= 2, 'both PNG decode and EMF sniff must notify overlay repaint');

  // Repaint: all 4 PNG instances draw from the 1 cached bitmap AND extensionless EMF shows EMF badge!
  const rec2 = createRecordingCanvas(800, 450);
  layer.paintPanes(rec2.ctx, frameCtx, LIGHT_CANVAS_TOKENS, 1, getAsset);
  const pngDraws = rec2.ops.filter((o) => o.op === 'drawImage' && o.args[0]?.kind === 'shared-png-50');
  assert.equal(pngDraws.length, 4, 'all 4 picture instances must draw from 1 shared decoded bitmap');
  assert.ok(rec2.ops.some((o) => o.op === 'fillText' && o.text === 'EMF'));
  layer.dispose();

  // Print also deduplicates mediaId=50 and sniffs extensionless PNG & EMF!
  const printAssetCalls = new Map();
  const printHtml = generatePrintDocumentHtml(
    {
      workbookTitle: 'SniffTest',
      sheetName: 'S1',
      usedEndRow: 2,
      usedEndCol: 5,
      rowHeightsPx: [30, 30, 30],
      colWidthsPx: [120, 120, 120, 120, 120, 120],
      hiddenRows: new Set(),
      hiddenCols: new Set(),
      merges: [],
      drawings,
      getMediaAsset: (id) => {
        printAssetCalls.set(id, (printAssetCalls.get(id) ?? 0) + 1);
        if (id === 50) return { bytes: pngBytes, mime: 'application/octet-stream' };
        if (id === 51) return { bytes: emfBytes, mime: '' };
        return null;
      },
      getCell: (r, c) => ({ row: r, col: c, displayText: '', valueKind: 'empty', rawValue: null, style: {} }),
    },
    undefined,
    { printDateText: '2026-12-27' },
  );
  assert.equal(printAssetCalls.get(50), 1, 'print must cache base64 URI per mediaId');
  assert.equal((printHtml.match(/data:image\/png;base64,/g) ?? []).length, 4);
  assert.ok(printHtml.includes('>EMF<'));
});

test('DrawingLayer: HTMLImageElement + URL.createObjectURL fallback when createImageBitmap is absent', async () => {
  const origCib = globalThis.createImageBitmap;
  const origImage = globalThis.Image;
  const origCreateUrl = URL.createObjectURL;
  const origRevokeUrl = URL.revokeObjectURL;

  const createdUrls = [];
  const revokedUrls = [];

  globalThis.createImageBitmap = undefined;
  URL.createObjectURL = () => {
    const u = `blob:mock-${createdUrls.length + 1}`;
    createdUrls.push(u);
    return u;
  };
  URL.revokeObjectURL = (u) => {
    revokedUrls.push(u);
  };
  globalThis.Image = class MockImage {
    constructor() {
      this.naturalWidth = 80;
      this.naturalHeight = 60;
      this.decoding = 'auto';
      this.src = '';
    }
    async decode() {
      return undefined;
    }
  };

  try {
    const layer = new DrawingLayer({ onImageDecoded: () => {} });
    const { ctx } = createRecordingCanvas(400, 300);
    layer.paintPanes(
      ctx,
      {
        drawings: [
          {
            id: 1,
            zOrder: 1,
            kind: 'picture',
            xPx: 0,
            yPx: 0,
            wPx: 80,
            hPx: 60,
            hidden: false,
            fromRow: 0,
            fromCol: 0,
            mediaId: 1,
            mime: 'image/png',
          },
        ],
        panes: [
          {
            pane: Rsf1PaneId.BottomRight,
            clipX: 44,
            clipY: 28,
            clipW: 356,
            clipH: 272,
            offX: 0,
            offY: 0,
            isFrozenX: false,
            isFrozenY: false,
          },
        ],
        headerW: 44,
        headerH: 28,
        frozenWidthPx: 0,
        frozenHeightPx: 0,
        frozenRows: 0,
        frozenCols: 0,
      },
      LIGHT_CANVAS_TOKENS,
      1,
      () => ({ bytes: createFakePngBytes(1), mime: 'image/png' }),
    );

    await flushMicrotasks();
    await flushMicrotasks();

    assert.equal(layer.cachedBitmapCount, 1);
    assert.deepEqual(createdUrls, ['blob:mock-1']);
    assert.deepEqual(revokedUrls, []);

    layer.dispose();
    assert.deepEqual(revokedUrls, ['blob:mock-1'], 'dispose must revoke ObjectURL created in fallback path');
  } finally {
    globalThis.createImageBitmap = origCib;
    globalThis.Image = origImage;
    URL.createObjectURL = origCreateUrl;
    URL.revokeObjectURL = origRevokeUrl;
  }
});

test('CanvasViewportRenderer: all 4 freeze panes (TL/TR/BL/BR), straddling drawing & workbook reload cache clear', async () => {
  const drawingsBySheet = new Map([
    [
      0,
      [
        // TopLeft rotated frozen logo (must stay strictly in TopLeft, NEVER bleed into BR!)
        {
          id: 1,
          zOrder: 1,
          kind: 'shape',
          xPx: 4,
          yPx: 4,
          wPx: 60,
          hPx: 20,
          hidden: false,
          fromRow: 0,
          fromCol: 0,
          toRow: 0,
          toCol: 0,
          rotDeg: 15,
          shape: { prstGeom: 'rect', text: 'PaneTL', fillCss: '#FFFFFF', strokeCss: '#22252A' },
        },
        // TopRight frozen row, scrollable col (col 4 -> xPx=480, row 0 -> yPx=4)
        {
          id: 2,
          zOrder: 2,
          kind: 'shape',
          xPx: 480,
          yPx: 4,
          wPx: 80,
          hPx: 20,
          hidden: false,
          fromRow: 0,
          fromCol: 4,
          toRow: 0,
          toCol: 4,
          shape: { prstGeom: 'rect', text: 'PaneTR', fillCss: '#FFFFFF', strokeCss: '#22252A' },
        },
        // BottomLeft scrollable row, frozen col (col 0 -> xPx=10, row 10 -> yPx=300)
        {
          id: 3,
          zOrder: 3,
          kind: 'shape',
          xPx: 10,
          yPx: 300,
          wPx: 80,
          hPx: 22,
          hidden: false,
          fromRow: 10,
          fromCol: 0,
          toRow: 10,
          toCol: 0,
          shape: { prstGeom: 'rect', text: 'PaneBL', fillCss: '#FFFFFF', strokeCss: '#22252A' },
        },
        // Picture straddling freeze row boundary (row 0..2, yPx=10..70 across frozenHeightPx=30)
        {
          id: 4,
          zOrder: 4,
          kind: 'picture',
          xPx: 140,
          yPx: 10,
          wPx: 60,
          hPx: 60,
          hidden: false,
          fromRow: 0,
          fromCol: 1,
          toRow: 2,
          toCol: 1,
          mediaId: 9,
          mime: 'image/png',
        },
      ],
    ],
  ]);

  const mediaMap = new Map([[9, { bytes: createFakePngBytes(9), mime: 'image/png' }]]);
  const { backend } = createDrawingBackend(drawingsBySheet, mediaMap);
  backend.setFreezePanes(0, 1, 1);

  const sheetListeners = new Set();
  backend.subscribeSheetChanges = (fn) => {
    sheetListeners.add(fn);
    return () => sheetListeners.delete(fn);
  };

  const closed = [];
  const { canvas, ops } = createRecordingCanvas(500, 300);
  const renderer = new CanvasViewportRenderer({
    canvas,
    backend,
    reducedMotion: true,
    createOffscreenCanvas: () => null,
    drawingLayerOptions: {
      decodeImage: async () => ({
        image: { kind: 'straddle-pic-9' },
        width: 60,
        height: 60,
        approxBytes: 60 * 60 * 4,
        close() {
          closed.push(9);
        },
      }),
    },
  });

  // Render at scroll=(0,0) -> let straddling pic decode, then re-render
  renderer.setViewport({ scrollX: 0, scrollY: 0, viewportWidth: 500, viewportHeight: 300, dpr: 1, zoom: 1 }, true);
  await flushMicrotasks();
  ops.length = 0;
  renderer.renderNow();

  // PaneTL draws strictly ONCE (in TopLeft, NOT duplicated into BottomRight despite rotDeg=15!)
  assert.equal(ops.filter((o) => o.op === 'fillText' && o.text === 'PaneTL').length, 1);
  // Straddling picture #4 draws in BOTH TopRight and BottomRight clipped to each pane!
  assert.equal(
    ops.filter((o) => o.op === 'drawImage' && o.args[0]?.kind === 'straddle-pic-9').length,
    2,
    'straddling drawing must paint in both frozen top and scrollable bottom panes',
  );

  // Scroll to (300, 200) -> PaneTL stays pinned, PaneTR scrolls into frozen top row, PaneBL scrolls into frozen left col!
  ops.length = 0;
  renderer.setViewport({ scrollX: 300, scrollY: 200 }, true);
  assert.equal(ops.filter((o) => o.op === 'fillText' && o.text === 'PaneTL').length, 1);
  assert.equal(ops.filter((o) => o.op === 'fillText' && o.text === 'PaneTR').length, 1);
  assert.equal(ops.filter((o) => o.op === 'fillText' && o.text === 'PaneBL').length, 1);

  // Simulate workbook reload on same sheet index 0 -> must close cached bitmaps immediately!
  assert.equal(renderer.drawingCacheCount, 1);
  for (const fn of sheetListeners) {
    fn({ kind: 'load', activeSheetIndex: 0, sheets: backend.listSheets() });
  }
  assert.deepEqual(closed, [9], 'workbook reload notification must close stale bitmaps on sheet 0');
  assert.equal(renderer.drawingCacheCount, 0);

  renderer.dispose();
});
