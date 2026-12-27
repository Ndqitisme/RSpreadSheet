/**
 * @rspreadsheet/core — Viewport-Bounded Sheet Drawing & Image Layer
 *
 * Renders Excel sheet drawings (`picture`, `shape`, `connector`, `placeholder`) clipped cleanly
 * per freeze pane between the foreground grid layer and top selection/header overlays:
 * - Viewport-bounded lazy decoding (`1.5×` viewport prefetch margin) so multi-dozen-MB workbooks
 *   only inflate and decode bitmaps near the visible viewport
 * - Bounded LRU `ImageBitmap` cache (default 32 entries / 48 MiB decoded pixel budget) calling
 *   `bitmap.close()` immediately on eviction, off-window completion, sheet switch, and `dispose()`
 * - Concurrent in-flight decode throttling (default max 6) to preserve 60 FPS / <= 18ms p95 scrolling
 * - Exact `srcRect` crop, clockwise rotation (`rotDeg`), and horizontal/vertical flip (`flipH`/`flipV`)
 * - Crisp industrial placeholder frames (Light & Dark WCAG-compliant) for EMF, WMF, Chart, and
 *   unrecognized/failed media — never silent blank areas
 * - Preset OOXML shapes (`rect`, `roundRect`, `ellipse`, `diamond`, `triangle`, arrows, `textBox`,
 *   polygons, callouts) with fill, stroke, and CJK/Vietnamese-safe word-wrapped aligned text
 * - Straight, elbow (`bentConnector*`), and curved connectors (`line`, `straightConnector1`, etc.)
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  cssColorToArgb,
  relativeLuminance,
  type CanvasThemeTokens,
} from '@rspreadsheet/theme';
import type {
  MediaAsset,
  SheetDrawingCrop,
  SheetDrawingItem,
  SheetDrawingShape,
} from './backend.js';
import type { Canvas2DContextLike } from './canvas-renderer.js';

export type { MediaAsset, SheetDrawingCrop, SheetDrawingItem, SheetDrawingShape };

const DRAWING_UI_FONT_STACK =
  "'Inter', 'Be Vietnam Pro', 'Segoe UI', system-ui, -apple-system, 'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', sans-serif";

const DRAWING_CJK_FONT_STACK =
  "'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', 'Hiragino Sans GB', 'Microsoft JhengHei', sans-serif";

function crispDrawingLine(coordPx: number, dpr: number): number {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  return (Math.round(coordPx * safeDpr) + 0.5) / safeDpr;
}

function splitDrawingCjkRuns(
  text: string,
): readonly { readonly text: string; readonly isCjk: boolean }[] {
  if (text.length === 0) return [];
  if (!CJK_CHAR_RE.test(text)) {
    return [{ text, isCjk: false }];
  }
  const runs: { readonly text: string; readonly isCjk: boolean }[] = [];
  let current = '';
  let currentCjk = CJK_CHAR_RE.test(text[0]!);
  for (const ch of text) {
    const chIsCjk = CJK_CHAR_RE.test(ch);
    if (chIsCjk !== currentCjk && current.length > 0) {
      runs.push({ text: current, isCjk: currentCjk });
      current = ch;
      currentCjk = chIsCjk;
    } else {
      current += ch;
    }
  }
  if (current.length > 0) {
    runs.push({ text: current, isCjk: currentCjk });
  }
  return runs;
}

/* ============================================================================
 * Public Drawing Layer Types (re-exports backend.ts SheetDrawing* contract)
 * ============================================================================ */

export interface DecodedDrawingImage {
  readonly image: unknown;
  readonly width: number;
  readonly height: number;
  readonly approxBytes: number;
  close(): void;
}

export type DrawingDecodeFn = (
  bytes: Uint8Array,
  mime: string,
) => Promise<DecodedDrawingImage>;

export interface DrawingLayerOptions {
  /** Called when an async image decode completes (triggers lightweight overlay repaint). */
  readonly onImageDecoded: () => void;
  /** Maximum decoded bitmaps held simultaneously in LRU cache. Default: `32`. */
  readonly maxCacheEntries?: number;
  /** Maximum decoded RGBA pixel memory budget in bytes. Default: `48 MiB`. */
  readonly maxCacheBytes?: number;
  /** Maximum simultaneous async image decodes in flight. Default: `6`. */
  readonly maxConcurrentDecodes?: number;
  /**
   * Prefetch window span multiplier relative to visible viewport size.
   * `1.5` adds `0.25×` margin on every side of each scrollable pane. Default: `1.5`.
   */
  readonly prefetchSpanMultiplier?: number;
  /** Optional custom async image decoder (defaults to `createImageBitmap` -> `HTMLImageElement`). */
  readonly decodeImage?: DrawingDecodeFn;
}

export interface DrawingPaneSpec {
  readonly pane: number;
  readonly clipX: number;
  readonly clipY: number;
  readonly clipW: number;
  readonly clipH: number;
  readonly offX: number;
  readonly offY: number;
  readonly isFrozenX: boolean;
  readonly isFrozenY: boolean;
}

export interface DrawingFrameContext {
  readonly drawings: readonly SheetDrawingItem[];
  readonly panes: readonly DrawingPaneSpec[];
  readonly headerW: number;
  readonly headerH: number;
  readonly frozenWidthPx: number;
  readonly frozenHeightPx: number;
  readonly frozenRows: number;
  readonly frozenCols: number;
}

export interface DrawingBoundsBox {
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
}

export interface ComputedPictureCrop {
  readonly sx: number;
  readonly sy: number;
  readonly sw: number;
  readonly sh: number;
  readonly dx: number;
  readonly dy: number;
  readonly dw: number;
  readonly dh: number;
  readonly hasCrop: boolean;
}

/* ============================================================================
 * Constants & Pure Geometry / MIME Helpers
 * ============================================================================ */

export const DEFAULT_MAX_CACHE_ENTRIES = 32;
export const DEFAULT_MAX_CACHE_BYTES = 48 * 1024 * 1024;
export const DEFAULT_MAX_CONCURRENT_DECODES = 6;
export const DEFAULT_PREFETCH_SPAN_MULTIPLIER = 1.5;

const PX_PER_PT = 12 / 11;
const DEG_TO_RAD = Math.PI / 180;
const CJK_CHAR_RE =
  /[\u2E80-\u2EFF\u3000-\u303F\u3040-\u30FF\u3100-\u312F\u3130-\u318F\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF]/;

const BROWSER_SUPPORTED_MIMES = new Set([
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/bmp',
  'image/x-ms-bmp',
  'image/gif',
  'image/webp',
  'image/svg+xml',
  'image/avif',
  'image/x-icon',
  'image/vnd.microsoft.icon',
]);

const SUPPORTED_SHAPE_GEOMS = new Set([
  'rect',
  'rectangle',
  'textbox',
  'roundrect',
  'round1rect',
  'round2samerect',
  'round2diagrect',
  'snip1rect',
  'snip2samerect',
  'snip2diagrect',
  'ellipse',
  'oval',
  'circle',
  'diamond',
  'flowchartdecision',
  'triangle',
  'isoscelestriangle',
  'rttriangle',
  'parallelogram',
  'flowchartinputoutput',
  'trapezoid',
  'pentagon',
  'homeplate',
  'chevron',
  'hexagon',
  'octagon',
  'rightarrow',
  'leftarrow',
  'uparrow',
  'downarrow',
  'leftrightarrow',
  'updownarrow',
  'line',
  'straightconnector1',
  'wedgerectcallout',
  'wedgeroundrectcallout',
  'callout1',
  'callout2',
  'callout3',
]);

/** Sniffs canonical image MIME type from magic header bytes (for extensionless xl/media/* entries). */
export function sniffImageMime(bytes: Uint8Array): string {
  if (bytes.byteLength >= 8) {
    // PNG: 89 50 4E 47 0D 0A 1A 0A
    if (
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47
    ) {
      return 'image/png';
    }
    // GIF87a / GIF89a
    if (
      bytes[0] === 0x47 &&
      bytes[1] === 0x49 &&
      bytes[2] === 0x46 &&
      bytes[3] === 0x38
    ) {
      return 'image/gif';
    }
    // WebP: RIFF....WEBP
    if (
      bytes.byteLength >= 12 &&
      bytes[0] === 0x52 &&
      bytes[1] === 0x49 &&
      bytes[2] === 0x46 &&
      bytes[3] === 0x46 &&
      bytes[8] === 0x57 &&
      bytes[9] === 0x45 &&
      bytes[10] === 0x42 &&
      bytes[11] === 0x50
    ) {
      return 'image/webp';
    }
    // EMF: record type 1 + signature " EMF" (0x20 0x45 0x4D 0x46) at byte 40
    if (
      bytes.byteLength >= 44 &&
      bytes[0] === 0x01 &&
      bytes[1] === 0x00 &&
      bytes[2] === 0x00 &&
      bytes[3] === 0x00 &&
      bytes[40] === 0x20 &&
      bytes[41] === 0x45 &&
      bytes[42] === 0x4d &&
      bytes[43] === 0x46
    ) {
      return 'image/x-emf';
    }
    // WMF: Aldus placeable (D7 CD C6 9A) or standard memory/disk header (01 00 09 00 / 02 00 09 00)
    if (
      (bytes[0] === 0xd7 && bytes[1] === 0xcd && bytes[2] === 0xc6 && bytes[3] === 0x9a) ||
      ((bytes[0] === 0x01 || bytes[0] === 0x02) &&
        bytes[1] === 0x00 &&
        bytes[2] === 0x09 &&
        bytes[3] === 0x00)
    ) {
      return 'image/x-wmf';
    }
  }
  if (bytes.byteLength >= 3) {
    // JPEG: FF D8 FF
    if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
      return 'image/jpeg';
    }
  }
  if (bytes.byteLength >= 2) {
    // BMP: 42 4D ("BM")
    if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
      return 'image/bmp';
    }
  }
  return 'application/octet-stream';
}

/** Returns `true` when the browser Canvas / `<img>` pipeline can decode `mime` natively. */
export function isBrowserSupportedImageMime(mime: string | undefined | null): boolean {
  if (!mime) return false;
  const normalized = mime.split(';')[0]!.trim().toLowerCase();
  return BROWSER_SUPPORTED_MIMES.has(normalized);
}

/** Returns `true` when `mime` explicitly names a known browser-unsupported metafile/binary format (not generic unknown/octet-stream). */
export function isExplicitlyUnsupportedMime(mime: string | undefined | null): boolean {
  if (!mime) return false;
  const normalized = mime.split(';')[0]!.trim().toLowerCase();
  if (
    normalized.length === 0 ||
    normalized === 'application/octet-stream' ||
    normalized === 'unknown' ||
    normalized === 'image/unknown'
  ) {
    return false;
  }
  return !BROWSER_SUPPORTED_MIMES.has(normalized);
}

/** Resolves a crisp industrial badge (`EMF`, `WMF`, `Chart`, `IMG`, etc.) and optional subtitle. */
export function resolvePlaceholderBadge(
  mime: string | undefined | null,
  label?: string | null,
): { readonly badge: string; readonly title: string | null } {
  const normMime = (mime ?? '').split(';')[0]!.trim().toLowerCase();
  const cleanLabel = (label ?? '').trim();

  if (normMime.includes('emf')) {
    return {
      badge: 'EMF',
      title: cleanLabel && cleanLabel.toUpperCase() !== 'EMF' ? cleanLabel : null,
    };
  }
  if (normMime.includes('wmf')) {
    return {
      badge: 'WMF',
      title: cleanLabel && cleanLabel.toUpperCase() !== 'WMF' ? cleanLabel : null,
    };
  }
  if (normMime.startsWith('image/')) {
    const rawSub = normMime.slice(6).replace(/^x-/, '').toUpperCase();
    const badge = rawSub === 'UNKNOWN' ? 'IMG' : rawSub.slice(0, 8) || 'IMG';
    return {
      badge,
      title: cleanLabel && cleanLabel.toUpperCase() !== badge ? cleanLabel : null,
    };
  }
  if (cleanLabel.length > 0) {
    const colonIdx = cleanLabel.indexOf(':');
    if (colonIdx > 0 && colonIdx <= 18) {
      const prefix = cleanLabel.slice(0, colonIdx).trim();
      const rest = cleanLabel.slice(colonIdx + 1).trim();
      if (prefix.length > 0) {
        return { badge: prefix, title: rest.length > 0 ? rest : null };
      }
    }
    const lower = cleanLabel.toLowerCase();
    if (lower.includes('chart') || lower.includes('biểu đồ') || lower.includes('图表')) {
      return {
        badge: 'Chart',
        title: lower === 'chart' ? null : cleanLabel,
      };
    }
    if (cleanLabel.length <= 16) {
      return { badge: cleanLabel, title: null };
    }
    return { badge: 'Object', title: cleanLabel };
  }
  return { badge: 'Object', title: null };
}

/** Returns `true` when `prstGeom` is directly drawn as a geometric vector shape. */
export function isSupportedShapeGeometry(prstGeom: string | undefined | null): boolean {
  if (!prstGeom) return true;
  return SUPPORTED_SHAPE_GEOMS.has(prstGeom.trim().toLowerCase());
}

/** Returns a stable z-order-sorted array without copying if already sorted. */
export function sortDrawingsByZOrder(
  drawings: readonly SheetDrawingItem[],
): readonly SheetDrawingItem[] {
  if (drawings.length <= 1) return drawings;
  let alreadySorted = true;
  for (let i = 1; i < drawings.length; i++) {
    if (drawings[i]!.zOrder < drawings[i - 1]!.zOrder) {
      alreadySorted = false;
      break;
    }
  }
  if (alreadySorted) return drawings;
  return drawings
    .map((item, idx) => ({ item, idx }))
    .sort((a, b) => a.item.zOrder - b.item.zOrder || a.idx - b.idx)
    .map((entry) => entry.item);
}

/** Computes the axis-aligned bounding box of a rectangle rotated clockwise by `rotDeg` around its center. */
export function computeRotatedAabb(
  x: number,
  y: number,
  w: number,
  h: number,
  rotDeg = 0,
): DrawingBoundsBox {
  const normDeg = ((rotDeg % 360) + 360) % 360;
  if (normDeg === 0) {
    return { x1: x, y1: y, x2: x + w, y2: y + h };
  }
  const rad = normDeg * DEG_TO_RAD;
  const cos = Math.abs(Math.cos(rad));
  const sin = Math.abs(Math.sin(rad));
  const rotW = w * cos + h * sin;
  const rotH = w * sin + h * cos;
  const cx = x + w / 2;
  const cy = y + h / 2;
  return {
    x1: cx - rotW / 2,
    y1: cy - rotH / 2,
    x2: cx + rotW / 2,
    y2: cy + rotH / 2,
  };
}

function boxesIntersect(
  a: DrawingBoundsBox,
  rx: number,
  ry: number,
  rw: number,
  rh: number,
): boolean {
  return a.x1 < rx + rw && a.x2 > rx && a.y1 < ry + rh && a.y2 > ry;
}

/**
 * Computes exact source & destination rectangles for OOXML `<a:srcRect>` crop fractions.
 * Standard positive fractions (`0..1`) crop the source bitmap (`sx, sy, sw, sh`);
 * negative fractions (Excel outward inset) cleanly inset the destination box.
 */
export function computePictureCropRect(
  natW: number,
  natH: number,
  crop: SheetDrawingCrop | null | undefined,
  dx: number,
  dy: number,
  dw: number,
  dh: number,
): ComputedPictureCrop | null {
  if (natW <= 0 || natH <= 0 || dw <= 0 || dh <= 0) return null;
  if (!crop) {
    return { sx: 0, sy: 0, sw: natW, sh: natH, dx, dy, dw, dh, hasCrop: false };
  }
  const left = Number.isFinite(crop.left) ? crop.left : 0;
  const top = Number.isFinite(crop.top) ? crop.top : 0;
  const right = Number.isFinite(crop.right) ? crop.right : 0;
  const bottom = Number.isFinite(crop.bottom) ? crop.bottom : 0;

  if (left === 0 && top === 0 && right === 0 && bottom === 0) {
    return { sx: 0, sy: 0, sw: natW, sh: natH, dx, dy, dw, dh, hasCrop: false };
  }

  const visWFrac = 1 - left - right;
  const visHFrac = 1 - top - bottom;
  if (visWFrac <= 0.0001 || visHFrac <= 0.0001) {
    return null;
  }

  let outDx = dx;
  let outDy = dy;
  let outDw = dw;
  let outDh = dh;

  const srcLeftFrac = Math.max(0, left);
  const srcRightFrac = Math.max(0, right);
  const srcTopFrac = Math.max(0, top);
  const srcBottomFrac = Math.max(0, bottom);

  if (left < 0) {
    const padPx = (-left / visWFrac) * dw;
    outDx += padPx;
    outDw -= padPx;
  }
  if (right < 0) {
    const padPx = (-right / visWFrac) * dw;
    outDw -= padPx;
  }
  if (top < 0) {
    const padPx = (-top / visHFrac) * dh;
    outDy += padPx;
    outDh -= padPx;
  }
  if (bottom < 0) {
    const padPx = (-bottom / visHFrac) * dh;
    outDh -= padPx;
  }

  const sx = natW * srcLeftFrac;
  const sy = natH * srcTopFrac;
  const sw = natW * (1 - srcLeftFrac - srcRightFrac);
  const sh = natH * (1 - srcTopFrac - srcBottomFrac);

  if (sw <= 0 || sh <= 0 || outDw <= 0 || outDh <= 0) {
    return null;
  }
  return {
    sx,
    sy,
    sw,
    sh,
    dx: outDx,
    dy: outDy,
    dw: outDw,
    dh: outDh,
    hasCrop: true,
  };
}

function resolveContrastTextOnFill(fillCss: string, fallback: string): string {
  try {
    const argb = cssColorToArgb(fillCss);
    if (((argb >>> 24) & 0xff) < 64) return fallback;
    return relativeLuminance(argb) > 0.36 ? '#22252A' : '#EDE9E4';
  } catch {
    return fallback;
  }
}

/* ============================================================================
 * Default Async Browser Image Decoder (`createImageBitmap` + `Image` fallback)
 * ============================================================================ */

async function defaultDecodeImage(
  bytes: Uint8Array,
  mime: string,
): Promise<DecodedDrawingImage> {
  const safeBytes: Uint8Array<ArrayBuffer> =
    bytes.buffer instanceof ArrayBuffer &&
    bytes.byteOffset === 0 &&
    bytes.byteLength === bytes.buffer.byteLength
      ? (bytes as Uint8Array<ArrayBuffer>)
      : new Uint8Array(bytes);
  const blob = new Blob([safeBytes], { type: mime || 'application/octet-stream' });

  if (typeof createImageBitmap === 'function') {
    const bitmap = await createImageBitmap(blob);
    const width = Math.max(1, bitmap.width || 1);
    const height = Math.max(1, bitmap.height || 1);
    let closed = false;
    return {
      image: bitmap,
      width,
      height,
      approxBytes: width * height * 4,
      close() {
        if (!closed) {
          closed = true;
          try {
            bitmap.close();
          } catch {
            // Ignore double-close
          }
        }
      },
    };
  }

  if (
    typeof Image !== 'undefined' &&
    typeof URL !== 'undefined' &&
    typeof URL.createObjectURL === 'function'
  ) {
    const url = URL.createObjectURL(blob);
    try {
      const img = new Image();
      img.decoding = 'async';
      img.src = url;
      if (typeof img.decode === 'function') {
        await img.decode();
      } else {
        await new Promise<void>((resolve, reject) => {
          img.onload = () => resolve();
          img.onerror = () => reject(new Error('Image load failed'));
        });
      }
      const width = Math.max(1, img.naturalWidth || img.width || 1);
      const height = Math.max(1, img.naturalHeight || img.height || 1);
      let revoked = false;
      return {
        image: img,
        width,
        height,
        approxBytes: width * height * 4,
        close() {
          if (!revoked) {
            revoked = true;
            try {
              URL.revokeObjectURL(url);
            } catch {
              // Ignore
            }
          }
        },
      };
    } catch (err) {
      try {
        URL.revokeObjectURL(url);
      } catch {
        // Ignore
      }
      throw err;
    }
  }

  throw new Error('No image decoder available (createImageBitmap / HTMLImageElement missing)');
}

/* ============================================================================
 * DrawingLayer — Viewport-Bounded LRU Decode Cache & Multi-Pane Canvas Painter
 * ============================================================================ */

interface PreparedPaneDrawings {
  readonly spec: DrawingPaneSpec;
  readonly items: SheetDrawingItem[];
}

export class DrawingLayer {
  private readonly onImageDecoded: () => void;
  private readonly maxCacheEntries: number;
  private readonly maxCacheBytes: number;
  private readonly maxConcurrentDecodes: number;
  private readonly prefetchMarginRatio: number;
  private readonly decodeImageFn: DrawingDecodeFn;

  // Bounded LRU cache (Map insertion order: oldest = LRU, newest = MRU)
  private readonly cache = new Map<number, DecodedDrawingImage>();
  private cachedBytes = 0;

  // Unsupported/failed media markers (avoids re-attempting EMF/WMF or broken bytes every frame)
  private readonly failedOrUnsupported = new Map<number, string>();

  // Async decode queue & concurrency guard
  private readonly inFlightIds = new Set<number>();
  private readonly queuedSet = new Set<number>();
  private visibleQueue: number[] = [];
  private prefetchQueue: number[] = [];
  private activeWindowIds = new Set<number>();
  private activeGetMediaAsset: ((mediaId: number) => MediaAsset | null) | null = null;
  private generation = 0;
  private disposed = false;

  // Latest prepared frame state (reused across panes within one render pass)
  private preparedByPane = new Map<number, PreparedPaneDrawings>();
  private preparedContext: DrawingFrameContext | null = null;

  constructor(options: DrawingLayerOptions) {
    this.onImageDecoded = options.onImageDecoded;
    this.maxCacheEntries = Math.max(1, options.maxCacheEntries ?? DEFAULT_MAX_CACHE_ENTRIES);
    this.maxCacheBytes = Math.max(1024, options.maxCacheBytes ?? DEFAULT_MAX_CACHE_BYTES);
    this.maxConcurrentDecodes = Math.max(
      1,
      options.maxConcurrentDecodes ?? DEFAULT_MAX_CONCURRENT_DECODES,
    );
    const spanMult = Math.max(1, options.prefetchSpanMultiplier ?? DEFAULT_PREFETCH_SPAN_MULTIPLIER);
    this.prefetchMarginRatio = (spanMult - 1) / 2;
    this.decodeImageFn = options.decodeImage ?? defaultDecodeImage;
  }

  /** Number of decoded bitmaps currently retained in the LRU cache. */
  get cachedBitmapCount(): number {
    return this.cache.size;
  }

  /** Estimated decoded RGBA pixel memory currently held in the LRU cache. */
  get cachedDecodedBytes(): number {
    return this.cachedBytes;
  }

  /** Number of async image decodes currently in flight. */
  get inFlightDecodeCount(): number {
    return this.inFlightIds.size;
  }

  /** Number of pending image decodes waiting for a concurrency slot. */
  get queuedDecodeCount(): number {
    return this.visibleQueue.length + this.prefetchQueue.length;
  }

  /** Returns `true` if `mediaId` currently has a decoded bitmap in the LRU cache. */
  hasDecodedMedia(mediaId: number): boolean {
    return this.cache.has(mediaId);
  }

  /**
   * Immediately closes and releases all decoded bitmaps (calling `bitmap.close()`), cancels
   * queued decodes, and invalidates any in-flight decodes so they auto-close upon completion.
   * Call on sheet switch, workbook reload, or backend swap.
   */
  clear(): void {
    this.generation++;
    for (const entry of this.cache.values()) {
      entry.close();
    }
    this.cache.clear();
    this.cachedBytes = 0;
    this.failedOrUnsupported.clear();
    this.inFlightIds.clear();
    this.queuedSet.clear();
    this.visibleQueue.length = 0;
    this.prefetchQueue.length = 0;
    this.activeWindowIds.clear();
    this.activeGetMediaAsset = null;
    this.preparedByPane.clear();
    this.preparedContext = null;
  }

  /** Releases all GPU/RAM resources permanently and suppresses any subsequent callbacks. */
  dispose(): void {
    this.disposed = true;
    this.clear();
  }

  /**
   * Convenience one-shot entry for cached-grid compositing: prepares viewport culling & prefetch
   * across all active freeze panes, paints every pane cleanly clipped, then schedules missing decodes.
   */
  paintPanes(
    ctx: Canvas2DContextLike,
    frameCtx: DrawingFrameContext,
    tokens: CanvasThemeTokens,
    dpr: number,
    getMediaAsset: ((mediaId: number) => MediaAsset | null) | null,
  ): void {
    if (frameCtx.drawings.length === 0) return;
    this.prepareFrame(frameCtx);
    for (const pane of frameCtx.panes) {
      const prepared = this.preparedByPane.get(pane.pane);
      if (!prepared || prepared.items.length === 0) continue;
      ctx.save();
      ctx.beginPath();
      ctx.rect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
      ctx.clip();
      this.paintPreparedPane(ctx, prepared, frameCtx, tokens, dpr);
      ctx.restore();
    }
    this.flushScheduledDecodes(getMediaAsset);
  }

  /**
   * Step 1 of split rendering (for direct single-canvas path where each pane is already clipped):
   * computes pane visibility & `1.5×` viewport prefetch window without invoking `getMediaAsset`.
   */
  prepareFrame(frameCtx: DrawingFrameContext): void {
    this.preparedByPane.clear();
    this.preparedContext = frameCtx;
    if (frameCtx.drawings.length === 0) {
      this.activeWindowIds.clear();
      this.dropOffWindowQueued();
      return;
    }

    const sorted = sortDrawingsByZOrder(frameCtx.drawings);
    const visibleMedia = new Set<number>();
    const prefetchMedia = new Set<number>();

    for (const pane of frameCtx.panes) {
      if (pane.clipW <= 0 || pane.clipH <= 0) continue;
      this.preparedByPane.set(pane.pane, { spec: pane, items: [] });
    }

    for (const item of sorted) {
      if (item.hidden) continue;
      if (item.kind === 'connector') {
        if (
          !Number.isFinite(item.xPx) ||
          !Number.isFinite(item.yPx) ||
          !Number.isFinite(item.wPx) ||
          !Number.isFinite(item.hPx) ||
          (item.wPx <= 0 && item.hPx <= 0)
        ) {
          continue;
        }
      } else if (
        !Number.isFinite(item.xPx) ||
        !Number.isFinite(item.yPx) ||
        !Number.isFinite(item.wPx) ||
        !Number.isFinite(item.hPx) ||
        item.wPx <= 0 ||
        item.hPx <= 0
      ) {
        continue;
      }

      const rotDeg = item.rotDeg ?? 0;
      const strokePad = item.kind === 'connector' ? Math.max(4, (item.shape?.strokeWidthPx ?? 2) * 2) : 0;

      for (const pane of frameCtx.panes) {
        if (pane.clipW <= 0 || pane.clipH <= 0) continue;

        // Prevent rotated purely-scrollable drawings from bleeding into frozen panes, and
        // prevent rotated purely-frozen drawings from spawning detached corners in scrollable panes
        if (
          pane.isFrozenY &&
          frameCtx.frozenRows > 0 &&
          item.yPx >= frameCtx.frozenHeightPx &&
          item.fromRow >= frameCtx.frozenRows
        ) {
          continue;
        }
        if (
          !pane.isFrozenY &&
          frameCtx.frozenRows > 0 &&
          item.yPx + item.hPx <= frameCtx.frozenHeightPx &&
          (item.toRow ?? item.fromRow) < frameCtx.frozenRows
        ) {
          continue;
        }
        if (
          pane.isFrozenX &&
          frameCtx.frozenCols > 0 &&
          item.xPx >= frameCtx.frozenWidthPx &&
          item.fromCol >= frameCtx.frozenCols
        ) {
          continue;
        }
        if (
          !pane.isFrozenX &&
          frameCtx.frozenCols > 0 &&
          item.xPx + item.wPx <= frameCtx.frozenWidthPx &&
          (item.toCol ?? item.fromCol) < frameCtx.frozenCols
        ) {
          continue;
        }

        const sx = frameCtx.headerW + item.xPx - pane.offX;
        const sy = frameCtx.headerH + item.yPx - pane.offY;
        const rawAabb = computeRotatedAabb(sx, sy, item.wPx, item.hPx, rotDeg);
        const aabb: DrawingBoundsBox =
          strokePad > 0
            ? {
                x1: rawAabb.x1 - strokePad,
                y1: rawAabb.y1 - strokePad,
                x2: rawAabb.x2 + strokePad,
                y2: rawAabb.y2 + strokePad,
              }
            : rawAabb;

        const isVisible = boxesIntersect(aabb, pane.clipX, pane.clipY, pane.clipW, pane.clipH);
        if (isVisible) {
          this.preparedByPane.get(pane.pane)?.items.push(item);
          if (item.kind === 'picture' && item.mediaId !== undefined) {
            if (!isExplicitlyUnsupportedMime(item.mime)) {
              visibleMedia.add(item.mediaId);
            }
          }
          continue;
        }

        // Prefetch check (1.5× viewport margin on scrollable axes)
        if (item.kind === 'picture' && item.mediaId !== undefined && !isExplicitlyUnsupportedMime(item.mime)) {
          const padX = pane.isFrozenX ? 0 : pane.clipW * this.prefetchMarginRatio;
          const padY = pane.isFrozenY ? 0 : pane.clipH * this.prefetchMarginRatio;
          if (
            boxesIntersect(
              aabb,
              pane.clipX - padX,
              pane.clipY - padY,
              pane.clipW + padX * 2,
              pane.clipH + padY * 2,
            )
          ) {
            prefetchMedia.add(item.mediaId);
          }
        }
      }
    }

    // Update active viewport+prefetch media window
    const nextWindow = new Set<number>();
    for (const id of prefetchMedia) nextWindow.add(id);
    for (const id of visibleMedia) nextWindow.add(id);
    this.activeWindowIds = nextWindow;

    // Touch LRU recency: prefetch first, then visible (so visible items are MRU and last to evict)
    for (const id of prefetchMedia) {
      if (!visibleMedia.has(id)) this.touchLru(id);
    }
    for (const id of visibleMedia) {
      this.touchLru(id);
    }

    // Drop any queued decodes that scrolled outside the 1.5× window
    this.dropOffWindowQueued();

    // Enqueue missing visible pictures first, then prefetch pictures
    for (const id of visibleMedia) {
      this.enqueueDecode(id, true);
    }
    for (const id of prefetchMedia) {
      if (!visibleMedia.has(id)) {
        this.enqueueDecode(id, false);
      }
    }
  }

  /** Returns `true` if `paneId` has at least one visible drawing prepared for the current frame. */
  hasPaneDrawings(paneId: number): boolean {
    const prepared = this.preparedByPane.get(paneId);
    return Boolean(prepared && prepared.items.length > 0);
  }

  /**
   * Step 2 of split rendering: paints all visible drawings belonging to `paneId` inside the
   * caller's already-clipped pane context.
   */
  paintPane(
    ctx: Canvas2DContextLike,
    paneId: number,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const frameCtx = this.preparedContext;
    if (!frameCtx) return;
    const prepared = this.preparedByPane.get(paneId);
    if (!prepared || prepared.items.length === 0) return;
    this.paintPreparedPane(ctx, prepared, frameCtx, tokens, dpr);
  }

  /**
   * Step 3 of split rendering: kicks off up to `maxConcurrentDecodes` lazy decodes via
   * `getMediaAsset` (MUST be called after any zero-copy WASM RSF1 frame view finishes reading).
   */
  flushScheduledDecodes(
    getMediaAsset: ((mediaId: number) => MediaAsset | null) | null,
  ): void {
    this.activeGetMediaAsset = getMediaAsset;
    if (!getMediaAsset || this.disposed) return;
    this.pumpDecodeQueue();
  }

  /* ==========================================================================
   * LRU Cache & Priority Async Decode Scheduler
   * ========================================================================== */

  private touchLru(mediaId: number): DecodedDrawingImage | undefined {
    const hit = this.cache.get(mediaId);
    if (hit !== undefined) {
      this.cache.delete(mediaId);
      this.cache.set(mediaId, hit);
    }
    return hit;
  }

  private dropOffWindowQueued(): void {
    if (this.visibleQueue.length > 0) {
      this.visibleQueue = this.visibleQueue.filter((id) => {
        const keep = this.activeWindowIds.has(id);
        if (!keep) this.queuedSet.delete(id);
        return keep;
      });
    }
    if (this.prefetchQueue.length > 0) {
      this.prefetchQueue = this.prefetchQueue.filter((id) => {
        const keep = this.activeWindowIds.has(id);
        if (!keep) this.queuedSet.delete(id);
        return keep;
      });
    }
  }

  private enqueueDecode(mediaId: number, highPriority: boolean): void {
    if (
      this.cache.has(mediaId) ||
      this.failedOrUnsupported.has(mediaId) ||
      this.inFlightIds.has(mediaId)
    ) {
      return;
    }
    if (this.queuedSet.has(mediaId)) {
      if (highPriority) {
        const idx = this.prefetchQueue.indexOf(mediaId);
        if (idx >= 0) {
          this.prefetchQueue.splice(idx, 1);
          this.visibleQueue.push(mediaId);
        }
      }
      return;
    }
    this.queuedSet.add(mediaId);
    if (highPriority) {
      this.visibleQueue.push(mediaId);
    } else {
      this.prefetchQueue.push(mediaId);
    }
  }

  private pumpDecodeQueue(): void {
    if (this.disposed || !this.activeGetMediaAsset) return;
    const getAsset = this.activeGetMediaAsset;

    while (
      this.inFlightIds.size < this.maxConcurrentDecodes &&
      (this.visibleQueue.length > 0 || this.prefetchQueue.length > 0)
    ) {
      const mediaId =
        this.visibleQueue.length > 0 ? this.visibleQueue.shift()! : this.prefetchQueue.shift()!;
      this.queuedSet.delete(mediaId);

      if (
        !this.activeWindowIds.has(mediaId) ||
        this.cache.has(mediaId) ||
        this.failedOrUnsupported.has(mediaId) ||
        this.inFlightIds.has(mediaId)
      ) {
        continue;
      }

      let asset: MediaAsset | null = null;
      try {
        asset = getAsset(mediaId);
      } catch {
        asset = null;
      }

      if (!asset || asset.bytes.byteLength === 0) {
        this.failedOrUnsupported.set(mediaId, 'image/unknown');
        this.notifyDecoded();
        continue;
      }

      const rawMime = asset.mime?.trim() || '';
      const effectiveMime =
        rawMime && rawMime !== 'application/octet-stream' ? rawMime : sniffImageMime(asset.bytes);

      if (!isBrowserSupportedImageMime(effectiveMime)) {
        this.failedOrUnsupported.set(mediaId, effectiveMime);
        this.notifyDecoded();
        continue;
      }

      const decodeGen = this.generation;
      this.inFlightIds.add(mediaId);

      let decodePromise: Promise<DecodedDrawingImage>;
      try {
        decodePromise = Promise.resolve(this.decodeImageFn(asset.bytes, effectiveMime));
      } catch (err) {
        decodePromise = Promise.reject(err);
      }

      decodePromise.then(
        (decoded) => {
          this.inFlightIds.delete(mediaId);
          if (this.disposed || decodeGen !== this.generation || !this.activeWindowIds.has(mediaId)) {
            decoded.close();
            this.pumpDecodeQueue();
            return;
          }
          this.insertIntoLru(mediaId, decoded);
          this.notifyDecoded();
          this.pumpDecodeQueue();
        },
        () => {
          this.inFlightIds.delete(mediaId);
          if (!this.disposed && decodeGen === this.generation) {
            this.failedOrUnsupported.set(mediaId, effectiveMime);
            this.notifyDecoded();
            this.pumpDecodeQueue();
          }
        },
      );
    }
  }

  private insertIntoLru(mediaId: number, decoded: DecodedDrawingImage): void {
    const existing = this.cache.get(mediaId);
    if (existing) {
      this.cache.delete(mediaId);
      this.cachedBytes = Math.max(0, this.cachedBytes - existing.approxBytes);
      existing.close();
    }

    // Evict LRU entries until both entry count and decoded byte budget fit.
    // Prefer evicting off-window items first so currently visible drawings stay resident!
    while (
      this.cache.size > 0 &&
      (this.cache.size >= this.maxCacheEntries ||
        this.cachedBytes + decoded.approxBytes > this.maxCacheBytes)
    ) {
      let victimKey: number | undefined;
      for (const key of this.cache.keys()) {
        if (!this.activeWindowIds.has(key)) {
          victimKey = key;
          break;
        }
      }
      if (victimKey === undefined) {
        victimKey = this.cache.keys().next().value;
      }
      if (victimKey === undefined) break;
      const victim = this.cache.get(victimKey)!;
      this.cache.delete(victimKey);
      this.cachedBytes = Math.max(0, this.cachedBytes - victim.approxBytes);
      victim.close();
    }

    this.cache.set(mediaId, decoded);
    this.cachedBytes += decoded.approxBytes;
  }

  private notifyDecoded(): void {
    if (!this.disposed) {
      this.onImageDecoded();
    }
  }

  /* ==========================================================================
   * Per-Pane Drawing Dispatch & Item Renderers
   * ========================================================================== */

  private paintPreparedPane(
    ctx: Canvas2DContextLike,
    prepared: PreparedPaneDrawings,
    frameCtx: DrawingFrameContext,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const { spec, items } = prepared;
    for (const item of items) {
      const dx = frameCtx.headerW + item.xPx - spec.offX;
      const dy = frameCtx.headerH + item.yPx - spec.offY;
      switch (item.kind) {
        case 'picture':
          this.paintPicture(ctx, item, dx, dy, tokens, dpr);
          break;
        case 'shape':
          this.paintShape(ctx, item, dx, dy, tokens, dpr);
          break;
        case 'connector':
          this.paintConnector(ctx, item, dx, dy, tokens, dpr);
          break;
        case 'placeholder':
          this.paintPlaceholder(ctx, item, dx, dy, item.mime, item.label, tokens, dpr);
          break;
      }
    }
  }

  private paintPicture(
    ctx: Canvas2DContextLike,
    item: SheetDrawingItem,
    dx: number,
    dy: number,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const dw = item.wPx;
    const dh = item.hPx;

    // 1. Explicitly browser-unsupported format (EMF/WMF) -> industrial placeholder card
    if (isExplicitlyUnsupportedMime(item.mime)) {
      this.paintPlaceholder(ctx, item, dx, dy, item.mime, item.label, tokens, dpr);
      return;
    }

    // 2. Missing mediaId or previously failed/unsupported decode -> industrial placeholder card
    const mediaId = item.mediaId;
    if (mediaId === undefined) {
      this.paintPlaceholder(ctx, item, dx, dy, item.mime, item.label, tokens, dpr);
      return;
    }
    const failedMime = this.failedOrUnsupported.get(mediaId);
    if (failedMime !== undefined) {
      this.paintPlaceholder(ctx, item, dx, dy, failedMime || item.mime, item.label, tokens, dpr);
      return;
    }

    // 3. Still decoding asynchronously -> subtle neutral frame (never blank flash!)
    const decoded = this.touchLru(mediaId);
    if (!decoded) {
      this.paintLoadingFrame(ctx, dx, dy, dw, dh, item.rotDeg ?? 0, tokens, dpr);
      return;
    }

    // 4. Decoded bitmap ready -> paint with exact crop, rotation, and flip!
    if (typeof ctx.drawImage !== 'function') return;

    const rotDeg = item.rotDeg ?? 0;
    const flipH = Boolean(item.flipH);
    const flipV = Boolean(item.flipV);
    const hasTransform = (rotDeg % 360) !== 0 || flipH || flipV;

    ctx.save();
    const richCtx = ctx as Canvas2DContextLike & {
      imageSmoothingEnabled?: boolean;
      imageSmoothingQuality?: ImageSmoothingQuality;
    };
    if ('imageSmoothingEnabled' in richCtx) richCtx.imageSmoothingEnabled = true;
    if ('imageSmoothingQuality' in richCtx) richCtx.imageSmoothingQuality = 'high';

    let drawX = dx;
    let drawY = dy;
    if (hasTransform) {
      ctx.translate(dx + dw / 2, dy + dh / 2);
      if ((rotDeg % 360) !== 0 && typeof ctx.rotate === 'function') {
        ctx.rotate(rotDeg * DEG_TO_RAD);
      }
      if (flipH || flipV) {
        ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
      }
      drawX = -dw / 2;
      drawY = -dh / 2;
    }

    const cropRect = computePictureCropRect(
      decoded.width,
      decoded.height,
      item.crop,
      drawX,
      drawY,
      dw,
      dh,
    );
    if (cropRect) {
      if (cropRect.hasCrop) {
        ctx.drawImage(
          decoded.image,
          cropRect.sx,
          cropRect.sy,
          cropRect.sw,
          cropRect.sh,
          cropRect.dx,
          cropRect.dy,
          cropRect.dw,
          cropRect.dh,
        );
      } else {
        ctx.drawImage(decoded.image, cropRect.dx, cropRect.dy, cropRect.dw, cropRect.dh);
      }
    }
    ctx.restore();
  }

  private paintLoadingFrame(
    ctx: Canvas2DContextLike,
    dx: number,
    dy: number,
    dw: number,
    dh: number,
    rotDeg: number,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const hairline = 1 / Math.max(1, dpr);
    ctx.save();
    let x = dx;
    let y = dy;
    if ((rotDeg % 360) !== 0) {
      ctx.translate(dx + dw / 2, dy + dh / 2);
      ctx.rotate?.(rotDeg * DEG_TO_RAD);
      x = -dw / 2;
      y = -dh / 2;
    }
    ctx.fillStyle =
      tokens.mode === 'dark' ? 'rgba(50, 46, 41, 0.65)' : 'rgba(246, 243, 239, 0.72)';
    ctx.fillRect(x, y, dw, dh);
    ctx.strokeStyle = tokens.borderStrong;
    ctx.lineWidth = hairline;
    ctx.setLineDash([]);
    ctx.strokeRect(
      crispDrawingLine(x, dpr),
      crispDrawingLine(y, dpr),
      Math.max(0, dw - hairline),
      Math.max(0, dh - hairline),
    );
    ctx.restore();
  }

  private paintPlaceholder(
    ctx: Canvas2DContextLike,
    item: SheetDrawingItem,
    dx: number,
    dy: number,
    mime: string | undefined | null,
    label: string | undefined | null,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const dw = item.wPx;
    const dh = item.hPx;
    const rotDeg = item.rotDeg ?? 0;
    const hairline = 1 / Math.max(1, dpr);
    const { badge, title } = resolvePlaceholderBadge(mime, label);

    ctx.save();
    let x = dx;
    let y = dy;
    if ((rotDeg % 360) !== 0) {
      ctx.translate(dx + dw / 2, dy + dh / 2);
      ctx.rotate?.(rotDeg * DEG_TO_RAD);
      x = -dw / 2;
      y = -dh / 2;
    }

    // Clip everything strictly inside the placeholder bounds
    ctx.beginPath();
    ctx.rect(x, y, dw, dh);
    ctx.clip();

    // Subtle Warm Stone tinted fill
    ctx.fillStyle =
      tokens.mode === 'dark' ? 'rgba(50, 46, 41, 0.88)' : 'rgba(246, 243, 239, 0.88)';
    ctx.fillRect(x, y, dw, dh);

    // Crisp 1px dashed industrial border
    ctx.strokeStyle = tokens.controlBorder;
    ctx.lineWidth = Math.max(1, hairline);
    ctx.setLineDash([4, 3]);
    ctx.strokeRect(
      crispDrawingLine(x, dpr),
      crispDrawingLine(y, dpr),
      Math.max(0, dw - 1),
      Math.max(0, dh - 1),
    );
    ctx.setLineDash([]);

    // Centered badge pill + optional subtitle
    if (dw >= 20 && dh >= 14) {
      const compact = dw < 56 || dh < 30;
      const badgeFontPx = compact ? 9 : 11;
      const badgeFont = `600 ${badgeFontPx}px ${DRAWING_UI_FONT_STACK}`;
      ctx.font = badgeFont;
      const badgeText = this.truncateWithEllipsis(ctx, badge, Math.max(12, dw - 14));
      const badgeTextW = ctx.measureText(badgeText).width;
      const pillPadX = compact ? 4 : 8;
      const pillH = compact ? 14 : 20;
      const pillW = Math.min(dw - 6, Math.ceil(badgeTextW + pillPadX * 2));

      const showTitle = Boolean(title && !compact && dh >= 46 && dw >= 60);
      const totalContentH = showTitle ? pillH + 4 + 14 : pillH;
      const pillX = x + (dw - pillW) / 2;
      const pillY = y + (dh - totalContentH) / 2;

      this.traceRoundedRect(ctx, pillX, pillY, pillW, pillH, 4);
      ctx.fillStyle = tokens.mode === 'dark' ? tokens.pressedBg : '#FFFFFF';
      ctx.fill();
      ctx.strokeStyle = tokens.borderStrong;
      ctx.lineWidth = hairline;
      ctx.stroke();

      ctx.fillStyle = tokens.labelText;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(badgeText, pillX + pillW / 2, pillY + pillH / 2 + 0.5);

      if (showTitle && title) {
        const titleFont = `400 11px ${DRAWING_UI_FONT_STACK}`;
        ctx.font = titleFont;
        const shownTitle = this.truncateWithEllipsis(ctx, title, Math.max(16, dw - 16));
        ctx.fillStyle = tokens.secondaryText;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(shownTitle, x + dw / 2, pillY + pillH + 11);
      }
    }

    ctx.restore();
  }

  private paintShape(
    ctx: Canvas2DContextLike,
    item: SheetDrawingItem,
    dx: number,
    dy: number,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const dw = item.wPx;
    const dh = item.hPx;
    const shape = item.shape;
    if (!shape) {
      this.paintPlaceholder(ctx, item, dx, dy, null, item.label ?? 'Shape', tokens, dpr);
      return;
    }

    const geom = (shape.prstGeom || 'rect').trim().toLowerCase();
    const hasText = Boolean(shape.text && shape.text.length > 0);
    if (!isSupportedShapeGeometry(geom) && !hasText && !shape.fillCss && !shape.strokeCss) {
      this.paintPlaceholder(ctx, item, dx, dy, null, item.label ?? shape.prstGeom, tokens, dpr);
      return;
    }

    // Line-typed shapes delegate cleanly to connector geometry
    if (geom === 'line' || geom === 'straightconnector1') {
      this.paintConnector(ctx, item, dx, dy, tokens, dpr);
      return;
    }

    const rotDeg = item.rotDeg ?? 0;
    const flipH = Boolean(item.flipH);
    const flipV = Boolean(item.flipV);

    ctx.save();
    let localX = dx;
    let localY = dy;
    if ((rotDeg % 360) !== 0 || flipH || flipV) {
      ctx.translate(dx + dw / 2, dy + dh / 2);
      if ((rotDeg % 360) !== 0) {
        ctx.rotate?.(rotDeg * DEG_TO_RAD);
      }
      localX = -dw / 2;
      localY = -dh / 2;
    }

    // 1. Shape geometry (flips with flipH/flipV)
    ctx.save();
    if (flipH || flipV) {
      ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
    }

    this.tracePresetShapePath(ctx, geom, localX, localY, dw, dh);

    if (shape.fillCss) {
      ctx.fillStyle = shape.fillCss;
      ctx.fill();
    }
    const strokeW = shape.strokeWidthPx ?? (shape.strokeCss ? 1 : 0);
    if (shape.strokeCss && strokeW > 0) {
      ctx.strokeStyle = shape.strokeCss;
      ctx.lineWidth = Math.max(1 / Math.max(1, dpr), strokeW);
      ctx.lineJoin = 'round';
      ctx.setLineDash([]);
      ctx.stroke();
    }
    ctx.restore();

    // 2. Shape text (rotates with shape, NEVER mirrored by flipH/flipV!)
    if (hasText) {
      this.paintShapeText(ctx, shape, geom, localX, localY, dw, dh, tokens);
    }

    ctx.restore();
  }

  private tracePresetShapePath(
    ctx: Canvas2DContextLike,
    geom: string,
    x: number,
    y: number,
    w: number,
    h: number,
  ): void {
    switch (geom) {
      case 'roundrect':
      case 'round1rect':
      case 'round2samerect':
      case 'round2diagrect':
      case 'wedgeroundrectcallout': {
        const r = Math.min(Math.min(w, h) * 0.16, 18);
        this.traceRoundedRect(ctx, x, y, w, h, r);
        return;
      }
      case 'ellipse':
      case 'oval':
      case 'circle': {
        ctx.beginPath();
        if (typeof ctx.ellipse === 'function') {
          ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
        } else {
          ctx.save();
          ctx.translate(x + w / 2, y + h / 2);
          ctx.scale(w / 2, h / 2);
          ctx.arc(0, 0, 1, 0, Math.PI * 2);
          ctx.restore();
        }
        ctx.closePath();
        return;
      }
      case 'diamond':
      case 'flowchartdecision': {
        ctx.beginPath();
        ctx.moveTo(x + w / 2, y);
        ctx.lineTo(x + w, y + h / 2);
        ctx.lineTo(x + w / 2, y + h);
        ctx.lineTo(x, y + h / 2);
        ctx.closePath();
        return;
      }
      case 'triangle':
      case 'isoscelestriangle': {
        ctx.beginPath();
        ctx.moveTo(x + w / 2, y);
        ctx.lineTo(x + w, y + h);
        ctx.lineTo(x, y + h);
        ctx.closePath();
        return;
      }
      case 'rttriangle': {
        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineTo(x + w, y + h);
        ctx.lineTo(x, y + h);
        ctx.closePath();
        return;
      }
      case 'parallelogram':
      case 'flowchartinputoutput': {
        const skew = Math.min(w * 0.2, h * 0.35);
        ctx.beginPath();
        ctx.moveTo(x + skew, y);
        ctx.lineTo(x + w, y);
        ctx.lineTo(x + w - skew, y + h);
        ctx.lineTo(x, y + h);
        ctx.closePath();
        return;
      }
      case 'trapezoid': {
        const inset = Math.min(w * 0.2, h * 0.35);
        ctx.beginPath();
        ctx.moveTo(x + inset, y);
        ctx.lineTo(x + w - inset, y);
        ctx.lineTo(x + w, y + h);
        ctx.lineTo(x, y + h);
        ctx.closePath();
        return;
      }
      case 'pentagon':
      case 'homeplate': {
        const tip = Math.min(w * 0.25, h * 0.5);
        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineTo(x + w - tip, y);
        ctx.lineTo(x + w, y + h / 2);
        ctx.lineTo(x + w - tip, y + h);
        ctx.lineTo(x, y + h);
        ctx.closePath();
        return;
      }
      case 'chevron': {
        const tip = Math.min(w * 0.25, h * 0.5);
        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineTo(x + w - tip, y);
        ctx.lineTo(x + w, y + h / 2);
        ctx.lineTo(x + w - tip, y + h);
        ctx.lineTo(x, y + h);
        ctx.lineTo(x + tip, y + h / 2);
        ctx.closePath();
        return;
      }
      case 'hexagon': {
        const dx = w * 0.25;
        ctx.beginPath();
        ctx.moveTo(x + dx, y);
        ctx.lineTo(x + w - dx, y);
        ctx.lineTo(x + w, y + h / 2);
        ctx.lineTo(x + w - dx, y + h);
        ctx.lineTo(x + dx, y + h);
        ctx.lineTo(x, y + h / 2);
        ctx.closePath();
        return;
      }
      case 'octagon': {
        const d = Math.min(w, h) * 0.29;
        ctx.beginPath();
        ctx.moveTo(x + d, y);
        ctx.lineTo(x + w - d, y);
        ctx.lineTo(x + w, y + d);
        ctx.lineTo(x + w, y + h - d);
        ctx.lineTo(x + w - d, y + h);
        ctx.lineTo(x + d, y + h);
        ctx.lineTo(x, y + h - d);
        ctx.lineTo(x, y + d);
        ctx.closePath();
        return;
      }
      case 'rightarrow': {
        const headW = Math.min(w * 0.42, h * 0.65);
        const shaftInset = h * 0.25;
        ctx.beginPath();
        ctx.moveTo(x, y + shaftInset);
        ctx.lineTo(x + w - headW, y + shaftInset);
        ctx.lineTo(x + w - headW, y);
        ctx.lineTo(x + w, y + h / 2);
        ctx.lineTo(x + w - headW, y + h);
        ctx.lineTo(x + w - headW, y + h - shaftInset);
        ctx.lineTo(x, y + h - shaftInset);
        ctx.closePath();
        return;
      }
      case 'leftarrow': {
        const headW = Math.min(w * 0.42, h * 0.65);
        const shaftInset = h * 0.25;
        ctx.beginPath();
        ctx.moveTo(x, y + h / 2);
        ctx.lineTo(x + headW, y);
        ctx.lineTo(x + headW, y + shaftInset);
        ctx.lineTo(x + w, y + shaftInset);
        ctx.lineTo(x + w, y + h - shaftInset);
        ctx.lineTo(x + headW, y + h - shaftInset);
        ctx.lineTo(x + headW, y + h);
        ctx.closePath();
        return;
      }
      case 'uparrow': {
        const headH = Math.min(h * 0.42, w * 0.65);
        const shaftInset = w * 0.25;
        ctx.beginPath();
        ctx.moveTo(x + w / 2, y);
        ctx.lineTo(x + w, y + headH);
        ctx.lineTo(x + w - shaftInset, y + headH);
        ctx.lineTo(x + w - shaftInset, y + h);
        ctx.lineTo(x + shaftInset, y + h);
        ctx.lineTo(x + shaftInset, y + headH);
        ctx.lineTo(x, y + headH);
        ctx.closePath();
        return;
      }
      case 'downarrow': {
        const headH = Math.min(h * 0.42, w * 0.65);
        const shaftInset = w * 0.25;
        ctx.beginPath();
        ctx.moveTo(x + shaftInset, y);
        ctx.lineTo(x + w - shaftInset, y);
        ctx.lineTo(x + w - shaftInset, y + h - headH);
        ctx.lineTo(x + w, y + h - headH);
        ctx.lineTo(x + w / 2, y + h);
        ctx.lineTo(x, y + h - headH);
        ctx.lineTo(x + shaftInset, y + h - headH);
        ctx.closePath();
        return;
      }
      case 'leftrightarrow': {
        const headW = Math.min(w * 0.3, h * 0.55);
        const shaftInset = h * 0.25;
        ctx.beginPath();
        ctx.moveTo(x, y + h / 2);
        ctx.lineTo(x + headW, y);
        ctx.lineTo(x + headW, y + shaftInset);
        ctx.lineTo(x + w - headW, y + shaftInset);
        ctx.lineTo(x + w - headW, y);
        ctx.lineTo(x + w, y + h / 2);
        ctx.lineTo(x + w - headW, y + h);
        ctx.lineTo(x + w - headW, y + h - shaftInset);
        ctx.lineTo(x + headW, y + h - shaftInset);
        ctx.lineTo(x + headW, y + h);
        ctx.closePath();
        return;
      }
      case 'updownarrow': {
        const headH = Math.min(h * 0.3, w * 0.55);
        const shaftInset = w * 0.25;
        ctx.beginPath();
        ctx.moveTo(x + w / 2, y);
        ctx.lineTo(x + w, y + headH);
        ctx.lineTo(x + w - shaftInset, y + headH);
        ctx.lineTo(x + w - shaftInset, y + h - headH);
        ctx.lineTo(x + w, y + h - headH);
        ctx.lineTo(x + w / 2, y + h);
        ctx.lineTo(x, y + h - headH);
        ctx.lineTo(x + shaftInset, y + h - headH);
        ctx.lineTo(x + shaftInset, y + headH);
        ctx.lineTo(x, y + headH);
        ctx.closePath();
        return;
      }
      default: {
        ctx.beginPath();
        ctx.rect(x, y, w, h);
        ctx.closePath();
      }
    }
  }

  private paintShapeText(
    ctx: Canvas2DContextLike,
    shape: SheetDrawingShape,
    geom: string,
    x: number,
    y: number,
    w: number,
    h: number,
    tokens: CanvasThemeTokens,
  ): void {
    const padX = Math.min(6, Math.max(2, w * 0.08));
    const padY = Math.min(4, Math.max(1, h * 0.08));
    const boxX = x + padX;
    const boxY = y + padY;
    const boxW = Math.max(1, w - padX * 2);
    const boxH = Math.max(1, h - padY * 2);

    const fontSizePt = shape.fontSizePt ?? 11;
    const fontSizePx = Math.max(7, fontSizePt * PX_PER_PT);
    const lineHeightPx = fontSizePx * 1.45;
    const weight = shape.bold ? '700' : '400';
    const uiFont = `${weight} ${fontSizePx}px ${DRAWING_UI_FONT_STACK}`;
    const cjkFont = `${weight} ${fontSizePx}px ${DRAWING_CJK_FONT_STACK}`;

    const textColor =
      shape.fontCss ||
      (shape.fillCss ? resolveContrastTextOnFill(shape.fillCss, tokens.cellText) : tokens.cellText);

    const isTextBox = geom === 'textbox';
    const hAlign = shape.hAlign ?? (isTextBox ? 'left' : 'center');
    const vAlign = shape.vAlign ?? (isTextBox ? 'top' : 'middle');

    ctx.save();
    ctx.beginPath();
    ctx.rect(boxX, boxY, boxW, boxH);
    ctx.clip();

    const lines = this.wrapShapeTextLines(ctx, shape.text, boxW, uiFont, cjkFont);
    const totalH = lines.length * lineHeightPx;

    let startCenterY: number;
    if (vAlign === 'top') {
      startCenterY = boxY + lineHeightPx / 2;
    } else if (vAlign === 'bottom') {
      startCenterY = boxY + boxH - totalH + lineHeightPx / 2;
    } else {
      startCenterY = boxY + (boxH - totalH) / 2 + lineHeightPx / 2;
    }

    ctx.fillStyle = textColor;
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'left';

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i]!;
      if (line.length === 0) continue;
      const centerY = startCenterY + i * lineHeightPx;
      if (centerY + lineHeightPx / 2 < boxY || centerY - lineHeightPx / 2 > boxY + boxH) {
        continue;
      }

      const runs = splitDrawingCjkRuns(line);
      let lineW = 0;
      const runWidths: number[] = [];
      for (const run of runs) {
        ctx.font = run.isCjk ? cjkFont : uiFont;
        const rw = ctx.measureText(run.text).width;
        runWidths.push(rw);
        lineW += rw;
      }

      let cursorX = boxX;
      if (hAlign === 'center') {
        cursorX = boxX + Math.max(0, (boxW - lineW) / 2);
      } else if (hAlign === 'right') {
        cursorX = boxX + Math.max(0, boxW - lineW);
      }

      for (let r = 0; r < runs.length; r++) {
        const run = runs[r]!;
        ctx.font = run.isCjk ? cjkFont : uiFont;
        ctx.fillText(run.text, cursorX, centerY);
        cursorX += runWidths[r]!;
      }
    }

    ctx.restore();
  }

  private paintConnector(
    ctx: Canvas2DContextLike,
    item: SheetDrawingItem,
    dx: number,
    dy: number,
    tokens: CanvasThemeTokens,
    dpr: number,
  ): void {
    const dw = item.wPx;
    const dh = item.hPx;
    const geom = (item.shape?.prstGeom || 'straightConnector1').trim().toLowerCase();
    const strokeCss = item.shape?.strokeCss || tokens.cellText;
    const strokeW = Math.max(1 / Math.max(1, dpr), item.shape?.strokeWidthPx ?? 1.5);

    const rotDeg = item.rotDeg ?? 0;
    const flipH = Boolean(item.flipH);
    const flipV = Boolean(item.flipV);
    const hasTransform = (rotDeg % 360) !== 0 || flipH || flipV;

    ctx.save();
    let x = dx;
    let y = dy;
    if (hasTransform) {
      ctx.translate(dx + dw / 2, dy + dh / 2);
      if ((rotDeg % 360) !== 0) {
        ctx.rotate?.(rotDeg * DEG_TO_RAD);
      }
      if (flipH || flipV) {
        ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
      }
      x = -dw / 2;
      y = -dh / 2;
    }

    ctx.strokeStyle = strokeCss;
    ctx.lineWidth = strokeW;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.setLineDash([]);
    ctx.beginPath();

    if (geom === 'bentconnector2') {
      ctx.moveTo(x, y);
      ctx.lineTo(x + dw, y);
      ctx.lineTo(x + dw, y + dh);
    } else if (geom.startsWith('bentconnector')) {
      if (dw >= dh) {
        const midX = x + dw / 2;
        ctx.moveTo(x, y);
        ctx.lineTo(midX, y);
        ctx.lineTo(midX, y + dh);
        ctx.lineTo(x + dw, y + dh);
      } else {
        const midY = y + dh / 2;
        ctx.moveTo(x, y);
        ctx.lineTo(x, midY);
        ctx.lineTo(x + dw, midY);
        ctx.lineTo(x + dw, y + dh);
      }
    } else if (geom.startsWith('curvedconnector') && typeof ctx.quadraticCurveTo === 'function') {
      ctx.moveTo(x, y);
      ctx.quadraticCurveTo(x + dw * 0.5, y, x + dw * 0.5, y + dh * 0.5);
      ctx.quadraticCurveTo(x + dw * 0.5, y + dh, x + dw, y + dh);
    } else {
      // Straight line (`line`, `straightConnector1`, or horizontal/vertical segments)
      if (!hasTransform && dh === 0) {
        const sy = crispDrawingLine(y, dpr);
        ctx.moveTo(x, sy);
        ctx.lineTo(x + dw, sy);
      } else if (!hasTransform && dw === 0) {
        const sx = crispDrawingLine(x, dpr);
        ctx.moveTo(sx, y);
        ctx.lineTo(sx, y + dh);
      } else {
        ctx.moveTo(x, y);
        ctx.lineTo(x + dw, y + dh);
      }
    }

    ctx.stroke();
    ctx.restore();
  }

  /* ==========================================================================
   * Text Wrapping, Ellipsis & Rounded Rect Helpers
   * ========================================================================== */

  private measureMixedLine(
    ctx: Canvas2DContextLike,
    text: string,
    uiFont: string,
    cjkFont: string,
  ): number {
    if (text.length === 0) return 0;
    const runs = splitDrawingCjkRuns(text);
    let total = 0;
    for (const run of runs) {
      ctx.font = run.isCjk ? cjkFont : uiFont;
      total += ctx.measureText(run.text).width;
    }
    return total;
  }

  private wrapShapeTextLines(
    ctx: Canvas2DContextLike,
    raw: string,
    maxWidth: number,
    uiFont: string,
    cjkFont: string,
  ): string[] {
    const paragraphs = raw.split(/\r?\n/);
    const lines: string[] = [];

    for (const para of paragraphs) {
      if (para.length === 0) {
        lines.push('');
        continue;
      }

      // Tokenize into words/whitespace while letting CJK ideographs break cleanly per character
      const tokens: string[] = [];
      let buf = '';
      for (const ch of para) {
        if (/\s/.test(ch)) {
          if (buf.length > 0) {
            tokens.push(buf);
            buf = '';
          }
          tokens.push(ch);
        } else if (CJK_CHAR_RE.test(ch)) {
          if (buf.length > 0) {
            tokens.push(buf);
            buf = '';
          }
          tokens.push(ch);
        } else {
          buf += ch;
        }
      }
      if (buf.length > 0) tokens.push(buf);

      let current = '';
      for (const token of tokens) {
        const candidate = current + token;
        if (
          current.length > 0 &&
          this.measureMixedLine(ctx, candidate, uiFont, cjkFont) > maxWidth
        ) {
          lines.push(current.trimEnd());
          current = token.trimStart();
        } else {
          current = candidate;
        }
      }
      if (current.length > 0) {
        lines.push(current);
      }
    }

    return lines.length > 0 ? lines : [''];
  }

  private truncateWithEllipsis(
    ctx: Canvas2DContextLike,
    text: string,
    maxWidth: number,
  ): string {
    if (ctx.measureText(text).width <= maxWidth) return text;
    const ellipsis = '…';
    const ellW = ctx.measureText(ellipsis).width;
    const chars = Array.from(text);
    let lo = 0;
    let hi = chars.length;
    while (lo < hi) {
      const mid = (lo + hi + 1) >>> 1;
      const cand = chars.slice(0, mid).join('');
      if (ctx.measureText(cand).width + ellW <= maxWidth) {
        lo = mid;
      } else {
        hi = mid - 1;
      }
    }
    return lo > 0 ? `${chars.slice(0, lo).join('')}${ellipsis}` : ellipsis;
  }

  private traceRoundedRect(
    ctx: Canvas2DContextLike,
    x: number,
    y: number,
    w: number,
    h: number,
    radius: number,
  ): void {
    const r = Math.max(0, Math.min(radius, w / 2, h / 2));
    const q = ctx.quadraticCurveTo
      ? (cx: number, cy: number, ex: number, ey: number) => ctx.quadraticCurveTo!(cx, cy, ex, ey)
      : (_cx: number, _cy: number, ex: number, ey: number) => ctx.lineTo(ex, ey);
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.lineTo(x + w - r, y);
    if (r > 0) q(x + w, y, x + w, y + r);
    ctx.lineTo(x + w, y + h - r);
    if (r > 0) q(x + w, y + h, x + w - r, y + h);
    ctx.lineTo(x + r, y + h);
    if (r > 0) q(x, y + h, x, y + h - r);
    ctx.lineTo(x, y + r);
    if (r > 0) q(x, y, x + r, y);
    ctx.closePath();
  }
}
