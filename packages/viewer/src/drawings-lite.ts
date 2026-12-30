/**
 * `@rspreadsheet/viewer` — Viewport-bounded LRU ImageBitmap Drawing Layer.
 *
 * - Decodes only visible pictures (+ 1.5x viewport prefetch margin) with max 6 concurrent decodes.
 * - Bounded LRU cache (max 32 decoded bitmaps / 48 MiB pixel budget) calling `bitmap.close()`
 *   immediately on eviction, sheet change, and destroy (crucial for 68 MB BMP workbooks).
 * - Supports `srcRect` crop, rotation/flip, z-order, shapes/textboxes, connectors, and crisp
 *   industrial placeholders for browser-unsupported formats (EMF, WMF, Charts).
 * Licensed under MIT OR Apache-2.0.
 */

import type { ViewerCharts } from './charts-lite.js';
import type { SheetDrawingItem, SheetDrawingShape, SheetMetrics, ViewerTheme } from './types.js';
import { Rsf1Pane } from './rsf1-lite.js';

interface DecodedEntry {
  readonly kind: 'bitmap' | 'image' | 'unsupported';
  readonly bitmap?: ImageBitmap;
  readonly image?: HTMLImageElement;
  readonly objectUrl?: string;
  readonly width: number;
  readonly height: number;
  readonly byteBudget: number;
}

const MAX_CACHED_IMAGES = 32;
const MAX_DECODED_BYTES = 48 * 1024 * 1024;
const MAX_CONCURRENT_DECODES = 6;

const UNSUPPORTED_MIMES = new Set(['image/x-emf', 'image/emf', 'image/x-wmf', 'image/wmf']);

export class ViewerDrawingLayer {
  private readonly cache = new Map<number, DecodedEntry>();
  private readonly inFlight = new Set<number>();
  private readonly queue: Array<{ mediaId: number; mime: string }> = [];
  private decodedBytes = 0;
  private activeDecodes = 0;
  private generation = 0;
  private getMediaBytes: ((mediaId: number) => Uint8Array | null) | null = null;
  private onDecoded: (() => void) | null = null;
  private charts: ViewerCharts | null = null;
  private sheetIndex = 0;

  configure(
    getMediaBytes: (mediaId: number) => Uint8Array | null,
    onDecoded: () => void,
  ): void {
    this.getMediaBytes = getMediaBytes;
    this.onDecoded = onDecoded;
  }

  setCharts(charts: ViewerCharts): void {
    this.charts = charts;
  }

  /** The sheet that the drawings of the next frames belong to. */
  setSheet(sheetIndex: number): void {
    this.sheetIndex = sheetIndex;
  }

  clear(): void {
    this.generation += 1;
    this.charts?.clear();
    this.queue.length = 0;
    this.inFlight.clear();
    for (const entry of this.cache.values()) {
      this.releaseEntry(entry);
    }
    this.cache.clear();
    this.decodedBytes = 0;
  }

  private releaseEntry(entry: DecodedEntry): void {
    const tryRelease = (fn: () => void): boolean => {
      try {
        fn();
        return true;
      } catch {
        return false;
      }
    };
    if (entry.bitmap && typeof entry.bitmap.close === 'function') {
      tryRelease(() => entry.bitmap!.close!());
    }
    if (entry.objectUrl && typeof URL !== 'undefined' && typeof URL.revokeObjectURL === 'function') {
      tryRelease(() => URL.revokeObjectURL(entry.objectUrl!));
    }
  }

  private touch(mediaId: number): DecodedEntry | undefined {
    const entry = this.cache.get(mediaId);
    if (!entry) return undefined;
    this.cache.delete(mediaId);
    this.cache.set(mediaId, entry);
    return entry;
  }

  private put(mediaId: number, entry: DecodedEntry): void {
    const prev = this.cache.get(mediaId);
    if (prev) {
      this.decodedBytes -= prev.byteBudget;
      this.releaseEntry(prev);
      this.cache.delete(mediaId);
    }
    this.cache.set(mediaId, entry);
    this.decodedBytes += entry.byteBudget;
    while (
      this.cache.size > MAX_CACHED_IMAGES ||
      (this.decodedBytes > MAX_DECODED_BYTES && this.cache.size > 1)
    ) {
      const oldestKey = this.cache.keys().next().value;
      if (oldestKey === undefined) break;
      const oldest = this.cache.get(oldestKey)!;
      this.cache.delete(oldestKey);
      this.decodedBytes -= oldest.byteBudget;
      this.releaseEntry(oldest);
    }
  }

  private requestDecode(mediaId: number, mime: string): void {
    if (this.cache.has(mediaId) || this.inFlight.has(mediaId)) return;
    if (UNSUPPORTED_MIMES.has(mime.toLowerCase())) {
      this.put(mediaId, { kind: 'unsupported', width: 0, height: 0, byteBudget: 0 });
      return;
    }
    this.inFlight.add(mediaId);
    this.queue.push({ mediaId, mime });
    this.pumpQueue();
  }

  private pumpQueue(): void {
    while (this.activeDecodes < MAX_CONCURRENT_DECODES && this.queue.length > 0) {
      const item = this.queue.shift()!;
      this.activeDecodes += 1;
      const gen = this.generation;
      void this.decodeOne(item.mediaId, item.mime, gen).finally(() => {
        this.activeDecodes -= 1;
        this.inFlight.delete(item.mediaId);
        this.pumpQueue();
      });
    }
  }

  private async decodeOne(mediaId: number, mime: string, gen: number): Promise<void> {
    if (gen !== this.generation || !this.getMediaBytes) return;
    const raw = this.getMediaBytes(mediaId);
    if (gen !== this.generation) return;
    if (!raw || raw.byteLength === 0) {
      this.put(mediaId, { kind: 'unsupported', width: 0, height: 0, byteBudget: 0 });
      this.onDecoded?.();
      return;
    }

    const safeCopy = new Uint8Array(raw.byteLength);
    safeCopy.set(raw);
    const blob = new Blob([safeCopy], { type: mime || 'application/octet-stream' });

    if (typeof createImageBitmap === 'function') {
      try {
        const bitmap = await createImageBitmap(blob);
        if (gen !== this.generation) {
          bitmap.close?.();
          return;
        }
        const byteBudget = Math.max(1024, bitmap.width * bitmap.height * 4);
        this.put(mediaId, {
          kind: 'bitmap',
          bitmap,
          width: bitmap.width,
          height: bitmap.height,
          byteBudget,
        });
        this.onDecoded?.();
        return;
      } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- rơi xuống nhánh dự phòng HTMLImageElement khi createImageBitmap từ chối định dạng ảnh
        // Fall through to HTMLImageElement decode fallback.
      }
    }

    if (typeof Image !== 'undefined' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
      const objectUrl = URL.createObjectURL(blob);
      try {
        const img = await new Promise<HTMLImageElement>((resolve, reject) => {
          const el = new Image();
          el.onload = () => resolve(el);
          el.onerror = () => reject(new Error('Image decode failed'));
          el.src = objectUrl;
        });
        if (gen !== this.generation) {
          URL.revokeObjectURL(objectUrl);
          return;
        }
        const byteBudget = Math.max(1024, (img.naturalWidth || 1) * (img.naturalHeight || 1) * 4);
        this.put(mediaId, {
          kind: 'image',
          image: img,
          objectUrl,
          width: img.naturalWidth,
          height: img.naturalHeight,
          byteBudget,
        });
        this.onDecoded?.();
        return;
      } catch {
        URL.revokeObjectURL(objectUrl);
      }
    }

    if (gen === this.generation) {
      this.put(mediaId, { kind: 'unsupported', width: 0, height: 0, byteBudget: 0 });
      this.onDecoded?.();
    }
  }

  /**
   * Paints all visible drawings for `paneId` clipped inside `clipRect`.
   * Drawings are already in content coordinates (`xPx, yPx` relative to `(0, 0)` of cell area).
   */
  paintPane(
    ctx: CanvasRenderingContext2D,
    drawings: readonly SheetDrawingItem[],
    paneId: number,
    clip: { readonly x: number; readonly y: number; readonly w: number; readonly h: number },
    metrics: SheetMetrics,
    scrollX: number,
    scrollY: number,
    theme: ViewerTheme,
    uiFont: string,
    chartFallbackLabel: string,
  ): void {
    if (drawings.length === 0 || clip.w <= 0 || clip.h <= 0) return;

    const scrollsX = paneId === Rsf1Pane.TopRight || paneId === Rsf1Pane.BottomRight;
    const scrollsY = paneId === Rsf1Pane.BottomLeft || paneId === Rsf1Pane.BottomRight;
    const offX = scrollsX ? scrollX : 0;
    const offY = scrollsY ? scrollY : 0;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;

    // 1.5x viewport prefetch margin so scrolling into images is seamless
    const padX = clip.w * 0.5;
    const padY = clip.h * 0.5;

    ctx.save();
    ctx.beginPath();
    ctx.rect(clip.x, clip.y, clip.w, clip.h);
    ctx.clip();

    for (let i = 0; i < drawings.length; i++) {
      const item = drawings[i]!;
      const isConn = item.kind === 'connector';
      if (
        item.hidden ||
        (isConn ? item.wPx <= 0.5 && item.hPx <= 0.5 : item.wPx <= 0.5 || item.hPx <= 0.5)
      ) {
        continue;
      }

      // Determine whether this drawing intersects this freeze quadrant (handles straddling anchors too!)
      const endRow =
        item.toRow ?? (item.yPx + item.hPx > metrics.frozenHeightPx ? metrics.frozenRows : item.fromRow);
      const endCol =
        item.toCol ?? (item.xPx + item.wPx > metrics.frozenWidthPx ? metrics.frozenCols : item.fromCol);
      const hitsTop = metrics.frozenRows > 0 && item.fromRow < metrics.frozenRows;
      const hitsBottom = endRow >= metrics.frozenRows;
      const hitsLeft = metrics.frozenCols > 0 && item.fromCol < metrics.frozenCols;
      const hitsRight = endCol >= metrics.frozenCols;
      const inPane =
        paneId === Rsf1Pane.TopLeft
          ? hitsTop && hitsLeft
          : paneId === Rsf1Pane.TopRight
            ? hitsTop && hitsRight
            : paneId === Rsf1Pane.BottomLeft
              ? hitsBottom && hitsLeft
              : hitsBottom && hitsRight;
      if (!inPane) continue;

      const dx = headerW + item.xPx - offX;
      const dy = headerH + item.yPx - offY;
      const dw = item.wPx;
      const dh = item.hPx;
      const pad = isConn ? 4 : 0;

      // Prefetch check (1.5x margin)
      const inPrefetch =
        dx + dw + pad >= clip.x - padX &&
        dx - pad <= clip.x + clip.w + padX &&
        dy + dh + pad >= clip.y - padY &&
        dy - pad <= clip.y + clip.h + padY;

      if (!inPrefetch) continue;

      if (item.kind === 'picture' && item.mediaId !== undefined) {
        const entry = this.touch(item.mediaId);
        if (!entry) {
          this.requestDecode(item.mediaId, item.mime ?? '');
        }
      }

      // Strict visible clip culling before issuing Canvas commands
      if (
        dx + dw + pad < clip.x ||
        dx - pad > clip.x + clip.w ||
        dy + dh + pad < clip.y ||
        dy - pad > clip.y + clip.h
      ) {
        continue;
      }

      ctx.save();
      const rot = item.rotDeg ?? 0;
      if (rot !== 0 || item.flipH || item.flipV) {
        ctx.translate(dx + dw / 2, dy + dh / 2);
        if (rot !== 0) ctx.rotate((rot * Math.PI) / 180);
        if (item.flipH || item.flipV) {
          ctx.scale(item.flipH ? -1 : 1, item.flipV ? -1 : 1);
        }
        ctx.translate(-dw / 2, -dh / 2);
        this.paintItemLocal(ctx, item, 0, 0, dw, dh, theme, uiFont, chartFallbackLabel);
      } else {
        this.paintItemLocal(ctx, item, dx, dy, dw, dh, theme, uiFont, chartFallbackLabel);
      }
      ctx.restore();
    }

    ctx.restore();
  }

  private paintItemLocal(
    ctx: CanvasRenderingContext2D,
    item: SheetDrawingItem,
    x: number,
    y: number,
    w: number,
    h: number,
    theme: ViewerTheme,
    uiFont: string,
    chartFallbackLabel: string,
  ): void {
    if (item.kind === 'picture') {
      const entry = item.mediaId !== undefined ? this.cache.get(item.mediaId) : undefined;
      if (entry && (entry.kind === 'bitmap' || entry.kind === 'image')) {
        const src = entry.bitmap ?? entry.image!;
        const natW = entry.width;
        const natH = entry.height;
        const crop = item.crop;
        if (crop && natW > 0 && natH > 0) {
          const l = Math.max(0, Math.min(0.95, crop.left));
          const t = Math.max(0, Math.min(0.95, crop.top));
          const r = Math.max(0, Math.min(0.95 - l, crop.right));
          const b = Math.max(0, Math.min(0.95 - t, crop.bottom));
          const sx = natW * l;
          const sy = natH * t;
          const sw = Math.max(1, natW * (1 - l - r));
          const sh = Math.max(1, natH * (1 - t - b));
          ctx.drawImage(src, sx, sy, sw, sh, x, y, w, h);
        } else {
          ctx.drawImage(src, x, y, w, h);
        }
        return;
      }
      if (entry?.kind === 'unsupported') {
        const badge = mimeToBadge(item.mime, item.label);
        this.paintPlaceholder(ctx, x, y, w, h, badge, theme, uiFont);
        return;
      }
      // Subtle frame while async decode completes (~2-5 ms)
      ctx.fillStyle = theme === 'dark' ? 'rgba(255,255,255,0.04)' : 'rgba(34,37,42,0.04)';
      ctx.fillRect(x, y, w, h);
      return;
    }

    if (item.kind === 'shape' && item.shape) {
      this.paintShape(
        ctx,
        item.shape,
        x,
        y,
        w,
        h,
        theme,
        uiFont,
        Boolean(item.flipH),
        Boolean(item.flipV),
      );
      return;
    }

    if (item.kind === 'connector') {
      const stroke = item.shape?.strokeCss ?? (theme === 'dark' ? '#C5BFB6' : '#4A4F56');
      ctx.strokeStyle = stroke;
      ctx.lineWidth = Math.max(1, item.shape?.strokeWidthPx ?? 1.5);
      ctx.lineCap = 'round';
      ctx.beginPath();
      ctx.moveTo(x, y);
      ctx.lineTo(x + w, y + h);
      ctx.stroke();
      return;
    }

    if (item.chart && this.charts) {
      const scale = typeof ctx.getTransform === 'function' ? Math.abs(ctx.getTransform().a) || 1 : 1;
      const picture = this.charts.show(this.sheetIndex, item.id, w, h, scale, theme === 'dark');
      if (picture) ctx.drawImage(picture, x, y, w, h);
      if (picture !== null) return;
    }

    const label = item.label && item.label.trim().length > 0 ? item.label : chartFallbackLabel;
    this.paintPlaceholder(ctx, x, y, w, h, label, theme, uiFont);
  }

  private paintShape(
    ctx: CanvasRenderingContext2D,
    shape: SheetDrawingShape,
    x: number,
    y: number,
    w: number,
    h: number,
    theme: ViewerTheme,
    uiFont: string,
    flipH: boolean,
    flipV: boolean,
  ): void {
    const r = x + w;
    const b = y + h;
    const mx = x + w / 2;
    const my = y + h / 2;
    const poly = (...v: number[]): void => {
      ctx.moveTo(v[0]!, v[1]!);
      for (let i = 2; i < v.length; i += 2) ctx.lineTo(v[i]!, v[i + 1]!);
      ctx.closePath();
    };
    const ah = Math.min(w * 0.42, h * 0.65);
    const av = Math.min(h * 0.42, w * 0.65);
    const sh = h * 0.25;
    const sw = w * 0.25;
    const sk = Math.min(w * 0.2, h * 0.35);
    const tp = Math.min(sw, h * 0.5);
    const g = (shape.prstGeom || 'rect').toLowerCase();
    ctx.beginPath();
    switch (g) {
      case 'ellipse':
      case 'oval':
        ctx.ellipse(mx, my, w / 2, h / 2, 0, 0, Math.PI * 2);
        break;
      case 'diamond':
        poly(mx, y, r, my, mx, b, x, my);
        break;
      case 'triangle':
        poly(mx, y, r, b, x, b);
        break;
      case 'rttriangle':
        poly(x, y, r, b, x, b);
        break;
      case 'parallelogram':
        poly(x + sk, y, r, y, r - sk, b, x, b);
        break;
      case 'trapezoid':
        poly(x + sk, y, r - sk, y, r, b, x, b);
        break;
      case 'pentagon':
      case 'homeplate':
        poly(x, y, r - tp, y, r, my, r - tp, b, x, b);
        break;
      case 'chevron':
        poly(x, y, r - tp, y, r, my, r - tp, b, x, b, x + tp, my);
        break;
      case 'hexagon':
        poly(x + sw, y, r - sw, y, r, my, r - sw, b, x + sw, b, x, my);
        break;
      case 'roundrect': {
        const rad = Math.min(Math.min(w, h) * 0.16, 18);
        ctx.moveTo(x + rad, y);
        ctx.arcTo(r, y, r, b, rad);
        ctx.arcTo(r, b, x, b, rad);
        ctx.arcTo(x, b, x, y, rad);
        ctx.arcTo(x, y, r, y, rad);
        ctx.closePath();
        break;
      }
      case 'rightarrow':
        poly(x, y + sh, r - ah, y + sh, r - ah, y, r, my, r - ah, b, r - ah, b - sh, x, b - sh);
        break;
      case 'leftarrow':
        poly(x, my, x + ah, y, x + ah, y + sh, r, y + sh, r, b - sh, x + ah, b - sh, x + ah, b);
        break;
      case 'uparrow':
        poly(mx, y, r, y + av, r - sw, y + av, r - sw, b, x + sw, b, x + sw, y + av, x, y + av);
        break;
      case 'downarrow':
        poly(x + sw, y, r - sw, y, r - sw, b - av, r, b - av, mx, b, x, b - av, x + sw, b - av);
        break;
      case 'leftrightarrow': {
        const a = Math.min(w * 0.3, h * 0.55);
        poly(x, my, x + a, y, x + a, y + sh, r - a, y + sh, r - a, y, r, my, r - a, b, r - a, b - sh, x + a, b - sh, x + a, b);
        break;
      }
      case 'updownarrow': {
        const a = Math.min(h * 0.3, w * 0.55);
        poly(mx, y, r, y + a, r - sw, y + a, r - sw, b - a, r, b - a, mx, b, x, b - a, x + sw, b - a, x + sw, y + a, x, y + a);
        break;
      }
      default:
        ctx.rect(x, y, w, h);
        break;
    }

    if (shape.fillCss) {
      ctx.fillStyle = shape.fillCss;
      ctx.fill();
    }
    if (shape.strokeCss) {
      ctx.strokeStyle = shape.strokeCss;
      ctx.lineWidth = Math.max(1, shape.strokeWidthPx ?? 1);
      ctx.stroke();
    }

    if (shape.text && shape.text.trim().length > 0 && w > 8 && h > 8) {
      ctx.save();
      // Keep shape/textbox text upright even when shape geometry is flipped
      if (flipH || flipV) {
        ctx.translate(x + w / 2, y + h / 2);
        ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
        ctx.translate(-(x + w / 2), -(y + h / 2));
      }
      const sizePx = Math.max(9, Math.round((shape.fontSizePt ?? 10) * (12 / 11)));
      const weight = shape.bold ? '600' : '400';
      ctx.font = `${weight} ${sizePx}px ${uiFont}`;
      ctx.fillStyle = shape.fontCss ?? (theme === 'dark' ? '#EDE9E4' : '#22252A');
      ctx.textBaseline = 'middle';
      ctx.textAlign = shape.hAlign ?? 'left';
      const pad = 6;
      const maxW = Math.max(4, w - pad * 2);
      const lines = wrapShapeLines(ctx, shape.text, maxW);
      const lh = sizePx * 1.35;
      const totalH = lines.length * lh;
      let startY = y + pad + lh / 2;
      if (shape.vAlign === 'middle') startY = y + (h - totalH) / 2 + lh / 2;
      else if (shape.vAlign === 'bottom') startY = y + h - pad - totalH + lh / 2;
      const tx =
        shape.hAlign === 'center' ? x + w / 2 : shape.hAlign === 'right' ? x + w - pad : x + pad;
      ctx.beginPath();
      ctx.rect(x + 2, y + 2, Math.max(0, w - 4), Math.max(0, h - 4));
      ctx.clip();
      for (let i = 0; i < lines.length; i++) {
        ctx.fillText(lines[i]!, tx, startY + i * lh);
      }
      ctx.restore();
    }
  }

  private paintPlaceholder(
    ctx: CanvasRenderingContext2D,
    x: number,
    y: number,
    w: number,
    h: number,
    label: string,
    theme: ViewerTheme,
    uiFont: string,
  ): void {
    ctx.fillStyle = theme === 'dark' ? 'rgba(110,176,248,0.10)' : 'rgba(66,149,245,0.08)';
    ctx.fillRect(x, y, w, h);
    ctx.strokeStyle = theme === 'dark' ? '#6E6961' : '#A3A7AD';
    ctx.lineWidth = 1;
    ctx.setLineDash([4, 3]);
    ctx.strokeRect(x + 0.5, y + 0.5, Math.max(0, w - 1), Math.max(0, h - 1));
    ctx.setLineDash([]);

    if (w >= 28 && h >= 18) {
      ctx.font = `600 11px ${uiFont}`;
      ctx.fillStyle = theme === 'dark' ? '#C5BFB6' : '#4A4F56';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(label, x + w / 2, y + h / 2, Math.max(10, w - 8));
    }
  }
}

function mimeToBadge(mime: string | undefined, label: string | null | undefined): string {
  const m = (mime ?? '').toLowerCase();
  if (m.includes('emf')) return label ? `EMF · ${label}` : 'EMF';
  if (m.includes('wmf')) return label ? `WMF · ${label}` : 'WMF';
  return label && label.trim() ? label : 'IMG';
}

function wrapShapeLines(ctx: CanvasRenderingContext2D, text: string, maxW: number): string[] {
  const out: string[] = [];
  for (const para of text.split(/\r?\n/)) {
    if (!para) {
      out.push('');
      continue;
    }
    const words = para.split(/(\s+)/);
    let line = '';
    for (const word of words) {
      const next = line + word;
      if (line && ctx.measureText(next).width > maxW) {
        out.push(line.trimEnd());
        line = word.trimStart();
      } else {
        line = next;
      }
    }
    if (line) out.push(line);
  }
  return out.length > 0 ? out : [''];
}
