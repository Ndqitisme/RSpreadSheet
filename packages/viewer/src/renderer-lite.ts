/**
 * `@rspreadsheet/viewer` — Ultra-slim 4-Viewport HiDPI Canvas Renderer for `ViewerEngine`.
 * Paints RSF1 frames + viewport-bounded drawings + crisp row/col headers + frozen shadows + scrollbars.
 * Licensed under MIT OR Apache-2.0.
 */

import type { SheetDrawingItem, SheetMetrics, ViewerTheme } from './types.js';
import {
  Rsf1BorderStyle,
  Rsf1LiteView,
  Rsf1Overlay,
  Rsf1Pane,
  type Rsf1BorderScratch,
  type Rsf1CellScratch,
  type Rsf1OverlayItem,
} from './rsf1-lite.js';
import type { ViewerDrawingLayer } from './drawings-lite.js';

export const SCROLLBAR_GUTTER_PX = 14;
export const SCROLLBAR_TRACK_END_PAD_PX = 2;
export const SCROLLBAR_THUMB_IDLE_PX = 8;
export const SCROLLBAR_THUMB_ACTIVE_PX = 10;
export const SCROLLBAR_MIN_THUMB_V_PX = 40;
export const SCROLLBAR_MIN_THUMB_H_PX = 48;
export const SCROLLBAR_PAGE_STEP_RATIO = 0.9;
export const SCROLLBAR_REPEAT_DELAY_MS = 350;
export const SCROLLBAR_REPEAT_INTERVAL_MS = 60;

export type ViewerScrollAxis = 'x' | 'y';

export interface ViewerScrollbarAxisLayout {
  readonly axis: ViewerScrollAxis;
  readonly gutterX: number;
  readonly gutterY: number;
  readonly gutterW: number;
  readonly gutterH: number;
  readonly trackStart: number;
  readonly trackLen: number;
  readonly visibleContentPx: number;
  readonly scrollableContentPx: number;
  readonly maxScrollPx: number;
  readonly hasThumb: boolean;
  readonly thumbStart: number;
  readonly thumbLen: number;
  readonly thumbX: number;
  readonly thumbY: number;
  readonly thumbW: number;
  readonly thumbH: number;
  readonly thumbRadius: number;
}

export interface ViewerScrollbarLayout {
  readonly cssW: number;
  readonly cssH: number;
  readonly zoom: number;
  readonly gutterCss: number;
  readonly headerWCss: number;
  readonly headerHCss: number;
  readonly gridVwCss: number;
  readonly gridVhCss: number;
  readonly gridLogicalW: number;
  readonly gridLogicalH: number;
  readonly vertical: ViewerScrollbarAxisLayout;
  readonly horizontal: ViewerScrollbarAxisLayout;
}

export type ViewerScrollbarHit =
  | {
      readonly zone: 'thumb';
      readonly axis: ViewerScrollAxis;
      readonly grabOffsetCss: number;
      readonly axisLayout: ViewerScrollbarAxisLayout;
    }
  | {
      readonly zone: 'track';
      readonly axis: ViewerScrollAxis;
      readonly direction: -1 | 1;
      readonly pointerPosCss: number;
      readonly axisLayout: ViewerScrollbarAxisLayout;
    }
  | { readonly zone: 'track-disabled'; readonly axis: ViewerScrollAxis }
  | { readonly zone: 'corner' | 'header-cap'; readonly axis: null };

export function computeViewerScrollbarLayout(
  cssW: number,
  cssH: number,
  zoom: number,
  scrollX: number,
  scrollY: number,
  metrics: SheetMetrics,
  hoverAxis: ViewerScrollAxis | null = null,
  activeAxis: ViewerScrollAxis | null = null,
): ViewerScrollbarLayout {
  const z = Number.isFinite(zoom) && zoom > 0 ? zoom : 1;
  const vwCss = Math.max(1, cssW);
  const vhCss = Math.max(1, cssH);
  const gutterCss = SCROLLBAR_GUTTER_PX;
  const gridVwCss = Math.max(1, vwCss - gutterCss);
  const gridVhCss = Math.max(1, vhCss - gutterCss);
  const gridLogicalW = gridVwCss / z;
  const gridLogicalH = gridVhCss / z;

  const hw = metrics.rowHeaderWidthPx;
  const hh = metrics.colHeaderHeightPx;
  const headerWCss = hw * z;
  const headerHCss = hh * z;
  const frozenX = Math.max(hw, hw + metrics.frozenWidthPx);
  const frozenY = Math.max(hh, hh + metrics.frozenHeightPx);

  const visibleH = Math.max(1, gridLogicalH - frozenY);
  const scrollableH = Math.max(0, metrics.totalHeight - metrics.frozenHeightPx);
  const maxScrollY = Math.max(0, scrollableH - visibleH);
  const vGutterX = Math.max(0, vwCss - gutterCss);
  const vGutterY = headerHCss;
  const vGutterH = Math.max(0, gridVhCss - headerHCss);
  const vPad = vGutterH > SCROLLBAR_TRACK_END_PAD_PX * 2 ? SCROLLBAR_TRACK_END_PAD_PX : 0;
  const vTrackStart = vGutterY + vPad;
  const vTrackLen = Math.max(0, vGutterH - vPad * 2);
  const vThick =
    activeAxis === 'y' || hoverAxis === 'y' ? SCROLLBAR_THUMB_ACTIVE_PX : SCROLLBAR_THUMB_IDLE_PX;
  const vInset = (gutterCss - vThick) / 2;
  const hasV = maxScrollY > 0 && vTrackLen > 0;
  const vThumbLen = hasV
    ? Math.max(
        Math.min(vTrackLen, SCROLLBAR_MIN_THUMB_V_PX),
        Math.min(vTrackLen, (visibleH / Math.max(1, scrollableH)) * vTrackLen),
      )
    : 0;
  const vRatio = hasV ? Math.min(1, Math.max(0, scrollY / maxScrollY)) : 0;
  const vThumbStart = vTrackStart + vRatio * Math.max(0, vTrackLen - vThumbLen);

  const visibleW = Math.max(1, gridLogicalW - frozenX);
  const scrollableW = Math.max(0, metrics.totalWidth - metrics.frozenWidthPx);
  const maxScrollX = Math.max(0, scrollableW - visibleW);
  const hGutterX = headerWCss;
  const hGutterY = Math.max(0, vhCss - gutterCss);
  const hGutterW = Math.max(0, gridVwCss - headerWCss);
  const hPad = hGutterW > SCROLLBAR_TRACK_END_PAD_PX * 2 ? SCROLLBAR_TRACK_END_PAD_PX : 0;
  const hTrackStart = hGutterX + hPad;
  const hTrackLen = Math.max(0, hGutterW - hPad * 2);
  const hThick =
    activeAxis === 'x' || hoverAxis === 'x' ? SCROLLBAR_THUMB_ACTIVE_PX : SCROLLBAR_THUMB_IDLE_PX;
  const hInset = (gutterCss - hThick) / 2;
  const hasH = maxScrollX > 0 && hTrackLen > 0;
  const hThumbLen = hasH
    ? Math.max(
        Math.min(hTrackLen, SCROLLBAR_MIN_THUMB_H_PX),
        Math.min(hTrackLen, (visibleW / Math.max(1, scrollableW)) * hTrackLen),
      )
    : 0;
  const hRatio = hasH ? Math.min(1, Math.max(0, scrollX / maxScrollX)) : 0;
  const hThumbStart = hTrackStart + hRatio * Math.max(0, hTrackLen - hThumbLen);

  return {
    cssW: vwCss,
    cssH: vhCss,
    zoom: z,
    gutterCss,
    headerWCss,
    headerHCss,
    gridVwCss,
    gridVhCss,
    gridLogicalW,
    gridLogicalH,
    vertical: {
      axis: 'y',
      gutterX: vGutterX,
      gutterY: vGutterY,
      gutterW: gutterCss,
      gutterH: vGutterH,
      trackStart: vTrackStart,
      trackLen: vTrackLen,
      visibleContentPx: visibleH,
      scrollableContentPx: scrollableH,
      maxScrollPx: maxScrollY,
      hasThumb: hasV,
      thumbStart: vThumbStart,
      thumbLen: vThumbLen,
      thumbX: vGutterX + vInset,
      thumbY: vThumbStart,
      thumbW: vThick,
      thumbH: vThumbLen,
      thumbRadius: vThick / 2,
    },
    horizontal: {
      axis: 'x',
      gutterX: hGutterX,
      gutterY: hGutterY,
      gutterW: hGutterW,
      gutterH: gutterCss,
      trackStart: hTrackStart,
      trackLen: hTrackLen,
      visibleContentPx: visibleW,
      scrollableContentPx: scrollableW,
      maxScrollPx: maxScrollX,
      hasThumb: hasH,
      thumbStart: hThumbStart,
      thumbLen: hThumbLen,
      thumbX: hThumbStart,
      thumbY: hGutterY + hInset,
      thumbW: hThumbLen,
      thumbH: hThick,
      thumbRadius: hThick / 2,
    },
  };
}

export function hitTestViewerScrollbar(
  sb: ViewerScrollbarLayout,
  xCss: number,
  yCss: number,
): ViewerScrollbarHit | null {
  const inRight = xCss >= sb.gridVwCss;
  const inBottom = yCss >= sb.gridVhCss;
  if (!inRight && !inBottom) return null;
  if (inRight && inBottom) return { zone: 'corner', axis: null };
  if (inRight) {
    if (yCss < sb.headerHCss) return { zone: 'header-cap', axis: null };
    const v = sb.vertical;
    if (!v.hasThumb) return { zone: 'track-disabled', axis: 'y' };
    if (yCss >= v.thumbStart && yCss <= v.thumbStart + v.thumbLen) {
      return { zone: 'thumb', axis: 'y', grabOffsetCss: yCss - v.thumbStart, axisLayout: v };
    }
    return {
      zone: 'track',
      axis: 'y',
      direction: yCss < v.thumbStart ? -1 : 1,
      pointerPosCss: yCss,
      axisLayout: v,
    };
  }
  if (xCss < sb.headerWCss) return { zone: 'header-cap', axis: null };
  const h = sb.horizontal;
  if (!h.hasThumb) return { zone: 'track-disabled', axis: 'x' };
  if (xCss >= h.thumbStart && xCss <= h.thumbStart + h.thumbLen) {
    return { zone: 'thumb', axis: 'x', grabOffsetCss: xCss - h.thumbStart, axisLayout: h };
  }
  return {
    zone: 'track',
    axis: 'x',
    direction: xCss < h.thumbStart ? -1 : 1,
    pointerPosCss: xCss,
    axisLayout: h,
  };
}

export interface ViewerPalette {
  readonly cellBg: string;
  readonly headerBg: string;
  readonly cellText: string;
  readonly headerText: string;
  readonly labelText: string;
  readonly gridLine: string;
  readonly headBorder: string;
  readonly borderStrong: string;
  readonly accent: string;
  readonly accentStrong: string;
  readonly accentText: string;
  readonly selectedHeaderBg: string;
  readonly selectionFill: string;
  readonly findWash: string;
  readonly findActiveWash: string;
  readonly findBorder: string;
  readonly warning: string;
  readonly frozenShadow: string;
  readonly scrollTrack: string;
  readonly scrollTrackBorder: string;
  readonly scrollThumb: string;
  readonly scrollThumbHover: string;
  readonly scrollThumbActive: string;
  readonly leadTriangle: string;
  readonly defaultBgArgb: number;
}

export const LIGHT_PALETTE: ViewerPalette = {
  cellBg: '#FFFFFF',
  headerBg: '#F4F7F9',
  cellText: '#1A2026',
  headerText: '#3E4751',
  labelText: '#313941',
  gridLine: '#DCE0E4',
  headBorder: '#C9D0D6',
  borderStrong: '#B2BCC4',
  accent: '#107EB7',
  accentStrong: '#026392',
  accentText: '#005D8C',
  selectedHeaderBg: '#CFEAFA',
  selectionFill: 'rgba(16, 126, 183, 0.10)',
  findWash: 'rgba(232, 164, 40, 0.22)',
  findActiveWash: 'rgba(232, 164, 40, 0.42)',
  findBorder: '#B7791F',
  warning: '#84550F',
  frozenShadow: 'rgba(26, 32, 38, 0.14)',
  scrollTrack: '#F7F9FA',
  scrollTrackBorder: '#E1E5E9',
  scrollThumb: '#BAC2C8',
  scrollThumbHover: '#929DA6',
  scrollThumbActive: '#737F88',
  leadTriangle: '#B2BCC4',
  defaultBgArgb: 0xffffffff,
};

export const DARK_PALETTE: ViewerPalette = {
  cellBg: '#1A1F23',
  headerBg: '#22282D',
  cellText: '#EEF0F3',
  headerText: '#BCC3CB',
  labelText: '#D1D7DC',
  gridLine: '#2D3339',
  headBorder: '#373E45',
  borderStrong: '#454E58',
  accent: '#44A2D9',
  accentStrong: '#0C6797',
  accentText: '#7EC8F2',
  selectedHeaderBg: '#1C3A4E',
  selectionFill: 'rgba(68, 162, 217, 0.17)',
  findWash: 'rgba(243, 209, 115, 0.24)',
  findActiveWash: 'rgba(243, 209, 115, 0.44)',
  findBorder: '#F3D173',
  warning: '#E4BB5F',
  frozenShadow: 'rgba(0, 0, 0, 0.44)',
  scrollTrack: '#161A1F',
  scrollTrackBorder: '#2C3238',
  scrollThumb: '#535C65',
  scrollThumbHover: '#77828C',
  scrollThumbActive: '#A9B2BB',
  leadTriangle: '#454E58',
  defaultBgArgb: 0xff1a1f23,
};

import {
  CJK_FONT_STACK as CJK_FONT,
  UI_FONT_STACK as UI_FONT,
  crispLine as crisp,
  normalizeDisplayFontFamily as normalizeViewerFontFamily,
  snapTextCoord as snapText,
} from '@rspreadsheet/theme';
const CJK_RE =
  /[\u2E80-\u2EFF\u3000-\u303F\u3040-\u30FF\u3100-\u312F\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF]/;
const PX_PER_PT = 4 / 3;
const DEFAULT_FONT_SIZE_PX = 13.5;

function resolveViewerFontSizePx(ptTimes100: number): number {
  const pt = ptTimes100 / 100;
  if (!Number.isFinite(pt) || pt <= 0) return DEFAULT_FONT_SIZE_PX;
  if (pt >= 9.5 && pt <= 10.3) return 13.5;
  if (pt > 10.3 && pt <= 11.3) return 14;
  return Math.max(11, Math.round(pt * PX_PER_PT * 2) / 2);
}

const rgbaCache = new Map<number, string>();
function argbToCss(argb: number): string {
  const u = argb >>> 0;
  let hit = rgbaCache.get(u);
  if (hit) return hit;
  const a = (u >>> 24) & 0xff;
  const r = (u >>> 16) & 0xff;
  const g = (u >>> 8) & 0xff;
  const b = u & 0xff;
  hit = a === 255 ? `rgb(${r},${g},${b})` : `rgba(${r},${g},${b},${(a / 255).toFixed(3)})`;
  if (rgbaCache.size > 512) rgbaCache.clear();
  rgbaCache.set(u, hit);
  return hit;
}

const colLettersCache: string[] = [];
function colToLetters(col: number): string {
  if (col < 16384 && colLettersCache[col]) return colLettersCache[col]!;
  let n = col + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.trunc((n - 1) / 26);
  }
  if (col < 16384) colLettersCache[col] = s;
  return s;
}

export interface ViewerSelectionRect {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

export interface PaintFrameParams {
  readonly ctx: CanvasRenderingContext2D;
  readonly canvasW: number;
  readonly canvasH: number;
  readonly cssW?: number;
  readonly cssH?: number;
  readonly dpr?: number;
  readonly zoom?: number;
  readonly logicalW: number;
  readonly logicalH: number;
  readonly gridLogicalW?: number;
  readonly gridLogicalH?: number;
  readonly effScale: number;
  readonly frame: Rsf1LiteView;
  readonly metrics: SheetMetrics;
  readonly axisLayout: Float64Array;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly theme: ViewerTheme;
  readonly selection: ViewerSelectionRect | null;
  readonly drawings: readonly SheetDrawingItem[];
  readonly drawingLayer: ViewerDrawingLayer;
  readonly chartFallbackLabel: string;
  readonly hoverScrollAxis?: ViewerScrollAxis | null;
  readonly activeScrollAxis?: ViewerScrollAxis | null;
}

const cellScratch: Rsf1CellScratch = {
  xPx: 0,
  yPx: 0,
  wPx: 0,
  hPx: 0,
  bgArgb: 0,
  fgArgb: 0,
  strOffset: 0,
  strByteLen: 0,
  styleFlags: 0,
};

const borderScratch: Rsf1BorderScratch = {
  x1Px: 0,
  y1Px: 0,
  x2Px: 0,
  y2Px: 0,
  colorArgb: 0,
  lineStyle: 0,
  pane: 0,
  widthPx: 1,
};

const PANE_ORDER = [Rsf1Pane.TopLeft, Rsf1Pane.TopRight, Rsf1Pane.BottomLeft, Rsf1Pane.BottomRight];

export function paintViewerFrame(params: PaintFrameParams): void {
  const {
    ctx,
    canvasW,
    canvasH,
    logicalW,
    logicalH,
    effScale,
    frame,
    metrics,
    axisLayout,
    scrollX,
    scrollY,
    theme,
    selection,
    drawings,
    drawingLayer,
    chartFallbackLabel,
  } = params;

  const zoom = params.zoom ?? 1;
  const dpr = params.dpr ?? effScale / zoom;
  const cssW = params.cssW ?? logicalW * zoom;
  const cssH = params.cssH ?? logicalH * zoom;
  const gridLogicalW = params.gridLogicalW ?? Math.max(1, (cssW - SCROLLBAR_GUTTER_PX) / zoom);
  const gridLogicalH = params.gridLogicalH ?? Math.max(1, (cssH - SCROLLBAR_GUTTER_PX) / zoom);

  const pal = theme === 'dark' ? DARK_PALETTE : LIGHT_PALETTE;
  const headerW = metrics.rowHeaderWidthPx;
  const headerH = metrics.colHeaderHeightPx;
  const frozenX = Math.max(headerW, frame.header.frozenXPx);
  const frozenY = Math.max(headerH, frame.header.frozenYPx);
  const hairline = 1 / effScale;

  // 1. Clear full backing store at identity transform (eliminates HiDPI 1.25x seam & keeps opaque ClearType surface)
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.fillStyle = pal.cellBg;
  ctx.fillRect(0, 0, canvasW, canvasH);
  ctx.setTransform(effScale, 0, 0, effScale, 0, 0);

  // 2. Partition RSF1 overlays once
  const paneSlices: Array<{ pane: number; start: number; count: number }> = [];
  const cellFonts = new Map<number, { sizePx: number; family: string }>();
  const contentOvs = new Map<number, Rsf1OverlayItem[]>();
  const topOvs = new Map<number, Rsf1OverlayItem[]>();
  const textRooms = new Map<number, Rsf1OverlayItem>();

  for (let i = 0; i < frame.header.overlayCount; i++) {
    const ov = frame.readOverlay(i);
    if (ov.kind === Rsf1Overlay.PaneSlice) {
      paneSlices.push({ pane: ov.pane, start: ov.colorArgb, count: ov.strOffset });
    } else if (ov.kind === Rsf1Overlay.CellFont) {
      cellFonts.set(ov.aux, {
        sizePx: resolveViewerFontSizePx(ov.colorArgb),
        family: ov.label.replace(/["\\]/g, ''),
      });
    } else if (ov.kind === Rsf1Overlay.TextRoom) {
      textRooms.set(ov.aux, ov);
    } else if (ov.kind === Rsf1Overlay.CellCoordTag) {
      // unused in viewer
    } else if (
      ov.kind === Rsf1Overlay.DataBar ||
      ov.kind === Rsf1Overlay.CellIcon ||
      ov.kind === Rsf1Overlay.Checkbox ||
      ov.kind === Rsf1Overlay.FilterButton
    ) {
      let arr = contentOvs.get(ov.pane);
      if (!arr) {
        arr = [];
        contentOvs.set(ov.pane, arr);
      }
      arr.push(ov);
    } else {
      let arr = topOvs.get(ov.pane);
      if (!arr) {
        arr = [];
        topOvs.set(ov.pane, arr);
      }
      arr.push(ov);
    }
  }
  if (paneSlices.length === 0 && frame.header.cellCount > 0) {
    paneSlices.push({ pane: Rsf1Pane.BottomRight, start: 0, count: frame.header.cellCount });
  }

  const paneClips: Record<number, { x: number; y: number; w: number; h: number }> = {
    [Rsf1Pane.TopLeft]: {
      x: headerW,
      y: headerH,
      w: Math.max(0, Math.min(gridLogicalW, frozenX) - headerW),
      h: Math.max(0, Math.min(gridLogicalH, frozenY) - headerH),
    },
    [Rsf1Pane.TopRight]: {
      x: frozenX,
      y: headerH,
      w: Math.max(0, gridLogicalW - frozenX),
      h: Math.max(0, Math.min(gridLogicalH, frozenY) - headerH),
    },
    [Rsf1Pane.BottomLeft]: {
      x: headerW,
      y: frozenY,
      w: Math.max(0, Math.min(gridLogicalW, frozenX) - headerW),
      h: Math.max(0, gridLogicalH - frozenY),
    },
    [Rsf1Pane.BottomRight]: {
      x: frozenX,
      y: frozenY,
      w: Math.max(0, gridLogicalW - frozenX),
      h: Math.max(0, gridLogicalH - frozenY),
    },
  };

  // Partition custom borders by pane when multiple panes exist
  let bordersByPane: Map<number, number[]> | null = null;
  if (frame.header.borderCount > 0 && paneSlices.length > 1) {
    bordersByPane = new Map();
    for (let i = 0; i < frame.header.borderCount; i++) {
      const b = frame.readBorder(i, borderScratch);
      if (b.lineStyle === Rsf1BorderStyle.None) continue;
      let list = bordersByPane.get(b.pane);
      if (!list) {
        list = [];
        bordersByPane.set(b.pane, list);
      }
      list.push(i);
    }
  }

  const hideGridlines = frame.header.hideGridlines || !metrics.showGridlines;

  // 3. Paint each pane: Base fills -> DataBars/Icons -> Selection/Find washes -> Gridlines -> Borders -> Text -> Widgets -> Drawings -> Top Overlays
  const paintedPanes = new Set<number>();
  for (const slice of paneSlices) {
    const clip = paneClips[slice.pane];
    if (!clip || clip.w <= 0 || clip.h <= 0) continue;
    paintedPanes.add(slice.pane);

    const cOvs = contentOvs.get(slice.pane) ?? [];
    const tOvs = topOvs.get(slice.pane) ?? [];

    ctx.save();
    ctx.beginPath();
    ctx.rect(clip.x, clip.y, clip.w, clip.h);
    ctx.clip();

    // Pass A: Cell background fills
    let lastFill = '';
    const end = slice.start + slice.count;
    for (let i = slice.start; i < end; i++) {
      const c = frame.readCell(i, cellScratch);
      const bg = c.bgArgb >>> 0;
      if (bg !== pal.defaultBgArgb && (bg >>> 24) !== 0) {
        const css = argbToCss(bg);
        if (css !== lastFill) {
          ctx.fillStyle = css;
          lastFill = css;
        }
        ctx.fillRect(c.xPx, c.yPx, c.wPx, c.hPx);
      }
    }

    // Pass A2: DataBar & CellIcon
    for (const ov of cOvs) {
      if (ov.kind === Rsf1Overlay.DataBar && ov.wPx > 0 && ov.hPx > 0) {
        const a = (ov.colorArgb >>> 24) & 0xff;
        const r = (ov.colorArgb >>> 16) & 0xff;
        const g = (ov.colorArgb >>> 8) & 0xff;
        const b = ov.colorArgb & 0xff;
        ctx.fillStyle = `rgba(${r},${g},${b},${a >= 255 ? 0.32 : (a / 255).toFixed(3)})`;
        ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
      } else if (ov.kind === Rsf1Overlay.CellIcon) {
        paintSimpleRuleIcon(ctx, ov);
      }
    }

    // Pass B: FindMatch & Selection washes under content
    for (const ov of tOvs) {
      if (ov.kind === Rsf1Overlay.FindMatch) {
        ctx.fillStyle = (ov.flags & 1) !== 0 ? pal.findActiveWash : pal.findWash;
        ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
      } else if (ov.kind === Rsf1Overlay.Selection && (ov.flags & 2) === 0) {
        ctx.fillStyle = pal.selectionFill;
        ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
      }
    }

    const spills = new Map<number, ViewerTextSpill>();
    for (const [i, room] of textRooms) {
      if (i < slice.start || i >= end) continue;
      const c = frame.readCell(i, cellScratch);
      const text = frame.decodeString(c.strOffset, c.strByteLen);
      const spill = measureTextSpill(ctx, c, text, cellFonts.get(i), room);
      if (spill) spills.set(i, spill);
    }
    const spillList = [...spills.values()];

    // Pass C: Coalesced crisp hairline gridlines
    if (!hideGridlines && slice.count > 0) {
      ctx.strokeStyle = pal.gridLine;
      ctx.lineWidth = hairline;
      ctx.setLineDash([]);
      ctx.beginPath();
      for (let i = slice.start; i < end; i++) {
        const c = frame.readCell(i, cellScratch);
        if (c.wPx <= 0 || c.hPx <= 0) continue;
        const rx = crisp(c.xPx + c.wPx, effScale);
        const by = crisp(c.yPx + c.hPx, effScale);
        ctx.moveTo(c.xPx, by);
        ctx.lineTo(c.xPx + c.wPx, by);
        // Text running over a cell boundary hides the line there, like Excel.
        const right = c.xPx + c.wPx;
        if (spillList.some((s) => s.yPx === c.yPx && s.x1 < right - 1 && s.x2 > right + 1)) continue;
        ctx.moveTo(rx, c.yPx);
        ctx.lineTo(rx, c.yPx + c.hPx);
      }
      ctx.stroke();
    }

    // Pass D: Custom cell borders
    if (frame.header.borderCount > 0) {
      const indices = bordersByPane ? bordersByPane.get(slice.pane) : undefined;
      if (!bordersByPane || (indices && indices.length > 0)) {
        paintBorders(ctx, frame, slice.pane, indices, effScale);
      }
    }

    // Pass E: Cell text + comment dots
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'left';
    let lastFont = '';
    lastFill = '';
    for (let i = slice.start; i < end; i++) {
      const c = frame.readCell(i, cellScratch);
      const flags = c.styleFlags;
      if ((flags & (1 << 11)) !== 0) {
        ctx.fillStyle = pal.warning;
        lastFill = pal.warning;
        ctx.beginPath();
        ctx.moveTo(c.xPx + c.wPx - 6, c.yPx);
        ctx.lineTo(c.xPx + c.wPx, c.yPx);
        ctx.lineTo(c.xPx + c.wPx, c.yPx + 6);
        ctx.closePath();
        ctx.fill();
      }
      if (c.strByteLen === 0) continue;
      const text = frame.decodeString(c.strOffset, c.strByteLen);
      if (!text) continue;
      const state = paintCellText(
        ctx,
        c,
        text,
        cellFonts.get(i),
        spills.get(i),
        lastFont,
        lastFill,
        effScale,
      );
      lastFont = state.lastFont;
      lastFill = state.lastFill;
    }

    // Pass F: Checkboxes & filter badges
    for (const ov of cOvs) {
      if (ov.kind === Rsf1Overlay.Checkbox) {
        const checked = (ov.flags & 1) !== 0;
        const bx = Math.round(ov.xPx + (ov.wPx - 14) / 2);
        const by = Math.round(ov.yPx + (ov.hPx - 14) / 2);
        ctx.fillStyle = checked ? pal.accentStrong : pal.cellBg;
        ctx.fillRect(bx, by, 14, 14);
        ctx.strokeStyle = checked ? pal.accentStrong : pal.borderStrong;
        ctx.lineWidth = 1;
        ctx.strokeRect(crisp(bx, effScale), crisp(by, effScale), 13, 13);
        if (checked) {
          ctx.strokeStyle = '#FFFFFF';
          ctx.lineWidth = 1.6;
          ctx.beginPath();
          ctx.moveTo(bx + 3, by + 7);
          ctx.lineTo(bx + 6, by + 10);
          ctx.lineTo(bx + 11, by + 4);
          ctx.stroke();
        }
      } else if (ov.kind === Rsf1Overlay.FilterButton) {
        const active = (ov.flags & 1) !== 0;
        ctx.fillStyle = active ? pal.selectedHeaderBg : pal.headerBg;
        ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
        ctx.strokeStyle = active ? pal.accent : pal.borderStrong;
        ctx.lineWidth = hairline;
        ctx.strokeRect(crisp(ov.xPx, effScale), crisp(ov.yPx, effScale), ov.wPx - 1, ov.hPx - 1);
        ctx.fillStyle = active ? pal.accentText : pal.labelText;
        const mx = ov.xPx + ov.wPx / 2;
        const my = ov.yPx + ov.hPx / 2;
        ctx.beginPath();
        ctx.moveTo(mx - 3.5, my - 1.5);
        ctx.lineTo(mx + 3.5, my - 1.5);
        ctx.lineTo(mx, my + 2.5);
        ctx.closePath();
        ctx.fill();
      }
    }

    ctx.restore();

    // Pass F2: Drawings Layer (clipped per pane, AFTER cell text, BEFORE selection overlays!)
    if (drawings.length > 0) {
      drawingLayer.paintPane(
        ctx,
        drawings,
        slice.pane,
        clip,
        metrics,
        scrollX,
        scrollY,
        theme,
        UI_FONT,
        chartFallbackLabel,
      );
    }

    // Pass G: Top overlays (Selection border, ActiveCell 2px inner ring, Find current border)
    if (tOvs.length > 0) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(clip.x, clip.y, clip.w, clip.h);
      ctx.clip();
      paintTopOverlays(ctx, tOvs, pal, effScale, hairline);
      ctx.restore();
    }
  }

  // Paint drawings/overlays on panes with 0 cells (e.g. image-only top area!)
  for (const paneId of PANE_ORDER) {
    if (paintedPanes.has(paneId)) continue;
    const clip = paneClips[paneId];
    if (!clip || clip.w <= 0 || clip.h <= 0) continue;
    if (drawings.length > 0) {
      drawingLayer.paintPane(
        ctx,
        drawings,
        paneId,
        clip,
        metrics,
        scrollX,
        scrollY,
        theme,
        UI_FONT,
        chartFallbackLabel,
      );
    }
    const tOvs = topOvs.get(paneId);
    if (tOvs && tOvs.length > 0) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(clip.x, clip.y, clip.w, clip.h);
      ctx.clip();
      paintTopOverlays(ctx, tOvs, pal, effScale, hairline);
      ctx.restore();
    }
  }

  // 4. Frozen Edge Shadows (clipped to usable grid excluding 14px docked scrollbars)
  if (frame.header.showFrozenRowShadow && frozenY > headerH) {
    const grad = ctx.createLinearGradient(0, frozenY, 0, frozenY + 6);
    grad.addColorStop(0, pal.frozenShadow);
    grad.addColorStop(1, 'rgba(0,0,0,0)');
    ctx.fillStyle = grad;
    ctx.fillRect(headerW, frozenY, Math.max(0, gridLogicalW - headerW), 6);
  }
  if (frame.header.showFrozenColShadow && frozenX > headerW) {
    const grad = ctx.createLinearGradient(frozenX, 0, frozenX + 6, 0);
    grad.addColorStop(0, pal.frozenShadow);
    grad.addColorStop(1, 'rgba(0,0,0,0)');
    ctx.fillStyle = grad;
    ctx.fillRect(frozenX, headerH, 6, Math.max(0, gridLogicalH - headerH));
  }

  // 5. Row & Column Headers (from 1-FFI-call visible_axis_layout)
  paintHeaders(
    ctx,
    axisLayout,
    metrics,
    logicalW,
    logicalH,
    gridLogicalW,
    gridLogicalH,
    frozenX,
    frozenY,
    scrollX,
    scrollY,
    selection,
    pal,
    effScale,
    hairline,
  );

  // 6. Dedicated 14px Google Sheets Docked Scrollbar Gutters & Rounded Pill Thumbs
  const sb = computeViewerScrollbarLayout(
    cssW,
    cssH,
    zoom,
    scrollX,
    scrollY,
    metrics,
    params.hoverScrollAxis ?? null,
    params.activeScrollAxis ?? null,
  );
  paintDockedScrollbars(
    ctx,
    sb,
    dpr,
    pal,
    params.hoverScrollAxis ?? null,
    params.activeScrollAxis ?? null,
  );

  ctx.restore();
}

function paintBorders(
  ctx: CanvasRenderingContext2D,
  frame: Rsf1LiteView,
  paneId: number,
  indices: readonly number[] | undefined,
  scale: number,
): void {
  const count = indices ? indices.length : frame.header.borderCount;
  ctx.save();
  for (let k = 0; k < count; k++) {
    const idx = indices ? indices[k]! : k;
    const b = frame.readBorder(idx, borderScratch);
    if (b.pane !== paneId || b.lineStyle === Rsf1BorderStyle.None) continue;
    ctx.strokeStyle = argbToCss(b.colorArgb);
    if (b.lineStyle === Rsf1BorderStyle.Dashed) ctx.setLineDash([4, 2]);
    else if (b.lineStyle === Rsf1BorderStyle.Dotted || b.lineStyle === Rsf1BorderStyle.Hair) {
      ctx.setLineDash([1.5, 1.5]);
    } else {
      ctx.setLineDash([]);
    }
    ctx.beginPath();
    if (b.lineStyle === Rsf1BorderStyle.Double) {
      ctx.lineWidth = 1 / scale;
      if (Math.abs(b.y1Px - b.y2Px) < 0.5) {
        ctx.moveTo(crisp(b.x1Px, scale), crisp(b.y1Px - 1, scale));
        ctx.lineTo(crisp(b.x2Px, scale), crisp(b.y2Px - 1, scale));
        ctx.moveTo(crisp(b.x1Px, scale), crisp(b.y1Px + 1, scale));
        ctx.lineTo(crisp(b.x2Px, scale), crisp(b.y2Px + 1, scale));
      } else {
        ctx.moveTo(crisp(b.x1Px - 1, scale), crisp(b.y1Px, scale));
        ctx.lineTo(crisp(b.x2Px - 1, scale), crisp(b.y2Px, scale));
        ctx.moveTo(crisp(b.x1Px + 1, scale), crisp(b.y1Px, scale));
        ctx.lineTo(crisp(b.x2Px + 1, scale), crisp(b.y2Px, scale));
      }
    } else {
      ctx.lineWidth = Math.max(1 / scale, b.widthPx);
      ctx.moveTo(crisp(b.x1Px, scale), crisp(b.y1Px, scale));
      ctx.lineTo(crisp(b.x2Px, scale), crisp(b.y2Px, scale));
    }
    ctx.stroke();
  }
  ctx.restore();
}

function splitViewerCjkRuns(text: string): Array<{ text: string; isCjk: boolean }> {
  if (!text) return [];
  if (!CJK_RE.test(text)) return [{ text, isCjk: false }];
  const out: Array<{ text: string; isCjk: boolean }> = [];
  let cur = '';
  let curCjk = CJK_RE.test(text[0]!);
  for (const ch of text) {
    const isCjk = CJK_RE.test(ch);
    if (isCjk !== curCjk && cur) {
      out.push({ text: cur, isCjk: curCjk });
      cur = ch;
      curCjk = isCjk;
    } else {
      cur += ch;
    }
  }
  if (cur) out.push({ text: cur, isCjk: curCjk });
  return out;
}

interface ViewerCellFont {
  sizePx: number;
  family: string;
}

interface ViewerTextSpill {
  yPx: number;
  dx: number;
  x1: number;
  x2: number;
}

interface ViewerTextSpec {
  boxX: number;
  boxW: number;
  filterPad: number;
  sizePx: number;
  uiFont: string;
  cjkFont: string;
}

function cellTextSpec(cell: Rsf1CellScratch, cellFont: ViewerCellFont | undefined): ViewerTextSpec {
  const f = cell.styleFlags;
  const padX = 6;
  const indent = ((f >>> 12) & 0xf) * 10;
  const filterPad = (f & (1 << 10)) !== 0 ? 20 : 0;
  const sizePx = cellFont?.sizePx ?? DEFAULT_FONT_SIZE_PX;
  const uiFam = normalizeViewerFontFamily(cellFont?.family, false);
  const cjkFam = normalizeViewerFontFamily(cellFont?.family, true);
  const pre = `${(f & (1 << 5)) !== 0 ? 'italic ' : ''}${(f & (1 << 4)) !== 0 ? '600' : '400'} ${sizePx}px `;
  return {
    boxX: cell.xPx + padX + indent,
    boxW: Math.max(0, cell.wPx - padX * 2 - indent - filterPad),
    filterPad,
    sizePx,
    uiFont: `${pre}${uiFam ? `"${uiFam}",` : ''}${UI_FONT}`,
    cjkFont: `${pre}${cjkFam ? `"${cjkFam}",` : ''}${CJK_FONT},${UI_FONT}`,
  };
}

const toSingleLine = (text: string): string => text.replace(/\r?\n|\r/g, ' ');

/** Where text wider than its cell shows over the blank cells beside it. */
function measureTextSpill(
  ctx: CanvasRenderingContext2D,
  cell: Rsf1CellScratch,
  text: string,
  cellFont: ViewerCellFont | undefined,
  room: Rsf1OverlayItem,
): ViewerTextSpill | null {
  const spec = cellTextSpec(cell, cellFont);
  let width = 0;
  for (const run of splitViewerCjkRuns(toSingleLine(text))) {
    ctx.font = run.isCjk ? spec.cjkFont : spec.uiFont;
    width += ctx.measureText(run.text).width;
  }
  const extra = width - spec.boxW;
  if (extra <= 0 || spec.boxW <= 1) return null;
  const dx = spec.boxX - extra * ([0, 0.5, 1][cell.styleFlags & 3] ?? 0);
  return {
    yPx: cell.yPx,
    dx,
    x1: Math.max(room.xPx, Math.min(cell.xPx, dx)),
    x2: Math.min(room.xPx + room.wPx, Math.max(cell.xPx + cell.wPx, dx + width)),
  };
}

function paintCellText(
  ctx: CanvasRenderingContext2D,
  cell: Rsf1CellScratch,
  text: string,
  cellFont: ViewerCellFont | undefined,
  spill: ViewerTextSpill | undefined,
  lastFont: string,
  lastFill: string,
  scale: number,
): { lastFont: string; lastFill: string } {
  const f = cell.styleFlags;
  const hAlign = f & 3;
  const vAlign = (f >>> 2) & 3;
  const underline = (f & (1 << 6)) !== 0;
  const strike = (f & (1 << 7)) !== 0;
  const wrap = (f & (1 << 8)) !== 0;
  const { boxX, boxW, filterPad, sizePx, uiFont: uiFontSpec, cjkFont: cjkFontSpec } = cellTextSpec(cell, cellFont);
  if (boxW <= 1) return { lastFont, lastFill };

  const lineH = sizePx <= 14 ? 18 : Math.round(sizePx * 1.4);
  const fgCss = argbToCss(cell.fgArgb);

  if (uiFontSpec !== lastFont) {
    ctx.font = uiFontSpec;
    lastFont = uiFontSpec;
  }
  if (fgCss !== lastFill) {
    ctx.fillStyle = fgCss;
    lastFill = fgCss;
  }

  let lines: string[];
  if (wrap) {
    lines = wrapCellLines(ctx, text, boxW);
  } else {
    lines = [toSingleLine(text)];
  }

  const totalH = lines.length * lineH;
  const vPad = Math.min(4, Math.max(1, (cell.hPx - totalH) / 2));
  let startY: number;
  if (vAlign === 0) startY = cell.yPx + vPad + lineH / 2;
  else if (vAlign === 2) startY = cell.yPx + cell.hPx - vPad - totalH + lineH / 2;
  else startY = cell.yPx + (cell.hPx - totalH) / 2 + lineH / 2;

  const measureRuns = (
    ln: string,
  ): { runs: Array<{ text: string; isCjk: boolean }>; widths: number[]; total: number } => {
    const runs = splitViewerCjkRuns(ln);
    const widths: number[] = [];
    let total = 0;
    for (const r of runs) {
      const fSpec = r.isCjk ? cjkFontSpec : uiFontSpec;
      if (fSpec !== lastFont) {
        ctx.font = fSpec;
        lastFont = fSpec;
      }
      const w = ctx.measureText(r.text).width;
      widths.push(w);
      total += w;
    }
    return { runs, widths, total };
  };

  const firstMeasured = lines.length === 1 ? measureRuns(lines[0]!) : null;
  const firstW = firstMeasured ? firstMeasured.total : boxW + 1;
  const needsClip =
    lines.length > 1 ||
    firstW > boxW ||
    lineH > cell.hPx - 1 ||
    startY - lineH / 2 < cell.yPx;

  if (needsClip) {
    ctx.save();
    ctx.beginPath();
    const left = spill ? spill.x1 : cell.xPx;
    const right = spill ? spill.x2 : cell.xPx + cell.wPx - filterPad;
    ctx.rect(left + 1, cell.yPx + 1, Math.max(0, right - left - 2), Math.max(0, cell.hPx - 2));
    ctx.clip();
  }

  for (let i = 0; i < lines.length; i++) {
    const m = i === 0 && firstMeasured ? firstMeasured : measureRuns(lines[i]!);
    const lw = m.total;
    let dx = boxX;
    if (spill) dx = spill.dx;
    else if (hAlign === 1) dx = boxX + Math.max(0, (boxW - lw) / 2);
    else if (hAlign === 2) dx = boxX + Math.max(0, boxW - lw);
    const cy = snapText(startY + i * lineH, scale);
    let curX = dx;
    for (let rIdx = 0; rIdx < m.runs.length; rIdx++) {
      const r = m.runs[rIdx]!;
      const fSpec = r.isCjk ? cjkFontSpec : uiFontSpec;
      if (fSpec !== lastFont) {
        ctx.font = fSpec;
        lastFont = fSpec;
      }
      ctx.fillText(r.text, snapText(curX, scale), cy);
      curX += m.widths[rIdx]!;
    }
    if (underline || strike) {
      ctx.strokeStyle = fgCss;
      ctx.lineWidth = 1;
      const uw = spill ? lw : Math.min(boxW, lw);
      if (underline) {
        ctx.beginPath();
        ctx.moveTo(dx, cy + sizePx * 0.45);
        ctx.lineTo(dx + uw, cy + sizePx * 0.45);
        ctx.stroke();
      }
      if (strike) {
        ctx.beginPath();
        ctx.moveTo(dx, cy);
        ctx.lineTo(dx + uw, cy);
        ctx.stroke();
      }
    }
  }

  if (needsClip) {
    ctx.restore();
    return { lastFont: '', lastFill: '' };
  }
  return { lastFont, lastFill };
}

function wrapCellLines(ctx: CanvasRenderingContext2D, raw: string, maxW: number): string[] {
  const out: string[] = [];
  for (const para of raw.split(/\r?\n/)) {
    if (!para) {
      out.push('');
      continue;
    }
    // Split on whitespace so words wrap intact unless a single token exceeds the cell width.
    const tokens = para.split(/(\s+)/);
    let cur = '';
    for (const tok of tokens) {
      const next = cur + tok;
      if (cur && ctx.measureText(next).width > maxW) {
        out.push(cur.trimEnd());
        cur = tok.trimStart();
      } else {
        cur = next;
      }
    }
    if (cur) out.push(cur);
  }
  return out.length > 0 ? out : [''];
}

function paintSimpleRuleIcon(ctx: CanvasRenderingContext2D, ov: Rsf1OverlayItem): void {
  const level = ov.aux & 0xff;
  const colors = ['#D9382C', '#E5A800', '#2E9E4F', '#2E9E4F', '#2E9E4F'];
  const r = Math.max(3, Math.min(ov.wPx, ov.hPx) * 0.36);
  ctx.fillStyle = colors[level % colors.length]!;
  ctx.beginPath();
  ctx.arc(ov.xPx + ov.wPx / 2, ov.yPx + ov.hPx / 2, r, 0, Math.PI * 2);
  ctx.fill();
}

function paintTopOverlays(
  ctx: CanvasRenderingContext2D,
  overlays: readonly Rsf1OverlayItem[],
  pal: ViewerPalette,
  scale: number,
  hairline: number,
): void {
  for (const ov of overlays) {
    if (ov.kind === Rsf1Overlay.FindMatch && (ov.flags & 1) !== 0) {
      ctx.strokeStyle = pal.findBorder;
      ctx.lineWidth = 1.5;
      ctx.strokeRect(crisp(ov.xPx, scale), crisp(ov.yPx, scale), Math.max(0, ov.wPx - 1), Math.max(0, ov.hPx - 1));
    } else if (ov.kind === Rsf1Overlay.Selection) {
      ctx.strokeStyle = pal.accent;
      ctx.lineWidth = hairline;
      ctx.strokeRect(crisp(ov.xPx, scale), crisp(ov.yPx, scale), Math.max(0, ov.wPx), Math.max(0, ov.hPx));
    } else if (ov.kind === Rsf1Overlay.ActiveCell) {
      ctx.strokeStyle = pal.accent;
      ctx.lineWidth = 2;
      ctx.strokeRect(ov.xPx + 1, ov.yPx + 1, Math.max(0, ov.wPx - 2), Math.max(0, ov.hPx - 2));
    }
  }
}

function paintHeaders(
  ctx: CanvasRenderingContext2D,
  axis: Float64Array,
  metrics: SheetMetrics,
  fullVw: number,
  fullVh: number,
  gridVw: number,
  gridVh: number,
  frozenX: number,
  frozenY: number,
  scrollX: number,
  scrollY: number,
  sel: ViewerSelectionRect | null,
  pal: ViewerPalette,
  scale: number,
  hairline: number,
): void {
  const hw = metrics.rowHeaderWidthPx;
  const hh = metrics.colHeaderHeightPx;

  // Header strip backgrounds (+2 logical px pad eliminates HiDPI 1.25x seam)
  ctx.fillStyle = pal.headerBg;
  ctx.fillRect(0, 0, fullVw + 2, hh);
  ctx.fillRect(0, hh, hw, Math.max(0, fullVh - hh + 2));

  if (axis.length >= 4) {
    const fc = Math.trunc(axis[0]!);
    const sc = Math.trunc(axis[1]!);
    const fr = Math.trunc(axis[2]!);
    const sr = Math.trunc(axis[3]!);

    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.strokeStyle = pal.headBorder;
    ctx.lineWidth = hairline;

    let p = 4;
    const drawColStrip = (count: number, offX: number, clipX: number, clipW: number): void => {
      if (count <= 0 || clipW <= 0) {
        p += count * 3;
        return;
      }
      ctx.save();
      ctx.beginPath();
      ctx.rect(clipX, 0, clipW, hh);
      ctx.clip();
      ctx.font = `600 12px ${UI_FONT}`;
      const colY = snapText(hh / 2, scale);
      for (let i = 0; i < count; i++) {
        const idx = axis[p++]!;
        const x = hw + axis[p++]! - offX;
        const w = axis[p++]!;
        const selected = sel !== null && idx >= sel.c1 && idx <= sel.c2;
        if (selected) {
          ctx.fillStyle = pal.selectedHeaderBg;
          ctx.fillRect(x, 0, w, hh);
          ctx.fillStyle = pal.accent;
          ctx.fillRect(x, hh - 2, w, 2);
        }
        ctx.fillStyle = selected ? pal.accentText : pal.headerText;
        ctx.fillText(colToLetters(idx), snapText(x + w / 2, scale), colY);
        const rx = crisp(x + w, scale);
        ctx.beginPath();
        ctx.moveTo(rx, 0);
        ctx.lineTo(rx, hh);
        ctx.stroke();
      }
      ctx.restore();
    };

    const drawRowStrip = (count: number, offY: number, clipY: number, clipH: number): void => {
      if (count <= 0 || clipH <= 0) {
        p += count * 3;
        return;
      }
      ctx.save();
      ctx.beginPath();
      ctx.rect(0, clipY, hw, clipH);
      ctx.clip();
      ctx.font = `600 11.5px ${UI_FONT}`;
      const rowX = snapText(hw / 2, scale);
      for (let i = 0; i < count; i++) {
        const idx = axis[p++]!;
        const y = hh + axis[p++]! - offY;
        const h = axis[p++]!;
        const selected = sel !== null && idx >= sel.r1 && idx <= sel.r2;
        if (selected) {
          ctx.fillStyle = pal.selectedHeaderBg;
          ctx.fillRect(0, y, hw, h);
          ctx.fillStyle = pal.accent;
          ctx.fillRect(hw - 2, y, 2, h);
        }
        ctx.fillStyle = selected ? pal.accentText : pal.headerText;
        ctx.fillText(String(idx + 1), rowX, snapText(y + h / 2, scale));
        const by = crisp(y + h, scale);
        ctx.beginPath();
        ctx.moveTo(0, by);
        ctx.lineTo(hw, by);
        ctx.stroke();
      }
      ctx.restore();
    };

    drawColStrip(fc, 0, hw, Math.max(0, Math.min(gridVw, frozenX) - hw));
    drawColStrip(sc, scrollX, frozenX, Math.max(0, gridVw - frozenX));
    drawRowStrip(fr, 0, hh, Math.max(0, Math.min(gridVh, frozenY) - hh));
    drawRowStrip(sr, scrollY, frozenY, Math.max(0, gridVh - frozenY));
  }

  // Lead corner box
  ctx.fillStyle = pal.headerBg;
  ctx.fillRect(0, 0, hw, hh);
  ctx.fillStyle = pal.leadTriangle;
  ctx.beginPath();
  ctx.moveTo(hw - 4, hh - 4);
  ctx.lineTo(hw - 12, hh - 4);
  ctx.lineTo(hw - 4, hh - 12);
  ctx.closePath();
  ctx.fill();

  // Crisp header separator lines
  ctx.strokeStyle = pal.headBorder;
  ctx.lineWidth = hairline;
  ctx.beginPath();
  const hby = crisp(hh, scale);
  const hrx = crisp(hw, scale);
  ctx.moveTo(0, hby);
  ctx.lineTo(fullVw + 2, hby);
  ctx.moveTo(hrx, 0);
  ctx.lineTo(hrx, fullVh + 2);
  ctx.stroke();
}

function paintDockedScrollbars(
  ctx: CanvasRenderingContext2D,
  sb: ViewerScrollbarLayout,
  dpr: number,
  pal: ViewerPalette,
  hoverAxis: ViewerScrollAxis | null,
  activeAxis: ViewerScrollAxis | null,
): void {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  const hairline = 1 / safeDpr;

  ctx.save();
  ctx.setTransform(safeDpr, 0, 0, safeDpr, 0, 0);

  if (sb.vertical.gutterH > 0) {
    ctx.fillStyle = pal.scrollTrack;
    ctx.fillRect(sb.vertical.gutterX, sb.vertical.gutterY, sb.vertical.gutterW + 1, sb.vertical.gutterH);
  }
  if (sb.horizontal.gutterW > 0) {
    ctx.fillStyle = pal.scrollTrack;
    ctx.fillRect(sb.horizontal.gutterX, sb.horizontal.gutterY, sb.horizontal.gutterW, sb.horizontal.gutterH + 1);
  }
  ctx.fillStyle = pal.scrollTrack;
  ctx.fillRect(sb.gridVwCss, sb.gridVhCss, sb.gutterCss + 1, sb.gutterCss + 1);

  if (sb.headerWCss > 0) {
    ctx.fillStyle = pal.headerBg;
    ctx.fillRect(0, sb.gridVhCss, sb.headerWCss, sb.gutterCss + 1);
    ctx.strokeStyle = pal.headBorder;
    ctx.lineWidth = hairline;
    ctx.beginPath();
    const capTopY = crisp(sb.gridVhCss, safeDpr);
    const capRightX = crisp(sb.headerWCss, safeDpr);
    ctx.moveTo(0, capTopY);
    ctx.lineTo(sb.headerWCss, capTopY);
    ctx.moveTo(capRightX, sb.gridVhCss);
    ctx.lineTo(capRightX, sb.cssH + 1);
    ctx.stroke();
  }

  ctx.strokeStyle = pal.scrollTrackBorder;
  ctx.lineWidth = hairline;
  ctx.beginPath();
  if (sb.vertical.gutterH > 0) {
    const vx = crisp(sb.gridVwCss, safeDpr);
    ctx.moveTo(vx, sb.headerHCss);
    ctx.lineTo(vx, sb.cssH + 1);
  }
  if (sb.horizontal.gutterW > 0) {
    const hy = crisp(sb.gridVhCss, safeDpr);
    ctx.moveTo(sb.headerWCss, hy);
    ctx.lineTo(sb.cssW + 1, hy);
  }
  ctx.stroke();

  if (sb.vertical.hasThumb && sb.vertical.thumbH > 0) {
    ctx.fillStyle =
      activeAxis === 'y'
        ? pal.scrollThumbActive
        : hoverAxis === 'y'
          ? pal.scrollThumbHover
          : pal.scrollThumb;
    roundRectFill(
      ctx,
      sb.vertical.thumbX,
      sb.vertical.thumbY,
      sb.vertical.thumbW,
      sb.vertical.thumbH,
      sb.vertical.thumbRadius,
    );
  }

  if (sb.horizontal.hasThumb && sb.horizontal.thumbW > 0) {
    ctx.fillStyle =
      activeAxis === 'x'
        ? pal.scrollThumbActive
        : hoverAxis === 'x'
          ? pal.scrollThumbHover
          : pal.scrollThumb;
    roundRectFill(
      ctx,
      sb.horizontal.thumbX,
      sb.horizontal.thumbY,
      sb.horizontal.thumbW,
      sb.horizontal.thumbH,
      sb.horizontal.thumbRadius,
    );
  }

  ctx.restore();
}

function roundRectFill(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number,
): void {
  const rr = Math.max(0, Math.min(r, w / 2, h / 2));
  ctx.beginPath();
  ctx.moveTo(x + rr, y);
  ctx.lineTo(x + w - rr, y);
  if (rr > 0) ctx.quadraticCurveTo(x + w, y, x + w, y + rr);
  ctx.lineTo(x + w, y + h - rr);
  if (rr > 0) ctx.quadraticCurveTo(x + w, y + h, x + w - rr, y + h);
  ctx.lineTo(x + rr, y + h);
  if (rr > 0) ctx.quadraticCurveTo(x, y + h, x, y + h - rr);
  ctx.lineTo(x, y + rr);
  if (rr > 0) ctx.quadraticCurveTo(x, y, x + rr, y);
  ctx.closePath();
  ctx.fill();
}
