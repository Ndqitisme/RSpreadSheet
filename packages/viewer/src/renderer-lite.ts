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
  readonly scrollThumb: string;
  readonly leadTriangle: string;
  readonly defaultBgArgb: number;
}

export const LIGHT_PALETTE: ViewerPalette = {
  cellBg: '#FFFFFF',
  headerBg: '#F6F3EF',
  cellText: '#22252A',
  headerText: '#6B6F76',
  labelText: '#4A4F56',
  gridLine: '#EFECE7',
  headBorder: '#E8E4DE',
  borderStrong: '#D8D2C9',
  accent: '#4295F5',
  accentStrong: '#1D6AD0',
  accentText: '#306EC3',
  selectedHeaderBg: '#EAF3FE',
  selectionFill: 'rgba(66, 149, 245, 0.11)',
  findWash: 'rgba(245, 158, 11, 0.22)',
  findActiveWash: 'rgba(245, 158, 11, 0.42)',
  findBorder: '#D97706',
  warning: '#8C5E08',
  frozenShadow: 'rgba(34, 30, 26, 0.14)',
  scrollThumb: 'rgba(143, 137, 128, 0.48)',
  leadTriangle: '#CFC8BF',
  defaultBgArgb: 0xffffffff,
};

export const DARK_PALETTE: ViewerPalette = {
  cellBg: '#2B2724',
  headerBg: '#322E29',
  cellText: '#EDE9E4',
  headerText: '#A49E96',
  labelText: '#C5BFB6',
  gridLine: '#3B362F',
  headBorder: '#3B362F',
  borderStrong: '#4A443C',
  accent: '#4295F5',
  accentStrong: '#1D6AD0',
  accentText: '#6EB0F8',
  selectedHeaderBg: '#303D4E',
  selectionFill: 'rgba(66, 149, 245, 0.18)',
  findWash: 'rgba(243, 188, 99, 0.24)',
  findActiveWash: 'rgba(243, 188, 99, 0.44)',
  findBorder: '#F3BC63',
  warning: '#E2B93B',
  frozenShadow: 'rgba(0, 0, 0, 0.42)',
  scrollThumb: 'rgba(164, 158, 150, 0.42)',
  leadTriangle: '#4A443D',
  defaultBgArgb: 0xff2b2724,
};

const UI_FONT =
  "'Inter','Be Vietnam Pro','Segoe UI',system-ui,-apple-system,'Microsoft YaHei UI','PingFang SC','Noto Sans SC',sans-serif";
const CJK_FONT =
  "'Microsoft YaHei UI','PingFang SC','Noto Sans SC','Hiragino Sans GB','Microsoft JhengHei',sans-serif";
const CJK_RE =
  /[\u2E80-\u2EFF\u3000-\u303F\u3040-\u30FF\u3100-\u312F\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF]/;
const PX_PER_PT = 12 / 11;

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
export function colToLetters(col: number): string {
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

function crisp(coord: number, scale: number): number {
  return (Math.round(coord * scale) + 0.5) / scale;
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
  readonly logicalW: number;
  readonly logicalH: number;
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

  const pal = theme === 'dark' ? DARK_PALETTE : LIGHT_PALETTE;
  const headerW = metrics.rowHeaderWidthPx;
  const headerH = metrics.colHeaderHeightPx;
  const frozenX = Math.max(headerW, frame.header.frozenXPx);
  const frozenY = Math.max(headerH, frame.header.frozenYPx);
  const hairline = 1 / effScale;

  // 1. Clear full backing store at identity transform (eliminates HiDPI 1.25x seam)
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

  for (let i = 0; i < frame.header.overlayCount; i++) {
    const ov = frame.readOverlay(i);
    if (ov.kind === Rsf1Overlay.PaneSlice) {
      paneSlices.push({ pane: ov.pane, start: ov.colorArgb, count: ov.strOffset });
    } else if (ov.kind === Rsf1Overlay.CellFont) {
      cellFonts.set(ov.aux, {
        sizePx: (ov.colorArgb / 100) * PX_PER_PT,
        family: ov.label.replace(/["\\]/g, ''),
      });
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
      w: Math.max(0, frozenX - headerW),
      h: Math.max(0, frozenY - headerH),
    },
    [Rsf1Pane.TopRight]: {
      x: frozenX,
      y: headerH,
      w: Math.max(0, logicalW - frozenX),
      h: Math.max(0, frozenY - headerH),
    },
    [Rsf1Pane.BottomLeft]: {
      x: headerW,
      y: frozenY,
      w: Math.max(0, frozenX - headerW),
      h: Math.max(0, logicalH - frozenY),
    },
    [Rsf1Pane.BottomRight]: {
      x: frozenX,
      y: frozenY,
      w: Math.max(0, logicalW - frozenX),
      h: Math.max(0, logicalH - frozenY),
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
        lastFont,
        lastFill,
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

  // 4. Frozen Edge Shadows
  if (frame.header.showFrozenRowShadow && frozenY > headerH) {
    const grad = ctx.createLinearGradient(0, frozenY, 0, frozenY + 6);
    grad.addColorStop(0, pal.frozenShadow);
    grad.addColorStop(1, 'rgba(0,0,0,0)');
    ctx.fillStyle = grad;
    ctx.fillRect(headerW, frozenY, Math.max(0, logicalW - headerW), 6);
  }
  if (frame.header.showFrozenColShadow && frozenX > headerW) {
    const grad = ctx.createLinearGradient(frozenX, 0, frozenX + 6, 0);
    grad.addColorStop(0, pal.frozenShadow);
    grad.addColorStop(1, 'rgba(0,0,0,0)');
    ctx.fillStyle = grad;
    ctx.fillRect(frozenX, headerH, 6, Math.max(0, logicalH - headerH));
  }

  // 5. Row & Column Headers (from 1-FFI-call visible_axis_layout)
  paintHeaders(
    ctx,
    axisLayout,
    metrics,
    logicalW,
    logicalH,
    frozenX,
    frozenY,
    scrollX,
    scrollY,
    selection,
    pal,
    effScale,
    hairline,
  );

  // 6. Floating Scrollbar Thumbs
  paintScrollbars(ctx, metrics, logicalW, logicalH, scrollX, scrollY, pal);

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

function paintCellText(
  ctx: CanvasRenderingContext2D,
  cell: Rsf1CellScratch,
  text: string,
  cellFont: { sizePx: number; family: string } | undefined,
  lastFont: string,
  lastFill: string,
): { lastFont: string; lastFill: string } {
  const f = cell.styleFlags;
  const hAlign = f & 3;
  const vAlign = (f >>> 2) & 3;
  const bold = (f & (1 << 4)) !== 0;
  const italic = (f & (1 << 5)) !== 0;
  const underline = (f & (1 << 6)) !== 0;
  const strike = (f & (1 << 7)) !== 0;
  const wrap = (f & (1 << 8)) !== 0;
  const hasFilter = (f & (1 << 10)) !== 0;
  const indent = (f >>> 12) & 0xf;

  const padX = 6;
  const filterPad = hasFilter ? 20 : 0;
  const boxX = cell.xPx + padX + indent * 10;
  const boxW = Math.max(0, cell.wPx - padX * 2 - indent * 10 - filterPad);
  if (boxW <= 1) return { lastFont, lastFill };

  const sizePx = cellFont?.sizePx ?? 12;
  const lineH = sizePx * 1.48;
  const familyPrefix = cellFont?.family ? `"${cellFont.family}",` : '';
  const fontSpec = `${italic ? 'italic ' : ''}${bold ? '600' : '400'} ${sizePx}px ${familyPrefix}${
    CJK_RE.test(text) ? `${CJK_FONT},${UI_FONT}` : UI_FONT
  }`;
  const fgCss = argbToCss(cell.fgArgb);

  if (fontSpec !== lastFont) {
    ctx.font = fontSpec;
    lastFont = fontSpec;
  }
  if (fgCss !== lastFill) {
    ctx.fillStyle = fgCss;
    lastFill = fgCss;
  }

  let lines: string[];
  if (wrap) {
    lines = wrapCellLines(ctx, text, boxW);
  } else {
    lines = [text.includes('\n') || text.includes('\r') ? text.replace(/\r?\n|\r/g, ' ') : text];
  }

  const totalH = lines.length * lineH;
  const vPad = Math.min(4, Math.max(1, (cell.hPx - totalH) / 2));
  let startY: number;
  if (vAlign === 0) startY = cell.yPx + vPad + lineH / 2;
  else if (vAlign === 2) startY = cell.yPx + cell.hPx - vPad - totalH + lineH / 2;
  else startY = cell.yPx + (cell.hPx - totalH) / 2 + lineH / 2;

  const firstW = lines.length === 1 ? ctx.measureText(lines[0]!).width : boxW + 1;
  const needsClip =
    lines.length > 1 ||
    firstW > boxW ||
    lineH > cell.hPx - 1 ||
    startY - lineH / 2 < cell.yPx;

  if (needsClip) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(cell.xPx + 1, cell.yPx + 1, Math.max(0, cell.wPx - 2 - filterPad), Math.max(0, cell.hPx - 2));
    ctx.clip();
  }

  for (let i = 0; i < lines.length; i++) {
    const ln = lines[i]!;
    const lw = lines.length === 1 ? firstW : ctx.measureText(ln).width;
    let dx = boxX;
    if (hAlign === 1) dx = boxX + Math.max(0, (boxW - lw) / 2);
    else if (hAlign === 2) dx = boxX + Math.max(0, boxW - lw);
    const cy = startY + i * lineH;
    ctx.fillText(ln, dx, cy);
    if (underline || strike) {
      ctx.strokeStyle = fgCss;
      ctx.lineWidth = 1;
      const uw = Math.min(boxW, lw);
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
    // Split on spaces (keeps words intact — Criterion #12: never break mid-word unless single word exceeds box)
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
  vw: number,
  vh: number,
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

  // Header strip backgrounds
  ctx.fillStyle = pal.headerBg;
  ctx.fillRect(0, 0, vw, hh);
  ctx.fillRect(0, hh, hw, Math.max(0, vh - hh));

  if (axis.length >= 4) {
    const fc = Math.trunc(axis[0]!);
    const sc = Math.trunc(axis[1]!);
    const fr = Math.trunc(axis[2]!);
    const sr = Math.trunc(axis[3]!);

    ctx.font = `500 11px ${UI_FONT}`;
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
      for (let i = 0; i < count; i++) {
        const idx = axis[p++]!;
        const x = hw + axis[p++]! - offX;
        const w = axis[p++]!;
        const selected = sel !== null && idx >= sel.c1 && idx <= sel.c2;
        if (selected) {
          ctx.fillStyle = pal.selectedHeaderBg;
          ctx.fillRect(x, 0, w, hh);
        }
        ctx.fillStyle = selected ? pal.accentText : pal.headerText;
        ctx.fillText(colToLetters(idx), x + w / 2, hh / 2 + 0.5);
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
      for (let i = 0; i < count; i++) {
        const idx = axis[p++]!;
        const y = hh + axis[p++]! - offY;
        const h = axis[p++]!;
        const selected = sel !== null && idx >= sel.r1 && idx <= sel.r2;
        if (selected) {
          ctx.fillStyle = pal.selectedHeaderBg;
          ctx.fillRect(0, y, hw, h);
        }
        ctx.fillStyle = selected ? pal.accentText : pal.headerText;
        ctx.fillText(String(idx + 1), hw / 2, y + h / 2 + 0.5);
        const by = crisp(y + h, scale);
        ctx.beginPath();
        ctx.moveTo(0, by);
        ctx.lineTo(hw, by);
        ctx.stroke();
      }
      ctx.restore();
    };

    drawColStrip(fc, 0, hw, Math.max(0, frozenX - hw));
    drawColStrip(sc, scrollX, frozenX, Math.max(0, vw - frozenX));
    drawRowStrip(fr, 0, hh, Math.max(0, frozenY - hh));
    drawRowStrip(sr, scrollY, frozenY, Math.max(0, vh - frozenY));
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
  ctx.strokeStyle = pal.borderStrong;
  ctx.lineWidth = hairline;
  ctx.beginPath();
  const hby = crisp(hh, scale);
  const hrx = crisp(hw, scale);
  ctx.moveTo(0, hby);
  ctx.lineTo(vw, hby);
  ctx.moveTo(hrx, 0);
  ctx.lineTo(hrx, vh);
  ctx.stroke();
}

function paintScrollbars(
  ctx: CanvasRenderingContext2D,
  metrics: SheetMetrics,
  vw: number,
  vh: number,
  scrollX: number,
  scrollY: number,
  pal: ViewerPalette,
): void {
  const hw = metrics.rowHeaderWidthPx;
  const hh = metrics.colHeaderHeightPx;
  const viewW = Math.max(1, vw - hw - metrics.frozenWidthPx);
  const viewH = Math.max(1, vh - hh - metrics.frozenHeightPx);
  const scrollW = Math.max(0, metrics.totalWidth - metrics.frozenWidthPx);
  const scrollH = Math.max(0, metrics.totalHeight - metrics.frozenHeightPx);

  ctx.fillStyle = pal.scrollThumb;
  if (scrollH > viewH) {
    const trackH = Math.max(1, vh - hh - 14);
    const thumbH = Math.max(24, Math.min(trackH, (viewH / scrollH) * trackH));
    const maxS = Math.max(1, scrollH - viewH);
    const ratio = Math.min(1, Math.max(0, scrollY / maxS));
    const y = hh + 3 + ratio * (trackH - thumbH);
    roundRectFill(ctx, vw - 9, y, 6, thumbH, 3);
  }
  if (scrollW > viewW) {
    const trackW = Math.max(1, vw - hw - 14);
    const thumbW = Math.max(24, Math.min(trackW, (viewW / scrollW) * trackW));
    const maxS = Math.max(1, scrollW - viewW);
    const ratio = Math.min(1, Math.max(0, scrollX / maxS));
    const x = hw + 3 + ratio * (trackW - thumbW);
    roundRectFill(ctx, x, vh - 9, thumbW, 6, 3);
  }
}

function roundRectFill(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number,
): void {
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.arcTo(x + w, y, x + w, y + h, r);
  ctx.arcTo(x + w, y + h, x, y + h, r);
  ctx.arcTo(x, y + h, x, y, r);
  ctx.arcTo(x, y, x + w, y, r);
  ctx.closePath();
  ctx.fill();
}
