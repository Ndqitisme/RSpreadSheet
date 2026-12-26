/**
 * @rspreadsheet/core — 4-Viewport 60 FPS HiDPI Canvas Renderer
 *
 * Implements docs/DESIGN.md:
 * - Scales by `devicePixelRatio` with crisp 1px lines at `Math.floor(x) + 0.5 / dpr`
 * - 4-Viewport Freeze Panes clipping (`Top-Left`, `Top-Right`, `Bottom-Left`, `Bottom-Right`)
 * - 6px soft `FrozenEdgeShadow` (linear gradient, shown ONLY when scrolled past freeze line)
 * - `SelectionFillUnderContent = true`, 2px inner Active Cell ring, 8x8 Fill Handle
 * - `MarchingAnts` copy/cut outline with 4px `marchingAntsGap` solid underlay (paused on reduced-motion)
 * - 12-color WCAG Peer Presence borders & 18px `4-4-4-0` rounded name tags clamped inside viewport
 * - `#SPILL!` dashed blocked range outline, interactive cell checkboxes, filter buttons, comment dots
 * - `CellDecoratorPlugin` (`PluginRegistry.resolveCellLook` + `paintCellDecorations`) with `textIndentLeft` & `hideText`
 * - CJK run-by-run baseline-aligned font fallback (`splitCjkTextRuns`, inheriting ReoGrid `CellTextFallback.cs`)
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  ICONS,
  argbToRgba,
  getPeerPresenceColor,
  resolveThemeTokens,
  unpackArgb,
  type CanvasThemeTokens,
  type ThemeMode,
} from '@rspreadsheet/theme';
import type {
  CellLookContext,
  CellRange,
  CellRect,
  DecoratorCanvasContext,
  PluginRegistry,
} from '@rspreadsheet/plugin-sdk';
import { colIndexToLetters, normalizeRange } from './clipboard.js';
import type { SheetBackend, SheetLayoutMetrics } from './backend.js';
import {
  Rsf1BorderLineStyle,
  Rsf1CheckboxOverlayFlags,
  Rsf1DataBarOverlayFlags,
  Rsf1FilterOverlayFlags,
  Rsf1FindOverlayFlags,
  Rsf1FrameView,
  Rsf1HAlign,
  Rsf1OverlayKind,
  Rsf1PaneId,
  Rsf1PeerOverlayFlags,
  Rsf1SelectionOverlayFlags,
  Rsf1VAlign,
  createEmptyCellCmd,
  type Rsf1BorderSegCmd,
  type Rsf1CellCmd,
  type Rsf1OverlayCmd,
} from './rsf1.js';
import { RULE_ICON_SETS, paintRuleIcon } from './rule-icons.js';

export const UI_FONT_STACK =
  "'Inter', 'Be Vietnam Pro', 'Segoe UI', system-ui, -apple-system, 'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', sans-serif";

export const CJK_FONT_STACK =
  "'Microsoft YaHei UI', 'PingFang SC', 'Noto Sans SC', 'Hiragino Sans GB', 'Microsoft JhengHei', sans-serif";

export const MONO_FONT_STACK =
  "'JetBrains Mono', 'Cascadia Mono', 'Consolas', ui-monospace, monospace";

/**
 * Snaps a logical CSS pixel coordinate to the exact center of a physical device pixel
 * (`Math.floor(x) + 0.5 / dpr`) so 1px strokes render razor-sharp on 100%/125%/150%/200% displays.
 */
export function crispLine(coordPx: number, dpr: number): number {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  return Math.floor(coordPx) + 0.5 / safeDpr;
}

export interface TextRunSegment {
  readonly text: string;
  readonly isCjk: boolean;
}

const CJK_CODEPOINT_RE =
  /[\u2E80-\u2EFF\u3000-\u303F\u3040-\u30FF\u3100-\u312F\u3130-\u318F\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF]/;

/**
 * Splits cell text into contiguous non-CJK (Latin/Vietnamese) and CJK runs so CJK characters
 * render with `CJK_FONT_STACK` at the exact same font size and baseline (ReoGrid `CellTextFallback.cs`).
 */
export function splitCjkTextRuns(text: string): readonly TextRunSegment[] {
  if (text.length === 0) return [];
  if (!CJK_CODEPOINT_RE.test(text)) {
    return [{ text, isCjk: false }];
  }
  const runs: TextRunSegment[] = [];
  let current = '';
  let currentCjk = CJK_CODEPOINT_RE.test(text[0]!);

  for (const ch of text) {
    const chIsCjk = CJK_CODEPOINT_RE.test(ch);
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

/** Portable structural 2D context interface (works with real HTMLCanvasElement & headless Node test mocks). */
export interface Canvas2DContextLike extends DecoratorCanvasContext {
  font: string;
  textAlign: CanvasTextAlign;
  textBaseline: CanvasTextBaseline;
  lineCap: CanvasLineCap;
  lineJoin: CanvasLineJoin;
  lineDashOffset: number;
  clearRect(x: number, y: number, w: number, h: number): void;
  setTransform(a: number, b: number, c: number, d: number, e: number, f: number): void;
  translate(x: number, y: number): void;
  scale(x: number, y: number): void;
  setLineDash(segments: number[]): void;
  fillText(text: string, x: number, y: number, maxWidth?: number): void;
  measureText(text: string): { readonly width: number };
  createLinearGradient(
    x0: number,
    y0: number,
    x1: number,
    y1: number,
  ): CanvasGradient;
  quadraticCurveTo?(cpx: number, cpy: number, x: number, y: number): void;
}

export interface CanvasElementLike {
  width: number;
  height: number;
  style?: { width: string; height: string };
  getContext(contextId: '2d', options?: unknown): Canvas2DContextLike | null;
}

export interface ViewportScrollState {
  readonly scrollX: number;
  readonly scrollY: number;
  readonly viewportWidth: number;
  readonly viewportHeight: number;
  readonly dpr: number;
  readonly zoom?: number;
}

export interface CanvasRendererOptions {
  readonly canvas: CanvasElementLike;
  readonly backend: SheetBackend;
  readonly themeMode?: ThemeMode;
  readonly pluginRegistry?: PluginRegistry | null;
  readonly reducedMotion?: boolean;
  readonly requestFrame?: (cb: (timestampMs: number) => void) => number;
  readonly cancelFrame?: (id: number) => void;
}

interface PaneClipRect {
  readonly pane: number;
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

interface CellCoordMeta {
  readonly row: number;
  readonly col: number;
}

interface CellFont {
  readonly sizePx: number;
  /** Family name, or `''` for the UI font. */
  readonly family: string;
}

/** The UI draws 11pt text at 12px so it lines up with the surrounding controls. */
const PX_PER_PT = 12 / 11;
const DEFAULT_FONT: CellFont = { sizePx: 12, family: '' };

interface ContentOcclusionBox {
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
}

export class CanvasViewportRenderer {
  private readonly canvas: CanvasElementLike;
  private readonly ctx: Canvas2DContextLike;
  private backend: SheetBackend;
  private tokens: CanvasThemeTokens;
  private pluginRegistry: PluginRegistry | null;
  private reducedMotion: boolean;
  private readonly reqFrame: (cb: (ts: number) => void) => number;
  private readonly canFrame: (id: number) => void;

  private scrollX = 0;
  private scrollY = 0;
  private viewportWidth = 800;
  private viewportHeight = 500;
  private dpr = 1;
  private zoom = 1;

  private rafId: number | null = null;
  private antsTimer: ReturnType<typeof setInterval> | null = null;
  private marchingAntsOffset = 0;
  private hasActiveMarchingAnts = false;
  private hoverScrollAxis: 'x' | 'y' | null = null;
  private disposed = false;

  // Reusable scratch objects (0 per-cell GC allocations during 60 FPS scrolling)
  private readonly cellScratch = createEmptyCellCmd();
  private readonly borderScratch: Rsf1BorderSegCmd = {
    x1Px: 0,
    y1Px: 0,
    x2Px: 0,
    y2Px: 0,
    colorArgb: 0,
    lineStyle: Rsf1BorderLineStyle.Thin,
    pane: 0,
    widthPx: 1,
  };

  constructor(options: CanvasRendererOptions) {
    this.canvas = options.canvas;
    const context = options.canvas.getContext('2d', { alpha: false });
    if (!context) {
      throw new Error('Failed to acquire 2D rendering context from canvas.');
    }
    this.ctx = context;
    this.backend = options.backend;
    this.tokens = resolveThemeTokens(options.themeMode ?? 'light');
    this.pluginRegistry = options.pluginRegistry ?? null;
    this.reducedMotion = Boolean(options.reducedMotion);
    this.reqFrame =
      options.requestFrame ??
      (typeof requestAnimationFrame === 'function'
        ? (cb) => requestAnimationFrame(cb)
        : (cb) => setTimeout(() => cb(Date.now()), 16) as unknown as number);
    this.canFrame =
      options.cancelFrame ??
      (typeof cancelAnimationFrame === 'function'
        ? (id) => cancelAnimationFrame(id)
        : (id) => clearTimeout(id));
  }

  get themeTokens(): CanvasThemeTokens {
    return this.tokens;
  }

  get viewport(): ViewportScrollState {
    return {
      scrollX: this.scrollX,
      scrollY: this.scrollY,
      viewportWidth: this.viewportWidth,
      viewportHeight: this.viewportHeight,
      dpr: this.dpr,
      zoom: this.zoom,
    };
  }

  setBackend(backend: SheetBackend): void {
    this.backend = backend;
    this.invalidate();
  }

  setPluginRegistry(registry: PluginRegistry | null): void {
    this.pluginRegistry = registry;
    this.invalidate();
  }

  setTheme(modeOrTokens: ThemeMode | CanvasThemeTokens): void {
    this.tokens =
      typeof modeOrTokens === 'string' ? resolveThemeTokens(modeOrTokens) : modeOrTokens;
    // Synchronous repaint on theme change guarantees 0 white flash or stale palette frames (GD8, GD9).
    this.renderNow();
  }

  setReducedMotion(reduced: boolean): void {
    this.reducedMotion = reduced;
    if (reduced) {
      this.stopMarchingAntsTimer();
      this.marchingAntsOffset = 0;
    } else if (this.hasActiveMarchingAnts) {
      this.ensureMarchingAntsTimer();
    }
    this.invalidate();
  }

  setHoveredScrollbar(axis: 'x' | 'y' | null): void {
    if (this.hoverScrollAxis !== axis) {
      this.hoverScrollAxis = axis;
      this.invalidate();
    }
  }

  setViewport(next: Partial<ViewportScrollState>, renderSync = false): void {
    if (next.scrollX !== undefined && Number.isFinite(next.scrollX)) {
      this.scrollX = Math.max(0, next.scrollX);
    }
    if (next.scrollY !== undefined && Number.isFinite(next.scrollY)) {
      this.scrollY = Math.max(0, next.scrollY);
    }
    if (next.viewportWidth !== undefined && Number.isFinite(next.viewportWidth)) {
      this.viewportWidth = Math.max(1, next.viewportWidth);
    }
    if (next.viewportHeight !== undefined && Number.isFinite(next.viewportHeight)) {
      this.viewportHeight = Math.max(1, next.viewportHeight);
    }
    if (next.dpr !== undefined && Number.isFinite(next.dpr) && next.dpr > 0) {
      this.dpr = next.dpr;
    }
    if (next.zoom !== undefined && Number.isFinite(next.zoom) && next.zoom > 0) {
      this.zoom = Math.min(4, Math.max(0.25, next.zoom));
    }

    if (renderSync) {
      this.renderNow();
    } else {
      this.invalidate();
    }
  }

  /** Coalesces multiple mutations in the same tick into a single 60 FPS animation frame. */
  invalidate(): void {
    if (this.disposed || this.rafId !== null) return;
    this.rafId = this.reqFrame(() => {
      this.rafId = null;
      if (!this.disposed) {
        this.renderNow();
      }
    });
  }

  /** Immediately encodes/decodes the RSF1 frame and paints all 4 viewports + headers. */
  renderNow(): Rsf1FrameView {
    if (this.rafId !== null) {
      this.canFrame(this.rafId);
      this.rafId = null;
    }

    const dpr = this.dpr;
    const zoom = this.zoom;
    const effScale = dpr * zoom;
    const logicalW = this.viewportWidth / zoom;
    const logicalH = this.viewportHeight / zoom;

    const backingW = Math.max(1, Math.round(this.viewportWidth * dpr));
    const backingH = Math.max(1, Math.round(this.viewportHeight * dpr));
    if (this.canvas.width !== backingW || this.canvas.height !== backingH) {
      this.canvas.width = backingW;
      this.canvas.height = backingH;
      if (this.canvas.style) {
        this.canvas.style.width = `${this.viewportWidth}px`;
        this.canvas.style.height = `${this.viewportHeight}px`;
      }
    }

    const sheetIdx = this.backend.getActiveSheetIndex();
    const rawBuffer = this.backend.renderViewportFrame(
      sheetIdx,
      this.scrollX,
      this.scrollY,
      logicalW,
      logicalH,
      effScale,
    );
    const frame = new Rsf1FrameView(rawBuffer);
    const metrics = this.backend.getSheetMetrics(sheetIdx);

    this.paintFrame(frame, metrics, sheetIdx, logicalW, logicalH, effScale);
    return frame;
  }

  /** Renders an externally supplied `Rsf1FrameView` directly (useful for replay & unit tests). */
  paintDecodedFrame(
    frame: Rsf1FrameView,
    metrics: SheetLayoutMetrics,
    sheetIdx = 0,
  ): void {
    const effScale = this.dpr * this.zoom;
    const logicalW = this.viewportWidth / this.zoom;
    const logicalH = this.viewportHeight / this.zoom;
    this.paintFrame(frame, metrics, sheetIdx, logicalW, logicalH, effScale);
  }

  dispose(): void {
    this.disposed = true;
    if (this.rafId !== null) {
      this.canFrame(this.rafId);
      this.rafId = null;
    }
    this.stopMarchingAntsTimer();
  }

  /* ============================================================================
   * Core 4-Viewport Painting Pipeline
   * ============================================================================ */

  private paintFrame(
    frame: Rsf1FrameView,
    metrics: SheetLayoutMetrics,
    sheetIdx: number,
    vw: number,
    vh: number,
    dpr: number,
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenX = Math.max(headerW, frame.header.frozenXPx);
    const frozenY = Math.max(headerH, frame.header.frozenYPx);

    ctx.save();
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

    // 1. Base surface clear (zero white flash in Dark Mode — GD9)
    ctx.fillStyle = tokens.cellBg;
    ctx.fillRect(0, 0, vw, vh);

    // Collect overlays by kind & pane in a single pass
    const paneSlices: { readonly pane: number; readonly start: number; readonly count: number }[] =
      [];
    const cellCoords = new Map<number, CellCoordMeta>();
    const cellFonts = new Map<number, CellFont>();
    const overlaysByPane = new Map<number, Rsf1OverlayCmd[]>();
    let sawMarchingAnts = false;
    const selectedRows = new Set<number>();
    const selectedCols = new Set<number>();
    const activeCellRectByPane = new Map<number, { x: number; y: number; w: number; h: number }>();

    for (let i = 0; i < frame.header.overlayCount; i++) {
      const ov = frame.getOverlay(i);
      if (ov.kind === Rsf1OverlayKind.PaneSlice) {
        paneSlices.push({
          pane: ov.pane,
          start: ov.colorArgb,
          count: ov.strOffset,
        });
        continue;
      }
      if (ov.kind === Rsf1OverlayKind.CellCoordTag) {
        cellCoords.set(ov.aux, { row: ov.colorArgb, col: ov.strOffset });
        continue;
      }
      if (ov.kind === Rsf1OverlayKind.CellFont) {
        cellFonts.set(ov.aux, {
          sizePx: (ov.colorArgb / 100) * PX_PER_PT,
          family: ov.label.replace(/["\\]/g, ''),
        });
        continue;
      }
      if (ov.kind === Rsf1OverlayKind.MarchingAnts) {
        sawMarchingAnts = true;
      }
      if (ov.kind === Rsf1OverlayKind.ActiveCell && !activeCellRectByPane.has(ov.pane)) {
        activeCellRectByPane.set(ov.pane, {
          x: ov.xPx,
          y: ov.yPx,
          w: ov.wPx,
          h: ov.hPx,
        });
      }
      const list = overlaysByPane.get(ov.pane);
      if (list) list.push(ov);
      else overlaysByPane.set(ov.pane, [ov]);
    }

    if (paneSlices.length === 0 && frame.header.cellCount > 0) {
      paneSlices.push({
        pane: Rsf1PaneId.BottomRight,
        start: 0,
        count: frame.header.cellCount,
      });
    }

    this.hasActiveMarchingAnts = sawMarchingAnts;
    if (sawMarchingAnts && !this.reducedMotion) {
      this.ensureMarchingAntsTimer();
    } else {
      this.stopMarchingAntsTimer();
    }

    // Define the 4 viewport clipping rectangles
    const paneClipMap = new Map<number, PaneClipRect>([
      [
        Rsf1PaneId.TopLeft,
        {
          pane: Rsf1PaneId.TopLeft,
          x: headerW,
          y: headerH,
          w: Math.max(0, frozenX - headerW),
          h: Math.max(0, frozenY - headerH),
        },
      ],
      [
        Rsf1PaneId.TopRight,
        {
          pane: Rsf1PaneId.TopRight,
          x: frozenX,
          y: headerH,
          w: Math.max(0, vw - frozenX),
          h: Math.max(0, frozenY - headerH),
        },
      ],
      [
        Rsf1PaneId.BottomLeft,
        {
          pane: Rsf1PaneId.BottomLeft,
          x: headerW,
          y: frozenY,
          w: Math.max(0, frozenX - headerW),
          h: Math.max(0, vh - frozenY),
        },
      ],
      [
        Rsf1PaneId.BottomRight,
        {
          pane: Rsf1PaneId.BottomRight,
          x: frozenX,
          y: frozenY,
          w: Math.max(0, vw - frozenX),
          h: Math.max(0, vh - frozenY),
        },
      ],
    ]);

    // 2. Render each of the 4 panes inside its own strict clip region
    for (const slice of paneSlices) {
      const clipRect = paneClipMap.get(slice.pane);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;

      const paneOverlays = overlaysByPane.get(slice.pane) ?? [];

      ctx.save();
      ctx.beginPath();
      ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      ctx.clip();

      this.paintPaneContents(
        frame,
        sheetIdx,
        slice.pane,
        slice.start,
        slice.count,
        paneOverlays,
        cellCoords,
        cellFonts,
        clipRect,
        activeCellRectByPane.get(slice.pane) ?? null,
        dpr,
      );

      ctx.restore();
    }

    // Also render any overlays on panes that had 0 cells (e.g. empty sheet selection)
    for (const [paneId, paneOverlays] of overlaysByPane.entries()) {
      if (paneSlices.some((s) => s.pane === paneId)) continue;
      const clipRect = paneClipMap.get(paneId);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;
      ctx.save();
      ctx.beginPath();
      ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      ctx.clip();
      this.paintPaneContents(
        frame,
        sheetIdx,
        paneId,
        0,
        0,
        paneOverlays,
        cellCoords,
        cellFonts,
        clipRect,
        activeCellRectByPane.get(paneId) ?? null,
        dpr,
      );
      ctx.restore();
    }

    // Derive selected rows & cols for header highlighting
    this.collectSelectedHeaderAxes(sheetIdx, metrics, overlaysByPane, selectedRows, selectedCols);

    // 3. Column Headers, Row Headers & Lead Corner
    this.paintHeadersAndCorner(
      metrics,
      sheetIdx,
      vw,
      vh,
      frozenX,
      frozenY,
      frame.header.tableMode,
      selectedRows,
      selectedCols,
      dpr,
    );

    // 4. Soft 6px FrozenEdgeShadow (ONLY when scrolled past freeze split — docs/DESIGN.md §3.3)
    const contentRight = Math.min(
      vw,
      headerW + metrics.totalContentWidthPx - this.scrollX,
    );
    const contentBottom = Math.min(
      vh,
      headerH + metrics.totalContentHeightPx - this.scrollY,
    );

    if (frame.header.showFrozenColShadow && frozenX > headerW && contentBottom > headerH) {
      const grad = ctx.createLinearGradient(frozenX, 0, frozenX + 6, 0);
      grad.addColorStop(0, tokens.frozenShadow);
      grad.addColorStop(1, 'rgba(0, 0, 0, 0)');
      ctx.fillStyle = grad;
      ctx.fillRect(frozenX, headerH, 6, Math.max(0, contentBottom - headerH));
    }

    if (frame.header.showFrozenRowShadow && frozenY > headerH && contentRight > headerW) {
      const grad = ctx.createLinearGradient(0, frozenY, 0, frozenY + 6);
      grad.addColorStop(0, tokens.frozenShadow);
      grad.addColorStop(1, 'rgba(0, 0, 0, 0)');
      ctx.fillStyle = grad;
      ctx.fillRect(headerW, frozenY, Math.max(0, contentRight - headerW), 6);
    }

    // 5. Floating 6px rounded 3px scrollbars (3px inset from edge — docs/DESIGN.md §3.3)
    this.paintFloatingScrollbars(metrics, vw, vh, frozenX, frozenY);

    ctx.restore();
  }

  private paintPaneContents(
    frame: Rsf1FrameView,
    sheetIdx: number,
    paneId: number,
    cellStart: number,
    cellCount: number,
    paneOverlays: readonly Rsf1OverlayCmd[],
    cellCoords: ReadonlyMap<number, CellCoordMeta>,
    cellFonts: ReadonlyMap<number, CellFont>,
    clipRect: PaneClipRect,
    activeCellRect: { x: number; y: number; w: number; h: number } | null,
    dpr: number,
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const cellEnd = cellStart + cellCount;
    const padX = frame.header.tableMode ? 10 : 8;

    // Cache resolved plugin CellLook per visible cell index in this frame
    const resolvedLooks = new Map<
      number,
      {
        readonly look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>>;
        readonly lookCtx: CellLookContext;
      }
    >();

    // Pass A: Cell backgrounds & CellDecoratorPlugin.paintDecoration (under selection tint!)
    for (let i = cellStart; i < cellEnd; i++) {
      const cell = frame.readCellInto(i, this.cellScratch);
      let bgCss = argbToRgba(cell.bgArgb);

      if (this.pluginRegistry) {
        const meta = cellCoords.get(i);
        if (meta) {
          const snap = this.backend.getCellSnapshot(sheetIdx, meta.row, meta.col);
          const lookCtx: CellLookContext = {
            sheetId: sheetIdx,
            row: meta.row,
            col: meta.col,
            value:
              snap.valueKind === 'error'
                ? { error: (String(snap.rawValue) as '#VALUE!') }
                : snap.rawValue,
            formattedText: cell.text,
            themeMode: tokens.mode,
            isSelected: false,
            isActive: false,
          };
          const look = this.pluginRegistry.resolveCellLook(lookCtx);
          if (look) {
            resolvedLooks.set(i, { look, lookCtx });
            if (look.backColor !== undefined) {
              bgCss =
                typeof look.backColor === 'number'
                  ? argbToRgba(look.backColor)
                  : look.backColor;
            }
          }
        }
      }

      if (bgCss !== tokens.cellBg) {
        ctx.fillStyle = bgCss;
        ctx.fillRect(cell.xPx, cell.yPx, cell.wPx, cell.hPx);
      }

      const decorated = resolvedLooks.get(i);
      if (decorated?.look.hasDecoration && this.pluginRegistry) {
        const rect: CellRect = {
          x: cell.xPx,
          y: cell.yPx,
          width: cell.wPx,
          height: cell.hPx,
          dpr,
        };
        this.pluginRegistry.paintCellDecorations(ctx, rect, decorated.lookCtx);
      }
    }

    // Pass A2: Native RSF1 DataBar Overlays (`OverlayKind.DataBar = 13`, painted over cell background & under text!)
    for (const ov of paneOverlays) {
      if (ov.kind === Rsf1OverlayKind.DataBar) {
        this.paintDataBarOverlay(ov, dpr);
      } else if (ov.kind === Rsf1OverlayKind.CellIcon) {
        paintRuleIcon(ctx, RULE_ICON_SETS[ov.aux >> 8]!, ov.aux & 0xff, ov.xPx, ov.yPx, ov.wPx);
      }
    }

    // Pass B: FindMatch washes + SelectionFillUnderContent + Peer multi-cell washes (UNDER gridlines & text!)
    for (const ov of paneOverlays) {
      if (ov.kind === Rsf1OverlayKind.FindMatch) {
        const isCurrent = (ov.flags & Rsf1FindOverlayFlags.IsCurrentMatch) !== 0;
        ctx.fillStyle = isCurrent ? tokens.findMatchActiveWash : tokens.findMatchWash;
        ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
      } else if (ov.kind === Rsf1OverlayKind.Selection) {
        if ((ov.flags & Rsf1SelectionOverlayFlags.SuppressFill) === 0) {
          ctx.fillStyle = tokens.selectionFill;
          if (
            activeCellRect &&
            activeCellRect.x < ov.xPx + ov.wPx &&
            activeCellRect.x + activeCellRect.w > ov.xPx &&
            activeCellRect.y < ov.yPx + ov.hPx &&
            activeCellRect.y + activeCellRect.h > ov.yPx
          ) {
            // Paint 4 non-overlapping strips around activeCellRect so the active cell stays untinted
            // while preserving any custom cell fill or CellDecoratorPlugin data bar underneath!
            const sx = ov.xPx;
            const sy = ov.yPx;
            const sr = ov.xPx + ov.wPx;
            const sb = ov.yPx + ov.hPx;
            const ax = Math.max(sx, activeCellRect.x);
            const ay = Math.max(sy, activeCellRect.y);
            const ar = Math.min(sr, activeCellRect.x + activeCellRect.w);
            const ab = Math.min(sb, activeCellRect.y + activeCellRect.h);

            if (ay > sy) ctx.fillRect(sx, sy, sr - sx, ay - sy);
            if (sb > ab) ctx.fillRect(sx, ab, sr - sx, sb - ab);
            if (ax > sx) ctx.fillRect(sx, ay, ax - sx, ab - ay);
            if (sr > ar) ctx.fillRect(ar, ay, sr - ar, ab - ay);
          } else {
            ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
          }
        }
      } else if (ov.kind === Rsf1OverlayKind.PeerPresence) {
        if ((ov.flags & Rsf1PeerOverlayFlags.HasMultiCellFill) !== 0) {
          const slot = ov.flags & Rsf1PeerOverlayFlags.ColorSlotMask;
          const peerColor = getPeerPresenceColor(slot);
          ctx.fillStyle = peerColor.selectionFill;
          ctx.fillRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx);
        }
      }
    }

    // Pass C: Crisp 1px Gridlines at Math.floor(x) + 0.5 / dpr
    if (!frame.header.hideGridlines && cellCount > 0) {
      ctx.strokeStyle = tokens.gridLine;
      ctx.lineWidth = 1;
      ctx.setLineDash([]);
      ctx.beginPath();
      for (let i = cellStart; i < cellEnd; i++) {
        const cell = frame.readCellInto(i, this.cellScratch);
        const rx = crispLine(cell.xPx + cell.wPx, dpr);
        const by = crispLine(cell.yPx + cell.hPx, dpr);
        ctx.moveTo(rx, cell.yPx);
        ctx.lineTo(rx, cell.yPx + cell.hPx);
        ctx.moveTo(cell.xPx, by);
        ctx.lineTo(cell.xPx + cell.wPx, by);
      }
      ctx.stroke();
    }

    // Pass D: Custom Cell Borders (`BorderSegCmd`)
    for (let i = 0; i < frame.header.borderCount; i++) {
      const b = frame.readBorderInto(i, this.borderScratch);
      if (b.pane !== paneId || b.lineStyle === Rsf1BorderLineStyle.None) continue;
      this.paintBorderSegment(b, dpr);
    }

    // Pass E: Cell Text, Spill Ghost Borders, Comment Dots (clipped strictly per cell!)
    const occupiedContentBoxes: ContentOcclusionBox[] = [];

    for (let i = cellStart; i < cellEnd; i++) {
      const cell = frame.readCellInto(i, this.cellScratch);
      const decorated = resolvedLooks.get(i)?.look;

      if (cell.spillGhost) {
        ctx.save();
        ctx.strokeStyle = tokens.accent;
        ctx.globalAlpha = 0.35;
        ctx.lineWidth = 1;
        ctx.strokeRect(
          crispLine(cell.xPx, dpr),
          crispLine(cell.yPx, dpr),
          Math.max(0, cell.wPx - 1),
          Math.max(0, cell.hPx - 1),
        );
        ctx.restore();
      }

      if (cell.hasCommentDot) {
        ctx.fillStyle = tokens.warning;
        ctx.beginPath();
        ctx.moveTo(cell.xPx + cell.wPx - 6, cell.yPx);
        ctx.lineTo(cell.xPx + cell.wPx, cell.yPx);
        ctx.lineTo(cell.xPx + cell.wPx, cell.yPx + 6);
        ctx.closePath();
        ctx.fill();
        occupiedContentBoxes.push({
          x1: cell.xPx + cell.wPx - 8,
          y1: cell.yPx,
          x2: cell.xPx + cell.wPx,
          y2: cell.yPx + 8,
        });
      }

      if (decorated?.hideText || cell.text.length === 0) {
        continue;
      }

      this.paintClippedCellText(cell, decorated, padX, cellFonts.get(i) ?? DEFAULT_FONT, occupiedContentBoxes);
    }

    // Pass F: Interactive Cell Widgets (Checkboxes & Filter Buttons)
    for (const ov of paneOverlays) {
      if (ov.kind === Rsf1OverlayKind.Checkbox) {
        this.paintCellCheckbox(ov, dpr);
        const bx = Math.round(ov.xPx + (ov.wPx - 16) / 2);
        const by = Math.round(ov.yPx + (ov.hPx - 16) / 2);
        occupiedContentBoxes.push({ x1: bx - 2, y1: by - 2, x2: bx + 18, y2: by + 18 });
      } else if (ov.kind === Rsf1OverlayKind.FilterButton) {
        this.paintFilterButton(ov, dpr);
        occupiedContentBoxes.push({
          x1: ov.xPx - 2,
          y1: ov.yPx - 2,
          x2: ov.xPx + ov.wPx + 2,
          y2: ov.yPx + ov.hPx + 2,
        });
      }
    }

    // Pass G: Find active border, SpillBorder / #SPILL! dashed error outline, PageBreak, Selection 1px border,
    //         Active Cell 2px inner ring, Fill Handle, Marching Ants, 12-Color Peer Presence
    for (const ov of paneOverlays) {
      switch (ov.kind) {
        case Rsf1OverlayKind.FindMatch: {
          if ((ov.flags & Rsf1FindOverlayFlags.IsCurrentMatch) !== 0) {
            ctx.strokeStyle = tokens.findMatchBorder;
            ctx.lineWidth = 1.5;
            ctx.setLineDash([]);
            ctx.strokeRect(
              crispLine(ov.xPx, dpr),
              crispLine(ov.yPx, dpr),
              Math.max(0, ov.wPx - 1),
              Math.max(0, ov.hPx - 1),
            );
          }
          break;
        }
        case Rsf1OverlayKind.SpillBorder: {
          ctx.save();
          ctx.strokeStyle = ov.colorArgb !== 0 ? argbToRgba(ov.colorArgb) : tokens.accent;
          ctx.lineWidth = 1;
          ctx.setLineDash([]);
          ctx.strokeRect(
            crispLine(ov.xPx, dpr),
            crispLine(ov.yPx, dpr),
            Math.max(0, ov.wPx - 1),
            Math.max(0, ov.hPx - 1),
          );
          ctx.restore();
          break;
        }
        case Rsf1OverlayKind.SpillBlocked: {
          // Dashed #SPILL! indicator
          ctx.save();
          ctx.strokeStyle = tokens.error;
          ctx.lineWidth = 1.5;
          ctx.setLineDash([4, 3]);
          ctx.strokeRect(
            crispLine(ov.xPx + 0.5, dpr),
            crispLine(ov.yPx + 0.5, dpr),
            Math.max(0, ov.wPx - 1),
            Math.max(0, ov.hPx - 1),
          );
          ctx.restore();
          break;
        }
        case Rsf1OverlayKind.PageBreak: {
          ctx.save();
          ctx.strokeStyle = ov.colorArgb !== 0 ? argbToRgba(ov.colorArgb) : tokens.borderStrong;
          ctx.lineWidth = 1;
          ctx.setLineDash([4, 4]);
          ctx.beginPath();
          if ((ov.flags & 1) !== 0) {
            const px = crispLine(ov.xPx, dpr);
            ctx.moveTo(px, ov.yPx);
            ctx.lineTo(px, ov.yPx + ov.hPx);
          } else {
            const py = crispLine(ov.yPx, dpr);
            ctx.moveTo(ov.xPx, py);
            ctx.lineTo(ov.xPx + ov.wPx, py);
          }
          ctx.stroke();
          ctx.restore();
          break;
        }
        case Rsf1OverlayKind.Selection: {
          ctx.save();
          ctx.strokeStyle = tokens.accent;
          ctx.lineWidth = 1;
          ctx.setLineDash([]);
          ctx.strokeRect(
            crispLine(ov.xPx, dpr),
            crispLine(ov.yPx, dpr),
            Math.max(0, ov.wPx),
            Math.max(0, ov.hPx),
          );
          ctx.restore();
          break;
        }
        case Rsf1OverlayKind.ActiveCell: {
          // 2px Inner Ring (`DrawInnerRing` — never bleeds outside selection boundary!)
          ctx.save();
          ctx.strokeStyle = tokens.accent;
          ctx.lineWidth = 2;
          ctx.setLineDash([]);
          ctx.strokeRect(
            ov.xPx + 1,
            ov.yPx + 1,
            Math.max(0, ov.wPx - 2),
            Math.max(0, ov.hPx - 2),
          );
          ctx.restore();
          break;
        }
        default:
          break;
      }
    }

    // Fill Handle (8x8px with 1px fillHandleBorder — drawn after selection ring so corner is clean)
    for (const ov of paneOverlays) {
      if (
        ov.kind === Rsf1OverlayKind.Selection &&
        (ov.flags & Rsf1SelectionOverlayFlags.HasFillHandle) !== 0
      ) {
        const hx = Math.round(ov.xPx + ov.wPx - 4);
        const hy = Math.round(ov.yPx + ov.hPx - 4);
        ctx.fillStyle = tokens.fillHandleBorder;
        ctx.fillRect(hx - 1, hy - 1, 10, 10);
        ctx.fillStyle = tokens.accent;
        ctx.fillRect(hx, hy, 8, 8);
      }
    }

    // MarchingAnts Copy/Cut Outline (4px solid gap underlay + 2px [4, 4] dashes — docs/DESIGN.md §3.3)
    for (const ov of paneOverlays) {
      if (ov.kind === Rsf1OverlayKind.MarchingAnts) {
        ctx.save();
        // 1) 4px solid MarchingAntsGapColor underlay so dashes read cleanly over blue selection & Dark Mode!
        ctx.strokeStyle = tokens.marchingAntsGap;
        ctx.lineWidth = 4;
        ctx.setLineDash([]);
        ctx.strokeRect(ov.xPx + 1, ov.yPx + 1, Math.max(0, ov.wPx - 2), Math.max(0, ov.hPx - 2));

        // 2) 2px dashed stroke
        ctx.strokeStyle = tokens.marchingAnts;
        ctx.lineWidth = 2;
        ctx.setLineDash([4, 4]);
        ctx.lineDashOffset = this.reducedMotion ? 0 : -this.marchingAntsOffset;
        ctx.strokeRect(ov.xPx + 1, ov.yPx + 1, Math.max(0, ov.wPx - 2), Math.max(0, ov.hPx - 2));
        ctx.restore();
      }
    }

    // 12-Color Peer Presence Overlays + Collision-Aware Compact Name Tags
    for (const ov of paneOverlays) {
      if (ov.kind === Rsf1OverlayKind.PeerPresence) {
        this.paintPeerPresence(ov, clipRect, occupiedContentBoxes);
      }
    }
  }

  private paintDataBarOverlay(ov: Rsf1OverlayCmd, dpr: number): void {
    if (ov.wPx <= 0 || ov.hPx <= 0) return;
    const ctx = this.ctx;
    const { a, r, g, b } = unpackArgb(ov.colorArgb >>> 0);
    if (a === 0 && ov.colorArgb === 0) return;

    // Keep opaque OpenXML DataBar colors translucent (0.32 alpha) so foreground cell text
    // maintains >= 4.5:1 WCAG contrast in both Light Mode and Dark Mode.
    const fillAlpha = a >= 255 ? 0.32 : Number((a / 255).toFixed(4));
    const radius = Math.min(2, ov.wPx / 2, ov.hPx / 2);

    ctx.save();
    this.traceRoundedRect(ov.xPx, ov.yPx, ov.wPx, ov.hPx, radius);
    ctx.fillStyle = `rgba(${r}, ${g}, ${b}, ${fillAlpha})`;
    ctx.fill();

    if ((ov.flags & Rsf1DataBarOverlayFlags.HasBorder) !== 0 && ov.wPx >= 2 && ov.hPx >= 2) {
      const strokeAlpha = a >= 255 ? 0.85 : Math.min(1, fillAlpha + 0.35);
      this.traceRoundedRect(
        crispLine(ov.xPx, dpr),
        crispLine(ov.yPx, dpr),
        Math.max(0, ov.wPx - 1),
        Math.max(0, ov.hPx - 1),
        radius,
      );
      ctx.strokeStyle = `rgba(${r}, ${g}, ${b}, ${strokeAlpha})`;
      ctx.lineWidth = 1;
      ctx.setLineDash([]);
      ctx.stroke();
    }
    ctx.restore();
  }

  private paintClippedCellText(
    cell: Rsf1CellCmd,
    look:
      | NonNullable<ReturnType<PluginRegistry['resolveCellLook']>>
      | undefined,
    basePadX: number,
    font: CellFont,
    occupiedContentBoxes?: ContentOcclusionBox[],
  ): void {
    const ctx = this.ctx;
    const decoratorIndent = Math.max(0, look?.textIndentLeft ?? 0);
    const styleIndent = cell.indentLevel * 10;
    const filterRightPad = cell.hasFilterBtn ? 22 : 0;

    // ReoGrid NOTICE.md 2026-10-18: left text indent moves the text box whole and shrinks wrap/align width!
    const boxX = cell.xPx + basePadX + decoratorIndent + styleIndent;
    const boxW = Math.max(0, cell.wPx - basePadX * 2 - decoratorIndent - styleIndent - filterRightPad);
    if (boxW <= 1) return;

    const fgColor =
      look?.textColor !== undefined
        ? typeof look.textColor === 'number'
          ? argbToRgba(look.textColor)
          : look.textColor
        : argbToRgba(cell.fgArgb);

    const isBold = cell.bold || Boolean(look?.addFontStyles?.bold);
    const isItalic = cell.italic || Boolean(look?.addFontStyles?.italic);
    const isUnderline = cell.underline || Boolean(look?.addFontStyles?.underline);
    const isStrike = cell.strike || Boolean(look?.addFontStyles?.strikethrough);

    const fontSizePx = font.sizePx;
    const lineHeightPx = fontSizePx * 1.5; // >= 1.45 so Vietnamese stacked diacritics (Ấ, Ể, Ỡ, ệ) never clip!
    const scale = fontSizePx / DEFAULT_FONT.sizePx;
    const family = font.family ? `"${font.family}", ` : '';
    const weight = isBold ? '600' : '400';
    const italicPrefix = isItalic ? 'italic ' : '';

    ctx.save();
    ctx.beginPath();
    ctx.rect(
      cell.xPx + 1,
      cell.yPx + 1,
      Math.max(0, cell.wPx - 2 - filterRightPad),
      Math.max(0, cell.hPx - 2),
    );
    ctx.clip();

    ctx.fillStyle = fgColor;
    ctx.strokeStyle = fgColor;
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'left';

    const lines = cell.wrap ? this.wrapTextToLines(cell.text, boxW, `${italicPrefix}${weight} ${fontSizePx}px ${family}${UI_FONT_STACK}`) : [cell.text];
    const totalTextH = lines.length * lineHeightPx;

    let startCenterY: number;
    if (cell.vAlign === Rsf1VAlign.Top) {
      startCenterY = cell.yPx + 4 + lineHeightPx / 2;
    } else if (cell.vAlign === Rsf1VAlign.Bottom) {
      startCenterY = cell.yPx + cell.hPx - 4 - totalTextH + lineHeightPx / 2;
    } else {
      startCenterY = cell.yPx + (cell.hPx - totalTextH) / 2 + lineHeightPx / 2;
    }

    for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
      const line = lines[lineIdx]!;
      const runs = splitCjkTextRuns(line);
      let lineWidth = 0;
      const runWidths: number[] = [];

      for (const run of runs) {
        ctx.font = `${italicPrefix}${weight} ${fontSizePx}px ${family}${run.isCjk ? CJK_FONT_STACK : UI_FONT_STACK}`;
        const w = ctx.measureText(run.text).width;
        runWidths.push(w);
        lineWidth += w;
      }

      let drawX = boxX;
      if (cell.hAlign === Rsf1HAlign.Center) {
        drawX = boxX + Math.max(0, (boxW - lineWidth) / 2);
      } else if (cell.hAlign === Rsf1HAlign.Right) {
        drawX = boxX + Math.max(0, boxW - lineWidth);
      }

      const centerY = startCenterY + lineIdx * lineHeightPx;
      let cursorX = drawX;
      for (let rIdx = 0; rIdx < runs.length; rIdx++) {
        const run = runs[rIdx]!;
        ctx.font = `${italicPrefix}${weight} ${fontSizePx}px ${family}${run.isCjk ? CJK_FONT_STACK : UI_FONT_STACK}`;
        ctx.fillText(run.text, cursorX, centerY);
        cursorX += runWidths[rIdx]!;
      }

      if (occupiedContentBoxes && lineWidth > 0) {
        const glyphLeft = Math.max(cell.xPx, drawX - 1);
        const glyphRight = Math.min(cell.xPx + cell.wPx, drawX + Math.min(boxW, lineWidth) + 1);
        const glyphTop = Math.max(cell.yPx, centerY - 7 * scale);
        const glyphBottom = Math.min(cell.yPx + cell.hPx, centerY + 7 * scale);
        if (glyphRight > glyphLeft && glyphBottom > glyphTop) {
          occupiedContentBoxes.push({
            x1: glyphLeft,
            y1: glyphTop,
            x2: glyphRight,
            y2: glyphBottom,
          });
        }
      }

      if (isUnderline && lineWidth > 0) {
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(drawX, centerY + 6 * scale);
        ctx.lineTo(drawX + Math.min(boxW, lineWidth), centerY + 6 * scale);
        ctx.stroke();
      }
      if (isStrike && lineWidth > 0) {
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(drawX, centerY);
        ctx.lineTo(drawX + Math.min(boxW, lineWidth), centerY);
        ctx.stroke();
      }
    }

    ctx.restore();
  }

  private wrapTextToLines(
    raw: string,
    maxWidth: number,
    font: string,
  ): string[] {
    const ctx = this.ctx;
    ctx.font = font;
    const paragraphs = raw.split(/\r?\n/);
    const lines: string[] = [];

    for (const para of paragraphs) {
      if (para.length === 0) {
        lines.push('');
        continue;
      }
      const words = para.split(/(\s+)/);
      let current = '';
      for (const token of words) {
        const candidate = current + token;
        if (current.length > 0 && ctx.measureText(candidate).width > maxWidth) {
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

  private paintBorderSegment(b: Rsf1BorderSegCmd, dpr: number): void {
    const ctx = this.ctx;
    ctx.save();
    ctx.strokeStyle = argbToRgba(b.colorArgb);
    ctx.lineWidth = Math.max(1, b.widthPx);

    if (b.lineStyle === Rsf1BorderLineStyle.Dashed) {
      ctx.setLineDash([4, 2]);
    } else if (b.lineStyle === Rsf1BorderLineStyle.Dotted || b.lineStyle === Rsf1BorderLineStyle.Hair) {
      ctx.setLineDash([1.5, 1.5]);
    } else {
      ctx.setLineDash([]);
    }

    const isOddWidth = Math.round(b.widthPx) % 2 === 1;
    const x1 = isOddWidth ? crispLine(b.x1Px, dpr) : Math.round(b.x1Px);
    const y1 = isOddWidth ? crispLine(b.y1Px, dpr) : Math.round(b.y1Px);
    const x2 = isOddWidth ? crispLine(b.x2Px, dpr) : Math.round(b.x2Px);
    const y2 = isOddWidth ? crispLine(b.y2Px, dpr) : Math.round(b.y2Px);

    if (b.lineStyle === Rsf1BorderLineStyle.Double) {
      ctx.lineWidth = 1;
      const isHorizontal = Math.abs(b.y1Px - b.y2Px) < 0.5;
      ctx.beginPath();
      if (isHorizontal) {
        ctx.moveTo(x1, crispLine(b.y1Px - 1, dpr));
        ctx.lineTo(x2, crispLine(b.y2Px - 1, dpr));
        ctx.moveTo(x1, crispLine(b.y1Px + 1, dpr));
        ctx.lineTo(x2, crispLine(b.y2Px + 1, dpr));
      } else {
        ctx.moveTo(crispLine(b.x1Px - 1, dpr), y1);
        ctx.lineTo(crispLine(b.x2Px - 1, dpr), y2);
        ctx.moveTo(crispLine(b.x1Px + 1, dpr), y1);
        ctx.lineTo(crispLine(b.x2Px + 1, dpr), y2);
      }
      ctx.stroke();
    } else {
      ctx.beginPath();
      ctx.moveTo(x1, y1);
      ctx.lineTo(x2, y2);
      ctx.stroke();
    }
    ctx.restore();
  }

  private paintCellCheckbox(ov: Rsf1OverlayCmd, dpr: number): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const checked = (ov.flags & Rsf1CheckboxOverlayFlags.Checked) !== 0;
    const boxSize = 16;
    const bx = Math.round(ov.xPx + (ov.wPx - boxSize) / 2);
    const by = Math.round(ov.yPx + (ov.hPx - boxSize) / 2);

    ctx.save();
    this.traceRoundedRect(bx + 0.5 / dpr, by + 0.5 / dpr, boxSize - 1, boxSize - 1, 4);
    if (checked) {
      ctx.fillStyle = tokens.accentStrong;
      ctx.fill();
      ctx.strokeStyle = tokens.onAccent;
      ctx.lineWidth = 1.8;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.beginPath();
      ctx.moveTo(bx + 4, by + 8.3);
      ctx.lineTo(bx + 6.8, by + 11.2);
      ctx.lineTo(bx + 12, by + 5.2);
      ctx.stroke();
    } else {
      ctx.fillStyle = tokens.cellBg;
      ctx.fill();
      ctx.strokeStyle = tokens.controlBorder; // WCAG >= 3.0:1
      ctx.lineWidth = 1.25;
      ctx.stroke();
    }
    ctx.restore();
  }

  private paintFilterButton(ov: Rsf1OverlayCmd, dpr: number): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const isActive = (ov.flags & Rsf1FilterOverlayFlags.ActiveFilter) !== 0;
    const sortAsc = (ov.flags & Rsf1FilterOverlayFlags.SortAsc) !== 0;
    const sortDesc = (ov.flags & Rsf1FilterOverlayFlags.SortDesc) !== 0;

    ctx.save();
    this.traceRoundedRect(
      crispLine(ov.xPx, dpr),
      crispLine(ov.yPx, dpr),
      ov.wPx - 1,
      ov.hPx - 1,
      4,
    );
    ctx.fillStyle = isActive || sortAsc || sortDesc ? tokens.selectedHeaderBg : tokens.headerBg;
    ctx.fill();
    ctx.strokeStyle = isActive ? tokens.accent : tokens.borderStrong;
    ctx.lineWidth = 1;
    ctx.stroke();

    // Draw crisp funnel icon scaled from ICONS.filter geometry
    const cx = ov.xPx + ov.wPx / 2;
    const cy = ov.yPx + ov.hPx / 2;
    ctx.strokeStyle = isActive || sortAsc || sortDesc ? tokens.accentText : tokens.labelText;
    ctx.lineWidth = 1.4;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    if (typeof Path2D !== 'undefined') {
      ctx.save();
      ctx.translate(ov.xPx + 3, ov.yPx + 3);
      ctx.scale(12 / 24, 12 / 24);
      const p = new Path2D(ICONS.filter);
      (ctx as unknown as CanvasRenderingContext2D).stroke(p);
      ctx.restore();
    } else {
      ctx.moveTo(cx - 4.5, cy - 3.5);
      ctx.lineTo(cx + 4.5, cy - 3.5);
      ctx.lineTo(cx + 1.2, cy + 0.5);
      ctx.lineTo(cx + 1.2, cy + 4);
      ctx.lineTo(cx - 1.2, cy + 3);
      ctx.lineTo(cx - 1.2, cy + 0.5);
      ctx.closePath();
      ctx.stroke();
    }
    ctx.restore();
  }

  private paintPeerPresence(
    ov: Rsf1OverlayCmd,
    clipRect: PaneClipRect,
    occupiedContentBoxes: readonly ContentOcclusionBox[],
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const slot = ov.flags & Rsf1PeerOverlayFlags.ColorSlotMask;
    const peerColor = getPeerPresenceColor(slot);
    const borderHex = tokens.mode === 'dark' ? peerColor.borderDark : peerColor.borderLight;

    ctx.save();
    ctx.strokeStyle = borderHex;
    ctx.lineWidth = 2;
    ctx.setLineDash([]);
    ctx.strokeRect(
      ov.xPx + 1,
      ov.yPx + 1,
      Math.max(0, ov.wPx - 2),
      Math.max(0, ov.hPx - 2),
    );

    // Collision-aware Compact Name Pill: 15px tall, 5px horizontal pad, 11px/600 UI font.
    // Picks a corner/edge slot that avoids covering text in the cell above or Row 0!
    const intersectsClip =
      ov.xPx < clipRect.x + clipRect.w &&
      ov.xPx + ov.wPx > clipRect.x &&
      ov.yPx < clipRect.y + clipRect.h &&
      ov.yPx + ov.hPx > clipRect.y;

    if (
      intersectsClip &&
      (ov.flags & Rsf1PeerOverlayFlags.ShowNameTag) !== 0 &&
      ov.label.length > 0
    ) {
      ctx.font = `600 11px ${UI_FONT_STACK}`;
      const labelText = ov.label.length > 24 ? `${ov.label.slice(0, 23)}…` : ov.label;
      const textW = ctx.measureText(labelText).width;
      const tagW = Math.min(Math.max(16, clipRect.w - 2), Math.ceil(textW + 10));
      const tagH = 15;

      const minX = clipRect.x;
      const maxX = Math.max(clipRect.x, clipRect.x + clipRect.w - tagW);
      const minY = clipRect.y;
      const maxY = Math.max(clipRect.y, clipRect.y + clipRect.h - tagH);
      const clampX = (x: number): number => Math.max(minX, Math.min(maxX, Math.round(x)));
      const clampY = (y: number): number => Math.max(minY, Math.min(maxY, Math.round(y)));

      const candidates: {
        readonly x: number;
        readonly y: number;
        readonly r: readonly [number, number, number, number];
      }[] = [];

      // 1. Straddle top-right / top-left along the 15px text-free inter-row corridor (`ov.yPx - 8 .. ov.yPx + 7`)
      if (ov.yPx - 8 >= clipRect.y) {
        candidates.push({
          x: clampX(ov.xPx + ov.wPx - tagW - 2),
          y: clampY(ov.yPx - 8),
          r: [4, 4, 4, 4],
        });
        candidates.push({
          x: clampX(ov.xPx + 2),
          y: clampY(ov.yPx - 8),
          r: [4, 4, 4, 4],
        });
      }
      // 2. Classic docked above-left / above-right when cell above is blank
      if (ov.yPx - tagH >= clipRect.y) {
        candidates.push({
          x: clampX(ov.xPx),
          y: clampY(ov.yPx - tagH),
          r: [4, 4, 4, 0],
        });
        candidates.push({
          x: clampX(ov.xPx + ov.wPx - tagW),
          y: clampY(ov.yPx - tagH),
          r: [4, 4, 0, 4],
        });
      }
      // 3. Inside top-right / bottom-right (protects Row 0 left-aligned header/data text!)
      candidates.push({
        x: clampX(ov.xPx + ov.wPx - tagW - 2),
        y: clampY(ov.yPx + 2),
        r: [3, 3, 3, 3],
      });
      if (ov.hPx >= tagH + 6) {
        candidates.push({
          x: clampX(ov.xPx + ov.wPx - tagW - 2),
          y: clampY(ov.yPx + ov.hPx - tagH - 2),
          r: [3, 3, 3, 3],
        });
      }
      // 4. Straddle bottom-right / bottom-left below peer box
      if (ov.yPx + ov.hPx + tagH - 7 <= clipRect.y + clipRect.h) {
        candidates.push({
          x: clampX(ov.xPx + ov.wPx - tagW - 2),
          y: clampY(ov.yPx + ov.hPx - 7),
          r: [4, 4, 4, 4],
        });
        candidates.push({
          x: clampX(ov.xPx + 2),
          y: clampY(ov.yPx + ov.hPx - 7),
          r: [4, 4, 4, 4],
        });
      }
      // 5. Inside top-left (fallback when cell contains right-aligned numbers on Row 0)
      candidates.push({
        x: clampX(ov.xPx + 2),
        y: clampY(ov.yPx + 2),
        r: [3, 3, 3, 3],
      });

      const scoreOverlap = (tx: number, ty: number): number => {
        const tx2 = tx + tagW;
        const ty2 = ty + tagH;
        let area = 0;
        for (const box of occupiedContentBoxes) {
          const ix = Math.min(tx2, box.x2) - Math.max(tx, box.x1);
          if (ix <= 0) continue;
          const iy = Math.min(ty2, box.y2) - Math.max(ty, box.y1);
          if (iy <= 0) continue;
          area += ix * iy;
        }
        return area;
      };

      let chosen = candidates[0]!;
      let bestScore = Number.POSITIVE_INFINITY;
      for (const cand of candidates) {
        const overlap = scoreOverlap(cand.x, cand.y);
        if (overlap === 0) {
          chosen = cand;
          bestScore = 0;
          break;
        }
        if (overlap < bestScore) {
          bestScore = overlap;
          chosen = cand;
        }
      }

      const [tl, tr, br, bl] = chosen.r;
      this.traceRoundedRect4(chosen.x, chosen.y, tagW, tagH, tl, tr, br, bl);
      ctx.fillStyle = peerColor.tagFill;
      ctx.fill();

      ctx.fillStyle = peerColor.tagText;
      ctx.textAlign = 'left';
      ctx.textBaseline = 'middle';
      ctx.fillText(labelText, chosen.x + 5, chosen.y + tagH / 2 + 0.5);
      // Record this tag in occupiedContentBoxes so a second peer nearby won't stack directly over it!
      (occupiedContentBoxes as ContentOcclusionBox[]).push({
        x1: chosen.x,
        y1: chosen.y,
        x2: chosen.x + tagW,
        y2: chosen.y + tagH,
      });
    }
    ctx.restore();
  }

  private collectSelectedHeaderAxes(
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    overlaysByPane: ReadonlyMap<number, readonly Rsf1OverlayCmd[]>,
    selectedRows: Set<number>,
    selectedCols: Set<number>,
  ): void {
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;

    for (const [paneId, list] of overlaysByPane.entries()) {
      const offX =
        paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight ? this.scrollX : 0;
      const offY =
        paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight ? this.scrollY : 0;

      for (const ov of list) {
        if (ov.kind !== Rsf1OverlayKind.Selection && ov.kind !== Rsf1OverlayKind.ActiveCell) {
          continue;
        }
        const contentX1 = ov.xPx - headerW + offX + 1;
        const contentX2 = ov.xPx + ov.wPx - headerW + offX - 1;
        const contentY1 = ov.yPx - headerH + offY + 1;
        const contentY2 = ov.yPx + ov.hPx - headerH + offY - 1;

        const c1 = this.backend.colAtContentX(sheetIdx, Math.max(0, contentX1)).col;
        const c2 = this.backend.colAtContentX(sheetIdx, Math.max(0, contentX2)).col;
        const r1 = this.backend.rowAtContentY(sheetIdx, Math.max(0, contentY1)).row;
        const r2 = this.backend.rowAtContentY(sheetIdx, Math.max(0, contentY2)).row;

        const range: CellRange = normalizeRange({
          startRow: r1,
          startCol: c1,
          endRow: r2,
          endCol: c2,
        });
        for (let r = range.startRow; r <= Math.min(range.endRow, range.startRow + 300); r++) {
          selectedRows.add(r);
        }
        for (let c = range.startCol; c <= Math.min(range.endCol, range.startCol + 150); c++) {
          selectedCols.add(c);
        }
      }
    }
  }

  private paintHeadersAndCorner(
    metrics: SheetLayoutMetrics,
    sheetIdx: number,
    vw: number,
    vh: number,
    frozenX: number,
    frozenY: number,
    isTableMode: boolean,
    selectedRows: ReadonlySet<number>,
    selectedCols: ReadonlySet<number>,
    dpr: number,
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;

    // Header surface backgrounds
    ctx.fillStyle = tokens.headerBg;
    ctx.fillRect(0, 0, vw, headerH);
    ctx.fillRect(0, 0, headerW, vh);

    // 1. Column Headers (Frozen left + Scrollable right)
    const drawColHeaderRange = (
      cStart: number,
      cEnd: number,
      scrollOffX: number,
      clipX: number,
      clipW: number,
    ): void => {
      if (clipW <= 0 || cStart > cEnd) return;
      ctx.save();
      ctx.beginPath();
      ctx.rect(clipX, 0, clipW, headerH);
      ctx.clip();

      ctx.font = `600 12px ${UI_FONT_STACK}`;
      ctx.textBaseline = 'middle';

      for (let c = cStart; c <= cEnd; c++) {
        if (this.backend.isColHidden(sheetIdx, c)) continue;
        const w = this.backend.getColWidthPx(sheetIdx, c);
        if (w <= 0) continue;
        const x = headerW + this.backend.getColOffsetPx(sheetIdx, c) - scrollOffX;
        if (x + w < clipX || x > clipX + clipW) continue;

        const isSel = selectedCols.has(c);
        if (isSel) {
          ctx.fillStyle = tokens.selectedHeaderBg;
          ctx.fillRect(x, 0, w, headerH);
          // 2px accent bar along bottom inner edge (docs/DESIGN.md §3.3)
          ctx.fillStyle = tokens.accent;
          ctx.fillRect(x, headerH - 2, w, 2);
        }

        ctx.strokeStyle = tokens.headBorder;
        ctx.lineWidth = 1;
        ctx.beginPath();
        const rx = crispLine(x + w, dpr);
        ctx.moveTo(rx, 0);
        ctx.lineTo(rx, headerH);
        ctx.stroke();

        ctx.fillStyle = isSel ? tokens.accentText : isTableMode ? tokens.cellText : tokens.headerText;
        const label = colIndexToLetters(c);
        if (isTableMode) {
          ctx.textAlign = 'left';
          ctx.fillText(label, x + 10, headerH / 2 + 0.5);
        } else {
          ctx.textAlign = 'center';
          ctx.fillText(label, x + w / 2, headerH / 2 + 0.5);
        }
      }
      ctx.restore();
    };

    if (metrics.frozenCols > 0) {
      drawColHeaderRange(0, metrics.frozenCols - 1, 0, headerW, frozenX - headerW);
    }
    const firstScrollCol = Math.max(
      metrics.frozenCols,
      this.backend.colAtContentX(sheetIdx, metrics.frozenWidthPx + this.scrollX).col,
    );
    const lastScrollCol = Math.min(
      metrics.colCount - 1,
      this.backend.colAtContentX(sheetIdx, metrics.frozenWidthPx + this.scrollX + (vw - frozenX) + 120).col,
    );
    drawColHeaderRange(firstScrollCol, lastScrollCol, this.scrollX, frozenX, vw - frozenX);

    // 2. Row Headers (Frozen top + Scrollable bottom)
    const drawRowHeaderRange = (
      rStart: number,
      rEnd: number,
      scrollOffY: number,
      clipY: number,
      clipH: number,
    ): void => {
      if (clipH <= 0 || rStart > rEnd) return;
      ctx.save();
      ctx.beginPath();
      ctx.rect(0, clipY, headerW, clipH);
      ctx.clip();

      ctx.font = `600 11px ${UI_FONT_STACK}`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';

      for (let r = rStart; r <= rEnd; r++) {
        if (this.backend.isRowHidden(sheetIdx, r)) continue;
        const h = this.backend.getRowHeightPx(sheetIdx, r);
        if (h <= 0) continue;
        const y = headerH + this.backend.getRowOffsetPx(sheetIdx, r) - scrollOffY;
        if (y + h < clipY || y > clipY + clipH) continue;

        const isSel = selectedRows.has(r);
        if (isSel) {
          ctx.fillStyle = tokens.selectedHeaderBg;
          ctx.fillRect(0, y, headerW, h);
          // 2px accent bar along right inner edge
          ctx.fillStyle = tokens.accent;
          ctx.fillRect(headerW - 2, y, 2, h);
        }

        ctx.strokeStyle = tokens.headBorder;
        ctx.lineWidth = 1;
        ctx.beginPath();
        const by = crispLine(y + h, dpr);
        ctx.moveTo(0, by);
        ctx.lineTo(headerW, by);
        ctx.stroke();

        ctx.fillStyle = isSel ? tokens.accentText : tokens.headerText;
        ctx.fillText(String(r + 1), headerW / 2, y + h / 2 + 0.5);
      }
      ctx.restore();
    };

    if (metrics.frozenRows > 0) {
      drawRowHeaderRange(0, metrics.frozenRows - 1, 0, headerH, frozenY - headerH);
    }
    const firstScrollRow = Math.max(
      metrics.frozenRows,
      this.backend.rowAtContentY(sheetIdx, metrics.frozenHeightPx + this.scrollY).row,
    );
    const lastScrollRow = Math.min(
      metrics.rowCount - 1,
      this.backend.rowAtContentY(sheetIdx, metrics.frozenHeightPx + this.scrollY + (vh - frozenY) + 30).row,
    );
    drawRowHeaderRange(firstScrollRow, lastScrollRow, this.scrollY, frozenY, vh - frozenY);

    // 3. Lead Select-All Corner (8x8px flat right-triangle inset 4px — docs/DESIGN.md §3.3 & §4.2)
    ctx.fillStyle = tokens.headerBg;
    ctx.fillRect(0, 0, headerW, headerH);
    ctx.fillStyle = tokens.leadTriangle;
    ctx.beginPath();
    ctx.moveTo(headerW - 4, headerH - 12);
    ctx.lineTo(headerW - 4, headerH - 4);
    ctx.lineTo(headerW - 12, headerH - 4);
    ctx.closePath();
    ctx.fill();

    // Header outer divider hairlines
    ctx.strokeStyle = tokens.headBorder;
    ctx.lineWidth = 1;
    ctx.beginPath();
    const hLineY = crispLine(headerH, dpr);
    const vLineX = crispLine(headerW, dpr);
    ctx.moveTo(0, hLineY);
    ctx.lineTo(vw, hLineY);
    ctx.moveTo(vLineX, 0);
    ctx.lineTo(vLineX, vh);
    ctx.stroke();
  }

  private paintFloatingScrollbars(
    metrics: SheetLayoutMetrics,
    vw: number,
    vh: number,
    frozenX: number,
    frozenY: number,
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const trackH = Math.max(0, vh - frozenY - 12);
    const scrollableContentH = Math.max(1, metrics.totalContentHeightPx - metrics.frozenHeightPx);
    const visibleContentH = Math.max(1, vh - frozenY);

    if (scrollableContentH > visibleContentH && trackH > 24) {
      const thumbH = Math.max(28, Math.min(trackH, (visibleContentH / scrollableContentH) * trackH));
      const maxScrollY = Math.max(1, scrollableContentH - visibleContentH);
      const ratioY = Math.min(1, Math.max(0, this.scrollY / maxScrollY));
      const thumbY = frozenY + 3 + ratioY * (trackH - thumbH);

      ctx.fillStyle =
        this.hoverScrollAxis === 'y' ? tokens.scrollThumbHover : tokens.scrollThumb;
      this.traceRoundedRect(vw - 9, thumbY, 6, thumbH, 3);
      ctx.fill();
    }

    const trackW = Math.max(0, vw - frozenX - 12);
    const scrollableContentW = Math.max(1, metrics.totalContentWidthPx - metrics.frozenWidthPx);
    const visibleContentW = Math.max(1, vw - frozenX);

    if (scrollableContentW > visibleContentW && trackW > 24) {
      const thumbW = Math.max(28, Math.min(trackW, (visibleContentW / scrollableContentW) * trackW));
      const maxScrollX = Math.max(1, scrollableContentW - visibleContentW);
      const ratioX = Math.min(1, Math.max(0, this.scrollX / maxScrollX));
      const thumbX = frozenX + 3 + ratioX * (trackW - thumbW);

      ctx.fillStyle =
        this.hoverScrollAxis === 'x' ? tokens.scrollThumbHover : tokens.scrollThumb;
      this.traceRoundedRect(thumbX, vh - 9, thumbW, 6, 3);
      ctx.fill();
    }
  }

  private traceRoundedRect(x: number, y: number, w: number, h: number, r: number): void {
    this.traceRoundedRect4(x, y, w, h, r, r, r, r);
  }

  private traceRoundedRect4(
    x: number,
    y: number,
    w: number,
    h: number,
    tl: number,
    tr: number,
    br: number,
    bl: number,
  ): void {
    const ctx = this.ctx;
    const q = ctx.quadraticCurveTo ? ctx.quadraticCurveTo.bind(ctx) : ( _cx: number, _cy: number, ex: number, ey: number ) => ctx.lineTo(ex, ey);
    ctx.beginPath();
    ctx.moveTo(x + tl, y);
    ctx.lineTo(x + w - tr, y);
    if (tr > 0) q(x + w, y, x + w, y + tr);
    ctx.lineTo(x + w, y + h - br);
    if (br > 0) q(x + w, y + h, x + w - br, y + h);
    ctx.lineTo(x + bl, y + h);
    if (bl > 0) q(x, y + h, x, y + h - bl);
    ctx.lineTo(x, y + tl);
    if (tl > 0) q(x, y, x + tl, y);
    ctx.closePath();
  }

  private ensureMarchingAntsTimer(): void {
    if (this.antsTimer !== null || this.reducedMotion || this.disposed) return;
    // ~10fps phase advance per docs/DESIGN.md §3.3 (low CPU, crisp dash march)
    this.antsTimer = setInterval(() => {
      if (this.disposed || !this.hasActiveMarchingAnts || this.reducedMotion) {
        this.stopMarchingAntsTimer();
        return;
      }
      this.marchingAntsOffset = (this.marchingAntsOffset + 1) % 8;
      this.invalidate();
    }, 100);
  }

  private stopMarchingAntsTimer(): void {
    if (this.antsTimer !== null) {
      clearInterval(this.antsTimer);
      this.antsTimer = null;
    }
  }
}
