/**
 * @rspreadsheet/core — 4-Viewport 60 FPS HiDPI Canvas Renderer
 *
 * Implements docs/DESIGN.md with Skia GPU batching & overlay-only repaint caching:
 * - Scales by `devicePixelRatio` with crisp physical-pixel 1px lines at `(Math.round(x * dpr) + 0.5) / dpr`
 *   (razor-sharp on 100%, 125%, 150%, 175%, and 200% displays)
 * - Two-layer Offscreen Grid Cache (`baseLayer` + transparent `fgLayer`) for 0-FFI / 0-cell-redraw
 *   overlay-only repaints during 10fps Marching Ants, scrollbar hover, and pure selection moves
 * - 4-Viewport Freeze Panes clipping (`Top-Left`, `Top-Right`, `Bottom-Left`, `Bottom-Right`)
 * - 6px soft `FrozenEdgeShadow` (linear gradient, shown ONLY when scrolled past freeze line)
 * - `SelectionFillUnderContent = true`, 2px inner Active Cell ring, 8x8 Fill Handle
 * - `MarchingAnts` copy/cut outline with 4px `marchingAntsGap` solid underlay (paused on reduced-motion,
 *   `document.hidden` / `visibilitychange`, and window `blur`)
 * - 12-color WCAG Peer Presence borders & 18px `4-4-4-0` rounded name tags clamped inside viewport
 * - `#SPILL!` dashed blocked range outline, interactive cell checkboxes, hoisted Path2D filter buttons, comment dots
 * - `CellDecoratorPlugin` (`PluginRegistry.resolveCellLook` + `paintCellDecorations`) strictly gated on `hasCellDecorators`
 * - CJK run-by-run baseline-aligned font fallback (`splitCjkTextRuns`) + bounded LRU text measurement/wrap caches
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  CJK_FONT_STACK,
  ICONS,
  MONO_FONT_STACK,
  UI_FONT_STACK,
  argbToRgba,
  crispLine,
  cssColorToArgb,
  getPeerPresenceColor,
  normalizeDisplayFontFamily,
  resolveThemeTokens,
  snapTextCoord,
  unpackArgb,
  type CanvasThemeTokens,
  type ThemeMode,
} from '@rspreadsheet/theme';
import type {
  CellCoord,
  CellLookContext,
  CellRange,
  CellRect,
  DecoratorCanvasContext,
  PluginRegistry,
} from '@rspreadsheet/plugin-sdk';
import { colIndexToLetters, formatNumberForLocale, normalizeRange } from './clipboard.js';
import {
  hasCellDecorators,
  type BackendOverlayState,
  type MediaAsset,
  type SheetBackend,
  type SheetDrawingItem,
  type SheetLayoutMetrics,
  type SheetViewFlags,
} from './backend.js';
import { resolveDvChipColors } from './dv-chips.js';
import {
  DrawingLayer,
  sortDrawingsByZOrder,
  type DrawingFrameContext,
  type DrawingLayerOptions,
  type DrawingPaneSpec,
} from './drawing-layer.js';
import { getFormulaRefColor, type FormulaRefHighlight } from './formula-refs.js';
import type { DataValidation } from './rules.js';

export interface PageBreakGridOverlay {
  readonly sheetIndex: number;
  readonly printArea: CellRange | null;
  readonly explicitPrintArea: CellRange | null;
  readonly rowBreaks: readonly number[];
  readonly colBreaks: readonly number[];
  /** The breaks among `rowBreaks` and `colBreaks` the user set: drawn solid, the automatic ones dashed. */
  readonly manualRowBreaks?: readonly number[];
  readonly manualColBreaks?: readonly number[];
  /** Where a break being dragged would land; `null` over a place that removes it. */
  readonly dragged?: { readonly axis: 'row' | 'col'; readonly from: number; readonly to: number | null };
  /** `'page-break'` renders Excel Page Break Preview (exterior gray mask, 2px blue frame, and centered `Trang X` watermarks). */
  readonly mode?: 'normal-breaks' | 'page-break';
  readonly pageOrder?: 'down-then-over' | 'over-then-down';
  readonly pageWatermarkTemplate?: string;
}

export interface DrawingSelectionOverlay {
  readonly sheetIndex: number;
  readonly id: number;
  /** Where it is being dragged to. */
  readonly placement: DrawingRect | null;
}

export interface DragMovePreviewOverlay {
  readonly sheetIndex: number;
  readonly range: CellRange;
}

const FORMULA_ERROR_TEXTS = new Set([
  '#N/A',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#CALC!',
  '#SPILL!',
  '#NULL!',
]);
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
  createEmptyCellGeom,
  type Rsf1BorderSegCmd,
  type Rsf1CellCmd,
  type Rsf1CellGeom,
  type Rsf1OverlayCmd,
} from './rsf1.js';
import { RULE_ICON_SETS, paintRuleIcon } from './rule-icons.js';
import {
  SCROLLBAR_GUTTER_PX,
  computeDockedScrollbarLayout,
  computeSmartEffectiveScrollMetrics,
  measureSmartUsedSpanOffsets,
  type DockedScrollbarLayout,
  type ScrollbarAxis,
  type SmartUsedSpanOffsets,
} from './scrollbar.js';
import {
  drawingFrame,
  drawingHandles,
  placedDrawing,
  sameDrawingFrame,
  type DrawingRect,
} from './drawing-geometry.js';
import { CJK_CHAR_RE, splitCjkTextRuns, wrapText, type TextRunSegment } from './text-wrap.js';

export {
  CJK_FONT_STACK,
  MONO_FONT_STACK,
  UI_FONT_STACK,
  crispLine,
  normalizeDisplayFontFamily,
  snapTextCoord,
};

/** Returns the logical lineWidth of an exact 1-physical-pixel hairline at `dpr`. */
function crispHairlineWidth(dpr: number): number {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  return 1 / safeDpr;
}

/** Snaps a coordinate to either a physical pixel center (odd physical width) or edge (even physical width). */
function crispBorderCoord(coordPx: number, isOddPhysical: boolean, dpr: number): number {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  return isOddPhysical
    ? (Math.round(coordPx * safeDpr) + 0.5) / safeDpr
    : Math.round(coordPx * safeDpr) / safeDpr;
}

function resolvePhysicalStroke(
  logicalWidthPx: number,
  dpr: number,
): { readonly strokeWidth: number; readonly isOddPhysical: boolean } {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  const physW = logicalWidthPx <= 1 ? 1 : Math.max(1, Math.round(logicalWidthPx * safeDpr));
  return {
    strokeWidth: physW / safeDpr,
    isOddPhysical: (physW & 1) === 1,
  };
}

const ARGB_RGBA_CACHE_MAX = 512;
const argbRgbaCache = new Map<number, string>();

/** Bounded u32 ARGB -> CSS `rgba(...)` cache avoiding repeated `toFixed(4)` formatting per cell. */
export function cachedArgbToRgba(argb: number): string {
  const key = argb >>> 0;
  const hit = argbRgbaCache.get(key);
  if (hit !== undefined) return hit;
  const formatted = argbToRgba(key);
  if (argbRgbaCache.size >= ARGB_RGBA_CACHE_MAX) {
    const oldest = argbRgbaCache.keys().next().value;
    if (oldest !== undefined) argbRgbaCache.delete(oldest);
  }
  argbRgbaCache.set(key, formatted);
  return formatted;
}

let cachedFilterIconPath: Path2D | null | undefined;
function getFilterIconPath(): Path2D | null {
  if (cachedFilterIconPath !== undefined) return cachedFilterIconPath;
  cachedFilterIconPath = typeof Path2D !== 'undefined' ? new Path2D(ICONS.filter) : null;
  return cachedFilterIconPath;
}

/** Portable structural 2D context interface (works with real HTMLCanvasElement & headless Node test mocks). */
export interface Canvas2DContextLike extends DecoratorCanvasContext {
  globalCompositeOperation?: GlobalCompositeOperation;
  font: string;
  textAlign: CanvasTextAlign;
  textBaseline: CanvasTextBaseline;
  lineCap: CanvasLineCap;
  lineJoin: CanvasLineJoin;
  lineDashOffset: number;
  clearRect(x: number, y: number, w: number, h: number): void;
  setTransform(a: number, b: number, c: number, d: number, e: number, f: number): void;
  translate(x: number, y: number): void;
  rotate?(angle: number): void;
  scale(x: number, y: number): void;
  setLineDash(segments: number[]): void;
  stroke(path?: Path2D): void;
  fillText(text: string, x: number, y: number, maxWidth?: number): void;
  measureText(text: string): { readonly width: number };
  createLinearGradient(
    x0: number,
    y0: number,
    x1: number,
    y1: number,
  ): CanvasGradient;
  quadraticCurveTo?(cpx: number, cpy: number, x: number, y: number): void;
  ellipse?(
    x: number,
    y: number,
    radiusX: number,
    radiusY: number,
    rotation: number,
    startAngle: number,
    endAngle: number,
    counterclockwise?: boolean,
  ): void;
  drawImage?(image: unknown, dx: number, dy: number): void;
  drawImage?(image: unknown, dx: number, dy: number, dw: number, dh: number): void;
  drawImage?(
    image: unknown,
    sx: number,
    sy: number,
    sw: number,
    sh: number,
    dx: number,
    dy: number,
    dw: number,
    dh: number,
  ): void;
}

export interface CanvasElementLike {
  width: number;
  height: number;
  style?: { width: string; height: string };
  getContext(contextId: '2d', options?: unknown): Canvas2DContextLike | null;
}

export interface VisibilityDocumentLike {
  readonly hidden?: boolean;
  addEventListener?(type: string, listener: () => void): void;
  removeEventListener?(type: string, listener: () => void): void;
  readonly fonts?: {
    addEventListener?(type: string, listener: () => void): void;
    removeEventListener?(type: string, listener: () => void): void;
  };
}

export interface FocusWindowLike {
  addEventListener?(type: string, listener: () => void): void;
  removeEventListener?(type: string, listener: () => void): void;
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
  /** Optional offscreen canvas factory for grid-layer caching (auto-detected in browsers). */
  readonly createOffscreenCanvas?: (width: number, height: number) => CanvasElementLike | null;
  /** Optional document handle for `visibilitychange` pause (defaults to global `document`). */
  readonly doc?: VisibilityDocumentLike | null;
  /** Optional window handle for `blur`/`focus` pause (defaults to global `window`). */
  readonly win?: FocusWindowLike | null;
  /** Optional drawing/image decode cache overrides (LRU cap, byte budget, custom decoder). */
  readonly drawingLayerOptions?: Partial<Omit<DrawingLayerOptions, 'onImageDecoded'>>;
}

const EMPTY_DRAWINGS: readonly SheetDrawingItem[] = Object.freeze([]);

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

/** Standard 96-DPI CSS point-to-pixel ratio (`96 / 72 = 4 / 3`) with crisp body-text snapping (`10pt -> 13.5px`, `11pt -> 14px`). */
const PX_PER_PT = 4 / 3;
const DEFAULT_FONT: CellFont = { sizePx: 13.5, family: '' };

function resolveDisplayFontSizePx(sizePtTimes100: number): number {
  const pt = sizePtTimes100 / 100;
  if (!Number.isFinite(pt) || pt <= 0) return DEFAULT_FONT.sizePx;
  if (pt >= 9.5 && pt <= 10.3) return 13.5;
  if (pt > 10.3 && pt <= 11.3) return 14;
  return Math.max(11, Math.round(pt * PX_PER_PT * 2) / 2);
}

const TEXT_WIDTH_CACHE_MAX = 4096;
const WRAPPED_LINES_CACHE_MAX = 1024;

interface ContentOcclusionBox {
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
}

interface TextPaintState {
  lastFont: string;
  lastFillStyle: string;
}

interface CellTextSpec {
  readonly boxX: number;
  readonly boxW: number;
  readonly filterRightPad: number;
  readonly uiFont: string;
  readonly cjkFont: string;
}

interface MeasuredRuns {
  readonly runs: readonly TextRunSegment[];
  readonly widths: readonly number[];
  readonly total: number;
}

interface TextSpill {
  readonly yPx: number;
  readonly drawX: number;
  readonly x1: number;
  readonly x2: number;
}

/** Without wrapping a line break shows as a space, so the canvas never draws a control glyph. */
function toSingleLine(text: string): string {
  return /[\r\n]/.test(text) ? text.replace(/\r?\n|\r/g, ' ') : text;
}

interface VisibleAxisEntry {
  readonly index: number;
  readonly offsetPx: number;
  readonly sizePx: number;
  readonly label: string;
}

interface VisibleAxisCache {
  readonly key: string;
  readonly frozen: readonly VisibleAxisEntry[];
  readonly scrollable: readonly VisibleAxisEntry[];
}

interface BorderBatch {
  readonly colorArgb: number;
  readonly widthPx: number;
  readonly lineStyle: number;
  readonly coords: number[];
}

interface GridLayerCacheState {
  readonly key: string;
  readonly backingW: number;
  readonly backingH: number;
  readonly sheetIdx: number;
  readonly metrics: SheetLayoutMetrics;
  readonly frozenX: number;
  readonly frozenY: number;
  readonly tableMode: boolean;
  readonly showFrozenRowShadow: boolean;
  readonly showFrozenColShadow: boolean;
  readonly hasOccupiedBoxes: boolean;
  readonly staticOverlaysByPane: Map<number, Rsf1OverlayCmd[]>;
  dynamicOverlaysByPane: Map<number, Rsf1OverlayCmd[]>;
  dynamicOverlayVersion: number;
  readonly occupiedBoxesByPane: Map<number, ContentOcclusionBox[]>;
}

const SINGLE_PANE_IDS: readonly number[] = [
  Rsf1PaneId.TopLeft,
  Rsf1PaneId.TopRight,
  Rsf1PaneId.BottomLeft,
  Rsf1PaneId.BottomRight,
];

function isDynamicOverlayKind(kind: number): boolean {
  return (
    kind === Rsf1OverlayKind.Selection ||
    kind === Rsf1OverlayKind.ActiveCell ||
    kind === Rsf1OverlayKind.MarchingAnts ||
    kind === Rsf1OverlayKind.FindMatch ||
    kind === Rsf1OverlayKind.PeerPresence
  );
}

function isStaticTopOverlayKind(kind: number): boolean {
  return (
    kind === Rsf1OverlayKind.SpillBorder ||
    kind === Rsf1OverlayKind.SpillBlocked ||
    kind === Rsf1OverlayKind.PageBreak
  );
}

function isCanvasElementLike(value: unknown): value is CanvasElementLike {
  return (
    typeof value === 'object' &&
    value !== null &&
    'getContext' in value &&
    typeof value.getContext === 'function'
  );
}

function createBrowserOffscreenCanvas(width: number, height: number): CanvasElementLike | null {
  if (typeof document !== 'undefined' && typeof document.createElement === 'function') {
    const c: unknown = document.createElement('canvas');
    if (isCanvasElementLike(c)) {
      c.width = width;
      c.height = height;
      return c;
    }
  }
  if (typeof OffscreenCanvas !== 'undefined') {
    const offscreen: unknown = new OffscreenCanvas(width, height);
    if (isCanvasElementLike(offscreen)) {
      return offscreen;
    }
  }
  return null;
}

export class CanvasViewportRenderer {
  private readonly canvas: CanvasElementLike;
  private readonly ctx: Canvas2DContextLike;
  private backend: SheetBackend;
  private tokens: CanvasThemeTokens;
  private defaultBgArgb: number;
  private themeVersion = 0;
  private pluginRegistry: PluginRegistry | null;
  private pluginVersion = 0;
  private pluginUnsubs: (() => void)[] = [];
  private reducedMotion: boolean;
  private readonly reqFrame: (cb: (ts: number) => void) => number;
  private readonly canFrame: (id: number) => void;
  private readonly offscreenFactory: ((width: number, height: number) => CanvasElementLike | null) | null;
  private readonly doc: VisibilityDocumentLike | null;
  private readonly win: FocusWindowLike | null;
  private readonly hostCleanups: (() => void)[] = [];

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
  private pageVisible = true;
  private windowFocused = true;
  private externalPaused = false;
  private hoverScrollAxis: ScrollbarAxis | null = null;
  private activeScrollAxis: ScrollbarAxis | null = null;
  private focusCrosshairEnabled = false;
  private formulaRefHighlights: readonly FormulaRefHighlight[] = [];
  private pageBreakOverlay: PageBreakGridOverlay | null = null;
  private dragMovePreview: DragMovePreviewOverlay | null = null;
  private drawingSelection: DrawingSelectionOverlay | null = null;
  private editedCell: (CellCoord & { readonly sheetIndex: number }) | null = null;
  private editedCellAt: { readonly x: number; readonly y: number } | null = null;
  private gridHasSpills = false;
  private listDvCache: { readonly key: string; readonly rules: readonly DataValidation[] } | null = null;
  private readonly drawingLayer: DrawingLayer;
  private lastDrawingSheetIdx = -1;
  private sheetDrawingsCache: { readonly key: string; readonly items: readonly SheetDrawingItem[] } | null = null;
  private sheetChangeUnsub: (() => void) | null = null;
  private readonly fetchMediaAsset = (mediaId: number): MediaAsset | null => {
    return this.backend.getMediaAsset?.(mediaId) ?? null;
  };
  private disposed = false;
  /** Called after each painted frame, for what is drawn beside the canvas. */
  onFrame: (() => void) | null = null;

  // Bounded LRU text measurement & wrapping caches
  private readonly textWidthCache = new Map<string, number>();
  private readonly wrappedLinesCache = new Map<string, readonly string[]>();
  private readonly fittedNumberCache = new Map<string, string | null>();

  // Visible axis layout caches (eliminates 150-250 WASM FFI calls/frame on unchanged scroll/layout)
  private colAxisCache: VisibleAxisCache | null = null;
  private rowAxisCache: VisibleAxisCache | null = null;

  // Single Opaque Offscreen Static Grid Cache (`alpha: false` -> 100% ClearType RGB Subpixel AA + 50% lower offscreen RAM!)
  private baseLayerCanvas: CanvasElementLike | null = null;
  private baseLayerCtx: Canvas2DContextLike | null = null;
  private gridCache: GridLayerCacheState | null = null;
  private pendingOverlayOnly = false;
  private _lastRenderUsedGridCache = false;
  private lockedHorizonWidthPx: number | null = null;
  private lockedHorizonHeightPx: number | null = null;
  private usedSpanCache: { readonly key: string; readonly offsets: SmartUsedSpanOffsets } | null = null;

  // Reusable scratch objects (0 per-cell GC allocations during 60 FPS scrolling)
  private readonly cellScratch = createEmptyCellCmd();
  private readonly geomScratch: Rsf1CellGeom = createEmptyCellGeom();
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
    this.defaultBgArgb = cssColorToArgb(this.tokens.cellBg) >>> 0;
    this.pluginRegistry = options.pluginRegistry ?? null;
    this.reducedMotion = Boolean(options.reducedMotion);
    this.reqFrame =
      options.requestFrame ??
      (typeof requestAnimationFrame === 'function'
        ? (cb) => requestAnimationFrame(cb)
        : (cb) => Number(setTimeout(() => cb(Date.now()), 16)));
    this.canFrame =
      options.cancelFrame ??
      (typeof cancelAnimationFrame === 'function'
        ? (id) => cancelAnimationFrame(id)
        : (id) => clearTimeout(id));
    this.offscreenFactory =
      typeof context.drawImage === 'function'
        ? (options.createOffscreenCanvas ?? createBrowserOffscreenCanvas)
        : null;
    this.doc =
      options.doc !== undefined
        ? options.doc
        : typeof document !== 'undefined'
          ? document
          : null;
    this.win =
      options.win !== undefined
        ? options.win
        : typeof window !== 'undefined'
          ? window
          : null;

    if (this.doc && typeof this.doc.hidden === 'boolean') {
      this.pageVisible = !this.doc.hidden;
    }

    this.drawingLayer = new DrawingLayer({
      charts: {
        read: (id) => this.backend.getChart?.(this.lastDrawingSheetIdx, id) ?? '',
        format: (code, values) => this.backend.formatValues?.(code, values) ?? values.map(String),
        createCanvas: (width, height) => this.offscreenFactory?.(width, height) ?? null,
      },
      ...options.drawingLayerOptions,
      onImageDecoded: () => {
        this.invalidateOverlay();
      },
    });

    this.bindPluginListeners();
    this.bindSheetChangeListener();
    this.bindHostLifecycleListeners();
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

  /** Whether the most recent rendered frame hit the offscreen static grid layer cache. */
  get lastRenderUsedGridCache(): boolean {
    return this._lastRenderUsedGridCache;
  }

  /** Number of decoded sheet drawing bitmaps currently resident in the bounded LRU cache. */
  get drawingCacheCount(): number {
    return this.drawingLayer.cachedBitmapCount;
  }

  /** Estimated decoded RGBA pixel memory currently held by the sheet drawing cache. */
  get drawingCacheBytes(): number {
    return this.drawingLayer.cachedDecodedBytes;
  }

  /** Immediately releases all decoded sheet drawing bitmaps (`bitmap.close()`). */
  clearDrawingCache(): void {
    this.drawingLayer.clear();
    this.sheetDrawingsCache = null;
  }

  /** Whether the 10fps Marching Ants timer is currently running (useful for diagnostics & tests). */
  get isMarchingAntsTimerActive(): boolean {
    return this.antsTimer !== null;
  }

  /** Whether host-driven animation pause (e.g. native modal dialog or native window focus loss) is active. */
  get isExternalPaused(): boolean {
    return this.externalPaused;
  }

  /** Pauses or resumes Marching Ants animations from an outer host (native Win32/macOS modal dialogs, focus loss). */
  setExternalPaused(paused: boolean): void {
    const next = Boolean(paused);
    if (this.externalPaused === next) return;
    this.externalPaused = next;
    if (next) {
      this.stopMarchingAntsTimer();
    } else if (this.canRunMarchingAnts()) {
      this.ensureMarchingAntsTimer();
    }
  }

  setBackend(backend: SheetBackend): void {
    this.backend = backend;
    this.lockedHorizonWidthPx = null;
    this.lockedHorizonHeightPx = null;
    this.usedSpanCache = null;
    this.listDvCache = null;
    this.lastDrawingSheetIdx = -1;
    this.sheetDrawingsCache = null;
    this.drawingLayer.clear();
    this.bindSheetChangeListener();
    this.invalidateGridLayerCache();
    this.invalidate();
  }

  setPluginRegistry(registry: PluginRegistry | null): void {
    this.pluginRegistry = registry;
    this.pluginVersion++;
    this.bindPluginListeners();
    this.invalidateGridLayerCache();
    this.invalidate();
  }

  setTheme(modeOrTokens: ThemeMode | CanvasThemeTokens): void {
    this.tokens =
      typeof modeOrTokens === 'string' ? resolveThemeTokens(modeOrTokens) : modeOrTokens;
    this.defaultBgArgb = cssColorToArgb(this.tokens.cellBg) >>> 0;
    this.themeVersion++;
    this.invalidateGridLayerCache();
    // Synchronous repaint on theme change guarantees 0 white flash or stale palette frames.
    this.renderNow();
  }

  setReducedMotion(reduced: boolean): void {
    this.reducedMotion = reduced;
    if (reduced) {
      this.stopMarchingAntsTimer();
      this.marchingAntsOffset = 0;
    } else if (this.canRunMarchingAnts()) {
      this.ensureMarchingAntsTimer();
    }
    this.invalidateOverlay();
  }

  setHoveredScrollbar(axis: 'x' | 'y' | null): void {
    if (this.hoverScrollAxis !== axis) {
      this.hoverScrollAxis = axis;
      this.invalidateOverlay();
    }
  }

  setActiveScrollbar(axis: 'x' | 'y' | null): void {
    if (this.activeScrollAxis !== axis) {
      this.activeScrollAxis = axis;
      this.invalidateOverlay();
    }
  }

  /** Locks the effective scrollable content span on `axis` during an active thumb drag to prevent mid-drag thumb jumps. */
  lockScrollbarHorizon(axis: ScrollbarAxis, totalContentSpanPx: number): void {
    if (!Number.isFinite(totalContentSpanPx) || totalContentSpanPx <= 0) return;
    if (axis === 'y') this.lockedHorizonHeightPx = totalContentSpanPx;
    else this.lockedHorizonWidthPx = totalContentSpanPx;
  }

  /** Releases any temporary thumb-drag horizon lock so effective scroll range settles back to usedRange + buffer. */
  unlockScrollbarHorizon(): void {
    if (this.lockedHorizonWidthPx !== null || this.lockedHorizonHeightPx !== null) {
      this.lockedHorizonWidthPx = null;
      this.lockedHorizonHeightPx = null;
      this.invalidateOverlay();
    }
  }

  /** Computes exact `14 CSS px` Google Sheets docked scrollbar geometry for the active sheet. */
  getScrollbarLayout(metrics?: SheetLayoutMetrics): DockedScrollbarLayout {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const resolvedMetrics = metrics ?? this.backend.getSheetMetrics(sheetIdx);
    let cachedUsedOffsets: SmartUsedSpanOffsets | null = null;
    if (!this.backend.hasExplicitFixedScrollFloor?.()) {
      const cacheKey = `${this.backend.getContentVersion?.() ?? 0}|${sheetIdx}|${resolvedMetrics.rowCount}|${resolvedMetrics.colCount}|${resolvedMetrics.frozenRows}|${resolvedMetrics.frozenCols}|${resolvedMetrics.totalContentWidthPx}|${resolvedMetrics.totalContentHeightPx}`;
      if (this.usedSpanCache && this.usedSpanCache.key === cacheKey) {
        cachedUsedOffsets = this.usedSpanCache.offsets;
      } else {
        cachedUsedOffsets = measureSmartUsedSpanOffsets(this.backend, sheetIdx, resolvedMetrics);
        this.usedSpanCache = { key: cacheKey, offsets: cachedUsedOffsets };
      }
    }
    const effectiveMetrics = computeSmartEffectiveScrollMetrics({
      backend: this.backend,
      sheetIdx,
      metrics: resolvedMetrics,
      viewportWidthCss: this.viewportWidth,
      viewportHeightCss: this.viewportHeight,
      zoom: this.zoom,
      scrollX: this.scrollX,
      scrollY: this.scrollY,
      cachedUsedOffsets,
      lockedWidthPx: this.lockedHorizonWidthPx,
      lockedHeightPx: this.lockedHorizonHeightPx,
    });
    return computeDockedScrollbarLayout({
      viewportWidthCss: this.viewportWidth,
      viewportHeightCss: this.viewportHeight,
      zoom: this.zoom,
      scrollX: this.scrollX,
      scrollY: this.scrollY,
      metrics: effectiveMetrics,
      hoverAxis: this.hoverScrollAxis,
      activeAxis: this.activeScrollAxis,
    });
  }

  /**
   * Computes raw scroll limits against the sheet's full allocated `rowCount` / `colCount`
   * so wheel / touchpad scrolling can glide smoothly past `usedRange + buffer` up to the sheet end
   * while expanding the dynamic scrollbar horizon along the way.
   */
  getSheetBoundaryMaxScroll(
    metrics?: SheetLayoutMetrics,
  ): { readonly maxScrollX: number; readonly maxScrollY: number } {
    const resolvedMetrics =
      metrics ?? this.backend.getSheetMetrics(this.backend.getActiveSheetIndex());
    const fullLayout = computeDockedScrollbarLayout({
      viewportWidthCss: this.viewportWidth,
      viewportHeightCss: this.viewportHeight,
      zoom: this.zoom,
      scrollX: this.scrollX,
      scrollY: this.scrollY,
      metrics: resolvedMetrics,
      hoverAxis: null,
      activeAxis: null,
    });
    return {
      maxScrollX: fullLayout.horizontal.maxScrollPx,
      maxScrollY: fullLayout.vertical.maxScrollPx,
    };
  }

  /** Whether the soft row + column Focus Crosshair highlight is enabled. */
  get focusCrosshair(): boolean {
    return this.focusCrosshairEnabled;
  }

  /** Toggles the Focus Cell Crosshair highlight in the overlay pass (0 grid cache bust!). */
  setFocusCrosshair(enabled: boolean): void {
    const next = Boolean(enabled);
    if (this.focusCrosshairEnabled !== next) {
      this.focusCrosshairEnabled = next;
      this.invalidateOverlay();
    }
  }

  /** Sets colored formula reference highlights rendered in the overlay pass (0 grid cache bust!). */
  setFormulaRefHighlights(refs: readonly FormulaRefHighlight[]): void {
    if (this.formulaRefHighlights.length === 0 && refs.length === 0) return;
    this.formulaRefHighlights = refs;
    this.invalidateOverlay();
  }

  /** Sets Excel Print Area border & dashed automatic page-break lines in the overlay pass (0 grid cache bust!). */
  get pageBreaks(): PageBreakGridOverlay | null {
    return this.pageBreakOverlay;
  }

  setPageBreakOverlay(overlay: PageBreakGridOverlay | null): void {
    if (this.pageBreakOverlay === null && overlay === null) return;
    this.pageBreakOverlay = overlay;
    this.invalidateOverlay();
  }

  /** Sets the 2px dashed Ghost Outline rendered during selection-border drag move/copy (0 grid cache bust!). */
  setDragMovePreview(preview: DragMovePreviewOverlay | null): void {
    if (this.dragMovePreview === null && preview === null) return;
    this.dragMovePreview = preview;
    this.invalidateOverlay();
  }

  /** While a cell is edited its old text does not run on beside the editor. */
  setEditedCell(cell: (CellCoord & { readonly sheetIndex: number }) | null): void {
    if (this.editedCell === null && cell === null) return;
    this.editedCell = cell;
    if (!this.gridHasSpills) return;
    this.invalidateGridLayerCache();
    this.invalidate();
  }

  /** The part of the sheet on show that scrolls, in sheet pixels. */
  visibleSheetArea(): DrawingRect {
    const m = this.backend.getSheetMetrics(this.backend.getActiveSheetIndex());
    const [left, top] = [m.rowHeaderWidthPx + m.frozenWidthPx, m.colHeaderHeightPx + m.frozenHeightPx];
    return {
      x: this.scrollX + m.frozenWidthPx,
      y: this.scrollY + m.frozenHeightPx,
      w: Math.max(0, (this.viewportWidth - SCROLLBAR_GUTTER_PX) / this.zoom - left),
      h: Math.max(0, (this.viewportHeight - SCROLLBAR_GUTTER_PX) / this.zoom - top),
    };
  }

  /** Marks the selected drawing, and shows it at `placement` while it is dragged. */
  setDrawingSelection(selection: DrawingSelectionOverlay | null): void {
    if (this.drawingSelection === null && selection === null) return;
    this.drawingSelection = selection;
    this.invalidateOverlay();
  }

  setViewport(next: Partial<ViewportScrollState>, renderSync = false): void {
    let changed = false;
    if (next.scrollX !== undefined && Number.isFinite(next.scrollX)) {
      const sx = Math.max(0, next.scrollX);
      if (sx !== this.scrollX) {
        this.scrollX = sx;
        changed = true;
      }
    }
    if (next.scrollY !== undefined && Number.isFinite(next.scrollY)) {
      const sy = Math.max(0, next.scrollY);
      if (sy !== this.scrollY) {
        this.scrollY = sy;
        changed = true;
      }
    }
    if (next.viewportWidth !== undefined && Number.isFinite(next.viewportWidth)) {
      const vw = Math.max(1, next.viewportWidth);
      if (vw !== this.viewportWidth) {
        this.viewportWidth = vw;
        changed = true;
      }
    }
    if (next.viewportHeight !== undefined && Number.isFinite(next.viewportHeight)) {
      const vh = Math.max(1, next.viewportHeight);
      if (vh !== this.viewportHeight) {
        this.viewportHeight = vh;
        changed = true;
      }
    }
    if (next.dpr !== undefined && Number.isFinite(next.dpr) && next.dpr > 0) {
      if (next.dpr !== this.dpr) {
        this.dpr = next.dpr;
        changed = true;
      }
    }
    if (next.zoom !== undefined && Number.isFinite(next.zoom) && next.zoom > 0) {
      const z = Math.min(4, Math.max(0.25, next.zoom));
      if (z !== this.zoom) {
        this.zoom = z;
        changed = true;
      }
    }

    if (changed) {
      this.invalidateGridLayerCache();
    }

    if (renderSync) {
      this.renderNow();
    } else if (changed || this.gridCache === null) {
      this.invalidate();
    } else {
      this.invalidateOverlay();
    }
  }

  /** Invalidates offscreen grid layer & visible axis caches so the next frame rebuilds from scratch. */
  invalidateGridLayerCache(): void {
    this.gridCache = null;
    this.colAxisCache = null;
    this.rowAxisCache = null;
    this.usedSpanCache = null;
    this.sheetDrawingsCache = null;
  }

  /**
   * Coalesces full grid invalidations in the same tick into a single 60 FPS animation frame.
   * Always busts the offscreen grid layer cache so external state changes (CellDecoratorPlugin,
   * volatile recalcs, remote shared frames) never serve stale pixels.
   */
  invalidate(): void {
    this.pendingOverlayOnly = false;
    this.invalidateGridLayerCache();
    this.scheduleFrame();
  }

  /**
   * Schedules an overlay-only repaint (selection move, peer presence, find highlight,
   * Marching Ants tick, scrollbar hover, reduced-motion toggle) preserving the static grid cache.
   */
  invalidateOverlay(): void {
    if (this.rafId === null) {
      this.pendingOverlayOnly = true;
    }
    this.scheduleFrame();
  }

  private scheduleFrame(): void {
    if (this.disposed || this.rafId !== null) return;
    this.rafId = this.reqFrame(() => {
      this.rafId = null;
      if (!this.disposed) {
        this.renderFrameInternal(false);
        this.onFrame?.();
      }
    });
  }

  /** Immediately encodes/decodes a fresh RSF1 frame and paints all 4 viewports + headers. */
  renderNow(): Rsf1FrameView {
    if (this.rafId !== null) {
      this.canFrame(this.rafId);
      this.rafId = null;
    }
    this.pendingOverlayOnly = false;
    const frame = this.renderFrameInternal(true)!;
    this.onFrame?.();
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
    const gridLogicalW = Math.max(1, (this.viewportWidth - SCROLLBAR_GUTTER_PX) / this.zoom);
    const gridLogicalH = Math.max(1, (this.viewportHeight - SCROLLBAR_GUTTER_PX) / this.zoom);
    const drawings = this.getSortedSheetDrawings(sheetIdx, -1);
    this.invalidateGridLayerCache();
    this._lastRenderUsedGridCache = false;
    this.paintFrameDirect(
      frame,
      metrics,
      sheetIdx,
      logicalW,
      logicalH,
      gridLogicalW,
      gridLogicalH,
      effScale,
      -1,
      null,
      undefined,
      drawings,
    );
  }

  dispose(): void {
    this.disposed = true;
    if (this.rafId !== null) {
      this.canFrame(this.rafId);
      this.rafId = null;
    }
    this.stopMarchingAntsTimer();
    this.sheetChangeUnsub?.();
    this.sheetChangeUnsub = null;
    this.drawingLayer.dispose();
    this.sheetDrawingsCache = null;
    for (const unsub of this.pluginUnsubs) unsub();
    this.pluginUnsubs.length = 0;
    for (const cleanup of this.hostCleanups) cleanup();
    this.hostCleanups.length = 0;
    this.textWidthCache.clear();
    this.wrappedLinesCache.clear();
    this.gridCache = null;
    this.colAxisCache = null;
    this.rowAxisCache = null;
    this.listDvCache = null;
    this.formulaRefHighlights = [];
    this.baseLayerCanvas = null;
    this.baseLayerCtx = null;
  }

  private bindSheetChangeListener(): void {
    this.sheetChangeUnsub?.();
    this.sheetChangeUnsub = null;
    if (typeof this.backend.subscribeSheetChanges !== 'function') return;
    this.sheetChangeUnsub = this.backend.subscribeSheetChanges((ev) => {
      if (ev.kind === 'load' || ev.kind === 'switch' || ev.kind === 'delete') {
        this.lockedHorizonWidthPx = null;
        this.lockedHorizonHeightPx = null;
        this.drawingLayer.clear();
        this.sheetDrawingsCache = null;
      }
    });
  }

  private getSortedSheetDrawings(
    sheetIdx: number,
    contentVersion: number,
  ): readonly SheetDrawingItem[] {
    if (this.lastDrawingSheetIdx !== sheetIdx) {
      if (this.lastDrawingSheetIdx !== -1) {
        this.drawingLayer.clear();
      }
      this.lastDrawingSheetIdx = sheetIdx;
      this.sheetDrawingsCache = null;
    }
    if (typeof this.backend.getSheetDrawings !== 'function') {
      return EMPTY_DRAWINGS;
    }
    const key = `${contentVersion}|${sheetIdx}`;
    if (contentVersion >= 0 && this.sheetDrawingsCache && this.sheetDrawingsCache.key === key) {
      return this.withDraggedDrawing(sheetIdx, this.sheetDrawingsCache.items);
    }
    const raw = this.backend.getSheetDrawings(sheetIdx);
    const sorted = !raw || raw.length === 0 ? EMPTY_DRAWINGS : sortDrawingsByZOrder(raw);
    if (contentVersion >= 0) {
      this.sheetDrawingsCache = { key, items: sorted };
    }
    return this.withDraggedDrawing(sheetIdx, sorted);
  }

  private withDraggedDrawing(
    sheetIdx: number,
    drawings: readonly SheetDrawingItem[],
  ): readonly SheetDrawingItem[] {
    const selection = this.drawingSelection;
    const placement = selection?.sheetIndex === sheetIdx ? selection.placement : null;
    const dragged = placement && drawings.find((d) => d.id === selection!.id);
    if (!dragged) return drawings;
    return drawings.map((d) => (sameDrawingFrame(d, dragged) ? placedDrawing(d, placement) : d));
  }

  private paintDrawingSelection(
    ctx: Canvas2DContextLike,
    sheetIdx: number,
    drawings: readonly SheetDrawingItem[],
    metrics: SheetLayoutMetrics,
    paneClipMap: ReadonlyMap<number, PaneClipRect>,
    dpr: number,
  ): void {
    const selection = this.drawingSelection;
    const item =
      selection?.sheetIndex === sheetIdx ? drawings.find((d) => d.id === selection.id && !d.hidden) : undefined;
    if (!item) return;
    const frame = drawingFrame(item);
    const px = 1 / this.zoom;
    const size = 8 * px;
    const { panes, headerW, headerH } = this.buildDrawingFrameContext(drawings, metrics, paneClipMap);
    for (const pane of panes) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
      ctx.clip();
      ctx.translate(headerW - pane.offX, headerH - pane.offY);
      ctx.strokeStyle = this.tokens.accent;
      ctx.fillStyle = '#FFFFFF';
      ctx.lineWidth = px;
      ctx.save();
      if (!item.frame && item.rotDeg) {
        const [cx, cy] = [frame.x + frame.w / 2, frame.y + frame.h / 2];
        ctx.translate(cx, cy);
        ctx.rotate?.((item.rotDeg * Math.PI) / 180);
        ctx.translate(-cx, -cy);
      }
      const box = (x: number, y: number, w: number, h: number): void => {
        const [left, top] = [crispLine(x, dpr), crispLine(y, dpr)];
        ctx.strokeRect(left, top, crispLine(x + w, dpr) - left, crispLine(y + h, dpr) - top);
      };
      box(frame.x, frame.y, frame.w, frame.h);
      ctx.restore();
      for (const { x, y } of drawingHandles(item, frame, this.zoom)) {
        ctx.fillRect(x - size / 2, y - size / 2, size, size);
        box(x - size / 2, y - size / 2, size, size);
      }
      ctx.restore();
    }
  }

  private buildDrawingFrameContext(
    drawings: readonly SheetDrawingItem[],
    metrics: SheetLayoutMetrics,
    paneClipMap: ReadonlyMap<number, PaneClipRect>,
  ): DrawingFrameContext {
    const panes: DrawingPaneSpec[] = [];
    for (const paneId of SINGLE_PANE_IDS) {
      const clip = paneClipMap.get(paneId);
      if (!clip || clip.w <= 0 || clip.h <= 0) continue;
      const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
      const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
      panes.push({
        pane: paneId,
        clipX: clip.x,
        clipY: clip.y,
        clipW: clip.w,
        clipH: clip.h,
        offX: isScrollX ? this.scrollX : 0,
        offY: isScrollY ? this.scrollY : 0,
        isFrozenX: !isScrollX,
        isFrozenY: !isScrollY,
      });
    }
    return {
      drawings,
      panes,
      headerW: metrics.rowHeaderWidthPx,
      headerH: metrics.colHeaderHeightPx,
      frozenWidthPx: metrics.frozenWidthPx,
      frozenHeightPx: metrics.frozenHeightPx,
      frozenRows: metrics.frozenRows,
      frozenCols: metrics.frozenCols,
    };
  }


  private bindPluginListeners(): void {
    for (const unsub of this.pluginUnsubs) unsub();
    this.pluginUnsubs.length = 0;
    if (!this.pluginRegistry) return;
    const onPluginChange = (): void => {
      this.pluginVersion++;
      this.invalidateGridLayerCache();
    };
    this.pluginUnsubs.push(
      this.pluginRegistry.on('registered', onPluginChange),
      this.pluginRegistry.on('unregistered', onPluginChange),
    );
  }

  private bindHostLifecycleListeners(): void {
    const doc = this.doc;
    if (doc?.addEventListener && doc.removeEventListener) {
      const onVisibilityChange = (): void => {
        this.pageVisible = !doc.hidden;
        if (!this.pageVisible) {
          this.stopMarchingAntsTimer();
        } else if (this.canRunMarchingAnts()) {
          this.ensureMarchingAntsTimer();
        }
      };
      doc.addEventListener('visibilitychange', onVisibilityChange);
      this.hostCleanups.push(() => doc.removeEventListener?.('visibilitychange', onVisibilityChange));

      const fonts = doc.fonts;
      if (fonts?.addEventListener && fonts.removeEventListener) {
        const onFontsLoaded = (): void => {
          this.textWidthCache.clear();
          this.wrappedLinesCache.clear();
          this.invalidateGridLayerCache();
          this.invalidate();
        };
        fonts.addEventListener('loadingdone', onFontsLoaded);
        this.hostCleanups.push(() => fonts.removeEventListener?.('loadingdone', onFontsLoaded));
      }
    }

    const win = this.win;
    if (win?.addEventListener && win.removeEventListener) {
      const onBlur = (): void => {
        this.windowFocused = false;
        this.stopMarchingAntsTimer();
      };
      const onFocus = (): void => {
        this.windowFocused = true;
        if (this.canRunMarchingAnts()) {
          this.ensureMarchingAntsTimer();
        }
      };
      win.addEventListener('blur', onBlur);
      win.addEventListener('focus', onFocus);
      this.hostCleanups.push(() => {
        win.removeEventListener?.('blur', onBlur);
        win.removeEventListener?.('focus', onFocus);
      });
    }
  }


  private buildGridCacheKey(
    contentVersion: number,
    sheetIdx: number,
    logicalW: number,
    logicalH: number,
    effScale: number,
  ): string {
    return `${contentVersion}|${this.pluginVersion}|${sheetIdx}|${this.scrollX}|${this.scrollY}|${logicalW}|${logicalH}|${effScale}|${this.themeVersion}`;
  }

  private ensureOffscreenLayers(backingW: number, backingH: number): boolean {
    if (!this.offscreenFactory) return false;
    if (!this.baseLayerCanvas || !this.baseLayerCtx) {
      const base = this.offscreenFactory(backingW, backingH);
      const baseCtx = base?.getContext('2d', { alpha: false }) ?? null;
      if (!base || !baseCtx) return false;
      this.baseLayerCanvas = base;
      this.baseLayerCtx = baseCtx;
    }
    if (this.baseLayerCanvas.width !== backingW || this.baseLayerCanvas.height !== backingH) {
      this.baseLayerCanvas.width = backingW;
      this.baseLayerCanvas.height = backingH;
    }
    return true;
  }

  private renderFrameInternal(forceFull: boolean): Rsf1FrameView | null {
    const overlayOnlyHint = this.pendingOverlayOnly;
    this.pendingOverlayOnly = false;

    const dpr = this.dpr;
    const zoom = this.zoom;
    const effScale = dpr * zoom;
    const logicalW = this.viewportWidth / zoom;
    const logicalH = this.viewportHeight / zoom;
    const gridLogicalW = Math.max(1, (this.viewportWidth - SCROLLBAR_GUTTER_PX) / zoom);
    const gridLogicalH = Math.max(1, (this.viewportHeight - SCROLLBAR_GUTTER_PX) / zoom);

    const backingW = Math.max(1, Math.round(this.viewportWidth * dpr));
    const backingH = Math.max(1, Math.round(this.viewportHeight * dpr));
    if (this.canvas.width !== backingW || this.canvas.height !== backingH) {
      this.canvas.width = backingW;
      this.canvas.height = backingH;
      if (this.canvas.style) {
        this.canvas.style.width = `${this.viewportWidth}px`;
        this.canvas.style.height = `${this.viewportHeight}px`;
      }
      this.invalidateGridLayerCache();
    }

    const sheetIdx = this.backend.getActiveSheetIndex();
    const hasContentVerFn = typeof this.backend.getContentVersion === 'function';
    const rawContentVer = hasContentVerFn ? this.backend.getContentVersion!() : undefined;
    const cacheDisabledByBackend = hasContentVerFn && rawContentVer === undefined;
    const hasContentVer = typeof rawContentVer === 'number' && Number.isFinite(rawContentVer);
    const contentVersion = hasContentVer ? rawContentVer : -1;
    const overlayState = this.backend.getOverlayState?.() ?? null;
    const cacheKey = this.buildGridCacheKey(contentVersion, sheetIdx, logicalW, logicalH, effScale);

    // Fast path: Overlay-only repaint using cached single opaque static grid layer
    // (0 WASM render_viewport calls, 0 RSF1 decodes, 0 cell text/border/gridline redraws!)
    const canTryCacheHit =
      !forceFull &&
      !cacheDisabledByBackend &&
      this.gridCache !== null &&
      this.baseLayerCanvas !== null &&
      this.gridCache.backingW === backingW &&
      this.gridCache.backingH === backingH &&
      this.gridCache.key === cacheKey &&
      (hasContentVer || overlayOnlyHint);

    if (canTryCacheHit && this.gridCache) {
      const activeSheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
      const peersNeedBoxes =
        overlayState !== null &&
        overlayState.peers.some((p) => p.activeSheetId === activeSheetId) &&
        !this.gridCache.hasOccupiedBoxes;
      const canProjectOverlay =
        overlayState === null ||
        overlayState.overlayVersion === this.gridCache.dynamicOverlayVersion ||
        typeof this.backend.getOverlayState === 'function';

      if (!peersNeedBoxes && canProjectOverlay) {
        if (overlayState && overlayState.overlayVersion !== this.gridCache.dynamicOverlayVersion) {
          this.gridCache.dynamicOverlaysByPane = this.projectDynamicOverlaysFromBackend(
            sheetIdx,
            this.gridCache.metrics,
            overlayState,
            gridLogicalW,
            gridLogicalH,
          );
          this.gridCache.dynamicOverlayVersion = overlayState.overlayVersion;
        }
        this._lastRenderUsedGridCache = true;
        const cachedDrawings = this.getSortedSheetDrawings(sheetIdx, contentVersion);
        this.compositeCachedGridAndOverlays(
          this.gridCache,
          overlayState,
          contentVersion,
          logicalW,
          logicalH,
          gridLogicalW,
          gridLogicalH,
          effScale,
          cachedDrawings,
        );
        return null;
      }
    }

    // Full path: prefetch metrics, view flags, list DV rules, visible axes & sheet drawings BEFORE acquiring
    // the zero-copy RSF1 linear-memory view so NO WASM FFI call can trigger `memory.grow()` mid-paint!
    this._lastRenderUsedGridCache = false;
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const viewFlags = this.backend.getSheetViewFlags?.(sheetIdx);
    const listDvRules = viewFlags?.showFormulas
      ? []
      : this.getListDataValidations(sheetIdx, contentVersion);
    const drawings = this.getSortedSheetDrawings(sheetIdx, contentVersion);
    const frozenXPre = Math.max(metrics.rowHeaderWidthPx, metrics.rowHeaderWidthPx + metrics.frozenWidthPx);
    const frozenYPre = Math.max(metrics.colHeaderHeightPx, metrics.colHeaderHeightPx + metrics.frozenHeightPx);
    const dvAxes =
      listDvRules.length > 0
        ? this.getVisibleAxes(sheetIdx, contentVersion, metrics, frozenXPre, frozenYPre, gridLogicalW, gridLogicalH)
        : null;
    const prefetchedFg = { viewFlags, listDvRules, dvAxes };
    const edited = this.editedCell?.sheetIndex === sheetIdx ? this.editedCell : null;
    this.gridHasSpills = false;
    this.editedCellAt = edited && {
      x:
        metrics.rowHeaderWidthPx +
        this.backend.getColOffsetPx(sheetIdx, edited.col) -
        (edited.col < metrics.frozenCols ? 0 : this.scrollX),
      y:
        metrics.colHeaderHeightPx +
        this.backend.getRowOffsetPx(sheetIdx, edited.row) -
        (edited.row < metrics.frozenRows ? 0 : this.scrollY),
    };

    const rawBuffer = this.backend.renderViewportFrame(
      sheetIdx,
      this.scrollX,
      this.scrollY,
      gridLogicalW,
      gridLogicalH,
      effScale,
    );
    const safeBuffer = hasCellDecorators(this.pluginRegistry) ? rawBuffer.slice() : rawBuffer;
    const frame = new Rsf1FrameView(safeBuffer);

    if (this.ensureOffscreenLayers(backingW, backingH)) {
      this.paintFrameWithLayerCache(
        frame,
        metrics,
        sheetIdx,
        contentVersion,
        overlayState,
        cacheKey,
        backingW,
        backingH,
        logicalW,
        logicalH,
        gridLogicalW,
        gridLogicalH,
        effScale,
        prefetchedFg,
        drawings,
      );
    } else {
      this.paintFrameDirect(
        frame,
        metrics,
        sheetIdx,
        logicalW,
        logicalH,
        gridLogicalW,
        gridLogicalH,
        effScale,
        contentVersion,
        overlayState,
        prefetchedFg,
        drawings,
      );
    }
    return frame;
  }


  private collectFrameMeta(frame: Rsf1FrameView): {
    readonly paneSlices: { readonly pane: number; readonly start: number; readonly count: number }[];
    readonly cellCoords: Map<number, CellCoordMeta>;
    readonly cellFonts: Map<number, CellFont>;
    readonly staticOverlaysByPane: Map<number, Rsf1OverlayCmd[]>;
    readonly dynamicOverlaysByPane: Map<number, Rsf1OverlayCmd[]>;
    readonly paneContentOverlays: Map<number, Rsf1OverlayCmd[]>;
    readonly bordersByPane: Map<number, number[]> | null;
    readonly hasPeerNameTags: boolean;
  } {
    const paneSlices: { readonly pane: number; readonly start: number; readonly count: number }[] = [];
    const cellCoords = new Map<number, CellCoordMeta>();
    const cellFonts = new Map<number, CellFont>();
    const staticOverlaysByPane = new Map<number, Rsf1OverlayCmd[]>();
    const dynamicOverlaysByPane = new Map<number, Rsf1OverlayCmd[]>();
    const paneContentOverlays = new Map<number, Rsf1OverlayCmd[]>();
    let hasPeerNameTags = false;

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
          sizePx: resolveDisplayFontSizePx(ov.colorArgb),
          family: ov.label.replace(/["\\]/g, ''),
        });
        continue;
      }
      if (
        ov.kind === Rsf1OverlayKind.PeerPresence &&
        (ov.flags & Rsf1PeerOverlayFlags.ShowNameTag) !== 0 &&
        ov.label.length > 0
      ) {
        hasPeerNameTags = true;
      }

      if (isDynamicOverlayKind(ov.kind)) {
        const list = dynamicOverlaysByPane.get(ov.pane);
        if (list) list.push(ov);
        else dynamicOverlaysByPane.set(ov.pane, [ov]);
      } else if (isStaticTopOverlayKind(ov.kind)) {
        const list = staticOverlaysByPane.get(ov.pane);
        if (list) list.push(ov);
        else staticOverlaysByPane.set(ov.pane, [ov]);
      } else {
        // Static content overlays baked into grid layers (DataBar, CellIcon, Checkbox, FilterButton)
        const list = paneContentOverlays.get(ov.pane);
        if (list) list.push(ov);
        else paneContentOverlays.set(ov.pane, [ov]);
      }
    }

    if (paneSlices.length === 0 && frame.header.cellCount > 0) {
      paneSlices.push({
        pane: Rsf1PaneId.BottomRight,
        start: 0,
        count: frame.header.cellCount,
      });
    }

    // Partition custom borders by pane ONCE per frame instead of scanning all borders up to 4x!
    let bordersByPane: Map<number, number[]> | null = null;
    if (frame.header.borderCount > 0 && paneSlices.length > 1) {
      bordersByPane = new Map<number, number[]>();
      for (let i = 0; i < frame.header.borderCount; i++) {
        const b = frame.readBorderInto(i, this.borderScratch);
        if (b.lineStyle === Rsf1BorderLineStyle.None) continue;
        const list = bordersByPane.get(b.pane);
        if (list) list.push(i);
        else bordersByPane.set(b.pane, [i]);
      }
    }

    return {
      paneSlices,
      cellCoords,
      cellFonts,
      staticOverlaysByPane,
      dynamicOverlaysByPane,
      paneContentOverlays,
      bordersByPane,
      hasPeerNameTags,
    };
  }

  private buildPaneClipMap(
    headerW: number,
    headerH: number,
    frozenX: number,
    frozenY: number,
    vw: number,
    vh: number,
  ): Map<number, PaneClipRect> {
    return new Map<number, PaneClipRect>([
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
  }

  /** Projects dynamic selection/marching-ants/find/peer overlays in JS for zero-WASM overlay repaints. */
  private projectDynamicOverlaysFromBackend(
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    overlayState: BackendOverlayState,
    vw: number,
    vh: number,
  ): Map<number, Rsf1OverlayCmd[]> {
    const out = new Map<number, Rsf1OverlayCmd[]>();
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenRows = metrics.frozenRows;
    const frozenCols = metrics.frozenCols;
    const activeSheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;

    const paneOfCoord = (row: number, col: number): number => {
      const top = row < frozenRows;
      const left = col < frozenCols;
      if (top && left) return Rsf1PaneId.TopLeft;
      if (top) return Rsf1PaneId.TopRight;
      if (left) return Rsf1PaneId.BottomLeft;
      return Rsf1PaneId.BottomRight;
    };

    const rangeIntersectsPane = (range: CellRange, pane: number): boolean => {
      const top = range.startRow < frozenRows;
      const bottom = range.endRow >= frozenRows;
      const left = range.startCol < frozenCols;
      const right = range.endCol >= frozenCols;
      switch (pane) {
        case Rsf1PaneId.TopLeft:
          return top && left;
        case Rsf1PaneId.TopRight:
          return top && right;
        case Rsf1PaneId.BottomLeft:
          return bottom && left;
        default:
          return bottom && right;
      }
    };

    const pushOv = (pane: number, ov: Rsf1OverlayCmd): void => {
      const list = out.get(pane);
      if (list) list.push(ov);
      else out.set(pane, [ov]);
    };

    const rangeRect = (
      range: CellRange,
      scrollOffX: number,
      scrollOffY: number,
    ): { readonly xPx: number; readonly yPx: number; readonly wPx: number; readonly hPx: number } => {
      const startX = headerW + this.backend.getColOffsetPx(sheetIdx, range.startCol) - scrollOffX;
      const startY = headerH + this.backend.getRowOffsetPx(sheetIdx, range.startRow) - scrollOffY;
      const endX =
        headerW +
        this.backend.getColOffsetPx(sheetIdx, range.endCol) +
        this.backend.getColWidthPx(sheetIdx, range.endCol) -
        scrollOffX;
      const endY =
        headerH +
        this.backend.getRowOffsetPx(sheetIdx, range.endRow) +
        this.backend.getRowHeightPx(sheetIdx, range.endRow) -
        scrollOffY;
      return {
        xPx: startX,
        yPx: startY,
        wPx: Math.max(0, endX - startX),
        hPx: Math.max(0, endY - startY),
      };
    };

    const activePanes: { readonly pane: number; readonly offX: number; readonly offY: number }[] = [];
    if (frozenRows > 0 && frozenCols > 0) {
      activePanes.push({ pane: Rsf1PaneId.TopLeft, offX: 0, offY: 0 });
    }
    if (frozenRows > 0) {
      activePanes.push({ pane: Rsf1PaneId.TopRight, offX: this.scrollX, offY: 0 });
    }
    if (frozenCols > 0) {
      activePanes.push({ pane: Rsf1PaneId.BottomLeft, offX: 0, offY: this.scrollY });
    }
    activePanes.push({ pane: Rsf1PaneId.BottomRight, offX: this.scrollX, offY: this.scrollY });

    const sel = overlayState.selection;
    const allSelections: { readonly range: CellRange; readonly isPrimary: boolean }[] = [];
    if (sel) {
      for (const ex of sel.extraRanges) {
        allSelections.push({ range: normalizeRange(ex), isPrimary: false });
      }
      if (sel.primaryRange) {
        allSelections.push({ range: normalizeRange(sel.primaryRange), isPrimary: true });
      }
    }

    let activeRange: CellRange | null = null;
    if (sel?.activeCell) {
      const ac = sel.activeCell;
      activeRange = this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col) ?? {
        startRow: ac.row,
        startCol: ac.col,
        endRow: ac.row,
        endCol: ac.col,
      };
    }

    const copyNorm = sel?.copyRange ? normalizeRange(sel.copyRange) : null;

    for (const p of activePanes) {
      // Find matches
      for (let mIdx = 0; mIdx < overlayState.find.matches.length; mIdx++) {
        const match = overlayState.find.matches[mIdx]!;
        if (paneOfCoord(match.row, match.col) !== p.pane) continue;
        const rect = rangeRect(
          { startRow: match.row, startCol: match.col, endRow: match.row, endCol: match.col },
          p.offX,
          p.offY,
        );
        if (rect.xPx + rect.wPx < headerW || rect.xPx > vw || rect.yPx + rect.hPx < headerH || rect.yPx > vh) {
          continue;
        }
        pushOv(p.pane, {
          kind: Rsf1OverlayKind.FindMatch,
          pane: p.pane,
          flags: mIdx === overlayState.find.currentIndex ? Rsf1FindOverlayFlags.IsCurrentMatch : 0,
          ...rect,
          colorArgb: 0,
          strOffset: 0,
          strByteLen: 0,
          aux: 0,
          label: '',
        });
      }

      // Selections
      for (const s of allSelections) {
        if (!rangeIntersectsPane(s.range, p.pane)) continue;
        const rect = rangeRect(s.range, p.offX, p.offY);
        const isSingleActive =
          s.isPrimary &&
          s.range.startRow === s.range.endRow &&
          s.range.startCol === s.range.endCol;
        const endPane = paneOfCoord(s.range.endRow, s.range.endCol);
        let flags = s.isPrimary && endPane === p.pane ? Rsf1SelectionOverlayFlags.HasFillHandle : 0;
        if (isSingleActive) flags |= Rsf1SelectionOverlayFlags.SuppressFill;
        pushOv(p.pane, {
          kind: Rsf1OverlayKind.Selection,
          pane: p.pane,
          flags,
          ...rect,
          colorArgb: 0,
          strOffset: 0,
          strByteLen: 0,
          aux: 0,
          label: '',
        });
      }

      // Active Cell
      if (activeRange && rangeIntersectsPane(activeRange, p.pane)) {
        const rect = rangeRect(activeRange, p.offX, p.offY);
        pushOv(p.pane, {
          kind: Rsf1OverlayKind.ActiveCell,
          pane: p.pane,
          flags: 0,
          ...rect,
          colorArgb: 0,
          strOffset: 0,
          strByteLen: 0,
          aux: 0,
          label: '',
        });
      }

      // Marching Ants
      if (copyNorm && rangeIntersectsPane(copyNorm, p.pane)) {
        const rect = rangeRect(copyNorm, p.offX, p.offY);
        pushOv(p.pane, {
          kind: Rsf1OverlayKind.MarchingAnts,
          pane: p.pane,
          flags: sel?.isCut ? 1 : 0,
          ...rect,
          colorArgb: 0,
          strOffset: 0,
          strByteLen: 0,
          aux: 0,
          label: '',
        });
      }

      // Peers
      for (const peer of overlayState.peers) {
        if (peer.activeSheetId !== activeSheetId) continue;
        const peerRange = peer.selection
          ? normalizeRange(peer.selection)
          : peer.cursor
            ? {
                startRow: peer.cursor.row,
                startCol: peer.cursor.col,
                endRow: peer.cursor.row,
                endCol: peer.cursor.col,
              }
            : null;
        if (!peerRange || !rangeIntersectsPane(peerRange, p.pane)) continue;
        const rect = rangeRect(peerRange, p.offX, p.offY);
        const isMulti =
          peerRange.endRow > peerRange.startRow || peerRange.endCol > peerRange.startCol;
        const anchorPane = paneOfCoord(peerRange.startRow, peerRange.startCol);
        let pFlags = peer.colorSlot & 0x0f;
        if (anchorPane === p.pane) pFlags |= Rsf1PeerOverlayFlags.ShowNameTag;
        if (isMulti) pFlags |= Rsf1PeerOverlayFlags.HasMultiCellFill;
        pushOv(p.pane, {
          kind: Rsf1OverlayKind.PeerPresence,
          pane: p.pane,
          flags: pFlags,
          ...rect,
          colorArgb: 0,
          strOffset: 0,
          strByteLen: 0,
          aux: peer.peerId & 0xffff,
          label: peer.displayName,
        });
      }
    }

    return out;
  }


  private paintFrameWithLayerCache(
    frame: Rsf1FrameView,
    metrics: SheetLayoutMetrics,
    sheetIdx: number,
    contentVersion: number,
    overlayState: BackendOverlayState | null,
    cacheKey: string,
    backingW: number,
    backingH: number,
    fullVw: number,
    fullVh: number,
    gridVw: number,
    gridVh: number,
    dpr: number,
    prefetchedFg?: {
      readonly viewFlags: SheetViewFlags | undefined;
      readonly listDvRules: readonly DataValidation[];
      readonly dvAxes: { readonly colAxis: VisibleAxisCache; readonly rowAxis: VisibleAxisCache } | null;
    },
    drawings: readonly SheetDrawingItem[] = EMPTY_DRAWINGS,
  ): void {
    const baseCtx = this.baseLayerCtx!;
    const tokens = this.tokens;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenX = Math.max(headerW, frame.header.frozenXPx);
    const frozenY = Math.max(headerH, frame.header.frozenYPx);

    const meta = this.collectFrameMeta(frame);
    const paneClipMap = this.buildPaneClipMap(headerW, headerH, frozenX, frozenY, gridVw, gridVh);
    const hasDecorators = hasCellDecorators(this.pluginRegistry) && meta.cellCoords.size > 0;
    const padX = frame.header.tableMode ? 10 : 8;
    const hasDrawings = drawings.length > 0;
    if (hasDrawings) {
      this.drawingLayer.prepareFrame(this.buildDrawingFrameContext(drawings, metrics, paneClipMap));
    }
    const occupiedBoxesByPane = new Map<number, ContentOcclusionBox[]>();

    // Render all static passes (Pass A/A2 fills + Pass C gridlines + Pass D borders + Pass E text + Pass F widgets)
    // onto a SINGLE OPAQUE (`alpha: false`) baseLayerCanvas so DirectWrite/Skia renders 100% ClearType RGB Subpixel AA!
    baseCtx.save();
    baseCtx.setTransform(1, 0, 0, 1, 0, 0);
    baseCtx.fillStyle = tokens.cellBg;
    baseCtx.fillRect(0, 0, backingW, backingH);
    baseCtx.setTransform(dpr, 0, 0, dpr, 0, 0);

    for (const slice of meta.paneSlices) {
      const clipRect = paneClipMap.get(slice.pane);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;

      const contentOvs = meta.paneContentOverlays.get(slice.pane) ?? [];

      baseCtx.save();
      baseCtx.beginPath();
      baseCtx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      baseCtx.clip();
      const resolvedLooks = this.paintPaneStaticBase(
        baseCtx,
        frame,
        sheetIdx,
        slice.start,
        slice.count,
        contentOvs,
        meta.cellCoords,
        hasDecorators,
        dpr,
      );
      const paneBoxes: ContentOcclusionBox[] | undefined = meta.hasPeerNameTags ? [] : undefined;
      this.paintPaneStaticForeground(
        baseCtx,
        frame,
        sheetIdx,
        contentVersion,
        metrics,
        frozenX,
        frozenY,
        gridVw,
        gridVh,
        slice.pane,
        slice.start,
        slice.count,
        contentOvs,
        resolvedLooks,
        meta.cellFonts,
        meta.bordersByPane,
        padX,
        paneBoxes,
        dpr,
        prefetchedFg,
      );
      baseCtx.restore();

      if (paneBoxes) {
        occupiedBoxesByPane.set(slice.pane, paneBoxes);
      }
    }

    // Also bake any content overlays on panes that had 0 cells (e.g. synthetic frames)
    for (const [paneId, contentOvs] of meta.paneContentOverlays.entries()) {
      if (meta.paneSlices.some((s) => s.pane === paneId) || contentOvs.length === 0) continue;
      const clipRect = paneClipMap.get(paneId);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;

      baseCtx.save();
      baseCtx.beginPath();
      baseCtx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      baseCtx.clip();
      for (const ov of contentOvs) {
        if (ov.kind === Rsf1OverlayKind.DataBar) this.paintDataBarOverlay(baseCtx, ov, dpr);
        else if (ov.kind === Rsf1OverlayKind.CellIcon) {
          paintRuleIcon(baseCtx, RULE_ICON_SETS[ov.aux >> 8]!, ov.aux & 0xff, ov.xPx, ov.yPx, ov.wPx);
        }
      }
      const paneBoxes: ContentOcclusionBox[] | undefined = meta.hasPeerNameTags ? [] : undefined;
      this.paintPaneInteractiveWidgets(baseCtx, contentOvs, paneBoxes, dpr);
      baseCtx.restore();
      if (paneBoxes) occupiedBoxesByPane.set(paneId, paneBoxes);
    }

    if (meta.paneSlices.length === 0) {
      this.maybePaintFallbackEmptyGridlines(baseCtx, frame, prefetchedFg, sheetIdx, contentVersion, metrics, frozenX, frozenY, gridVw, gridVh, paneClipMap, dpr);
    }

    baseCtx.restore();

    const cacheState: GridLayerCacheState = {
      key: cacheKey,
      backingW,
      backingH,
      sheetIdx,
      metrics,
      frozenX,
      frozenY,
      tableMode: frame.header.tableMode,
      showFrozenRowShadow: frame.header.showFrozenRowShadow,
      showFrozenColShadow: frame.header.showFrozenColShadow,
      hasOccupiedBoxes: meta.hasPeerNameTags,
      staticOverlaysByPane: meta.staticOverlaysByPane,
      dynamicOverlaysByPane: meta.dynamicOverlaysByPane,
      dynamicOverlayVersion: overlayState?.overlayVersion ?? -1,
      occupiedBoxesByPane,
    };
    this.gridCache = cacheState;

    this.compositeCachedGridAndOverlays(
      cacheState,
      overlayState,
      contentVersion,
      fullVw,
      fullVh,
      gridVw,
      gridVh,
      dpr,
      drawings,
    );
  }

  private compositeCachedGridAndOverlays(
    cache: GridLayerCacheState,
    overlayState: BackendOverlayState | null,
    contentVersion: number,
    fullVw: number,
    fullVh: number,
    gridVw: number,
    gridVh: number,
    dpr: number,
    drawings: readonly SheetDrawingItem[] = EMPTY_DRAWINGS,
  ): void {
    const ctx = this.ctx;
    const { metrics, sheetIdx, frozenX, frozenY } = cache;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const paneClipMap = this.buildPaneClipMap(headerW, headerH, frozenX, frozenY, gridVw, gridVh);

    // Sync Marching Ants timer state from dynamic overlays
    let sawMarchingAnts = false;
    const activeCellRectByPane = new Map<number, { x: number; y: number; w: number; h: number }>();
    for (const [paneId, ovs] of cache.dynamicOverlaysByPane.entries()) {
      for (const ov of ovs) {
        if (ov.kind === Rsf1OverlayKind.MarchingAnts) {
          sawMarchingAnts = true;
        } else if (ov.kind === Rsf1OverlayKind.ActiveCell && !activeCellRectByPane.has(paneId)) {
          activeCellRectByPane.set(paneId, { x: ov.xPx, y: ov.yPx, w: ov.wPx, h: ov.hPx });
        }
      }
    }
    this.updateMarchingAntsState(sawMarchingAnts);

    ctx.save();

    // 1. Blit Single Opaque Base Layer (ClearType RGB Subpixel text + fills + gridlines + borders + widgets) in 1 GPU quad!
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.drawImage!(this.baseLayerCanvas!, 0, 0);

    // 2. Dynamic washes + Focus Crosshair (`multiply` in Light Mode preserves deep ClearType black ink without wash-out!)
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    const useMultiplyWash =
      this.tokens.mode === 'light' && typeof ctx.globalCompositeOperation === 'string';
    for (const paneId of SINGLE_PANE_IDS) {
      const dynOvs = cache.dynamicOverlaysByPane.get(paneId);
      const hasDyn = Boolean(dynOvs && dynOvs.length > 0);
      if (!hasDyn && !this.focusCrosshairEnabled) continue;
      const clipRect = paneClipMap.get(paneId);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;

      ctx.save();
      try {
        ctx.beginPath();
        ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
        ctx.clip();
        if (useMultiplyWash) {
          ctx.globalCompositeOperation = 'multiply';
        }
        if (this.focusCrosshairEnabled) {
          this.paintPaneFocusCrosshair(
            ctx,
            sheetIdx,
            metrics,
            paneId,
            clipRect,
            overlayState,
            activeCellRectByPane.get(paneId) ?? null,
            dpr,
          );
        }
        if (dynOvs && dynOvs.length > 0) {
          this.paintPaneSelectionWashes(ctx, dynOvs, activeCellRectByPane.get(paneId) ?? null);
        }
      } finally {
        ctx.restore();
      }
    }

    // 3. Pass F2: Sheet Drawings (pictures, shapes, connectors, placeholders) clipped per freeze pane
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    if (drawings.length > 0) {
      const drawingFrameCtx = this.buildDrawingFrameContext(drawings, metrics, paneClipMap);
      this.drawingLayer.paintPanes(ctx, drawingFrameCtx, this.tokens, dpr, this.fetchMediaAsset);
    }

    // 4. Pass G: Top overlays (Spill, PageBreak, Selection 1px border, ActiveCell 2px inner ring, Fill Handle, MarchingAnts, Formula Refs, Peer Presence)
    const hasFormulaRefs = this.formulaRefHighlights.length > 0;
    const hasPageBreaks =
      this.pageBreakOverlay !== null && this.pageBreakOverlay.sheetIndex === sheetIdx;
    const hasDragMovePreview =
      this.dragMovePreview !== null && this.dragMovePreview.sheetIndex === sheetIdx;
    for (const paneId of SINGLE_PANE_IDS) {
      const staticOvs = cache.staticOverlaysByPane.get(paneId);
      const dynOvs = cache.dynamicOverlaysByPane.get(paneId);
      if (
        (!staticOvs || staticOvs.length === 0) &&
        (!dynOvs || dynOvs.length === 0) &&
        !hasFormulaRefs &&
        !hasPageBreaks &&
        !hasDragMovePreview
      ) {
        continue;
      }
      const clipRect = paneClipMap.get(paneId);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;

      ctx.save();
      ctx.beginPath();
      ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      ctx.clip();
      if (hasPageBreaks && this.pageBreakOverlay) {
        this.paintPanePageBreakOverlay(
          ctx,
          sheetIdx,
          metrics,
          paneId,
          clipRect,
          this.pageBreakOverlay,
          dpr,
        );
      }
      const baseBoxes = cache.occupiedBoxesByPane.get(paneId);
      const paneBoxes = baseBoxes ? baseBoxes.slice() : undefined;
      if (staticOvs && staticOvs.length > 0) {
        this.paintPaneTopOverlays(ctx, staticOvs, clipRect, paneBoxes, dpr);
      }
      if (dynOvs && dynOvs.length > 0) {
        this.paintPaneTopOverlays(ctx, dynOvs, clipRect, paneBoxes, dpr);
      }
      if (hasFormulaRefs) {
        this.paintPaneFormulaRefHighlights(ctx, sheetIdx, metrics, paneId, dpr);
      }
      if (hasDragMovePreview && this.dragMovePreview) {
        this.paintPaneDragMovePreview(ctx, sheetIdx, metrics, paneId, this.dragMovePreview, dpr);
      }
      ctx.restore();
    }

    this.paintDrawingSelection(ctx, sheetIdx, drawings, metrics, paneClipMap, dpr);

    // 5. Headers, FrozenEdgeShadow & Google Sheets 14px Docked Scrollbars
    this.paintChromeOverlays(
      metrics,
      sheetIdx,
      contentVersion,
      overlayState,
      cache.dynamicOverlaysByPane,
      fullVw,
      fullVh,
      gridVw,
      gridVh,
      frozenX,
      frozenY,
      cache.tableMode,
      cache.showFrozenRowShadow,
      cache.showFrozenColShadow,
      dpr,
    );

    ctx.restore();
  }


  private paintFrameDirect(
    frame: Rsf1FrameView,
    metrics: SheetLayoutMetrics,
    sheetIdx: number,
    fullVw: number,
    fullVh: number,
    gridVw: number,
    gridVh: number,
    dpr: number,
    contentVersion = -1,
    overlayState: BackendOverlayState | null = null,
    prefetchedFg?: {
      readonly viewFlags: SheetViewFlags | undefined;
      readonly listDvRules: readonly DataValidation[];
      readonly dvAxes: { readonly colAxis: VisibleAxisCache; readonly rowAxis: VisibleAxisCache } | null;
    },
    drawings: readonly SheetDrawingItem[] = EMPTY_DRAWINGS,
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenX = Math.max(headerW, frame.header.frozenXPx);
    const frozenY = Math.max(headerH, frame.header.frozenYPx);

    const clearW = Math.max(this.canvas.width, Math.ceil(fullVw * dpr));
    const clearH = Math.max(this.canvas.height, Math.ceil(fullVh * dpr));

    ctx.save();
    // 1. Base surface clear at identity transform (eliminates HiDPI 1.25x 1px right/bottom seam & Dark Mode white flash)
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.fillStyle = tokens.cellBg;
    ctx.fillRect(0, 0, clearW, clearH);
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

    const meta = this.collectFrameMeta(frame);
    const paneClipMap = this.buildPaneClipMap(headerW, headerH, frozenX, frozenY, gridVw, gridVh);
    const hasDecorators = hasCellDecorators(this.pluginRegistry) && meta.cellCoords.size > 0;
    const padX = frame.header.tableMode ? 10 : 8;
    const hasDrawings = drawings.length > 0;
    if (hasDrawings) {
      this.drawingLayer.prepareFrame(this.buildDrawingFrameContext(drawings, metrics, paneClipMap));
    }

    let sawMarchingAnts = false;
    const activeCellRectByPane = new Map<number, { x: number; y: number; w: number; h: number }>();
    for (const [paneId, ovs] of meta.dynamicOverlaysByPane.entries()) {
      for (const ov of ovs) {
        if (ov.kind === Rsf1OverlayKind.MarchingAnts) {
          sawMarchingAnts = true;
        } else if (ov.kind === Rsf1OverlayKind.ActiveCell && !activeCellRectByPane.has(paneId)) {
          activeCellRectByPane.set(paneId, { x: ov.xPx, y: ov.yPx, w: ov.wPx, h: ov.hPx });
        }
      }
    }
    this.updateMarchingAntsState(sawMarchingAnts);

    const paintedPanes = new Set<number>();

    // 2. Render each pane strictly inside its clip region
    for (const slice of meta.paneSlices) {
      const clipRect = paneClipMap.get(slice.pane);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;
      paintedPanes.add(slice.pane);

      const contentOvs = meta.paneContentOverlays.get(slice.pane) ?? [];
      const staticOvs = meta.staticOverlaysByPane.get(slice.pane) ?? [];
      const dynOvs = meta.dynamicOverlaysByPane.get(slice.pane) ?? [];
      const paneBoxes: ContentOcclusionBox[] | undefined = meta.hasPeerNameTags ? [] : undefined;

      ctx.save();
      ctx.beginPath();
      ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      ctx.clip();

      const resolvedLooks = this.paintPaneStaticBase(
        ctx,
        frame,
        sheetIdx,
        slice.start,
        slice.count,
        contentOvs,
        meta.cellCoords,
        hasDecorators,
        dpr,
      );
      if (this.focusCrosshairEnabled) {
        this.paintPaneFocusCrosshair(
          ctx,
          sheetIdx,
          metrics,
          slice.pane,
          clipRect,
          overlayState,
          activeCellRectByPane.get(slice.pane) ?? null,
          dpr,
        );
      }
      if (dynOvs.length > 0) {
        this.paintPaneSelectionWashes(ctx, dynOvs, activeCellRectByPane.get(slice.pane) ?? null);
      }
      this.paintPaneStaticForeground(
        ctx,
        frame,
        sheetIdx,
        contentVersion,
        metrics,
        frozenX,
        frozenY,
        gridVw,
        gridVh,
        slice.pane,
        slice.start,
        slice.count,
        contentOvs,
        resolvedLooks,
        meta.cellFonts,
        meta.bordersByPane,
        padX,
        paneBoxes,
        dpr,
        prefetchedFg,
      );
      if (hasDrawings) {
        this.drawingLayer.paintPane(ctx, slice.pane, tokens, dpr);
      }
      if (staticOvs.length > 0) {
        this.paintPaneTopOverlays(ctx, staticOvs, clipRect, paneBoxes, dpr);
      }
      if (dynOvs.length > 0) {
        this.paintPaneTopOverlays(ctx, dynOvs, clipRect, paneBoxes, dpr);
      }
      if (this.formulaRefHighlights.length > 0) {
        this.paintPaneFormulaRefHighlights(ctx, sheetIdx, metrics, slice.pane, dpr);
      }

      ctx.restore();
    }

    // Also render overlays & drawings on panes that had 0 cells (e.g. empty sheet selection or image-only rows)
    for (const paneId of SINGLE_PANE_IDS) {
      if (paintedPanes.has(paneId)) continue;
      const contentOvs = meta.paneContentOverlays.get(paneId);
      const staticOvs = meta.staticOverlaysByPane.get(paneId);
      const dynOvs = meta.dynamicOverlaysByPane.get(paneId);
      const paneHasDrawings = hasDrawings && this.drawingLayer.hasPaneDrawings(paneId);
      if (
        (!contentOvs || contentOvs.length === 0) &&
        (!staticOvs || staticOvs.length === 0) &&
        (!dynOvs || dynOvs.length === 0) &&
        !paneHasDrawings
      ) {
        continue;
      }
      const clipRect = paneClipMap.get(paneId);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;
      const paneBoxes: ContentOcclusionBox[] | undefined = meta.hasPeerNameTags ? [] : undefined;

      ctx.save();
      ctx.beginPath();
      ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      ctx.clip();
      if (contentOvs && contentOvs.length > 0) {
        for (const ov of contentOvs) {
          if (ov.kind === Rsf1OverlayKind.DataBar) this.paintDataBarOverlay(ctx, ov, dpr);
          else if (ov.kind === Rsf1OverlayKind.CellIcon) {
            paintRuleIcon(ctx, RULE_ICON_SETS[ov.aux >> 8]!, ov.aux & 0xff, ov.xPx, ov.yPx, ov.wPx);
          }
        }
      }
      if (this.focusCrosshairEnabled) {
        this.paintPaneFocusCrosshair(
          ctx,
          sheetIdx,
          metrics,
          paneId,
          clipRect,
          overlayState,
          activeCellRectByPane.get(paneId) ?? null,
          dpr,
        );
      }
      if (dynOvs && dynOvs.length > 0) {
        this.paintPaneSelectionWashes(ctx, dynOvs, activeCellRectByPane.get(paneId) ?? null);
      }
      if (contentOvs && contentOvs.length > 0) {
        this.paintPaneInteractiveWidgets(ctx, contentOvs, paneBoxes, dpr);
      }
      if (paneHasDrawings) {
        this.drawingLayer.paintPane(ctx, paneId, tokens, dpr);
      }
      if (staticOvs && staticOvs.length > 0) {
        this.paintPaneTopOverlays(ctx, staticOvs, clipRect, paneBoxes, dpr);
      }
      if (dynOvs && dynOvs.length > 0) {
        this.paintPaneTopOverlays(ctx, dynOvs, clipRect, paneBoxes, dpr);
      }
      if (this.formulaRefHighlights.length > 0) {
        this.paintPaneFormulaRefHighlights(ctx, sheetIdx, metrics, paneId, dpr);
      }
      ctx.restore();
    }

    // Flush lazy media decodes AFTER all RSF1 frame reads complete (prevents WASM memory.grow detachment!)
    if (hasDrawings) {
      this.drawingLayer.flushScheduledDecodes(this.fetchMediaAsset);
    }

    if (meta.paneSlices.length === 0) {
      this.maybePaintFallbackEmptyGridlines(ctx, frame, prefetchedFg, sheetIdx, contentVersion, metrics, frozenX, frozenY, gridVw, gridVh, paneClipMap, dpr);
    }

    if (
      (this.pageBreakOverlay && this.pageBreakOverlay.sheetIndex === sheetIdx) ||
      (this.dragMovePreview && this.dragMovePreview.sheetIndex === sheetIdx)
    ) {
      for (const paneId of SINGLE_PANE_IDS) {
        const clipRect = paneClipMap.get(paneId);
        if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;
        ctx.save();
        ctx.beginPath();
        ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
        ctx.clip();
        if (this.pageBreakOverlay && this.pageBreakOverlay.sheetIndex === sheetIdx) {
          this.paintPanePageBreakOverlay(
            ctx,
            sheetIdx,
            metrics,
            paneId,
            clipRect,
            this.pageBreakOverlay,
            dpr,
          );
        }
        if (this.dragMovePreview && this.dragMovePreview.sheetIndex === sheetIdx) {
          this.paintPaneDragMovePreview(ctx, sheetIdx, metrics, paneId, this.dragMovePreview, dpr);
        }
        ctx.restore();
      }
    }

    this.paintDrawingSelection(ctx, sheetIdx, drawings, metrics, paneClipMap, dpr);

    // 3-5. Headers, FrozenEdgeShadow & Google Sheets 14px Docked Scrollbars
    this.paintChromeOverlays(
      metrics,
      sheetIdx,
      contentVersion,
      overlayState,
      meta.dynamicOverlaysByPane,
      fullVw,
      fullVh,
      gridVw,
      gridVh,
      frozenX,
      frozenY,
      frame.header.tableMode,
      frame.header.showFrozenRowShadow,
      frame.header.showFrozenColShadow,
      dpr,
    );

    ctx.restore();
  }


  /** Pass A (non-default cell fills + CellDecoratorPlugin) & Pass A2 (DataBar + CellIcon). */
  private paintPaneStaticBase(
    ctx: Canvas2DContextLike,
    frame: Rsf1FrameView,
    sheetIdx: number,
    cellStart: number,
    cellCount: number,
    contentOverlays: readonly Rsf1OverlayCmd[],
    cellCoords: ReadonlyMap<number, CellCoordMeta>,
    hasDecorators: boolean,
    dpr: number,
  ): Map<
    number,
    {
      readonly look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>>;
      readonly lookCtx: CellLookContext;
    }
  > | null {
    const tokens = this.tokens;
    const defaultBgArgb = this.defaultBgArgb;
    const cellEnd = cellStart + cellCount;
    const resolvedLooks = hasDecorators
      ? new Map<
          number,
          {
            readonly look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>>;
            readonly lookCtx: CellLookContext;
          }
        >()
      : null;

    let lastFillStyle = '';

    for (let i = cellStart; i < cellEnd; i++) {
      // Zero UTF-8 decode in Pass A unless a CellDecoratorPlugin actually inspects this cell!
      const cell = frame.readCellStyleInto(i, this.cellScratch);
      let overrideBgCss: string | null = null;
      let decorated:
        | {
            readonly look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>>;
            readonly lookCtx: CellLookContext;
          }
        | undefined;

      if (hasDecorators && this.pluginRegistry) {
        const meta = cellCoords.get(i);
        if (meta) {
          const snap = this.backend.getCellSnapshot(sheetIdx, meta.row, meta.col);
          const formattedText =
            cell.strByteLen > 0 ? frame.decodeString(cell.strOffset, cell.strByteLen) : '';
          const lookCtx: CellLookContext = {
            sheetId: sheetIdx,
            row: meta.row,
            col: meta.col,
            value:
              snap.valueKind === 'error'
                ? { error: String(snap.rawValue) as '#VALUE!' }
                : snap.rawValue,
            formattedText,
            themeMode: tokens.mode,
            isSelected: false,
            isActive: false,
          };
          const look = this.pluginRegistry.resolveCellLook(lookCtx);
          if (look) {
            decorated = { look, lookCtx };
            resolvedLooks!.set(i, decorated);
            if (look.backColor !== undefined) {
              if (typeof look.backColor === 'number') {
                const u32 = look.backColor >>> 0;
                if (u32 !== defaultBgArgb && (u32 >>> 24) !== 0) {
                  overrideBgCss = cachedArgbToRgba(u32);
                }
              } else if (look.backColor !== tokens.cellBg) {
                overrideBgCss = look.backColor;
              }
            }
          }
        }
      }

      // Compare packed u32 bgArgb === defaultBgArgb BEFORE formatting CSS string!
      if (overrideBgCss !== null) {
        if (overrideBgCss !== lastFillStyle) {
          ctx.fillStyle = overrideBgCss;
          lastFillStyle = overrideBgCss;
        }
        ctx.fillRect(cell.xPx, cell.yPx, cell.wPx, cell.hPx);
      } else if (decorated?.look.backColor === undefined) {
        const bgU32 = cell.bgArgb >>> 0;
        if (bgU32 !== defaultBgArgb && (bgU32 >>> 24) !== 0) {
          const bgCss = cachedArgbToRgba(bgU32);
          if (bgCss !== lastFillStyle) {
            ctx.fillStyle = bgCss;
            lastFillStyle = bgCss;
          }
          ctx.fillRect(cell.xPx, cell.yPx, cell.wPx, cell.hPx);
        }
      }

      if (decorated?.look.hasDecoration && this.pluginRegistry) {
        const rect: CellRect = {
          x: cell.xPx,
          y: cell.yPx,
          width: cell.wPx,
          height: cell.hPx,
          dpr,
        };
        this.pluginRegistry.paintCellDecorations(ctx, rect, decorated.lookCtx);
        lastFillStyle = '';
      }
    }

    // Pass A2: Native RSF1 DataBar & CellIcon overlays (over cell background, under selection wash & text)
    for (const ov of contentOverlays) {
      if (ov.kind === Rsf1OverlayKind.DataBar) {
        this.paintDataBarOverlay(ctx, ov, dpr);
      } else if (ov.kind === Rsf1OverlayKind.CellIcon) {
        paintRuleIcon(ctx, RULE_ICON_SETS[ov.aux >> 8]!, ov.aux & 0xff, ov.xPx, ov.yPx, ov.wPx);
      }
    }

    return resolvedLooks;
  }

  /** Pass B: FindMatch washes + SelectionFillUnderContent + Peer multi-cell washes. */
  private paintPaneSelectionWashes(
    ctx: Canvas2DContextLike,
    dynOverlays: readonly Rsf1OverlayCmd[],
    activeCellRect: { x: number; y: number; w: number; h: number } | null,
  ): void {
    const tokens = this.tokens;
    for (const ov of dynOverlays) {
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
  }

  /** Soft row + column Focus Crosshair highlight drawn in overlay pass (0 grid cache bust!). */
  private paintPaneFocusCrosshair(
    ctx: Canvas2DContextLike,
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    paneId: number,
    clipRect: PaneClipRect,
    overlayState: BackendOverlayState | null,
    activeCellRect: { x: number; y: number; w: number; h: number } | null,
    dpr: number,
  ): void {
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
    const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
    const offX = isScrollX ? this.scrollX : 0;
    const offY = isScrollY ? this.scrollY : 0;

    let rowY: number | null = null;
    let rowH = 0;
    let colX: number | null = null;
    let colW = 0;

    const ac = overlayState?.selection?.activeCell ?? null;
    if (ac) {
      const merge = this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col);
      const r1 = merge?.startRow ?? ac.row;
      const r2 = merge?.endRow ?? ac.row;
      const c1 = merge?.startCol ?? ac.col;
      const c2 = merge?.endCol ?? ac.col;

      const rowMatchesPane = isScrollY ? r2 >= metrics.frozenRows : r1 < metrics.frozenRows;
      const colMatchesPane = isScrollX ? c2 >= metrics.frozenCols : c1 < metrics.frozenCols;

      if (rowMatchesPane) {
        rowY = headerH + this.backend.getRowOffsetPx(sheetIdx, r1) - offY;
        rowH =
          this.backend.getRowOffsetPx(sheetIdx, r2) +
          this.backend.getRowHeightPx(sheetIdx, r2) -
          this.backend.getRowOffsetPx(sheetIdx, r1);
      }
      if (colMatchesPane) {
        colX = headerW + this.backend.getColOffsetPx(sheetIdx, c1) - offX;
        colW =
          this.backend.getColOffsetPx(sheetIdx, c2) +
          this.backend.getColWidthPx(sheetIdx, c2) -
          this.backend.getColOffsetPx(sheetIdx, c1);
      }
    } else if (activeCellRect) {
      rowY = activeCellRect.y;
      rowH = activeCellRect.h;
      colX = activeCellRect.x;
      colW = activeCellRect.w;
    }

    if ((rowY === null || rowH <= 0) && (colX === null || colW <= 0)) return;

    const bandFill =
      this.tokens.mode === 'dark' ? 'rgba(110, 176, 248, 0.09)' : 'rgba(66, 149, 245, 0.07)';
    const guideStroke =
      this.tokens.mode === 'dark' ? 'rgba(110, 176, 248, 0.24)' : 'rgba(66, 149, 245, 0.22)';

    ctx.save();
    ctx.fillStyle = bandFill;

    if (rowY !== null && rowH > 0) {
      if (colX !== null && colW > 0) {
        const leftW = Math.max(0, colX - clipRect.x);
        if (leftW > 0) ctx.fillRect(clipRect.x, rowY, leftW, rowH);
        const rightStart = colX + colW;
        const rightW = Math.max(0, clipRect.x + clipRect.w - rightStart);
        if (rightW > 0) ctx.fillRect(rightStart, rowY, rightW, rowH);
      } else {
        ctx.fillRect(clipRect.x, rowY, clipRect.w, rowH);
      }
    }

    if (colX !== null && colW > 0) {
      if (rowY !== null && rowH > 0) {
        const topH = Math.max(0, rowY - clipRect.y);
        if (topH > 0) ctx.fillRect(colX, clipRect.y, colW, topH);
        const botStart = rowY + rowH;
        const botH = Math.max(0, clipRect.y + clipRect.h - botStart);
        if (botH > 0) ctx.fillRect(colX, botStart, colW, botH);
      } else {
        ctx.fillRect(colX, clipRect.y, colW, clipRect.h);
      }
    }

    ctx.strokeStyle = guideStroke;
    ctx.lineWidth = crispHairlineWidth(dpr);
    ctx.setLineDash([]);
    ctx.beginPath();
    if (rowY !== null && rowH > 0) {
      const ty = crispLine(rowY, dpr);
      const by = crispLine(rowY + rowH, dpr);
      ctx.moveTo(clipRect.x, ty);
      ctx.lineTo(clipRect.x + clipRect.w, ty);
      ctx.moveTo(clipRect.x, by);
      ctx.lineTo(clipRect.x + clipRect.w, by);
    }
    if (colX !== null && colW > 0) {
      const lx = crispLine(colX, dpr);
      const rx = crispLine(colX + colW, dpr);
      ctx.moveTo(lx, clipRect.y);
      ctx.lineTo(lx, clipRect.y + clipRect.h);
      ctx.moveTo(rx, clipRect.y);
      ctx.lineTo(rx, clipRect.y + clipRect.h);
    }
    ctx.stroke();
    ctx.restore();
  }

  /** Colored dashed reference highlights for active formula drafts (drawn in overlay pass!). */
  private paintPaneFormulaRefHighlights(
    ctx: Canvas2DContextLike,
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    paneId: number,
    dpr: number,
  ): void {
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
    const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
    const offX = isScrollX ? this.scrollX : 0;
    const offY = isScrollY ? this.scrollY : 0;

    for (const ref of this.formulaRefHighlights) {
      if (ref.sheetIdx !== sheetIdx) continue;
      const r = normalizeRange(ref.range);
      const top = r.startRow < metrics.frozenRows;
      const bottom = r.endRow >= metrics.frozenRows;
      const left = r.startCol < metrics.frozenCols;
      const right = r.endCol >= metrics.frozenCols;
      const intersects =
        paneId === Rsf1PaneId.TopLeft
          ? top && left
          : paneId === Rsf1PaneId.TopRight
            ? top && right
            : paneId === Rsf1PaneId.BottomLeft
              ? bottom && left
              : bottom && right;
      if (!intersects) continue;

      const x1 = headerW + this.backend.getColOffsetPx(sheetIdx, r.startCol) - offX;
      const y1 = headerH + this.backend.getRowOffsetPx(sheetIdx, r.startRow) - offY;
      const x2 =
        headerW +
        this.backend.getColOffsetPx(sheetIdx, r.endCol) +
        this.backend.getColWidthPx(sheetIdx, r.endCol) -
        offX;
      const y2 =
        headerH +
        this.backend.getRowOffsetPx(sheetIdx, r.endRow) +
        this.backend.getRowHeightPx(sheetIdx, r.endRow) -
        offY;
      const w = Math.max(0, x2 - x1);
      const h = Math.max(0, y2 - y1);
      if (w <= 0 || h <= 0) continue;

      const color = getFormulaRefColor(ref.colorIndex, this.tokens.mode);
      ctx.save();
      ctx.fillStyle = color.fill;
      ctx.fillRect(x1, y1, w, h);

      ctx.strokeStyle = color.stroke;
      ctx.lineWidth = ref.active ? 2 : 1.5;
      ctx.setLineDash([4, 2]);
      ctx.strokeRect(
        crispLine(x1 + 0.5, dpr),
        crispLine(y1 + 0.5, dpr),
        Math.max(0, w - 1),
        Math.max(0, h - 1),
      );

      ctx.setLineDash([]);
      ctx.fillStyle = color.stroke;
      const dot = 4;
      ctx.fillRect(x1 - 1, y1 - 1, dot, dot);
      ctx.fillRect(x1 + w - dot + 1, y1 - 1, dot, dot);
      ctx.fillRect(x1 - 1, y1 + h - dot + 1, dot, dot);
      ctx.fillRect(x1 + w - dot + 1, y1 + h - dot + 1, dot, dot);
      ctx.restore();
    }
  }

  /**
   * Defense-in-depth fallback gridline painter invoked when an RSF1 frame has `cellCount === 0`
   * (e.g. `EmptyPlaceholderBackend`) and gridlines are enabled, guaranteeing the canvas never shows
   * an empty white void.
   */
  private maybePaintFallbackEmptyGridlines(
    ctx: Canvas2DContextLike,
    frame: Rsf1FrameView,
    prefetchedFg: { readonly viewFlags?: SheetViewFlags | undefined } | null | undefined,
    sheetIdx: number,
    contentVersion: number,
    metrics: SheetLayoutMetrics,
    frozenX: number,
    frozenY: number,
    gridVw: number,
    gridVh: number,
    paneClipMap: ReadonlyMap<number, PaneClipRect>,
    dpr: number,
  ): void {
    const viewFlags = prefetchedFg ? prefetchedFg.viewFlags : this.backend.getSheetViewFlags?.(sheetIdx);
    if (frame.header.hideGridlines || viewFlags?.showGridlines === false) return;
    this.paintFallbackEmptyGridlines(ctx, sheetIdx, contentVersion, metrics, frozenX, frozenY, gridVw, gridVh, paneClipMap, dpr);
  }

  private paintFallbackEmptyGridlines(
    ctx: Canvas2DContextLike,
    sheetIdx: number,
    contentVersion: number,
    metrics: SheetLayoutMetrics,
    frozenX: number,
    frozenY: number,
    gridVw: number,
    gridVh: number,
    paneClipMap: ReadonlyMap<number, PaneClipRect>,
    dpr: number,
  ): void {
    const { colAxis, rowAxis } = this.getVisibleAxes(
      sheetIdx,
      contentVersion,
      metrics,
      frozenX,
      frozenY,
      gridVw,
      gridVh,
    );
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;

    for (const paneId of SINGLE_PANE_IDS) {
      const clipRect = paneClipMap.get(paneId);
      if (!clipRect || clipRect.w <= 0 || clipRect.h <= 0) continue;
      const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
      const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
      const cols = isScrollX ? colAxis.scrollable : colAxis.frozen;
      const rows = isScrollY ? rowAxis.scrollable : rowAxis.frozen;
      if (cols.length === 0 || rows.length === 0) continue;
      const offX = isScrollX ? this.scrollX : 0;
      const offY = isScrollY ? this.scrollY : 0;

      const xStart = Math.max(clipRect.x, headerW + cols[0]!.offsetPx - offX);
      const lastCol = cols[cols.length - 1]!;
      const xEnd = Math.min(
        clipRect.x + clipRect.w,
        headerW + lastCol.offsetPx + lastCol.sizePx - offX,
      );
      const yStart = Math.max(clipRect.y, headerH + rows[0]!.offsetPx - offY);
      const lastRow = rows[rows.length - 1]!;
      const yEnd = Math.min(
        clipRect.y + clipRect.h,
        headerH + lastRow.offsetPx + lastRow.sizePx - offY,
      );
      if (xEnd <= xStart || yEnd <= yStart) continue;

      ctx.save();
      ctx.beginPath();
      ctx.rect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
      ctx.clip();
      ctx.strokeStyle = this.tokens.gridLine;
      ctx.lineWidth = crispHairlineWidth(dpr);
      ctx.setLineDash([]);
      ctx.beginPath();
      for (const c of cols) {
        if (c.sizePx <= 0) continue;
        const rx = crispLine(headerW + c.offsetPx + c.sizePx - offX, dpr);
        ctx.moveTo(rx, yStart);
        ctx.lineTo(rx, yEnd);
      }
      for (const r of rows) {
        if (r.sizePx <= 0) continue;
        const by = crispLine(headerH + r.offsetPx + r.sizePx - offY, dpr);
        ctx.moveTo(xStart, by);
        ctx.lineTo(xEnd, by);
      }
      ctx.stroke();
      ctx.restore();
    }
  }

  private paintPaneDragMovePreview(
    ctx: Canvas2DContextLike,
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    paneId: number,
    preview: DragMovePreviewOverlay,
    dpr: number,
  ): void {
    const r = normalizeRange(preview.range);
    const top = r.startRow < metrics.frozenRows;
    const bottom = r.endRow >= metrics.frozenRows;
    const left = r.startCol < metrics.frozenCols;
    const right = r.endCol >= metrics.frozenCols;
    const intersects =
      paneId === Rsf1PaneId.TopLeft
        ? top && left
        : paneId === Rsf1PaneId.TopRight
          ? top && right
          : paneId === Rsf1PaneId.BottomLeft
            ? bottom && left
            : bottom && right;
    if (!intersects) return;

    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
    const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
    const offX = isScrollX ? this.scrollX : 0;
    const offY = isScrollY ? this.scrollY : 0;

    const x1 = headerW + this.backend.getColOffsetPx(sheetIdx, r.startCol) - offX;
    const y1 = headerH + this.backend.getRowOffsetPx(sheetIdx, r.startRow) - offY;
    const x2 =
      headerW +
      this.backend.getColOffsetPx(sheetIdx, r.endCol) +
      this.backend.getColWidthPx(sheetIdx, r.endCol) -
      offX;
    const y2 =
      headerH +
      this.backend.getRowOffsetPx(sheetIdx, r.endRow) +
      this.backend.getRowHeightPx(sheetIdx, r.endRow) -
      offY;
    const w = Math.max(0, x2 - x1);
    const h = Math.max(0, y2 - y1);
    if (w <= 0 || h <= 0) return;

    const isDark = this.tokens.mode === 'dark';
    ctx.save();
    ctx.fillStyle = isDark ? 'rgba(148, 163, 184, 0.12)' : 'rgba(100, 116, 139, 0.08)';
    ctx.fillRect(x1, y1, w, h);
    ctx.strokeStyle = isDark ? 'rgba(203, 213, 225, 0.92)' : 'rgba(71, 85, 105, 0.88)';
    ctx.lineWidth = 2;
    ctx.setLineDash([5, 3]);
    ctx.strokeRect(
      crispLine(x1 + 1, dpr),
      crispLine(y1 + 1, dpr),
      Math.max(0, w - 2),
      Math.max(0, h - 2),
    );
    ctx.restore();
  }

  /**
   * Paints Excel-style Print Area perimeter, dashed horizontal/vertical automatic page-break
   * boundaries, and (when `overlay.mode === 'page-break'`) the Page Break Preview exterior mask
   * and centered `O(visible_pages)` page number watermarks clipped to `paneId`.
   */
  private paintPanePageBreakOverlay(
    ctx: Canvas2DContextLike,
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    paneId: number,
    clipRect: PaneClipRect,
    overlay: PageBreakGridOverlay,
    dpr: number,
  ): void {
    const isPageBreakView = overlay.mode === 'page-break';
    const isDark = this.tokens.mode === 'dark';
    const maskFill = isDark ? 'rgba(15, 23, 42, 0.48)' : 'rgba(148, 163, 184, 0.24)';
    const areaRaw = overlay.explicitPrintArea ?? overlay.printArea;
    if (!areaRaw) {
      if (isPageBreakView) {
        ctx.save();
        ctx.fillStyle = maskFill;
        ctx.fillRect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
        ctx.restore();
      }
      return;
    }

    const area = normalizeRange(areaRaw);
    const top = area.startRow < metrics.frozenRows;
    const bottom = area.endRow >= metrics.frozenRows;
    const left = area.startCol < metrics.frozenCols;
    const right = area.endCol >= metrics.frozenCols;
    const intersects =
      paneId === Rsf1PaneId.TopLeft
        ? top && left
        : paneId === Rsf1PaneId.TopRight
          ? top && right
          : paneId === Rsf1PaneId.BottomLeft
            ? bottom && left
            : bottom && right;
    if (!intersects) {
      if (isPageBreakView) {
        ctx.save();
        ctx.fillStyle = maskFill;
        ctx.fillRect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
        ctx.restore();
      }
      return;
    }

    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
    const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
    const offX = isScrollX ? this.scrollX : 0;
    const offY = isScrollY ? this.scrollY : 0;

    const areaX1 = headerW + this.backend.getColOffsetPx(sheetIdx, area.startCol) - offX;
    const areaY1 = headerH + this.backend.getRowOffsetPx(sheetIdx, area.startRow) - offY;
    const areaX2 =
      headerW +
      this.backend.getColOffsetPx(sheetIdx, area.endCol) +
      this.backend.getColWidthPx(sheetIdx, area.endCol) -
      offX;
    const areaY2 =
      headerH +
      this.backend.getRowOffsetPx(sheetIdx, area.endRow) +
      this.backend.getRowHeightPx(sheetIdx, area.endRow) -
      offY;
    if (areaX2 <= areaX1 || areaY2 <= areaY1) {
      if (isPageBreakView) {
        ctx.save();
        ctx.fillStyle = maskFill;
        ctx.fillRect(clipRect.x, clipRect.y, clipRect.w, clipRect.h);
        ctx.restore();
      }
      return;
    }

    const cx1 = clipRect.x;
    const cy1 = clipRect.y;
    const cx2 = clipRect.x + clipRect.w;
    const cy2 = clipRect.y + clipRect.h;

    if (isPageBreakView) {
      const ix1 = Math.max(cx1, Math.min(cx2, areaX1));
      const iy1 = Math.max(cy1, Math.min(cy2, areaY1));
      const ix2 = Math.max(ix1, Math.min(cx2, areaX2));
      const iy2 = Math.max(iy1, Math.min(cy2, areaY2));
      ctx.save();
      ctx.fillStyle = maskFill;
      if (iy1 > cy1) ctx.fillRect(cx1, cy1, cx2 - cx1, iy1 - cy1);
      if (iy2 < cy2) ctx.fillRect(cx1, iy2, cx2 - cx1, cy2 - iy2);
      if (ix1 > cx1 && iy2 > iy1) ctx.fillRect(cx1, iy1, ix1 - cx1, iy2 - iy1);
      if (ix2 < cx2 && iy2 > iy1) ctx.fillRect(ix2, iy1, cx2 - ix2, iy2 - iy1);
      ctx.restore();
    }

    const spanX1 = Math.max(cx1 - 2, areaX1);
    const spanX2 = Math.min(cx2 + 2, areaX2);
    const spanY1 = Math.max(cy1 - 2, areaY1);
    const spanY2 = Math.min(cy2 + 2, areaY2);

    const excelPrintBlue = isDark ? '#669DF6' : '#1E4E8C';
    const breakStroke = isPageBreakView ? excelPrintBlue : isDark ? '#8FA6C4' : '#52657D';
    const areaFrameStroke = isPageBreakView ? excelPrintBlue : isDark ? '#A5B8D0' : '#3F5168';

    // Visible content coordinate bounds in this pane for O(log B) break & watermark culling
    const minContentX = Math.max(0, cx1 - headerW + offX);
    const maxContentX = Math.max(minContentX, cx2 - headerW + offX);
    const minContentY = Math.max(0, cy1 - headerH + offY);
    const maxContentY = Math.max(minContentY, cy2 - headerH + offY);

    const minVisCol = isScrollX
      ? Math.max(metrics.frozenCols, this.backend.colAtContentX(sheetIdx, minContentX).col)
      : 0;
    const maxVisCol = isScrollX
      ? this.backend.colAtContentX(sheetIdx, maxContentX).col + 1
      : Math.max(0, metrics.frozenCols - 1);
    const minVisRow = isScrollY
      ? Math.max(metrics.frozenRows, this.backend.rowAtContentY(sheetIdx, minContentY).row)
      : 0;
    const maxVisRow = isScrollY
      ? this.backend.rowAtContentY(sheetIdx, maxContentY).row + 1
      : Math.max(0, metrics.frozenRows - 1);

    ctx.save();

    // 1. Centered Page Number Watermarks (`Trang 1`, `Trang 2`, ...) in O(visible_pages)
    if (isPageBreakView && spanX2 > spanX1 && spanY2 > spanY1) {
      const rowEdges: number[] = [area.startRow];
      for (const rb of overlay.rowBreaks) {
        if (rb > area.startRow && rb <= area.endRow) rowEdges.push(rb);
      }
      rowEdges.push(area.endRow + 1);

      const colEdges: number[] = [area.startCol];
      for (const cb of overlay.colBreaks) {
        if (cb > area.startCol && cb <= area.endCol) colEdges.push(cb);
      }
      colEdges.push(area.endCol + 1);

      const numRowBands = rowEdges.length - 1;
      const numColBands = colEdges.length - 1;
      const rbStart = Math.max(0, lowerBoundIndex(rowEdges, minVisRow + 1) - 1);
      const cbStart = Math.max(0, lowerBoundIndex(colEdges, minVisCol + 1) - 1);
      const overThenDown = overlay.pageOrder === 'over-then-down';
      const tpl = overlay.pageWatermarkTemplate ?? 'Trang {0}';

      ctx.fillStyle = isDark ? 'rgba(148, 163, 184, 0.30)' : 'rgba(100, 116, 139, 0.28)';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      let lastFontPx = -1;

      for (let rbi = rbStart; rbi < numRowBands; rbi++) {
        const r0 = rowEdges[rbi]!;
        if (r0 > maxVisRow) break;
        const r1 = rowEdges[rbi + 1]! - 1;
        const by1 = headerH + this.backend.getRowOffsetPx(sheetIdx, r0) - offY;
        const by2 =
          headerH +
          this.backend.getRowOffsetPx(sheetIdx, r1) +
          this.backend.getRowHeightPx(sheetIdx, r1) -
          offY;
        if (by2 < cy1 || by1 > cy2) continue;
        const visBy1 = Math.max(cy1, by1);
        const visBy2 = Math.min(cy2, by2);
        const bh = by2 - by1;

        for (let cbi = cbStart; cbi < numColBands; cbi++) {
          const c0 = colEdges[cbi]!;
          if (c0 > maxVisCol) break;
          const c1 = colEdges[cbi + 1]! - 1;
          const bx1 = headerW + this.backend.getColOffsetPx(sheetIdx, c0) - offX;
          const bx2 =
            headerW +
            this.backend.getColOffsetPx(sheetIdx, c1) +
            this.backend.getColWidthPx(sheetIdx, c1) -
            offX;
          if (bx2 < cx1 || bx1 > cx2) continue;
          const bw = bx2 - bx1;
          const visBx1 = Math.max(cx1, bx1);
          const visBx2 = Math.min(cx2, bx2);
          if (visBx2 - visBx1 < 36 || visBy2 - visBy1 < 20) continue;

          const pageNum = overThenDown
            ? rbi * numColBands + cbi + 1
            : cbi * numRowBands + rbi + 1;
          const fontPx = Math.round(Math.min(34, Math.max(13, Math.min(bw * 0.16, bh * 0.22))));
          if (fontPx !== lastFontPx) {
            ctx.font = `700 ${fontPx}px ${UI_FONT_STACK}`;
            lastFontPx = fontPx;
          }
          const cx = snapTextCoord((Math.max(cx1 - 80, bx1) + Math.min(cx2 + 80, bx2)) * 0.5, dpr);
          const cy = snapTextCoord((Math.max(cy1 - 40, by1) + Math.min(cy2 + 40, by2)) * 0.5, dpr);
          ctx.fillText(tpl.replace('{0}', String(pageNum)), cx, cy);
        }
      }
    }

    // 2. Page-break boundaries: automatic ones dashed, manual ones solid, the dragged one thick
    if (spanX2 > spanX1 && spanY2 > spanY1) {
      const { dragged } = overlay;
      const dash = isPageBreakView ? [6, 4] : [5, 4];
      const lineWidth = isPageBreakView ? 1.5 : Math.max(1, crispHairlineWidth(dpr));
      const strokeBreaks = (
        axis: 'row' | 'col',
        breaks: readonly number[],
        style: { readonly width: number; readonly dash: number[] },
      ): void => {
        const isRow = axis === 'row';
        const [first, last] = isRow ? [area.startRow, area.endRow] : [area.startCol, area.endCol];
        const [minVis, maxVis] = isRow ? [minVisRow, maxVisRow] : [minVisCol, maxVisCol];
        ctx.lineWidth = style.width;
        ctx.setLineDash(style.dash);
        ctx.beginPath();
        for (let i = lowerBoundIndex(breaks, Math.max(first + 1, minVis)); i < breaks.length; i++) {
          const brk = breaks[i]!;
          if (brk > maxVis || brk > last) break;
          if (isRow) {
            const y = crispLine(headerH + this.backend.getRowOffsetPx(sheetIdx, brk) - offY, dpr);
            if (y >= cy1 - 1 && y <= cy2 + 1) (ctx.moveTo(spanX1, y), ctx.lineTo(spanX2, y));
          } else {
            const x = crispLine(headerW + this.backend.getColOffsetPx(sheetIdx, brk) - offX, dpr);
            if (x >= cx1 - 1 && x <= cx2 + 1) (ctx.moveTo(x, spanY1), ctx.lineTo(x, spanY2));
          }
        }
        ctx.stroke();
      };
      ctx.strokeStyle = breakStroke;
      for (const axis of ['row', 'col'] as const) {
        const all = (axis === 'row' ? overlay.rowBreaks : overlay.colBreaks).filter(
          (b) => dragged?.axis !== axis || b !== dragged.from,
        );
        const manual = new Set(axis === 'row' ? overlay.manualRowBreaks : overlay.manualColBreaks);
        const automatic = all.filter((b) => !manual.has(b));
        const own = all.filter((b) => manual.has(b));
        if (automatic.length > 0) strokeBreaks(axis, automatic, { width: lineWidth, dash });
        if (own.length > 0) strokeBreaks(axis, own, { width: isPageBreakView ? 2 : lineWidth, dash: [] });
      }
      if (dragged && dragged.to !== null) strokeBreaks(dragged.axis, [dragged.to], { width: 3, dash: [] });
    }

    // 3. Outer Print Area perimeter (2px solid Excel blue in page-break view; 1.5px solid when explicit Print Area is set)
    const isExplicit = overlay.explicitPrintArea !== null;
    ctx.strokeStyle = isPageBreakView || isExplicit ? areaFrameStroke : breakStroke;
    ctx.lineWidth = isPageBreakView ? 2 : isExplicit ? 1.5 : Math.max(1, crispHairlineWidth(dpr));
    ctx.setLineDash(isPageBreakView || isExplicit ? [] : [5, 4]);
    const fx = crispLine(areaX1, dpr);
    const fy = crispLine(areaY1, dpr);
    const fw = Math.max(0, crispLine(areaX2, dpr) - fx);
    const fh = Math.max(0, crispLine(areaY2, dpr) - fy);
    if (fw > 0 && fh > 0) {
      ctx.strokeRect(fx, fy, fw, fh);
    }

    ctx.restore();
  }

  /** Cached list of `kind === 'list'` Data Validation rules on `sheetIdx` (0 overhead when none). */
  private getListDataValidations(
    sheetIdx: number,
    contentVersion: number,
  ): readonly DataValidation[] {
    if (typeof this.backend.listDataValidations !== 'function') return [];
    const key = `${contentVersion}|${sheetIdx}`;
    if (contentVersion >= 0 && this.listDvCache && this.listDvCache.key === key) {
      return this.listDvCache.rules;
    }
    const rules = this.backend
      .listDataValidations(sheetIdx, { row: 0, col: 0 })
      .filter((r) => r.kind === 'list');
    if (contentVersion >= 0) {
      this.listDvCache = { key, rules };
    }
    return rules;
  }

  /** Pass C (coalesced gridlines), Pass D (batched custom borders), Pass E (batched text + DV chips), Pass F (widgets). */
  private paintPaneStaticForeground(
    ctx: Canvas2DContextLike,
    frame: Rsf1FrameView,
    sheetIdx: number,
    contentVersion: number,
    metrics: SheetLayoutMetrics,
    frozenX: number,
    frozenY: number,
    vw: number,
    vh: number,
    paneId: number,
    cellStart: number,
    cellCount: number,
    contentOverlays: readonly Rsf1OverlayCmd[],
    resolvedLooks: Map<
      number,
      {
        readonly look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>>;
        readonly lookCtx: CellLookContext;
      }
    > | null,
    cellFonts: ReadonlyMap<number, CellFont>,
    bordersByPane: ReadonlyMap<number, readonly number[]> | null,
    padX: number,
    occupiedContentBoxes: ContentOcclusionBox[] | undefined,
    dpr: number,
    prefetchedFg?: {
      readonly viewFlags: SheetViewFlags | undefined;
      readonly listDvRules: readonly DataValidation[];
      readonly dvAxes: { readonly colAxis: VisibleAxisCache; readonly rowAxis: VisibleAxisCache } | null;
    },
  ): void {
    const tokens = this.tokens;
    const cellEnd = cellStart + cellCount;

    // Pass C: Coalesced Crisp 1px Physical Hairline Gridlines (honors RSF1 flag & backend view flags; keeps explicit borders!)
    const viewFlags = prefetchedFg ? prefetchedFg.viewFlags : this.backend.getSheetViewFlags?.(sheetIdx);
    const hideGridlines = frame.header.hideGridlines || viewFlags?.showGridlines === false;
    const textState: TextPaintState = { lastFont: '', lastFillStyle: '' };
    const spills = this.measureTextSpills(
      ctx,
      frame,
      contentOverlays,
      (i) => resolvedLooks?.get(i)?.look,
      cellFonts,
      padX,
      textState,
    );
    if (!hideGridlines && cellCount > 0) {
      this.paintCoalescedGridlines(ctx, frame, cellStart, cellEnd, [...spills.values()], dpr);
    }

    // Pass D: Batched Custom Cell Borders grouped by (colorArgb, widthPx, lineStyle)
    if (frame.header.borderCount > 0) {
      const paneIndices = bordersByPane ? bordersByPane.get(paneId) : undefined;
      if (!bordersByPane || (paneIndices && paneIndices.length > 0)) {
        this.paintBatchedBorders(ctx, frame, paneId, paneIndices, dpr);
      }
    }

    // Optional DV List Chip lookup — strictly gated on sheets that actually have list DV rules (0 perf hit otherwise!)
    const listDvRules = prefetchedFg
      ? prefetchedFg.listDvRules
      : viewFlags?.showFormulas
        ? []
        : this.getListDataValidations(sheetIdx, contentVersion);
    let dvAxes: { readonly colAxis: VisibleAxisCache; readonly rowAxis: VisibleAxisCache } | null = null;
    const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
    const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
    const paneOffX = isScrollX ? this.scrollX : 0;
    const paneOffY = isScrollY ? this.scrollY : 0;
    if (listDvRules.length > 0) {
      dvAxes = prefetchedFg
        ? prefetchedFg.dvAxes
        : this.getVisibleAxes(sheetIdx, contentVersion, metrics, frozenX, frozenY, vw, vh);
    }

    // Pass E: Cell Text, DV List Colored Chips, Spill Ghost Borders, Comment Dots
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'left';
    textState.lastFont = '';
    const coordOf = (cell: Rsf1CellCmd): CellCoord => ({
      row: this.backend.rowAtContentY(sheetIdx, cell.yPx - metrics.colHeaderHeightPx + paneOffY + 1).row,
      col: this.backend.colAtContentX(sheetIdx, cell.xPx - metrics.rowHeaderWidthPx + paneOffX + 1).col,
    });

    for (let i = cellStart; i < cellEnd; i++) {
      const cell = frame.readCellStyleInto(i, this.cellScratch);
      const decorated = resolvedLooks?.get(i)?.look;

      if (cell.spillGhost) {
        ctx.save();
        ctx.strokeStyle = tokens.accent;
        ctx.globalAlpha = 0.35;
        ctx.lineWidth = crispHairlineWidth(dpr);
        ctx.strokeRect(
          crispLine(cell.xPx, dpr),
          crispLine(cell.yPx, dpr),
          Math.max(0, cell.wPx - 1),
          Math.max(0, cell.hPx - 1),
        );
        ctx.restore();
      }

      if (cell.hasCommentDot) {
        if (textState.lastFillStyle !== tokens.warning) {
          ctx.fillStyle = tokens.warning;
          textState.lastFillStyle = tokens.warning;
        }
        ctx.beginPath();
        ctx.moveTo(cell.xPx + cell.wPx - 6, cell.yPx);
        ctx.lineTo(cell.xPx + cell.wPx, cell.yPx);
        ctx.lineTo(cell.xPx + cell.wPx, cell.yPx + 6);
        ctx.closePath();
        ctx.fill();
        if (occupiedContentBoxes) {
          occupiedContentBoxes.push({
            x1: cell.xPx + cell.wPx - 8,
            y1: cell.yPx,
            x2: cell.xPx + cell.wPx,
            y2: cell.yPx + 8,
          });
        }
      }

      if (decorated?.hideText || cell.strByteLen === 0) {
        continue;
      }

      cell.text = frame.decodeString(cell.strOffset, cell.strByteLen);
      if (cell.text.length === 0) {
        continue;
      }

      if (
        dvAxes &&
        !cell.wrap &&
        !cell.text.startsWith('=') &&
        !FORMULA_ERROR_TEXTS.has(cell.text) &&
        this.isCellInListDv(
          cell,
          metrics,
          dvAxes.colAxis,
          dvAxes.rowAxis,
          isScrollX,
          isScrollY,
          paneOffX,
          paneOffY,
          listDvRules,
        ) &&
        this.paintDvColoredChip(
          ctx,
          cell,
          padX,
          cellFonts.get(i) ?? DEFAULT_FONT,
          textState,
          occupiedContentBoxes,
          dpr,
        )
      ) {
        continue;
      }

      this.paintClippedCellText(
        ctx,
        cell,
        decorated,
        padX,
        cellFonts.get(i) ?? DEFAULT_FONT,
        textState,
        dpr,
        occupiedContentBoxes,
        coordOf,
        spills.get(i),
      );
    }

    // Pass F: Interactive Cell Widgets (Checkboxes & Filter Buttons)
    if (contentOverlays.length > 0) {
      this.paintPaneInteractiveWidgets(ctx, contentOverlays, occupiedContentBoxes, dpr);
    }
  }

  private isCellInListDv(
    cell: Rsf1CellCmd,
    metrics: SheetLayoutMetrics,
    colAxis: VisibleAxisCache,
    rowAxis: VisibleAxisCache,
    isScrollX: boolean,
    isScrollY: boolean,
    offX: number,
    offY: number,
    rules: readonly DataValidation[],
  ): boolean {
    const contentX = cell.xPx - metrics.rowHeaderWidthPx + offX + 1;
    const contentY = cell.yPx - metrics.colHeaderHeightPx + offY + 1;
    const col = this.lookupAxisIndex(colAxis, contentX, !isScrollX);
    const row = this.lookupAxisIndex(rowAxis, contentY, !isScrollY);
    if (col === null || row === null) return false;
    for (const rule of rules) {
      for (const r of rule.ranges) {
        if (row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol) {
          return true;
        }
      }
    }
    return false;
  }

  /**
   * Paints a refined WCAG >= 4.5:1 rounded Colored Chip for Data Validation list cells.
   * Returns `false` when the cell is too narrow/short or displays a formula error so callers
   * fall through cleanly to `paintClippedCellText`.
   */
  private paintDvColoredChip(
    ctx: Canvas2DContextLike,
    cell: Rsf1CellCmd,
    basePadX: number,
    font: CellFont,
    state: TextPaintState,
    occupiedContentBoxes: ContentOcclusionBox[] | undefined,
    dpr: number,
  ): boolean {
    if (FORMULA_ERROR_TEXTS.has(cell.text)) return false;
    const filterRightPad = cell.hasFilterBtn ? 22 : 0;
    const styleIndent = cell.indentLevel * 10;
    const availX = cell.xPx + basePadX - 2 + styleIndent;
    const availW = Math.max(0, cell.wPx - (basePadX - 2) * 2 - styleIndent - filterRightPad);
    if (availW <= 12 || cell.hPx <= 12) return false;

    const colors = resolveDvChipColors(cell.text, this.tokens.mode);
    const fontSizePx = Math.min(font.sizePx, Math.max(10, cell.hPx - 8));
    const cleanChipFamily = normalizeDisplayFontFamily(font.family, false);
    const chipFont = `600 ${fontSizePx}px ${cleanChipFamily ? `"${cleanChipFamily}", ` : ''}${UI_FONT_STACK}`;
    const chipPadX = 8;
    const maxTextW = Math.max(0, availW - chipPadX * 2);

    let shownText = cell.text.replace(/\r?\n|\r/g, ' ');
    let textW = this.measureTextCached(ctx, chipFont, shownText, state);
    if (textW > maxTextW && maxTextW > 12) {
      const ellipsis = '…';
      const ellW = this.measureTextCached(ctx, chipFont, ellipsis, state);
      const chars = Array.from(shownText);
      let lo = 0;
      let hi = chars.length;
      while (lo < hi) {
        const mid = (lo + hi + 1) >>> 1;
        const candidate = chars.slice(0, mid).join('');
        if (this.measureTextCached(ctx, chipFont, candidate, state) + ellW <= maxTextW) {
          lo = mid;
        } else {
          hi = mid - 1;
        }
      }
      shownText = `${chars.slice(0, lo).join('')}${ellipsis}`;
      textW = this.measureTextCached(ctx, chipFont, shownText, state);
    }

    const pillW = Math.min(availW, Math.ceil(textW + chipPadX * 2));
    const pillH = Math.min(cell.hPx - 4, Math.max(18, Math.round(fontSizePx + 8)));
    const radius = Math.min(pillH / 2, 9);

    let pillX = availX;
    if (cell.hAlign === Rsf1HAlign.Center) {
      pillX = availX + Math.max(0, (availW - pillW) / 2);
    } else if (cell.hAlign === Rsf1HAlign.Right) {
      pillX = availX + Math.max(0, availW - pillW);
    }
    const pillY = cell.yPx + (cell.hPx - pillH) / 2;

    // Fast batched path: ellipsized chips already fit strictly inside cell bounds — skip save/clip/restore
    // and preserve `state.lastFont` across chips!
    const needsClip = pillW > availW || maxTextW <= 12 || textW > maxTextW + 0.5;
    if (needsClip) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(
        cell.xPx + 1,
        cell.yPx + 1,
        Math.max(0, cell.wPx - 2 - filterRightPad),
        Math.max(0, cell.hPx - 2),
      );
      ctx.clip();
    }

    this.traceRoundedRect(ctx, pillX, pillY, pillW, pillH, radius);
    if (needsClip || state.lastFillStyle !== colors.bg) {
      ctx.fillStyle = colors.bg;
      state.lastFillStyle = colors.bg;
    }
    ctx.fill();
    ctx.strokeStyle = colors.border;
    ctx.lineWidth = crispHairlineWidth(dpr);
    ctx.stroke();

    if (needsClip || state.lastFont !== chipFont) {
      ctx.font = chipFont;
      state.lastFont = chipFont;
    }
    if (needsClip || state.lastFillStyle !== colors.text) {
      ctx.fillStyle = colors.text;
      state.lastFillStyle = colors.text;
    }
    ctx.fillText(
      shownText,
      snapTextCoord(pillX + chipPadX, dpr),
      snapTextCoord(pillY + pillH / 2 + 0.5, dpr),
    );

    if (needsClip) {
      ctx.restore();
      state.lastFont = '';
      state.lastFillStyle = '';
    }

    if (occupiedContentBoxes) {
      occupiedContentBoxes.push({
        x1: pillX,
        y1: pillY,
        x2: pillX + pillW,
        y2: pillY + pillH,
      });
    }
    return true;
  }

  /**
   * Emits coalesced continuous horizontal & vertical gridlines while preserving exact
   * merged-cell gaps (merged interiors emit no CellDrawCmd, breaking both H and V runs cleanly).
   */
  private paintCoalescedGridlines(
    ctx: Canvas2DContextLike,
    frame: Rsf1FrameView,
    cellStart: number,
    cellEnd: number,
    spills: readonly TextSpill[],
    dpr: number,
  ): void {
    ctx.strokeStyle = this.tokens.gridLine;
    ctx.lineWidth = crispHairlineWidth(dpr);
    ctx.setLineDash([]);
    ctx.beginPath();

    let hasHRun = false;
    let hBy = 0;
    let hX1 = 0;
    let hX2 = 0;

    // Active vertical runs keyed by quantized rx coordinate (~10-20 columns in viewport)
    const openVRuns = new Map<number, { readonly rx: number; y1: number; y2: number }>();

    for (let i = cellStart; i < cellEnd; i++) {
      const g = frame.readCellGeomInto(i, this.geomScratch);
      if (g.wPx <= 0 || g.hPx <= 0) continue;

      const x1 = g.xPx;
      const y1 = g.yPx;
      const x2 = x1 + g.wPx;
      const y2 = y1 + g.hPx;
      const rx = crispLine(x2, dpr);
      const by = crispLine(y2, dpr);

      // Coalesce contiguous horizontal bottom edges along each row
      if (hasHRun && Math.abs(by - hBy) < 0.01 && Math.abs(x1 - hX2) <= 0.5) {
        hX2 = x2;
      } else {
        if (hasHRun) {
          ctx.moveTo(hX1, hBy);
          ctx.lineTo(hX2, hBy);
        }
        hasHRun = true;
        hBy = by;
        hX1 = x1;
        hX2 = x2;
      }

      // Text running over a cell boundary hides the line there, like Excel.
      if (spills.some((s) => s.yPx === y1 && s.x1 < x2 - 1 && s.x2 > x2 + 1)) continue;

      // Coalesce contiguous vertical right edges down each column
      const rxKey = Math.round(rx * 16);
      const existing = openVRuns.get(rxKey);
      if (existing && Math.abs(existing.y2 - y1) <= 0.5) {
        existing.y2 = y2;
      } else {
        if (existing) {
          ctx.moveTo(existing.rx, existing.y1);
          ctx.lineTo(existing.rx, existing.y2);
        }
        openVRuns.set(rxKey, { rx, y1, y2 });
      }
    }

    if (hasHRun) {
      ctx.moveTo(hX1, hBy);
      ctx.lineTo(hX2, hBy);
    }
    for (const run of openVRuns.values()) {
      ctx.moveTo(run.rx, run.y1);
      ctx.lineTo(run.rx, run.y2);
    }

    ctx.stroke();
  }

  /** Batches custom border strokes by `(colorArgb, widthPx, lineStyle)` with a single save/restore. */
  private paintBatchedBorders(
    ctx: Canvas2DContextLike,
    frame: Rsf1FrameView,
    paneId: number,
    paneIndices: readonly number[] | undefined,
    dpr: number,
  ): void {
    const batches = new Map<string, BorderBatch>();

    const addBorder = (b: Rsf1BorderSegCmd): void => {
      if (b.pane !== paneId || b.lineStyle === Rsf1BorderLineStyle.None) return;
      const colorU32 = b.colorArgb >>> 0;
      const widthQ8 = Math.round(b.widthPx * 256);
      const key = `${colorU32}:${widthQ8}:${b.lineStyle}`;
      let batch = batches.get(key);
      if (!batch) {
        batch = {
          colorArgb: colorU32,
          widthPx: b.widthPx,
          lineStyle: b.lineStyle,
          coords: [],
        };
        batches.set(key, batch);
      }
      batch.coords.push(b.x1Px, b.y1Px, b.x2Px, b.y2Px);
    };

    if (paneIndices) {
      for (let k = 0; k < paneIndices.length; k++) {
        addBorder(frame.readBorderInto(paneIndices[k]!, this.borderScratch));
      }
    } else {
      for (let i = 0; i < frame.header.borderCount; i++) {
        addBorder(frame.readBorderInto(i, this.borderScratch));
      }
    }

    if (batches.size === 0) return;

    ctx.save();
    for (const batch of batches.values()) {
      ctx.strokeStyle = cachedArgbToRgba(batch.colorArgb);
      if (batch.lineStyle === Rsf1BorderLineStyle.Dashed) {
        ctx.setLineDash([4, 2]);
      } else if (
        batch.lineStyle === Rsf1BorderLineStyle.Dotted ||
        batch.lineStyle === Rsf1BorderLineStyle.Hair
      ) {
        ctx.setLineDash([1.5, 1.5]);
      } else {
        ctx.setLineDash([]);
      }

      const coords = batch.coords;
      ctx.beginPath();

      if (batch.lineStyle === Rsf1BorderLineStyle.Double) {
        ctx.lineWidth = crispHairlineWidth(dpr);
        for (let i = 0; i < coords.length; i += 4) {
          const x1 = coords[i]!;
          const y1 = coords[i + 1]!;
          const x2 = coords[i + 2]!;
          const y2 = coords[i + 3]!;
          const isHorizontal = Math.abs(y1 - y2) < 0.5;
          if (isHorizontal) {
            const ax1 = crispLine(x1, dpr);
            const ax2 = crispLine(x2, dpr);
            ctx.moveTo(ax1, crispLine(y1 - 1, dpr));
            ctx.lineTo(ax2, crispLine(y2 - 1, dpr));
            ctx.moveTo(ax1, crispLine(y1 + 1, dpr));
            ctx.lineTo(ax2, crispLine(y2 + 1, dpr));
          } else {
            const ay1 = crispLine(y1, dpr);
            const ay2 = crispLine(y2, dpr);
            ctx.moveTo(crispLine(x1 - 1, dpr), ay1);
            ctx.lineTo(crispLine(x2 - 1, dpr), ay2);
            ctx.moveTo(crispLine(x1 + 1, dpr), ay1);
            ctx.lineTo(crispLine(x2 + 1, dpr), ay2);
          }
        }
      } else {
        const { strokeWidth, isOddPhysical } = resolvePhysicalStroke(
          Math.max(1, batch.widthPx),
          dpr,
        );
        ctx.lineWidth = strokeWidth;
        for (let i = 0; i < coords.length; i += 4) {
          ctx.moveTo(
            crispBorderCoord(coords[i]!, isOddPhysical, dpr),
            crispBorderCoord(coords[i + 1]!, isOddPhysical, dpr),
          );
          ctx.lineTo(
            crispBorderCoord(coords[i + 2]!, isOddPhysical, dpr),
            crispBorderCoord(coords[i + 3]!, isOddPhysical, dpr),
          );
        }
      }

      ctx.stroke();
    }
    ctx.restore();
  }

  private paintPaneInteractiveWidgets(
    ctx: Canvas2DContextLike,
    contentOverlays: readonly Rsf1OverlayCmd[],
    occupiedContentBoxes: ContentOcclusionBox[] | undefined,
    dpr: number,
  ): void {
    for (const ov of contentOverlays) {
      if (ov.kind === Rsf1OverlayKind.Checkbox) {
        this.paintCellCheckbox(ctx, ov, dpr);
        if (occupiedContentBoxes) {
          const bx = Math.round(ov.xPx + (ov.wPx - 16) / 2);
          const by = Math.round(ov.yPx + (ov.hPx - 16) / 2);
          occupiedContentBoxes.push({ x1: bx - 2, y1: by - 2, x2: bx + 18, y2: by + 18 });
        }
      } else if (ov.kind === Rsf1OverlayKind.FilterButton) {
        this.paintFilterButton(ctx, ov, dpr);
        if (occupiedContentBoxes) {
          occupiedContentBoxes.push({
            x1: ov.xPx - 2,
            y1: ov.yPx - 2,
            x2: ov.xPx + ov.wPx + 2,
            y2: ov.yPx + ov.hPx + 2,
          });
        }
      }
    }
  }

  /** Pass G: Find border, SpillBorder/#SPILL!, PageBreak, Selection border, ActiveCell ring, Fill Handle, MarchingAnts, Peer Presence. */
  private paintPaneTopOverlays(
    ctx: Canvas2DContextLike,
    overlays: readonly Rsf1OverlayCmd[],
    clipRect: PaneClipRect,
    occupiedContentBoxes: ContentOcclusionBox[] | undefined,
    dpr: number,
  ): void {
    const tokens = this.tokens;
    const hairlineW = crispHairlineWidth(dpr);

    for (const ov of overlays) {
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
          ctx.strokeStyle = ov.colorArgb !== 0 ? cachedArgbToRgba(ov.colorArgb) : tokens.accent;
          ctx.lineWidth = hairlineW;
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
          ctx.strokeStyle = ov.colorArgb !== 0 ? cachedArgbToRgba(ov.colorArgb) : tokens.borderStrong;
          ctx.lineWidth = hairlineW;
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
          ctx.lineWidth = hairlineW;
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

    // Fill Handle (8x8px with 1px fillHandleBorder)
    for (const ov of overlays) {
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
    for (const ov of overlays) {
      if (ov.kind === Rsf1OverlayKind.MarchingAnts) {
        ctx.save();
        ctx.strokeStyle = tokens.marchingAntsGap;
        ctx.lineWidth = 4;
        ctx.setLineDash([]);
        ctx.strokeRect(ov.xPx + 1, ov.yPx + 1, Math.max(0, ov.wPx - 2), Math.max(0, ov.hPx - 2));

        ctx.strokeStyle = tokens.marchingAnts;
        ctx.lineWidth = 2;
        ctx.setLineDash([4, 4]);
        ctx.lineDashOffset = this.reducedMotion ? 0 : -this.marchingAntsOffset;
        ctx.strokeRect(ov.xPx + 1, ov.yPx + 1, Math.max(0, ov.wPx - 2), Math.max(0, ov.hPx - 2));
        ctx.restore();
      }
    }

    // 12-Color Peer Presence Overlays + Collision-Aware 18px Name Tags
    for (const ov of overlays) {
      if (ov.kind === Rsf1OverlayKind.PeerPresence) {
        this.paintPeerPresence(ctx, ov, clipRect, occupiedContentBoxes);
      }
    }
  }

  private paintDataBarOverlay(ctx: Canvas2DContextLike, ov: Rsf1OverlayCmd, dpr: number): void {
    if (ov.wPx <= 0 || ov.hPx <= 0) return;
    const { a, r, g, b } = unpackArgb(ov.colorArgb >>> 0);
    if (a === 0 && ov.colorArgb === 0) return;

    const fillAlpha = a >= 255 ? 0.32 : Number((a / 255).toFixed(4));
    const radius = Math.min(2, ov.wPx / 2, ov.hPx / 2);

    ctx.save();
    this.traceRoundedRect(ctx, ov.xPx, ov.yPx, ov.wPx, ov.hPx, radius);
    ctx.fillStyle = `rgba(${r}, ${g}, ${b}, ${fillAlpha})`;
    ctx.fill();

    if ((ov.flags & Rsf1DataBarOverlayFlags.HasBorder) !== 0 && ov.wPx >= 2 && ov.hPx >= 2) {
      const strokeAlpha = a >= 255 ? 0.85 : Math.min(1, fillAlpha + 0.35);
      this.traceRoundedRect(
        ctx,
        crispLine(ov.xPx, dpr),
        crispLine(ov.yPx, dpr),
        Math.max(0, ov.wPx - 1),
        Math.max(0, ov.hPx - 1),
        radius,
      );
      ctx.strokeStyle = `rgba(${r}, ${g}, ${b}, ${strokeAlpha})`;
      ctx.lineWidth = crispHairlineWidth(dpr);
      ctx.setLineDash([]);
      ctx.stroke();
    }
    ctx.restore();
  }


  private measureTextCached(
    ctx: Canvas2DContextLike,
    font: string,
    text: string,
    state: TextPaintState,
  ): number {
    if (text.length === 0) return 0;
    const key = `${font}\0${text}`;
    const hit = this.textWidthCache.get(key);
    if (hit !== undefined) {
      return hit;
    }
    if (state.lastFont !== font) {
      ctx.font = font;
      state.lastFont = font;
    }
    const w = ctx.measureText(text).width;
    if (this.textWidthCache.size >= TEXT_WIDTH_CACHE_MAX) {
      const oldest = this.textWidthCache.keys().next().value;
      if (oldest !== undefined) this.textWidthCache.delete(oldest);
    }
    this.textWidthCache.set(key, w);
    return w;
  }

  private wrapTextToLinesCached(
    ctx: Canvas2DContextLike,
    raw: string,
    maxWidth: number,
    font: string,
    cjkFont: string,
    state: TextPaintState,
  ): readonly string[] {
    const key = `${font}\0${Math.round(maxWidth * 2)}\0${raw}`;
    const hit = this.wrappedLinesCache.get(key);
    if (hit !== undefined) {
      return hit;
    }

    const result = wrapText(raw, maxWidth, (piece) =>
      this.measureTextCached(ctx, CJK_CHAR_RE.test(piece) ? cjkFont : font, piece, state),
    );
    if (this.wrappedLinesCache.size >= WRAPPED_LINES_CACHE_MAX) {
      const oldest = this.wrappedLinesCache.keys().next().value;
      if (oldest !== undefined) this.wrappedLinesCache.delete(oldest);
    }
    this.wrappedLinesCache.set(key, result);
    return result;
  }

  /** What a number or date too wide for its cell shows; `null` for text, which is clipped instead. */
  private fitNumberText(
    cell: Rsf1CellCmd,
    at: CellCoord,
    maxWidth: number,
    font: string,
    measure: (text: string) => number,
  ): string | null {
    const key = [at.row, at.col, cell.styleFlags, maxWidth, font, cell.text].join('|');
    const known = this.fittedNumberCache.get(key);
    if (known !== undefined) return known;
    if (this.fittedNumberCache.size >= WRAPPED_LINES_CACHE_MAX) this.fittedNumberCache.clear();
    const fitted = this.computeFittedNumber(at, maxWidth, measure);
    this.fittedNumberCache.set(key, fitted);
    return fitted;
  }

  private computeFittedNumber(at: CellCoord, maxWidth: number, measure: (text: string) => number): string | null {
    const snap = this.backend.getCellSnapshot(this.backend.getActiveSheetIndex(), at.row, at.col);
    if (snap.valueKind !== 'number') return null;
    const general = (snap.style.numberFormat ?? 'general') === 'general' && !snap.style.numberFormatCode;
    if (general && typeof snap.rawValue === 'number') {
      for (let digits = 9; digits >= 0; digits--) {
        const text = formatNumberForLocale(snap.rawValue, this.backend.getLocale(), {
          useGrouping: false,
          maxFractionDigits: digits,
        });
        if (measure(text) <= maxWidth) return text;
      }
    }
    return '#'.repeat(Math.max(1, Math.floor(maxWidth / Math.max(1, measure('#')))));
  }

  private cellTextSpec(
    cell: Rsf1CellCmd,
    look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>> | undefined,
    basePadX: number,
    font: CellFont,
  ): CellTextSpec {
    const indent = Math.max(0, look?.textIndentLeft ?? 0) + cell.indentLevel * 10;
    const filterRightPad = cell.hasFilterBtn ? 22 : 0;
    const weight = cell.bold || look?.addFontStyles?.bold ? '600' : '400';
    const prefix = `${cell.italic || look?.addFontStyles?.italic ? 'italic ' : ''}${weight} ${font.sizePx}px `;
    const stack = (cjk: boolean): string => {
      const family = normalizeDisplayFontFamily(font.family, cjk);
      return `${prefix}${family ? `"${family}", ` : ''}${cjk ? CJK_FONT_STACK : UI_FONT_STACK}`;
    };
    // ReoGrid NOTICE.md 2026-10-18: left text indent moves the text box whole and shrinks wrap/align width!
    return {
      boxX: cell.xPx + basePadX + indent,
      boxW: Math.max(0, cell.wPx - basePadX * 2 - indent - filterRightPad),
      filterRightPad,
      uiFont: stack(false),
      cjkFont: stack(true),
    };
  }

  private measureTextRuns(
    ctx: Canvas2DContextLike,
    line: string,
    spec: CellTextSpec,
    state: TextPaintState,
  ): MeasuredRuns {
    const runs = splitCjkTextRuns(line);
    const widths = runs.map((run) =>
      this.measureTextCached(ctx, run.isCjk ? spec.cjkFont : spec.uiFont, run.text, state),
    );
    return { runs, widths, total: widths.reduce((sum, w) => sum + w, 0) };
  }

  /** Where each text wider than its cell shows over the blank cells beside it, by cell index. */
  private measureTextSpills(
    ctx: Canvas2DContextLike,
    frame: Rsf1FrameView,
    rooms: readonly Rsf1OverlayCmd[],
    lookOf: (cellIndex: number) => NonNullable<ReturnType<PluginRegistry['resolveCellLook']>> | undefined,
    cellFonts: ReadonlyMap<number, CellFont>,
    padX: number,
    state: TextPaintState,
  ): Map<number, TextSpill> {
    const spills = new Map<number, TextSpill>();
    for (const room of rooms) {
      if (room.kind !== Rsf1OverlayKind.TextRoom) continue;
      const cell = frame.readCellStyleInto(room.aux, this.cellScratch);
      const look = lookOf(room.aux);
      if (look?.hideText) continue;
      const spec = this.cellTextSpec(cell, look, padX, cellFonts.get(room.aux) ?? DEFAULT_FONT);
      const line = toSingleLine(frame.decodeString(cell.strOffset, cell.strByteLen));
      const extra = this.measureTextRuns(ctx, line, spec, state).total - spec.boxW;
      if (extra <= 0 || spec.boxW <= 1) continue;
      this.gridHasSpills = true;
      const edited = this.editedCellAt;
      if (edited && Math.abs(edited.x - cell.xPx) < 1 && Math.abs(edited.y - cell.yPx) < 1) continue;
      const share = cell.hAlign === Rsf1HAlign.Center ? 0.5 : cell.hAlign === Rsf1HAlign.Right ? 1 : 0;
      const drawX = spec.boxX - extra * share;
      spills.set(room.aux, {
        yPx: cell.yPx,
        drawX,
        x1: Math.max(room.xPx, Math.min(cell.xPx, drawX)),
        x2: Math.min(room.xPx + room.wPx, Math.max(cell.xPx + cell.wPx, drawX + spec.boxW + extra)),
      });
    }
    return spills;
  }

  private paintClippedCellText(
    ctx: Canvas2DContextLike,
    cell: Rsf1CellCmd,
    look: NonNullable<ReturnType<PluginRegistry['resolveCellLook']>> | undefined,
    basePadX: number,
    font: CellFont,
    state: TextPaintState,
    dpr: number,
    occupiedContentBoxes: ContentOcclusionBox[] | undefined,
    coordOf: (cell: Rsf1CellCmd) => CellCoord,
    spill: TextSpill | undefined,
  ): void {
    const spec = this.cellTextSpec(cell, look, basePadX, font);
    const { boxX, boxW, filterRightPad, uiFont, cjkFont } = spec;
    if (boxW <= 1) return;

    const fgColor =
      look?.textColor !== undefined
        ? typeof look.textColor === 'number'
          ? cachedArgbToRgba(look.textColor)
          : look.textColor
        : cachedArgbToRgba(cell.fgArgb);

    const isUnderline = cell.underline || Boolean(look?.addFontStyles?.underline);
    const isStrike = cell.strike || Boolean(look?.addFontStyles?.strikethrough);

    const fontSizePx = font.sizePx;
    // Keeps 18px line-height for 10pt-11pt (13.3px-14.67px) body text so 20px Excel rows fit without clipping
    // and Vietnamese stacked diacritics (`Ấ`, `Ể`, `Ỡ`, `ệ`) stay crisp and unclipped!
    const lineHeightPx = fontSizePx <= 15 ? 18 : Math.round(fontSizePx * 1.4);
    const scale = fontSizePx / DEFAULT_FONT.sizePx;

    let lines: readonly string[] = cell.wrap
      ? this.wrapTextToLinesCached(ctx, cell.text, boxW, uiFont, cjkFont, state)
      : [toSingleLine(cell.text)];

    const totalTextH = lines.length * lineHeightPx;
    // Adaptive vertical padding: keeps 4px on 30px rows, relaxes down to 1px on 20px rows
    // so Vietnamese bottom dots (`ệ`, `ộ`, `ạ`) and top stacked marks (`Ấ`, `Ể`) never clip!
    const vPad = Math.min(4, Math.max(1, (cell.hPx - totalTextH) / 2));

    let startCenterY: number;
    if (cell.vAlign === Rsf1VAlign.Top) {
      startCenterY = cell.yPx + vPad + lineHeightPx / 2;
    } else if (cell.vAlign === Rsf1VAlign.Bottom) {
      startCenterY = cell.yPx + cell.hPx - vPad - totalTextH + lineHeightPx / 2;
    } else {
      startCenterY = cell.yPx + (cell.hPx - totalTextH) / 2 + lineHeightPx / 2;
    }

    const isSingleLine = lines.length === 1;
    let first = isSingleLine ? this.measureTextRuns(ctx, lines[0]!, spec, state) : null;

    // A number cut in half reads as another number, so like Excel it is rounded to fit or shown as ####.
    if (first && !cell.wrap && !spill && first.total > boxW + basePadX - 1 && /^[^=]*\d/.test(lines[0]!)) {
      const fitted = this.fitNumberText(cell, coordOf(cell), boxW + basePadX - 1, uiFont, (t) =>
        this.measureTextCached(ctx, uiFont, t, state),
      );
      if (fitted !== null) {
        lines = [fitted];
        first = this.measureTextRuns(ctx, fitted, spec, state);
      }
    }
    // Part of the row the text may be painted on.
    const inkLeft = spill ? spill.x1 : cell.xPx;
    const inkRight = spill ? spill.x2 : cell.xPx + cell.wPx - filterRightPad;

    // Skip expensive ctx.save()/beginPath()/rect()/clip()/restore() whenever single-line text
    // fits strictly inside boxW and vertical bounds (major Skia GPU batching boost!).
    const fitsWithoutClip =
      first !== null &&
      first.total <= boxW &&
      lineHeightPx <= cell.hPx - 2 &&
      startCenterY - lineHeightPx / 2 >= cell.yPx + 1 - 0.01 &&
      startCenterY + lineHeightPx / 2 <= cell.yPx + cell.hPx - 1 + 0.01;

    if (state.lastFillStyle !== fgColor) {
      ctx.fillStyle = fgColor;
      state.lastFillStyle = fgColor;
    }
    let savedFont = state.lastFont;
    let savedFill = state.lastFillStyle;
    if (!fitsWithoutClip) {
      savedFont = state.lastFont;
      savedFill = state.lastFillStyle;
      const clipPadY = isSingleLine && cell.hPx <= 22 ? 0 : 1;
      ctx.save();
      ctx.beginPath();
      ctx.rect(
        inkLeft + 1,
        cell.yPx + clipPadY,
        Math.max(0, inkRight - inkLeft - 2),
        Math.max(0, cell.hPx - clipPadY * 2),
      );
      ctx.clip();
    }

    if (isUnderline || isStrike) {
      ctx.strokeStyle = fgColor;
    }

    for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
      const { runs, widths, total: lineWidth } =
        lineIdx === 0 && first ? first : this.measureTextRuns(ctx, lines[lineIdx]!, spec, state);

      let drawX = boxX;
      if (spill) {
        drawX = spill.drawX;
      } else if (cell.hAlign === Rsf1HAlign.Center) {
        drawX = boxX + Math.max(0, (boxW - lineWidth) / 2);
      } else if (cell.hAlign === Rsf1HAlign.Right) {
        drawX = boxX + Math.max(0, boxW - lineWidth);
      }
      const inkWidth = spill ? lineWidth : Math.min(boxW, lineWidth);

      const centerY = startCenterY + lineIdx * lineHeightPx;
      const snappedY = snapTextCoord(centerY, dpr);
      let cursorX = drawX;
      for (let rIdx = 0; rIdx < runs.length; rIdx++) {
        const run = runs[rIdx]!;
        const rFont = run.isCjk ? cjkFont : uiFont;
        if (state.lastFont !== rFont) {
          ctx.font = rFont;
          state.lastFont = rFont;
        }
        ctx.fillText(run.text, snapTextCoord(cursorX, dpr), snappedY);
        cursorX += widths[rIdx]!;
      }

      if (occupiedContentBoxes && lineWidth > 0) {
        const glyphLeft = Math.max(inkLeft, drawX - 1);
        const glyphRight = Math.min(inkRight, drawX + inkWidth + 1);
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
        ctx.lineTo(drawX + inkWidth, centerY + 6 * scale);
        ctx.stroke();
      }
      if (isStrike && lineWidth > 0) {
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(drawX, centerY);
        ctx.lineTo(drawX + inkWidth, centerY);
        ctx.stroke();
      }
    }

    if (!fitsWithoutClip) {
      ctx.restore();
      state.lastFont = savedFont;
      state.lastFillStyle = savedFill;
    }
  }


  private paintCellCheckbox(ctx: Canvas2DContextLike, ov: Rsf1OverlayCmd, dpr: number): void {
    const tokens = this.tokens;
    const checked = (ov.flags & Rsf1CheckboxOverlayFlags.Checked) !== 0;
    const boxSize = 16;
    const bx = Math.round(ov.xPx + (ov.wPx - boxSize) / 2);
    const by = Math.round(ov.yPx + (ov.hPx - boxSize) / 2);

    ctx.save();
    this.traceRoundedRect(ctx, crispLine(bx, dpr), crispLine(by, dpr), boxSize - 1, boxSize - 1, 4);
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

  private paintFilterButton(ctx: Canvas2DContextLike, ov: Rsf1OverlayCmd, dpr: number): void {
    const tokens = this.tokens;
    const isActive = (ov.flags & Rsf1FilterOverlayFlags.ActiveFilter) !== 0;
    const sortAsc = (ov.flags & Rsf1FilterOverlayFlags.SortAsc) !== 0;
    const sortDesc = (ov.flags & Rsf1FilterOverlayFlags.SortDesc) !== 0;

    ctx.save();
    this.traceRoundedRect(
      ctx,
      crispLine(ov.xPx, dpr),
      crispLine(ov.yPx, dpr),
      ov.wPx - 1,
      ov.hPx - 1,
      4,
    );
    ctx.fillStyle = isActive || sortAsc || sortDesc ? tokens.selectedHeaderBg : tokens.headerBg;
    ctx.fill();
    ctx.strokeStyle = isActive ? tokens.accent : tokens.borderStrong;
    ctx.lineWidth = crispHairlineWidth(dpr);
    ctx.stroke();

    // Draw crisp funnel icon using hoisted module-level Path2D cache
    const cx = ov.xPx + ov.wPx / 2;
    const cy = ov.yPx + ov.hPx / 2;
    ctx.strokeStyle = isActive || sortAsc || sortDesc ? tokens.accentText : tokens.labelText;
    ctx.lineWidth = 1.4;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    const filterPath = getFilterIconPath();
    if (filterPath) {
      ctx.save();
      ctx.translate(ov.xPx + 3, ov.yPx + 3);
      ctx.scale(12 / 24, 12 / 24);
      ctx.stroke(filterPath);
      ctx.restore();
    } else {
      ctx.beginPath();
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
    ctx: Canvas2DContextLike,
    ov: Rsf1OverlayCmd,
    clipRect: PaneClipRect,
    occupiedContentBoxes: ContentOcclusionBox[] | undefined,
  ): void {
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

    // Collision-aware Name Pill: 18px tall, 6px horizontal pad, 11px/600 UI font (docs/DESIGN.md §3.5)
    // Ensures stacked Vietnamese diacritics (`Ấ`, `Ể`, `Nguyễn Đức Quý`) never clip or crowd.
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
      const pillFont = `600 11px ${UI_FONT_STACK}`;
      const pillState: TextPaintState = { lastFont: '', lastFillStyle: '' };
      const labelText = ov.label.length > 24 ? `${ov.label.slice(0, 23)}…` : ov.label;
      const textW = this.measureTextCached(ctx, pillFont, labelText, pillState);
      if (pillState.lastFont !== pillFont) {
        ctx.font = pillFont;
      }
      const tagPadX = 6;
      const tagH = 18;
      const tagW = Math.min(Math.max(16, clipRect.w - 2), Math.ceil(textW + tagPadX * 2));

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

      // 1. Classic docked above-left / above-right when cell above is blank (`4-4-4-0` per docs/DESIGN.md §3.5)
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
      // 2. Straddle top-right / top-left along inter-row corridor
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
      // 3. Inside top-right / bottom-right (protects Row 0 left-aligned header/data text!)
      candidates.push({
        x: clampX(ov.xPx + ov.wPx - tagW - 2),
        y: clampY(ov.yPx + 2),
        r: [3, 3, 3, 3],
      });
      if (ov.hPx >= tagH + 4) {
        candidates.push({
          x: clampX(ov.xPx + ov.wPx - tagW - 2),
          y: clampY(ov.yPx + ov.hPx - tagH - 2),
          r: [3, 3, 3, 3],
        });
      }
      // 4. Below peer box (straddle bottom-right / bottom-left)
      if (ov.yPx + ov.hPx + tagH - 8 <= clipRect.y + clipRect.h) {
        candidates.push({
          x: clampX(ov.xPx + ov.wPx - tagW - 2),
          y: clampY(ov.yPx + ov.hPx - 8),
          r: [4, 4, 4, 4],
        });
        candidates.push({
          x: clampX(ov.xPx + 2),
          y: clampY(ov.yPx + ov.hPx - 8),
          r: [4, 4, 4, 4],
        });
      }
      // 5. Inside top-left (fallback when cell contains right-aligned numbers on Row 0)
      candidates.push({
        x: clampX(ov.xPx + 2),
        y: clampY(ov.yPx + 2),
        r: [3, 3, 3, 3],
      });

      const boxes = occupiedContentBoxes ?? [];
      const scoreOverlap = (tx: number, ty: number): number => {
        const tx2 = tx + tagW;
        const ty2 = ty + tagH;
        let area = 0;
        for (const box of boxes) {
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
      this.traceRoundedRect4(ctx, chosen.x, chosen.y, tagW, tagH, tl, tr, br, bl);
      ctx.fillStyle = peerColor.tagFill;
      ctx.fill();

      ctx.fillStyle = peerColor.tagText;
      ctx.textAlign = 'left';
      ctx.textBaseline = 'middle';
      ctx.fillText(labelText, chosen.x + tagPadX, chosen.y + tagH / 2 + 0.5);

      if (occupiedContentBoxes) {
        occupiedContentBoxes.push({
          x1: chosen.x,
          y1: chosen.y,
          x2: chosen.x + tagW,
          y2: chosen.y + tagH,
        });
      }
    }
    ctx.restore();
  }


  private getVisibleAxes(
    sheetIdx: number,
    contentVersion: number,
    metrics: SheetLayoutMetrics,
    frozenX: number,
    frozenY: number,
    vw: number,
    vh: number,
  ): { readonly colAxis: VisibleAxisCache; readonly rowAxis: VisibleAxisCache } {
    const colKey = `${contentVersion}|${sheetIdx}|${this.scrollX}|${vw}|${metrics.frozenCols}|${metrics.frozenWidthPx}|${metrics.colCount}`;
    const rowKey = `${contentVersion}|${sheetIdx}|${this.scrollY}|${vh}|${metrics.frozenRows}|${metrics.frozenHeightPx}|${metrics.rowCount}`;
    const colHit = contentVersion >= 0 && this.colAxisCache !== null && this.colAxisCache.key === colKey;
    const rowHit = contentVersion >= 0 && this.rowAxisCache !== null && this.rowAxisCache.key === rowKey;
    if (colHit && rowHit) {
      return { colAxis: this.colAxisCache!, rowAxis: this.rowAxisCache! };
    }

    // 1-call batched WASM fast path: reduces ~158 per-cell FFI crossings during scrolling down to 1!
    if (typeof this.backend.getVisibleAxisLayout === 'function') {
      const flat = this.backend.getVisibleAxisLayout(
        sheetIdx,
        this.scrollX,
        this.scrollY,
        vw,
        vh,
      );
      if (flat && flat.length >= 4) {
        const frozenC = Math.trunc(flat[0]!);
        const scrollC = Math.trunc(flat[1]!);
        const frozenR = Math.trunc(flat[2]!);
        const scrollR = Math.trunc(flat[3]!);
        const countsValid =
          Number.isFinite(frozenC) &&
          Number.isFinite(scrollC) &&
          Number.isFinite(frozenR) &&
          Number.isFinite(scrollR) &&
          frozenC >= 0 &&
          scrollC >= 0 &&
          frozenR >= 0 &&
          scrollR >= 0;
        const expectedLen = 4 + 3 * (frozenC + scrollC + frozenR + scrollR);
        if (countsValid && flat.length >= expectedLen) {
          let p = 4;
          const colFrozen: VisibleAxisEntry[] = new Array(frozenC);
          for (let i = 0; i < frozenC; i++) {
            const index = flat[p++]!;
            const offsetPx = flat[p++]!;
            const sizePx = flat[p++]!;
            colFrozen[i] = { index, offsetPx, sizePx, label: colIndexToLetters(index) };
          }
          const colScrollable: VisibleAxisEntry[] = new Array(scrollC);
          for (let i = 0; i < scrollC; i++) {
            const index = flat[p++]!;
            const offsetPx = flat[p++]!;
            const sizePx = flat[p++]!;
            colScrollable[i] = { index, offsetPx, sizePx, label: colIndexToLetters(index) };
          }
          const rowFrozen: VisibleAxisEntry[] = new Array(frozenR);
          for (let i = 0; i < frozenR; i++) {
            const index = flat[p++]!;
            const offsetPx = flat[p++]!;
            const sizePx = flat[p++]!;
            rowFrozen[i] = { index, offsetPx, sizePx, label: String(index + 1) };
          }
          const rowScrollable: VisibleAxisEntry[] = new Array(scrollR);
          for (let i = 0; i < scrollR; i++) {
            const index = flat[p++]!;
            const offsetPx = flat[p++]!;
            const sizePx = flat[p++]!;
            rowScrollable[i] = { index, offsetPx, sizePx, label: String(index + 1) };
          }
          const colAxis: VisibleAxisCache = {
            key: colKey,
            frozen: colFrozen,
            scrollable: colScrollable,
          };
          const rowAxis: VisibleAxisCache = {
            key: rowKey,
            frozen: rowFrozen,
            scrollable: rowScrollable,
          };
          if (contentVersion >= 0) {
            this.colAxisCache = colAxis;
            this.rowAxisCache = rowAxis;
          }
          return { colAxis, rowAxis };
        }
      }
    }

    const colAxis = colHit
      ? this.colAxisCache!
      : this.getVisibleColAxis(sheetIdx, contentVersion, metrics, frozenX, vw);
    const rowAxis = rowHit
      ? this.rowAxisCache!
      : this.getVisibleRowAxis(sheetIdx, contentVersion, metrics, frozenY, vh);
    return { colAxis, rowAxis };
  }

  private getVisibleColAxis(
    sheetIdx: number,
    contentVersion: number,
    metrics: SheetLayoutMetrics,
    frozenX: number,
    vw: number,
  ): VisibleAxisCache {
    const key = `${contentVersion}|${sheetIdx}|${this.scrollX}|${vw}|${metrics.frozenCols}|${metrics.frozenWidthPx}|${metrics.colCount}`;
    if (contentVersion >= 0 && this.colAxisCache && this.colAxisCache.key === key) {
      return this.colAxisCache;
    }

    const frozen: VisibleAxisEntry[] = [];
    if (metrics.frozenCols > 0) {
      for (let c = 0; c < metrics.frozenCols; c++) {
        if (this.backend.isColHidden(sheetIdx, c)) continue;
        const sizePx = this.backend.getColWidthPx(sheetIdx, c);
        if (sizePx <= 0) continue;
        frozen.push({
          index: c,
          offsetPx: this.backend.getColOffsetPx(sheetIdx, c),
          sizePx,
          label: colIndexToLetters(c),
        });
      }
    }

    const scrollable: VisibleAxisEntry[] = [];
    if (vw > frozenX && metrics.colCount > metrics.frozenCols) {
      const firstScrollCol = Math.max(
        metrics.frozenCols,
        this.backend.colAtContentX(sheetIdx, metrics.frozenWidthPx + this.scrollX).col,
      );
      const lastScrollCol = Math.min(
        metrics.colCount - 1,
        this.backend.colAtContentX(sheetIdx, metrics.frozenWidthPx + this.scrollX + (vw - frozenX) + 120).col,
      );
      for (let c = firstScrollCol; c <= lastScrollCol; c++) {
        if (this.backend.isColHidden(sheetIdx, c)) continue;
        const sizePx = this.backend.getColWidthPx(sheetIdx, c);
        if (sizePx <= 0) continue;
        scrollable.push({
          index: c,
          offsetPx: this.backend.getColOffsetPx(sheetIdx, c),
          sizePx,
          label: colIndexToLetters(c),
        });
      }
    }

    const cache: VisibleAxisCache = { key, frozen, scrollable };
    if (contentVersion >= 0) {
      this.colAxisCache = cache;
    }
    return cache;
  }

  private getVisibleRowAxis(
    sheetIdx: number,
    contentVersion: number,
    metrics: SheetLayoutMetrics,
    frozenY: number,
    vh: number,
  ): VisibleAxisCache {
    const key = `${contentVersion}|${sheetIdx}|${this.scrollY}|${vh}|${metrics.frozenRows}|${metrics.frozenHeightPx}|${metrics.rowCount}`;
    if (contentVersion >= 0 && this.rowAxisCache && this.rowAxisCache.key === key) {
      return this.rowAxisCache;
    }

    const frozen: VisibleAxisEntry[] = [];
    if (metrics.frozenRows > 0) {
      for (let r = 0; r < metrics.frozenRows; r++) {
        if (this.backend.isRowHidden(sheetIdx, r)) continue;
        const sizePx = this.backend.getRowHeightPx(sheetIdx, r);
        if (sizePx <= 0) continue;
        frozen.push({
          index: r,
          offsetPx: this.backend.getRowOffsetPx(sheetIdx, r),
          sizePx,
          label: String(r + 1),
        });
      }
    }

    const scrollable: VisibleAxisEntry[] = [];
    if (vh > frozenY && metrics.rowCount > metrics.frozenRows) {
      const firstScrollRow = Math.max(
        metrics.frozenRows,
        this.backend.rowAtContentY(sheetIdx, metrics.frozenHeightPx + this.scrollY).row,
      );
      const lastScrollRow = Math.min(
        metrics.rowCount - 1,
        this.backend.rowAtContentY(sheetIdx, metrics.frozenHeightPx + this.scrollY + (vh - frozenY) + 30).row,
      );
      for (let r = firstScrollRow; r <= lastScrollRow; r++) {
        if (this.backend.isRowHidden(sheetIdx, r)) continue;
        const sizePx = this.backend.getRowHeightPx(sheetIdx, r);
        if (sizePx <= 0) continue;
        scrollable.push({
          index: r,
          offsetPx: this.backend.getRowOffsetPx(sheetIdx, r),
          sizePx,
          label: String(r + 1),
        });
      }
    }

    const cache: VisibleAxisCache = { key, frozen, scrollable };
    if (contentVersion >= 0) {
      this.rowAxisCache = cache;
    }
    return cache;
  }

  private lookupAxisIndex(
    axis: VisibleAxisCache,
    contentCoord: number,
    isFrozenAxis: boolean,
  ): number | null {
    const entries = isFrozenAxis ? axis.frozen : axis.scrollable;
    if (entries.length === 0) return null;
    let lo = 0;
    let hi = entries.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >>> 1;
      const e = entries[mid]!;
      if (contentCoord < e.offsetPx) {
        hi = mid - 1;
      } else if (contentCoord >= e.offsetPx + e.sizePx) {
        lo = mid + 1;
      } else {
        return e.index;
      }
    }
    return null;
  }

  private collectSelectedHeaderAxes(
    sheetIdx: number,
    metrics: SheetLayoutMetrics,
    overlayState: BackendOverlayState | null,
    overlaysByPane: ReadonlyMap<number, readonly Rsf1OverlayCmd[]>,
    colAxis: VisibleAxisCache,
    rowAxis: VisibleAxisCache,
    selectedRows: Set<number>,
    selectedCols: Set<number>,
  ): void {
    const addRange = (r: CellRange): void => {
      const norm = normalizeRange(r);
      for (const e of rowAxis.frozen) {
        if (e.index >= norm.startRow && e.index <= norm.endRow) {
          selectedRows.add(e.index);
        }
      }
      for (const e of rowAxis.scrollable) {
        if (e.index >= norm.startRow && e.index <= norm.endRow) {
          selectedRows.add(e.index);
        }
      }
      for (const e of colAxis.frozen) {
        if (e.index >= norm.startCol && e.index <= norm.endCol) {
          selectedCols.add(e.index);
        }
      }
      for (const e of colAxis.scrollable) {
        if (e.index >= norm.startCol && e.index <= norm.endCol) {
          selectedCols.add(e.index);
        }
      }
    };

    // Fast path: derive selected headers directly from logical selection state (0 WASM FFI calls, O(visible) up to row 1,048,575!)
    if (overlayState?.selection) {
      const sel = overlayState.selection;
      if (sel.primaryRange) addRange(sel.primaryRange);
      for (const ex of sel.extraRanges) addRange(ex);
      if (sel.activeCell) {
        const activeMerge = this.backend.getMergedRegionAt(
          sheetIdx,
          sel.activeCell.row,
          sel.activeCell.col,
        );
        if (activeMerge) {
          addRange(activeMerge);
        } else {
          selectedRows.add(sel.activeCell.row);
          selectedCols.add(sel.activeCell.col);
        }
      }
      return;
    }

    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;

    for (const [paneId, list] of overlaysByPane.entries()) {
      const isScrollX = paneId === Rsf1PaneId.TopRight || paneId === Rsf1PaneId.BottomRight;
      const isScrollY = paneId === Rsf1PaneId.BottomLeft || paneId === Rsf1PaneId.BottomRight;
      const offX = isScrollX ? this.scrollX : 0;
      const offY = isScrollY ? this.scrollY : 0;

      for (const ov of list) {
        if (ov.kind !== Rsf1OverlayKind.Selection && ov.kind !== Rsf1OverlayKind.ActiveCell) {
          continue;
        }
        const contentX1 = Math.max(0, ov.xPx - headerW + offX + 1);
        const contentX2 = Math.max(0, ov.xPx + ov.wPx - headerW + offX - 1);
        const contentY1 = Math.max(0, ov.yPx - headerH + offY + 1);
        const contentY2 = Math.max(0, ov.yPx + ov.hPx - headerH + offY - 1);

        const c1 =
          this.lookupAxisIndex(colAxis, contentX1, !isScrollX) ??
          this.backend.colAtContentX(sheetIdx, contentX1).col;
        const c2 =
          this.lookupAxisIndex(colAxis, contentX2, !isScrollX) ??
          this.backend.colAtContentX(sheetIdx, contentX2).col;
        const r1 =
          this.lookupAxisIndex(rowAxis, contentY1, !isScrollY) ??
          this.backend.rowAtContentY(sheetIdx, contentY1).row;
        const r2 =
          this.lookupAxisIndex(rowAxis, contentY2, !isScrollY) ??
          this.backend.rowAtContentY(sheetIdx, contentY2).row;

        addRange({
          startRow: r1,
          startCol: c1,
          endRow: r2,
          endCol: c2,
        });
      }
    }
  }

  private paintChromeOverlays(
    metrics: SheetLayoutMetrics,
    sheetIdx: number,
    contentVersion: number,
    overlayState: BackendOverlayState | null,
    dynamicOverlaysByPane: ReadonlyMap<number, readonly Rsf1OverlayCmd[]>,
    fullVw: number,
    fullVh: number,
    gridVw: number,
    gridVh: number,
    frozenX: number,
    frozenY: number,
    tableMode: boolean,
    showFrozenRowShadow: boolean,
    showFrozenColShadow: boolean,
    dpr: number,
  ): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;

    const { colAxis, rowAxis } = this.getVisibleAxes(
      sheetIdx,
      contentVersion,
      metrics,
      frozenX,
      frozenY,
      gridVw,
      gridVh,
    );

    const selectedRows = new Set<number>();
    const selectedCols = new Set<number>();
    this.collectSelectedHeaderAxes(
      sheetIdx,
      metrics,
      overlayState,
      dynamicOverlaysByPane,
      colAxis,
      rowAxis,
      selectedRows,
      selectedCols,
    );

    // 3. Column Headers, Row Headers & Lead Corner
    this.paintHeadersAndCorner(
      metrics,
      colAxis,
      rowAxis,
      fullVw,
      fullVh,
      gridVw,
      gridVh,
      frozenX,
      frozenY,
      tableMode,
      selectedRows,
      selectedCols,
      dpr,
    );

    // 4. Soft 6px FrozenEdgeShadow (ONLY when scrolled past freeze split, clipped to usable grid!)
    const contentRight = Math.min(gridVw, headerW + metrics.totalContentWidthPx - this.scrollX);
    const contentBottom = Math.min(gridVh, headerH + metrics.totalContentHeightPx - this.scrollY);

    ctx.fillStyle = tokens.controlBorder;
    if (frozenX > headerW) ctx.fillRect(frozenX - 1, headerH, 1, Math.max(0, contentBottom - headerH));
    if (frozenY > headerH) ctx.fillRect(headerW, frozenY - 1, Math.max(0, contentRight - headerW), 1);

    if (showFrozenColShadow && frozenX > headerW && contentBottom > headerH) {
      const grad = ctx.createLinearGradient(frozenX, 0, frozenX + 6, 0);
      grad.addColorStop(0, tokens.frozenShadow);
      grad.addColorStop(1, 'rgba(0, 0, 0, 0)');
      ctx.fillStyle = grad;
      ctx.fillRect(frozenX, headerH, 6, Math.max(0, contentBottom - headerH));
    }

    if (showFrozenRowShadow && frozenY > headerH && contentRight > headerW) {
      const grad = ctx.createLinearGradient(0, frozenY, 0, frozenY + 6);
      grad.addColorStop(0, tokens.frozenShadow);
      grad.addColorStop(1, 'rgba(0, 0, 0, 0)');
      ctx.fillStyle = grad;
      ctx.fillRect(headerW, frozenY, Math.max(0, contentRight - headerW), 6);
    }

    // 5. Dedicated 14px Google Sheets Docked Scrollbar Gutters & Rounded Pill Thumbs
    this.paintDockedScrollbars(metrics);
  }

  private paintHeadersAndCorner(
    metrics: SheetLayoutMetrics,
    colAxis: VisibleAxisCache,
    rowAxis: VisibleAxisCache,
    fullVw: number,
    fullVh: number,
    gridVw: number,
    gridVh: number,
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
    const hairlineW = crispHairlineWidth(dpr);

    // Header surface backgrounds (+2 logical px pad eliminates HiDPI 1.25x 1px right/bottom seam)
    ctx.fillStyle = tokens.headerBg;
    ctx.fillRect(0, 0, fullVw + 2, headerH);
    ctx.fillRect(0, 0, headerW, fullVh + 2);

    // 1. Column Headers (Frozen left + Scrollable right) — batched divider stroke!
    const drawColEntries = (
      entries: readonly VisibleAxisEntry[],
      scrollOffX: number,
      clipX: number,
      clipW: number,
    ): void => {
      if (clipW <= 0 || entries.length === 0) return;
      ctx.save();
      ctx.beginPath();
      ctx.rect(clipX, 0, clipW, headerH);
      ctx.clip();

      // Pass 1: Selected fills + divider lines batched into one path
      ctx.strokeStyle = tokens.headBorder;
      ctx.lineWidth = hairlineW;
      ctx.setLineDash([]);
      ctx.beginPath();
      for (const e of entries) {
        const x = headerW + e.offsetPx - scrollOffX;
        if (x + e.sizePx < clipX || x > clipX + clipW) continue;
        if (selectedCols.has(e.index)) {
          ctx.fillStyle = tokens.selectedHeaderBg;
          ctx.fillRect(x, 0, e.sizePx, headerH);
          ctx.fillStyle = tokens.accent;
          ctx.fillRect(x, headerH - 2, e.sizePx, 2);
        }
        const rx = crispLine(x + e.sizePx, dpr);
        ctx.moveTo(rx, 0);
        ctx.lineTo(rx, headerH);
      }
      ctx.stroke();

      // Pass 2: Header text (single font assignment, state-tracked fillStyle, snapped physical pixel coords)
      ctx.font = `600 12px ${UI_FONT_STACK}`;
      ctx.textBaseline = 'middle';
      ctx.textAlign = isTableMode ? 'left' : 'center';
      const normalColor = isTableMode ? tokens.cellText : tokens.headerText;
      const colTextY = snapTextCoord(headerH / 2, dpr);
      let lastColor = '';
      for (const e of entries) {
        const x = headerW + e.offsetPx - scrollOffX;
        if (x + e.sizePx < clipX || x > clipX + clipW) continue;
        const color = selectedCols.has(e.index) ? tokens.accentText : normalColor;
        if (color !== lastColor) {
          ctx.fillStyle = color;
          lastColor = color;
        }
        ctx.fillText(
          e.label,
          snapTextCoord(isTableMode ? x + 10 : x + e.sizePx / 2, dpr),
          colTextY,
        );
      }
      ctx.restore();
    };

    if (colAxis.frozen.length > 0) {
      drawColEntries(colAxis.frozen, 0, headerW, Math.max(0, Math.min(gridVw, frozenX) - headerW));
    }
    drawColEntries(colAxis.scrollable, this.scrollX, frozenX, Math.max(0, gridVw - frozenX));

    // 2. Row Headers (Frozen top + Scrollable bottom) — batched divider stroke!
    const drawRowEntries = (
      entries: readonly VisibleAxisEntry[],
      scrollOffY: number,
      clipY: number,
      clipH: number,
    ): void => {
      if (clipH <= 0 || entries.length === 0) return;
      ctx.save();
      ctx.beginPath();
      ctx.rect(0, clipY, headerW, clipH);
      ctx.clip();

      ctx.strokeStyle = tokens.headBorder;
      ctx.lineWidth = hairlineW;
      ctx.setLineDash([]);
      ctx.beginPath();
      for (const e of entries) {
        const y = headerH + e.offsetPx - scrollOffY;
        if (y + e.sizePx < clipY || y > clipY + clipH) continue;
        if (selectedRows.has(e.index)) {
          ctx.fillStyle = tokens.selectedHeaderBg;
          ctx.fillRect(0, y, headerW, e.sizePx);
          ctx.fillStyle = tokens.accent;
          ctx.fillRect(headerW - 2, y, 2, e.sizePx);
        }
        const by = crispLine(y + e.sizePx, dpr);
        ctx.moveTo(0, by);
        ctx.lineTo(headerW, by);
      }
      ctx.stroke();

      ctx.font = `600 11.5px ${UI_FONT_STACK}`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      const rowTextX = snapTextCoord(headerW / 2, dpr);
      let lastColor = '';
      for (const e of entries) {
        const y = headerH + e.offsetPx - scrollOffY;
        if (y + e.sizePx < clipY || y > clipY + clipH) continue;
        const color = selectedRows.has(e.index) ? tokens.accentText : tokens.headerText;
        if (color !== lastColor) {
          ctx.fillStyle = color;
          lastColor = color;
        }
        ctx.fillText(e.label, rowTextX, snapTextCoord(y + e.sizePx / 2, dpr));
      }
      ctx.restore();
    };

    if (rowAxis.frozen.length > 0) {
      drawRowEntries(rowAxis.frozen, 0, headerH, Math.max(0, Math.min(gridVh, frozenY) - headerH));
    }
    drawRowEntries(rowAxis.scrollable, this.scrollY, frozenY, Math.max(0, gridVh - frozenY));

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
    ctx.lineWidth = hairlineW;
    ctx.beginPath();
    const hLineY = crispLine(headerH, dpr);
    const vLineX = crispLine(headerW, dpr);
    ctx.moveTo(0, hLineY);
    ctx.lineTo(fullVw + 2, hLineY);
    ctx.moveTo(vLineX, 0);
    ctx.lineTo(vLineX, fullVh + 2);
    ctx.stroke();
  }

  /**
   * Paints Google Sheets `14 CSS px` Dedicated Docked Scrollbar Gutters, bottom-left row-header
   * cap, bottom-right `14x14` neutral corner, and rounded pill thumbs (`8px` idle, `10px` hover/active,
   * min `40px` vertical / `48px` horizontal) at zoom-invariant CSS pixel coordinates.
   */
  private paintDockedScrollbars(metrics: SheetLayoutMetrics): void {
    const ctx = this.ctx;
    const tokens = this.tokens;
    const physDpr = this.dpr;
    const sb = this.getScrollbarLayout(metrics);
    const hairlineW = crispHairlineWidth(physDpr);

    ctx.save();
    ctx.setTransform(physDpr, 0, 0, physDpr, 0, 0);

    // 1. Vertical gutter track (`[vwCss - 14..vwCss, headerHCss..vhCss - 14]`)
    if (sb.vertical.gutterH > 0) {
      ctx.fillStyle = tokens.scrollTrack;
      ctx.fillRect(
        sb.vertical.gutterX,
        sb.vertical.gutterY,
        sb.vertical.gutterW + 1,
        sb.vertical.gutterH,
      );
    }

    // 2. Horizontal gutter track (`[headerWCss..vwCss - 14, vhCss - 14..vhCss]`)
    if (sb.horizontal.gutterW > 0) {
      ctx.fillStyle = tokens.scrollTrack;
      ctx.fillRect(
        sb.horizontal.gutterX,
        sb.horizontal.gutterY,
        sb.horizontal.gutterW,
        sb.horizontal.gutterH + 1,
      );
    }

    // 3. Bottom-right 14x14 neutral corner (`[vwCss - 14..vwCss, vhCss - 14..vhCss]`)
    ctx.fillStyle = tokens.scrollTrack;
    ctx.fillRect(sb.gridVwCss, sb.gridVhCss, sb.gutterCss + 1, sb.gutterCss + 1);

    // 4. Bottom-left row-header cap (`[0..headerWCss, vhCss - 14..vhCss]`, aligned with row numbers column!)
    if (sb.headerWCss > 0) {
      ctx.fillStyle = tokens.headerBg;
      ctx.fillRect(0, sb.gridVhCss, sb.headerWCss, sb.gutterCss + 1);
      ctx.strokeStyle = tokens.headBorder;
      ctx.lineWidth = hairlineW;
      ctx.setLineDash([]);
      ctx.beginPath();
      const capTopY = crispLine(sb.gridVhCss, physDpr);
      const capRightX = crispLine(sb.headerWCss, physDpr);
      ctx.moveTo(0, capTopY);
      ctx.lineTo(sb.headerWCss, capTopY);
      ctx.moveTo(capRightX, sb.gridVhCss);
      ctx.lineTo(capRightX, sb.viewportHeightCss + 1);
      ctx.stroke();
    }

    // 5. Crisp 1px track borders (`scrollTrackBorder`: `#E1E3E1` Light / `#2D333B` Dark)
    ctx.strokeStyle = tokens.scrollTrackBorder;
    ctx.lineWidth = hairlineW;
    ctx.setLineDash([]);
    ctx.beginPath();
    if (sb.vertical.gutterH > 0) {
      const vLeftX = crispLine(sb.gridVwCss, physDpr);
      ctx.moveTo(vLeftX, sb.headerHCss);
      ctx.lineTo(vLeftX, sb.viewportHeightCss + 1);
    }
    if (sb.horizontal.gutterW > 0) {
      const hTopY = crispLine(sb.gridVhCss, physDpr);
      ctx.moveTo(sb.headerWCss, hTopY);
      ctx.lineTo(sb.viewportWidthCss + 1, hTopY);
    }
    ctx.stroke();

    // 6. Vertical Rounded Pill Thumb (`8px` idle -> `10px` hover/active, min `40px`)
    if (sb.vertical.hasThumb && sb.vertical.thumbH > 0) {
      ctx.fillStyle =
        this.activeScrollAxis === 'y'
          ? tokens.scrollThumbActive
          : this.hoverScrollAxis === 'y'
            ? tokens.scrollThumbHover
            : tokens.scrollThumb;
      this.traceRoundedRect(
        ctx,
        sb.vertical.thumbX,
        sb.vertical.thumbY,
        sb.vertical.thumbW,
        sb.vertical.thumbH,
        sb.vertical.thumbRadius,
      );
      ctx.fill();
    }

    // 7. Horizontal Rounded Pill Thumb (`8px` idle -> `10px` hover/active, min `48px`)
    if (sb.horizontal.hasThumb && sb.horizontal.thumbW > 0) {
      ctx.fillStyle =
        this.activeScrollAxis === 'x'
          ? tokens.scrollThumbActive
          : this.hoverScrollAxis === 'x'
            ? tokens.scrollThumbHover
            : tokens.scrollThumb;
      this.traceRoundedRect(
        ctx,
        sb.horizontal.thumbX,
        sb.horizontal.thumbY,
        sb.horizontal.thumbW,
        sb.horizontal.thumbH,
        sb.horizontal.thumbRadius,
      );
      ctx.fill();
    }

    ctx.restore();
  }

  private traceRoundedRect(
    ctx: Canvas2DContextLike,
    x: number,
    y: number,
    w: number,
    h: number,
    r: number,
  ): void {
    this.traceRoundedRect4(ctx, x, y, w, h, r, r, r, r);
  }

  private traceRoundedRect4(
    ctx: Canvas2DContextLike,
    x: number,
    y: number,
    w: number,
    h: number,
    tl: number,
    tr: number,
    br: number,
    bl: number,
  ): void {
    const q = ctx.quadraticCurveTo
      ? (cx: number, cy: number, ex: number, ey: number) => ctx.quadraticCurveTo!(cx, cy, ex, ey)
      : (_cx: number, _cy: number, ex: number, ey: number) => ctx.lineTo(ex, ey);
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


  private canRunMarchingAnts(): boolean {
    return (
      !this.disposed &&
      this.hasActiveMarchingAnts &&
      !this.reducedMotion &&
      this.pageVisible &&
      this.windowFocused &&
      !this.externalPaused
    );
  }

  private updateMarchingAntsState(active: boolean): void {
    this.hasActiveMarchingAnts = active;
    if (this.canRunMarchingAnts()) {
      this.ensureMarchingAntsTimer();
    } else {
      this.stopMarchingAntsTimer();
    }
  }

  private ensureMarchingAntsTimer(): void {
    if (this.antsTimer !== null || !this.canRunMarchingAnts()) return;
    // ~10fps phase advance per docs/DESIGN.md §3.3 (paused automatically when hidden/blurred/modal)
    this.antsTimer = setInterval(() => {
      if (!this.canRunMarchingAnts()) {
        this.stopMarchingAntsTimer();
        return;
      }
      this.marchingAntsOffset = (this.marchingAntsOffset + 1) % 8;
      this.invalidateOverlay();
    }, 100);
  }

  private stopMarchingAntsTimer(): void {
    if (this.antsTimer !== null) {
      clearInterval(this.antsTimer);
      this.antsTimer = null;
    }
  }
}

function lowerBoundIndex(sorted: readonly number[], target: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (sorted[mid]! < target) {
      lo = mid + 1;
    } else {
      hi = mid;
    }
  }
  return lo;
}
