/**
 * `@rspreadsheet/viewer` — Mountable Ultra-Light Spreadsheet Viewer (`mount` & `preview`).
 *
 * - Chromeless full-grid layout (without toolbar or formula bar).
 * - Sheet tabs (filtering out hidden sheets), zoom controls, Ctrl+F find bar,
 *   Ctrl+C + right-click Copy over HTTP LAN/iframe, localization in
 *   32 locales, automatic `.xls` OLE2 detection, uncached-formula
 *   lazy recalculation, WASM trap recovery, and structured error banners.
 * Licensed under MIT OR Apache-2.0.
 */

import type {
  FindMatch,
  SheetDrawingItem,
  SheetInfo,
  SheetMetrics,
  ViewerError,
  ViewerErrorCode,
  ViewerEventMap,
  ViewerInitOptions,
  ViewerInstance,
  ViewerLocale,
  ViewerOptions,
  ViewerReadyPayload,
  ViewerSource,
  ViewerTheme,
} from './types.js';
import { getViewerStrings, resolveViewerLocale, shortcutText } from './i18n.js';
import { resolveContainerElement } from './wasm-utils.js';
import { CodedViewerError, normalizeViewerSource, sniffSpreadsheetBytes } from './sniff.js';
import {
  initViewerWasm,
  isWasmTrapError,
  lazyConvertXlsToXlsx,
  lazyLoadChartPainter,
  lazyRecalculateUncachedXlsx,
  resetViewerWasmRuntime,
  type RawViewerEngine,
  type ViewerWasmBinding,
} from './wasm-loader.js';
import { Rsf1LiteView } from './rsf1-lite.js';
import { ViewerCharts } from './charts-lite.js';
import { ViewerDrawingLayer } from './drawings-lite.js';
import {
  DARK_PALETTE,
  LIGHT_PALETTE,
  SCROLLBAR_PAGE_STEP_RATIO,
  SCROLLBAR_REPEAT_DELAY_MS,
  SCROLLBAR_REPEAT_INTERVAL_MS,
  computeViewerScrollbarLayout,
  hitTestViewerScrollbar,
  type ViewerScrollbarHit,
  paintViewerFrame,
  type ViewerScrollAxis,
  type ViewerScrollbarLayout,
  type ViewerSelectionRect,
} from './renderer-lite.js';
import { bindTouchGestures } from '@rspreadsheet/theme';
import { writeClipboardPayload, type ClipboardPayload } from './clipboard-http.js';

const EXCEL_MAX_ROWS = 1_048_576;
const EXCEL_MAX_COLS = 16_384;

const STYLE_ID = 'rspreadsheet-viewer-styles';
const VIEWER_CSS = `
.rsv-root{position:relative;display:flex;flex-direction:column;width:100%;height:100%;min-height:160px;overflow:hidden;box-sizing:border-box;font-family:'Segoe UI','Inter','Be Vietnam Pro',system-ui,-apple-system,'Arial','Microsoft YaHei UI','Microsoft YaHei','PingFang SC','Noto Sans SC',sans-serif;font-size:12.5px;font-weight:500;line-height:1.4;text-align:left;letter-spacing:normal;user-select:none;-webkit-user-select:none;outline:none;background:#F7F9FA;color:#1A2026;-webkit-font-smoothing:antialiased;-moz-osx-font-smoothing:grayscale;text-rendering:optimizeLegibility}
.rsv-root *{box-sizing:border-box}
.rsv-root[data-theme="dark"]{background:#13171A;color:#EEF0F3}
.rsv-stage{position:relative;flex:1 1 auto;min-height:0;overflow:hidden}
.rsv-canvas{display:block;width:100%;height:100%;cursor:cell;touch-action:none}
.rsv-footer{display:flex;align-items:center;justify-content:space-between;gap:8px;height:32px;padding:0 8px;border-top:1px solid #C9D0D6;background:#F7F9FA;flex:0 0 auto}
.rsv-root[data-theme="dark"] .rsv-footer{border-top-color:#373E45;background:#161A1F}
.rsv-tabs{display:flex;align-items:stretch;gap:2px;overflow-x:auto;overflow-y:hidden;height:100%;flex:1 1 auto;scrollbar-width:none}
.rsv-tabs::-webkit-scrollbar{display:none}
.rsv-tab{position:relative;display:inline-flex;align-items:center;padding:0 12px;border:none;border-bottom:2px solid transparent;background:transparent;color:#454E58;font:500 12px/1 inherit;cursor:pointer;white-space:nowrap;border-radius:4px 4px 0 0;transition:background .12s,color .12s}
.rsv-tab[data-hidden="true"]{color:#66707A}
.rsv-tab:hover{background:#E8F0F5;color:#1A2026}
.rsv-tab[data-active="true"]{background:#FFFFFF;color:#005D8C;border-bottom-color:#107EB7;font-weight:600}
.rsv-root[data-theme="dark"] .rsv-tab{color:#B4BCC3}
.rsv-root[data-theme="dark"] .rsv-tab[data-hidden="true"]{color:#8A939B}
.rsv-root[data-theme="dark"] .rsv-tab:hover{background:#283038;color:#EEF0F3}
.rsv-root[data-theme="dark"] .rsv-tab[data-active="true"]{background:#1A1F23;color:#7EC8F2;border-bottom-color:#44A2D9}
.rsv-controls{display:flex;align-items:center;gap:4px;flex:0 0 auto}
.rsv-btn{display:inline-flex;align-items:center;justify-content:center;height:22px;min-width:24px;padding:0 6px;border:1px solid transparent;border-radius:4px;background:transparent;color:inherit;font:600 11.5px/1 inherit;cursor:pointer}
.rsv-btn:hover{background:#DAE5EE}
.rsv-root[data-theme="dark"] .rsv-btn:hover{background:#303A44}
.rsv-find{position:absolute;top:8px;right:22px;z-index:20;display:none;align-items:center;gap:4px;padding:5px 7px;border:1px solid #B2BCC4;border-radius:6px;background:#FFFFFF;box-shadow:0 4px 14px rgba(0,0,0,.12)}
.rsv-root[data-theme="dark"] .rsv-find{border-color:#454E58;background:#1A1F23;box-shadow:0 4px 16px rgba(0,0,0,.4)}
.rsv-find[data-open="true"]{display:flex;animation:rsv-in .15s cubic-bezier(.2,.8,.2,1)}
.rsv-find-input{width:170px;height:24px;padding:0 6px;border:1px solid #6D7982;border-radius:4px;background:transparent;color:inherit;font:500 12.5px/1 inherit;outline:none}
.rsv-find-input:focus{border-color:#107EB7}
.rsv-root[data-theme="dark"] .rsv-find-input{border-color:#808B95}
.rsv-find-count{min-width:34px;text-align:center;color:#3E4751;font-variant-numeric:tabular-nums}
.rsv-root[data-theme="dark"] .rsv-find-count{color:#BCC3CB}
.rsv-find-case[data-on="true"]{background:#CFEAFA;color:#005D8C;border-color:#107EB7}
.rsv-root[data-theme="dark"] .rsv-find-case[data-on="true"]{background:#1C3A4E;color:#7EC8F2;border-color:#44A2D9}
.rsv-menu{position:absolute;z-index:30;display:none;min-width:144px;padding:4px;border:1px solid #B2BCC4;border-radius:6px;background:#FFFFFF;box-shadow:0 6px 20px rgba(0,0,0,.14)}
.rsv-root[data-theme="dark"] .rsv-menu{border-color:#454E58;background:#1A1F23;box-shadow:0 6px 20px rgba(0,0,0,.45)}
.rsv-menu[data-open="true"]{display:block;transform-origin:0 0;animation:rsv-in .14s cubic-bezier(.2,.8,.2,1)}
.rsv-menu-item{display:flex;align-items:center;justify-content:space-between;width:100%;padding:6px 10px;border:none;border-radius:4px;background:transparent;color:inherit;font:500 12px/1.2 inherit;cursor:pointer;text-align:left}
.rsv-menu-item:hover{background:#E8F0F5}
.rsv-root[data-theme="dark"] .rsv-menu-item:hover{background:#303A44}
.rsv-menu-kbd{font-size:11px;color:#3E4751}
.rsv-root[data-theme="dark"] .rsv-menu-kbd{color:#BCC3CB}
.rsv-overlay{position:absolute;inset:0;z-index:15;display:none;align-items:center;justify-content:center;padding:24px;background:rgba(241,244,247,.92);text-align:center}
.rsv-root[data-theme="dark"] .rsv-overlay{background:rgba(19,23,26,.92)}
.rsv-overlay[data-open="true"]{display:flex}
.rsv-card{max-width:420px;padding:16px 20px;border:1px solid #B2BCC4;border-radius:8px;background:#FFFFFF;box-shadow:0 2px 10px rgba(0,0,0,.06)}
.rsv-root[data-theme="dark"] .rsv-card{border-color:#454E58;background:#1A1F23}
.rsv-card[data-kind="error"]{border-color:#B32E2F;background:#FFEBEA;color:#B32E2F}
.rsv-root[data-theme="dark"] .rsv-card[data-kind="error"]{border-color:#F1938C;background:#422626;color:#F1938C}
.rsv-toast{position:absolute;bottom:42px;left:50%;transform:translateX(-50%);z-index:25;display:none;padding:6px 12px;border-radius:6px;background:#1A2026;color:#FFFFFF;font-size:12px;box-shadow:0 4px 12px rgba(0,0,0,.2)}
.rsv-toast[data-kind="error"]{background:#B32E2F}
.rsv-toast[data-open="true"]{display:block;animation:rsv-up .2s cubic-bezier(.2,.8,.2,1)}
@keyframes rsv-in{from{opacity:0;transform:scale(.97)}}
@keyframes rsv-up{from{opacity:0;transform:translate(-50%,6px)}}
@media (pointer:coarse){.rsv-footer{height:46px}.rsv-btn{height:40px;min-width:40px}.rsv-tab{padding:0 14px;font-size:14px}.rsv-menu-item{min-height:44px;font-size:14px}.rsv-find{left:8px;right:8px}.rsv-find-input{flex:1 1 0;width:0;height:40px;font-size:16px}}
@media (prefers-reduced-motion:reduce){.rsv-root *{animation-duration:1ms!important;transition-duration:1ms!important}}
`;

const RUST_CODE_RE = /^\[([A-Z0-9_]+)\]\s*/;

function ensureStylesInjected(container: HTMLElement): void {
  const doc = container.ownerDocument ?? document;
  const rootNode = container.getRootNode?.() ?? doc;
  if (
    rootNode &&
    'host' in rootNode &&
    typeof (rootNode as ShadowRoot).appendChild === 'function'
  ) {
    const shadow = rootNode as ShadowRoot;
    if (!shadow.getElementById(STYLE_ID)) {
      const style = doc.createElement('style');
      style.id = STYLE_ID;
      style.textContent = VIEWER_CSS;
      shadow.appendChild(style);
    }
    return;
  }
  if (!doc.getElementById(STYLE_ID) && doc.head) {
    const style = doc.createElement('style');
    style.id = STYLE_ID;
    style.textContent = VIEWER_CSS;
    doc.head.appendChild(style);
  }
}

function tryViewerOp(op: () => void): boolean {
  try {
    op();
    return true;
  } catch {
    return false;
  }
}

function mapRustErrorCode(raw: string): ViewerErrorCode {
  const m = RUST_CODE_RE.exec(raw);
  const code = m?.[1];
  switch (code) {
    case 'EMPTY_FILE':
      return 'EMPTY_FILE';
    case 'ENCRYPTED_FILE':
      return 'ENCRYPTED_FILE';
    case 'UNSUPPORTED_FORMAT':
      return 'UNSUPPORTED_FORMAT';
    case 'BUDGET_EXCEEDED':
      return 'BUDGET_EXCEEDED';
    case 'CORRUPT_ZIP':
      return 'CORRUPT_ZIP';
    default:
      return 'CORRUPT_ZIP';
  }
}

const DEFAULT_METRICS: SheetMetrics = {
  rowCount: 1_000,
  colCount: 26,
  defaultRowHeightPx: 24,
  defaultColWidthPx: 100,
  rowHeaderWidthPx: 44,
  colHeaderHeightPx: 28,
  frozenRows: 0,
  frozenCols: 0,
  frozenWidthPx: 0,
  frozenHeightPx: 0,
  totalWidth: 2_600,
  totalHeight: 24_000,
  showGridlines: true,
  showFormulas: false,
};

/**
 * Mounts an ultra-light read-only spreadsheet viewer inside `container` (HTMLElement or CSS selector).
 */
export function mount(
  container: string | HTMLElement,
  options: ViewerOptions = {},
): ViewerInstance {
  const host = resolveContainerElement(container, 'RSpreadsheetViewer');
  ensureStylesInjected(host);

  let locale: ViewerLocale = resolveViewerLocale(options.locale);
  let theme: ViewerTheme = options.theme === 'dark' ? 'dark' : 'light';
  let zoom = clampZoom(options.zoom ?? 1);
  let destroyed = false;

  const listeners: {
    ready: Set<(p: ViewerReadyPayload) => void>;
    error: Set<(e: ViewerError) => void>;
    sheetChange: Set<(p: { index: number; name: string }) => void>;
  } = {
    ready: new Set(),
    error: new Set(),
    sheetChange: new Set(),
  };
  if (options.onReady) listeners.ready.add(options.onReady);
  if (options.onError) listeners.error.add(options.onError);
  if (options.onSheetChange) listeners.sheetChange.add(options.onSheetChange);

  const emit = <K extends keyof ViewerEventMap>(event: K, payload: ViewerEventMap[K]): void => {
    for (const fn of listeners[event] as Set<(p: ViewerEventMap[K]) => void>) {
      try {
        fn(payload);
      } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- cô lập ngoại lệ từ callback người dùng để không làm hỏng chu trình dựng khung lưới
        // Isolate user listener errors.
      }
    }
  };

  // DOM structure
  const doc = host.ownerDocument ?? document;
  const root = doc.createElement('div');
  root.className = 'rsv-root';
  root.dataset['theme'] = theme;
  root.tabIndex = 0;

  const stage = doc.createElement('div');
  stage.className = 'rsv-stage';

  const canvas = doc.createElement('canvas');
  canvas.className = 'rsv-canvas';
  stage.appendChild(canvas);

  // Floating Find bar
  const findBar = doc.createElement('div');
  findBar.className = 'rsv-find';
  const findInput = doc.createElement('input');
  findInput.type = 'text';
  findInput.className = 'rsv-find-input';
  const findCount = doc.createElement('span');
  findCount.className = 'rsv-find-count';
  const findCaseBtn = doc.createElement('button');
  findCaseBtn.type = 'button';
  findCaseBtn.className = 'rsv-btn rsv-find-case';
  findCaseBtn.textContent = 'Aa';
  const findPrevBtn = doc.createElement('button');
  findPrevBtn.type = 'button';
  findPrevBtn.className = 'rsv-btn';
  findPrevBtn.textContent = '▲';
  const findNextBtn = doc.createElement('button');
  findNextBtn.type = 'button';
  findNextBtn.className = 'rsv-btn';
  findNextBtn.textContent = '▼';
  const findCloseBtn = doc.createElement('button');
  findCloseBtn.type = 'button';
  findCloseBtn.className = 'rsv-btn';
  findCloseBtn.textContent = '✕';
  findBar.append(findInput, findCount, findCaseBtn, findPrevBtn, findNextBtn, findCloseBtn);
  stage.appendChild(findBar);

  // Right-click context menu (viewer-safe subset: Copy + Find)
  const menu = doc.createElement('div');
  menu.className = 'rsv-menu';
  const menuCopyBtn = doc.createElement('button');
  menuCopyBtn.type = 'button';
  menuCopyBtn.className = 'rsv-menu-item';
  const menuCopyLabel = doc.createElement('span');
  const menuCopyKbd = doc.createElement('span');
  menuCopyKbd.className = 'rsv-menu-kbd';
  menuCopyBtn.append(menuCopyLabel, menuCopyKbd);

  const menuFindBtn = doc.createElement('button');
  menuFindBtn.type = 'button';
  menuFindBtn.className = 'rsv-menu-item';
  const menuFindLabel = doc.createElement('span');
  const menuFindKbd = doc.createElement('span');
  menuFindKbd.className = 'rsv-menu-kbd';
  menuFindKbd.textContent = shortcutText('Ctrl+F');
  menuFindBtn.append(menuFindLabel, menuFindKbd);
  menu.append(menuCopyBtn, menuFindBtn);
  stage.appendChild(menu);

  // Loading / Error overlay
  const overlay = doc.createElement('div');
  overlay.className = 'rsv-overlay';
  const overlayCard = doc.createElement('div');
  overlayCard.className = 'rsv-card';
  overlay.appendChild(overlayCard);
  stage.appendChild(overlay);

  // Toast
  const toastEl = doc.createElement('div');
  toastEl.className = 'rsv-toast';
  stage.appendChild(toastEl);

  // Footer (Sheet Tabs + Find + Zoom)
  const footer = doc.createElement('div');
  footer.className = 'rsv-footer';
  const tabsEl = doc.createElement('div');
  tabsEl.className = 'rsv-tabs';
  const controls = doc.createElement('div');
  controls.className = 'rsv-controls';
  const findToggleBtn = doc.createElement('button');
  findToggleBtn.type = 'button';
  findToggleBtn.className = 'rsv-btn';
  const zoomOutBtn = doc.createElement('button');
  zoomOutBtn.type = 'button';
  zoomOutBtn.className = 'rsv-btn';
  zoomOutBtn.textContent = '−';
  const zoomLabelBtn = doc.createElement('button');
  zoomLabelBtn.type = 'button';
  zoomLabelBtn.className = 'rsv-btn';
  const zoomInBtn = doc.createElement('button');
  zoomInBtn.type = 'button';
  zoomInBtn.className = 'rsv-btn';
  zoomInBtn.textContent = '+';
  controls.append(findToggleBtn, zoomOutBtn, zoomLabelBtn, zoomInBtn);
  footer.append(tabsEl, controls);

  root.append(stage, footer);
  host.replaceChildren(root);

  const ctx = canvas.getContext('2d', { alpha: false });
  const drawingLayer = new ViewerDrawingLayer();
  drawingLayer.setCharts(
    new ViewerCharts({
      chart: (sheetIndex, id) => engine?.chart_json?.(sheetIndex, id) ?? '',
      format: (code, values) => engine?.format_values?.(code, Float64Array.from(values)) ?? values.map(String),
      load: () => lazyLoadChartPainter({ baseUrl: options.baseUrl, chartsUrl: options.chartsUrl }),
      onReady: () => scheduleRender(),
    }),
  );

  // Engine & Viewport state
  let binding: ViewerWasmBinding | null = null;
  let engine: RawViewerEngine | null = null;
  let loadToken = 0;
  let sheets: SheetInfo[] = [];
  let activeSheet = 0;
  let metrics: SheetMetrics = DEFAULT_METRICS;
  let sheetDrawings: SheetDrawingItem[] = [];
  let scrollX = 0;
  let scrollY = 0;
  let activeCell: { row: number; col: number } | null = null;
  let anchorCell: { row: number; col: number } | null = null;
  let selection: ViewerSelectionRect | null = null;
  let dragging = false;
  let hoverScrollAxis: ViewerScrollAxis | null = null;
  let activeScrollAxis: ViewerScrollAxis | null = null;
  let thumbDragState: {
    axis: ViewerScrollAxis;
    grabOffsetCss: number;
    trackStartCss: number;
    trackLenCss: number;
    thumbLenCss: number;
    maxScrollPx: number;
    startPosCss: number;
    readonly startedAtEnd: boolean;
  } | null = null;
  let trackDragState: {
    axis: ViewerScrollAxis;
    direction: -1 | 1;
    pointerPosCss: number;
  } | null = null;
  let trackRepeatDelayTimer: ReturnType<typeof setTimeout> | null = null;
  let trackRepeatIntervalTimer: ReturnType<typeof setInterval> | null = null;

  let findOpen = false;
  let findMatchCase = false;
  let findMatches: FindMatch[] = [];
  let findIdx = -1;

  let rafId: number | null = null;
  let toastTimer: ReturnType<typeof setTimeout> | null = null;

  // Kick off WASM prefetch immediately (overlaps with file fetch for optimal TTFC!)
  let wasmInitPromise = initViewerWasm({
    wasmUrl: options.wasmUrl,
    baseUrl: options.baseUrl,
    fetch: options.fetch,
    pkgLoader: options.pkgLoader,
  });
  wasmInitPromise.catch(() => {
    // Handled cleanly when load() awaits wasmInitPromise
  });

  function updateLocalizedUi(): void {
    const s = getViewerStrings(locale);
    findInput.placeholder = s.findPlaceholder;
    findCaseBtn.title = s.matchCase;
    findPrevBtn.title = s.prevMatch;
    findNextBtn.title = s.nextMatch;
    findCloseBtn.title = s.close;
    menuCopyLabel.textContent = s.copy;
    menuCopyKbd.textContent = shortcutText(s.copyShortcut);
    menuFindLabel.textContent = s.find;
    findToggleBtn.textContent = s.find;
    findToggleBtn.title = `${s.find} (${shortcutText('Ctrl+F')})`;
    zoomOutBtn.title = s.zoomOut;
    zoomInBtn.title = s.zoomIn;
    zoomLabelBtn.title = s.zoomReset;
    zoomLabelBtn.textContent = `${Math.round(zoom * 100)}%`;
    updateFindCounter();
  }

  function showOverlay(kind: 'loading' | 'error' | null, message = ''): void {
    if (!kind) {
      overlay.dataset['open'] = 'false';
      return;
    }
    overlayCard.dataset['kind'] = kind;
    overlayCard.textContent = message;
    overlay.dataset['open'] = 'true';
  }

  function showToast(message: string, isError = false): void {
    if (toastTimer !== null) clearTimeout(toastTimer);
    toastEl.textContent = message;
    toastEl.dataset['kind'] = isError ? 'error' : 'info';
    toastEl.dataset['open'] = 'true';
    toastTimer = setTimeout(() => {
      toastEl.dataset['open'] = 'false';
      toastTimer = null;
    }, 2200);
  }

  function closeMenu(): void {
    menu.dataset['open'] = 'false';
  }

  function getStageRect(): { width: number; height: number } {
    const rect = stage.getBoundingClientRect();
    return {
      width: Math.max(1, Math.floor(rect.width || host.clientWidth || 800)),
      height: Math.max(1, Math.floor(rect.height || host.clientHeight || 500)),
    };
  }

  function getScrollbarLayout(): ViewerScrollbarLayout {
    const { width, height } = getStageRect();
    return computeViewerScrollbarLayout(
      width,
      height,
      zoom,
      scrollX,
      scrollY,
      metrics,
      hoverScrollAxis,
      activeScrollAxis,
    );
  }

  function clearTrackRepeatTimers(): void {
    if (trackRepeatDelayTimer !== null) {
      clearTimeout(trackRepeatDelayTimer);
      trackRepeatDelayTimer = null;
    }
    if (trackRepeatIntervalTimer !== null) {
      clearInterval(trackRepeatIntervalTimer);
      trackRepeatIntervalTimer = null;
    }
  }

  function clampScroll(): void {
    const sb = getScrollbarLayout();
    scrollX = Math.max(0, Math.min(sb.horizontal.maxScrollPx, scrollX));
    scrollY = Math.max(0, Math.min(sb.vertical.maxScrollPx, scrollY));
  }

  function syncEngineSelection(): void {
    if (!engine) return;
    try {
      const activeArr = activeCell ? new Uint32Array([activeCell.row, activeCell.col]) : new Uint32Array(0);
      const primArr = selection
        ? new Uint32Array([selection.r1, selection.c1, selection.r2, selection.c2])
        : new Uint32Array(0);
      engine.set_selection(activeArr, primArr);
    } catch (err) {
      handlePossibleTrap(err);
    }
  }

  function syncEngineTheme(): void {
    if (!engine) return;
    const pal = theme === 'dark' ? DARK_PALETTE : LIGHT_PALETTE;
    try {
      engine.set_theme_tokens(
        theme === 'dark',
        pal.defaultBgArgb,
        theme === 'dark' ? 0xfff1f3f5 : 0xff1f1f1f,
        theme === 'dark' ? 0xff32363e : 0xffdcdfe4,
      );
    } catch (err) {
      handlePossibleTrap(err);
    }
  }

  function handlePossibleTrap(err: unknown): boolean {
    if (!isWasmTrapError(err)) return false;
    resetViewerWasmRuntime();
    binding = null;
    engine = null;
    drawingLayer.clear();
    const strings = getViewerStrings(locale);
    const viewerErr: ViewerError = {
      code: 'WASM_TRAPPED',
      message: strings.errors.WASM_TRAPPED,
      cause: err,
    };
    showOverlay('error', viewerErr.message);
    emit('error', viewerErr);
    return true;
  }

  function scheduleRender(): void {
    if (destroyed || rafId !== null) return;
    rafId = requestAnimationFrame(() => {
      rafId = null;
      renderNow();
    });
  }

  function renderNow(): void {
    if (destroyed || !ctx || !engine || !binding) return;
    const { width, height } = getStageRect();
    const dpr = Math.max(1, (typeof window !== 'undefined' ? window.devicePixelRatio : 1) || 1);
    const backingW = Math.max(1, Math.round(width * dpr));
    const backingH = Math.max(1, Math.round(height * dpr));
    if (canvas.width !== backingW || canvas.height !== backingH) {
      canvas.width = backingW;
      canvas.height = backingH;
    }

    clampScroll();
    const sb = getScrollbarLayout();
    const logicalW = width / zoom;
    const logicalH = height / zoom;
    const effScale = dpr * zoom;

    try {
      // Prefetch axis layout BEFORE taking zero-copy linear memory view so memory.grow() cannot detach it!
      const axisLayout = engine.visible_axis_layout(
        activeSheet,
        scrollX,
        scrollY,
        sb.gridLogicalW,
        sb.gridLogicalH,
      );
      const byteLen = engine.render_viewport(
        activeSheet,
        scrollX,
        scrollY,
        sb.gridVwCss,
        sb.gridVhCss,
        dpr,
        zoom,
      );
      const ptr = engine.render_buffer_ptr();
      const viewBytes = new Uint8Array(binding.memory.buffer, ptr, byteLen);
      const frame = new Rsf1LiteView(viewBytes);
      const strings = getViewerStrings(locale);

      paintViewerFrame({
        ctx,
        canvasW: backingW,
        canvasH: backingH,
        cssW: width,
        cssH: height,
        dpr,
        zoom,
        logicalW,
        logicalH,
        gridLogicalW: sb.gridLogicalW,
        gridLogicalH: sb.gridLogicalH,
        effScale,
        frame,
        metrics,
        axisLayout,
        scrollX,
        scrollY,
        theme,
        selection,
        drawings: sheetDrawings,
        drawingLayer,
        chartFallbackLabel: strings.chartLabel,
        hoverScrollAxis,
        activeScrollAxis,
      });
    } catch (err) {
      handlePossibleTrap(err);
    }
  }

  function refreshActiveSheetMetadata(): void {
    if (!engine) return;
    try {
      const mRaw = engine.sheet_metrics_json(activeSheet);
      const parsed = JSON.parse(mRaw) as Partial<SheetMetrics>;
      metrics = { ...DEFAULT_METRICS, ...parsed };
      const dRaw = engine.get_sheet_drawings_json(activeSheet);
      const dParsed = JSON.parse(dRaw) as SheetDrawingItem[];
      drawingLayer.setSheet(activeSheet);
      sheetDrawings = Array.isArray(dParsed) ? dParsed : [];
      sheetDrawings.sort((a, b) => a.zOrder - b.zOrder);
    } catch (err) {
      if (handlePossibleTrap(err)) return;
      metrics = DEFAULT_METRICS;
      sheetDrawings = [];
    }
  }

  function renderTabs(): void {
    tabsEl.replaceChildren();
    for (const sh of sheets) {
      // Hidden sheets stay hidden unless the host asks for them.
      if (sh.hidden && !options.showHiddenSheets) continue;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rsv-tab';
      btn.textContent = sh.name;
      btn.dataset['active'] = String(sh.index === activeSheet);
      btn.dataset['hidden'] = String(sh.hidden);
      if (sh.tabColor && sh.index !== activeSheet) {
        btn.style.borderBottomColor = sh.tabColor;
      }
      btn.addEventListener('click', () => selectSheet(sh.index));
      tabsEl.appendChild(btn);
    }
  }

  function ensureCellVisible(row: number, col: number): void {
    if (!engine) return;
    const rectArr = engine.cell_rect(activeSheet, row, col);
    if (rectArr.length < 4) return;
    const cx = rectArr[0]!;
    const cy = rectArr[1]!;
    const cw = rectArr[2]!;
    const ch = rectArr[3]!;
    const sb = getScrollbarLayout();
    const viewW = Math.max(1, sb.gridLogicalW - metrics.rowHeaderWidthPx - metrics.frozenWidthPx);
    const viewH = Math.max(1, sb.gridLogicalH - metrics.colHeaderHeightPx - metrics.frozenHeightPx);

    if (col >= metrics.frozenCols) {
      const relX = cx - metrics.frozenWidthPx;
      if (relX < scrollX) scrollX = Math.max(0, relX - 16);
      else if (relX + cw > scrollX + viewW) scrollX = Math.max(0, relX + cw - viewW + 16);
    }
    if (row >= metrics.frozenRows) {
      const relY = cy - metrics.frozenHeightPx;
      if (relY < scrollY) scrollY = Math.max(0, relY - 16);
      else if (relY + ch > scrollY + viewH) scrollY = Math.max(0, relY + ch - viewH + 16);
    }
    clampScroll();
  }

  function updateFindCounter(): void {
    const s = getViewerStrings(locale);
    if (findMatches.length === 0) {
      findCount.textContent = findInput.value ? s.noMatches : '';
    } else {
      findCount.textContent = `${findIdx + 1}/${findMatches.length}`;
    }
  }

  function runFind(): void {
    if (!engine) return;
    const q = findInput.value;
    if (!q) {
      findMatches = [];
      findIdx = -1;
      engine.set_find_matches(new Uint32Array(0), -1);
      updateFindCounter();
      scheduleRender();
      return;
    }
    try {
      const raw = engine.find_matches_json(activeSheet, q, findMatchCase);
      const parsed = JSON.parse(raw) as FindMatch[];
      findMatches = Array.isArray(parsed) ? parsed : [];
      findIdx = findMatches.length > 0 ? 0 : -1;
      syncFindHighlights();
      if (findIdx >= 0) {
        const hit = findMatches[findIdx]!;
        selectSingleCell(hit.row, hit.col, true);
      }
      updateFindCounter();
      scheduleRender();
    } catch (err) {
      handlePossibleTrap(err);
    }
  }

  function syncFindHighlights(): void {
    if (!engine) return;
    const flat = new Uint32Array(findMatches.length * 2);
    for (let i = 0; i < findMatches.length; i++) {
      flat[i * 2] = findMatches[i]!.row;
      flat[i * 2 + 1] = findMatches[i]!.col;
    }
    engine.set_find_matches(flat, findIdx);
  }

  function stepFind(delta: number): void {
    if (findMatches.length === 0) return;
    findIdx = (findIdx + delta + findMatches.length) % findMatches.length;
    syncFindHighlights();
    const hit = findMatches[findIdx]!;
    selectSingleCell(hit.row, hit.col, true);
    updateFindCounter();
    scheduleRender();
  }

  function selectSingleCell(row: number, col: number, scrollIntoView = false): void {
    const r = Math.max(0, Math.min(metrics.rowCount - 1, row));
    const c = Math.max(0, Math.min(metrics.colCount - 1, col));
    let r1 = r;
    let c1 = c;
    let r2 = r;
    let c2 = c;
    if (engine) {
      const m = engine.merged_region_at(activeSheet, r, c);
      if (m.length === 4) {
        r1 = m[0]!;
        c1 = m[1]!;
        r2 = m[2]!;
        c2 = m[3]!;
      }
    }
    activeCell = { row: r1, col: c1 };
    anchorCell = { row: r1, col: c1 };
    selection = { r1, c1, r2, c2 };
    syncEngineSelection();
    if (scrollIntoView) ensureCellVisible(r1, c1);
    scheduleRender();
  }

  function extendSelectionTo(row: number, col: number): void {
    const r = Math.max(0, Math.min(metrics.rowCount - 1, row));
    const c = Math.max(0, Math.min(metrics.colCount - 1, col));
    const anchor = anchorCell ?? activeCell ?? { row: r, col: c };
    anchorCell = anchor;
    activeCell = anchor;
    selection = {
      r1: Math.min(anchor.row, r),
      c1: Math.min(anchor.col, c),
      r2: Math.max(anchor.row, r),
      c2: Math.max(anchor.col, c),
    };
    syncEngineSelection();
    scheduleRender();
  }

  function getSelectionClipboardPayload(): ClipboardPayload | null {
    if (!engine) return null;
    const sel =
      selection ??
      (activeCell
        ? { r1: activeCell.row, c1: activeCell.col, r2: activeCell.row, c2: activeCell.col }
        : { r1: 0, c1: 0, r2: 0, c2: 0 });
    try {
      const raw = engine.copy_range_tsv_html(activeSheet, sel.r1, sel.c1, sel.r2, sel.c2);
      const parsed = JSON.parse(raw) as ClipboardPayload;
      return { tsv: parsed.tsv ?? '', html: parsed.html ?? '' };
    } catch (err) {
      handlePossibleTrap(err);
      return null;
    }
  }

  async function copySelection(): Promise<boolean> {
    closeMenu();
    const payload = getSelectionClipboardPayload();
    if (!payload) return false;
    const res = await writeClipboardPayload(payload, host.ownerDocument ?? document);
    const strings = getViewerStrings(locale);
    if (res.ok) {
      showToast(strings.copiedToast, false);
      return true;
    }
    showToast(shortcutText(strings.errors.COPY_FAILED), true);
    emit('error', { code: 'COPY_FAILED', message: shortcutText(strings.errors.COPY_FAILED), cause: res.error });
    return false;
  }

  function selectSheet(index: number): void {
    if (!engine || index < 0 || index >= sheets.length) return;
    if (index === activeSheet && selection !== null) return;
    activeSheet = index;
    scrollX = 0;
    scrollY = 0;
    activeCell = { row: 0, col: 0 };
    anchorCell = { row: 0, col: 0 };
    selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    findMatches = [];
    findIdx = -1;
    engine.set_find_matches(new Uint32Array(0), -1);
    drawingLayer.clear();
    refreshActiveSheetMetadata();
    syncEngineSelection();
    renderTabs();
    updateFindCounter();
    renderNow();
    const info = sheets[activeSheet];
    if (info) emit('sheetChange', { index: info.index, name: info.name });
  }

  function openFind(): void {
    closeMenu();
    findOpen = true;
    findBar.dataset['open'] = 'true';
    findInput.focus();
    findInput.select();
  }

  function closeFind(): void {
    findOpen = false;
    findBar.dataset['open'] = 'false';
    findMatches = [];
    findIdx = -1;
    engine?.set_find_matches(new Uint32Array(0), -1);
    updateFindCounter();
    root.focus({ preventScroll: true });
    scheduleRender();
  }

  let lastAppliedTzOffset: number | null = null;
  let lastAppliedLocalDay: number | null = null;
  function syncViewerTimezone(eng: RawViewerEngine, seedClock = false): boolean {
    const nowMs = Date.now();
    const rawOff = -new Date(nowMs).getTimezoneOffset();
    const offset = rawOff === 0 ? 0 : rawOff;
    const localDay = Math.floor((nowMs + offset * 60_000) / 86_400_000);
    let changed = false;
    if (lastAppliedTzOffset !== offset && typeof eng.set_timezone_offset_minutes === 'function') {
      eng.set_timezone_offset_minutes(offset);
      lastAppliedTzOffset = offset;
      changed = true;
    }
    if ((seedClock || lastAppliedLocalDay !== localDay) && typeof eng.set_clock_unix_ms === 'function') {
      eng.set_clock_unix_ms(nowMs);
      if (lastAppliedLocalDay !== localDay) {
        lastAppliedLocalDay = localDay;
        changed = true;
      }
    }
    return changed;
  }

  async function ensureEngineReady(): Promise<{ binding: ViewerWasmBinding; engine: RawViewerEngine }> {
    if (binding?.isStale?.()) {
      binding = null;
      engine = null;
      lastAppliedTzOffset = null;
      lastAppliedLocalDay = null;
    }
    if (!binding) {
      wasmInitPromise = initViewerWasm({
        wasmUrl: options.wasmUrl,
        baseUrl: options.baseUrl,
        fetch: options.fetch,
        pkgLoader: options.pkgLoader,
      });
      binding = await wasmInitPromise;
    }
    if (!engine) {
      engine = new binding.ViewerEngine(locale);
      lastAppliedTzOffset = null;
      lastAppliedLocalDay = null;
      syncViewerTimezone(engine, true);
      syncEngineTheme();
      drawingLayer.configure(
        (mediaId) => {
          if (!engine) return null;
          try {
            return engine.get_media_bytes(mediaId) ?? null;
          } catch {
            return null;
          }
        },
        () => scheduleRender(),
      );
    }
    return { binding, engine };
  }

  async function load(source: ViewerSource): Promise<ViewerReadyPayload> {
    const token = ++loadToken;
    const strings = getViewerStrings(locale);
    closeMenu();
    showOverlay('loading', strings.loading);

    try {
      // Overlap source fetch + WASM download/instantiation in parallel!
      const [rawBytes, ready] = await Promise.all([
        normalizeViewerSource(source, options.fetch),
        ensureEngineReady(),
      ]);
      if (destroyed || token !== loadToken) {
        return {
          sheetCount: sheets.length,
          visibleSheetCount: sheets.filter((s) => !s.hidden).length,
          activeSheetIndex: activeSheet,
          sheets,
          recalculated: false,
          convertedFromXls: false,
        };
      }

      let xlsxBytes = rawBytes;
      let convertedFromXls = false;
      const sniffed = sniffSpreadsheetBytes(rawBytes);
      if (sniffed === 'empty') {
        throw new CodedViewerError('EMPTY_FILE', strings.errors.EMPTY_FILE);
      }
      if (sniffed === 'encrypted_ole2') {
        throw new CodedViewerError('ENCRYPTED_FILE', strings.errors.ENCRYPTED_FILE);
      }
      if (sniffed === 'unsupported') {
        throw new CodedViewerError('UNSUPPORTED_FORMAT', strings.errors.UNSUPPORTED_FORMAT);
      }
      if (sniffed === 'xls') {
        xlsxBytes = await lazyConvertXlsToXlsx(rawBytes, {
          baseUrl: options.baseUrl,
          xlsLoaderUrl: options.xlsLoaderUrl,
          xlsConverter: options.xlsConverter,
        });
        convertedFromXls = true;
        if (destroyed || token !== loadToken) {
          return {
            sheetCount: sheets.length,
            visibleSheetCount: sheets.filter((s) => !s.hidden).length,
            activeSheetIndex: activeSheet,
            sheets,
            recalculated: false,
            convertedFromXls: true,
          };
        }
      }

      const loadBytesIntoViewer = (targetEngine: RawViewerEngine, bytes: Uint8Array): void => {
        try {
          syncViewerTimezone(targetEngine, true);
          targetEngine.load_xlsx(bytes);
        } catch (err) {
          if (isWasmTrapError(err)) {
            resetViewerWasmRuntime();
            binding = null;
            engine = null;
            throw new CodedViewerError('WASM_TRAPPED', strings.errors.WASM_TRAPPED, err);
          }
          const msg = err instanceof Error ? err.message : String(err);
          const code = mapRustErrorCode(msg);
          throw new CodedViewerError(code, strings.errors[code], err);
        }
      };

      loadBytesIntoViewer(ready.engine, xlsxBytes);

      // Lazy uncached-formula recalculation ONLY when `has_uncached_formulas()` is true!
      let recalculated = false;
      if (ready.engine.has_uncached_formulas()) {
        const evaluated = await lazyRecalculateUncachedXlsx(xlsxBytes, {
          baseUrl: options.baseUrl,
          fullLoaderUrl: options.fullLoaderUrl,
          recalculateXlsx: options.recalculateXlsx,
        });
        if (destroyed || token !== loadToken) {
          return {
            sheetCount: sheets.length,
            visibleSheetCount: sheets.filter((s) => !s.hidden).length,
            activeSheetIndex: activeSheet,
            sheets,
            recalculated: true,
            convertedFromXls,
          };
        }
        if (evaluated !== xlsxBytes) {
          const activeReady = binding?.isStale?.() || !engine ? await ensureEngineReady() : ready;
          loadBytesIntoViewer(activeReady.engine, evaluated);
          recalculated = true;
        }
      }

      sheets = JSON.parse(ready.engine.list_sheets_json()) as SheetInfo[];
      activeSheet = ready.engine.active_sheet_index();
      scrollX = 0;
      scrollY = 0;
      activeCell = { row: 0, col: 0 };
      anchorCell = { row: 0, col: 0 };
      selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
      findMatches = [];
      findIdx = -1;
      drawingLayer.clear();
      refreshActiveSheetMetadata();
      syncEngineSelection();
      renderTabs();
      updateFindCounter();
      showOverlay(null);
      renderNow();

      const payload: ViewerReadyPayload = {
        sheetCount: sheets.length,
        visibleSheetCount: sheets.filter((s) => !s.hidden).length,
        activeSheetIndex: activeSheet,
        sheets: [...sheets],
        recalculated,
        convertedFromXls,
      };
      emit('ready', payload);
      return payload;
    } catch (err) {
      if (destroyed || token !== loadToken) {
        throw err;
      }
      const curStrings = getViewerStrings(locale);
      const code: ViewerErrorCode =
        err instanceof CodedViewerError
          ? err.code
          : isWasmTrapError(err)
            ? 'WASM_TRAPPED'
            : 'CORRUPT_ZIP';
      const viewerErr: ViewerError = {
        code,
        message: curStrings.errors[code] ?? curStrings.errors.CORRUPT_ZIP,
        cause: err instanceof CodedViewerError ? err.originalCause ?? err : err,
      };
      showOverlay('error', viewerErr.message);
      emit('error', viewerErr);
      throw viewerErr;
    }
  }


  const cleanups: Array<() => void> = [];
  const listen = <T extends EventTarget>(
    target: T,
    type: string,
    fn: EventListenerOrEventListenerObject,
    opts?: AddEventListenerOptions,
  ): void => {
    target.addEventListener(type, fn, opts);
    cleanups.push(() => target.removeEventListener(type, fn, opts));
  };

  function pointerToCss(ev: MouseEvent | PointerEvent): { xCss: number; yCss: number } {
    const anyEv = ev as { offsetX?: number; offsetY?: number; clientX?: number; clientY?: number };
    const rect = canvas.getBoundingClientRect();
    if (typeof anyEv.clientX === 'number' && typeof anyEv.clientY === 'number') {
      return {
        xCss: anyEv.clientX - rect.left,
        yCss: anyEv.clientY - rect.top,
      };
    }
    return {
      xCss: typeof anyEv.offsetX === 'number' ? anyEv.offsetX : 0,
      yCss: typeof anyEv.offsetY === 'number' ? anyEv.offsetY : 0,
    };
  }

  function pointerToLogical(ev: MouseEvent | PointerEvent): { x: number; y: number } {
    const { xCss, yCss } = pointerToCss(ev);
    return { x: xCss / zoom, y: yCss / zoom };
  }

  function tryExpandGrid(minRows: number, minCols: number): boolean {
    if (!engine || typeof engine.ensure_grid !== 'function') return false;
    try {
      const targetR = Math.min(EXCEL_MAX_ROWS, Math.max(metrics.rowCount, Math.trunc(minRows)));
      const targetC = Math.min(EXCEL_MAX_COLS, Math.max(metrics.colCount, Math.trunc(minCols)));
      if (targetR <= metrics.rowCount && targetC <= metrics.colCount) return false;
      const grew = engine.ensure_grid(activeSheet, targetR, targetC);
      if (grew) {
        const mRaw = engine.sheet_metrics_json(activeSheet);
        metrics = { ...DEFAULT_METRICS, ...(JSON.parse(mRaw) as Partial<SheetMetrics>) };
      }
      return grew;
    } catch (err) {
      handlePossibleTrap(err);
      return false;
    }
  }

  function stepTrackPage(axis: ViewerScrollAxis, direction: -1 | 1, pointerPosCss: number): boolean {
    const sb = getScrollbarLayout();
    const al = axis === 'y' ? sb.vertical : sb.horizontal;
    if (!al.hasThumb || al.maxScrollPx <= 0) return false;
    if (
      (direction < 0 && pointerPosCss >= al.thumbStart) ||
      (direction > 0 && pointerPosCss <= al.thumbStart + al.thumbLen)
    ) {
      return false;
    }
    const cur = axis === 'y' ? scrollY : scrollX;
    const next = Math.max(0, Math.min(al.maxScrollPx, cur + direction * SCROLLBAR_PAGE_STEP_RATIO * al.visibleContentPx));
    if (Math.abs(next - cur) < 0.01) return false;
    if (axis === 'y') scrollY = next;
    else scrollX = next;
    scheduleRender();
    const after = axis === 'y' ? getScrollbarLayout().vertical : getScrollbarLayout().horizontal;
    if (!after.hasThumb) return false;
    if (
      (direction < 0 && pointerPosCss >= after.thumbStart) ||
      (direction > 0 && pointerPosCss <= after.thumbStart + after.thumbLen)
    ) {
      return false;
    }
    return direction < 0 ? next > 0 : next < after.maxScrollPx;
  }

  function startTrackRepeatTimers(): void {
    clearTrackRepeatTimers();
    trackRepeatDelayTimer = setTimeout(() => {
      trackRepeatDelayTimer = null;
      if (!trackDragState) return;
      trackRepeatIntervalTimer = setInterval(() => {
        if (!trackDragState) {
          clearTrackRepeatTimers();
          return;
        }
        const cont = stepTrackPage(
          trackDragState.axis,
          trackDragState.direction,
          trackDragState.pointerPosCss,
        );
        if (!cont) clearTrackRepeatTimers();
      }, SCROLLBAR_REPEAT_INTERVAL_MS);
    }, SCROLLBAR_REPEAT_DELAY_MS);
  }

  listen(canvas, 'pointerdown', (rawEv) => {
    const ev = rawEv as PointerEvent;
    closeMenu();
    root.focus({ preventScroll: true });
    if (!engine || ev.pointerType === 'touch') return;
    const { xCss, yCss } = pointerToCss(ev);
    const sb = getScrollbarLayout();
    const sbHit = hitTestViewerScrollbar(sb, xCss, yCss);

    // 0. Dedicated 14px Google Sheets Docked Scrollbar Hit-Test (blocks cell selection completely!)
    if (sbHit !== null) {
      ev.preventDefault?.();
      clearTrackRepeatTimers();
      if ((ev.button ?? 0) !== 0) return;
      if (sbHit.zone === 'thumb') {
        grabThumb(sbHit, xCss, yCss);
        tryViewerOp(() => canvas.setPointerCapture?.(ev.pointerId));
        return;
      }
      if (sbHit.zone === 'track') {
        trackDragState = {
          axis: sbHit.axis,
          direction: sbHit.direction,
          pointerPosCss: sbHit.pointerPosCss,
        };
        hoverScrollAxis = sbHit.axis;
        tryViewerOp(() => canvas.setPointerCapture?.(ev.pointerId));
        if (stepTrackPage(sbHit.axis, sbHit.direction, sbHit.pointerPosCss)) {
          startTrackRepeatTimers();
        }
        return;
      }
      return;
    }

    if (pressCell(xCss, yCss, ev.button, ev.shiftKey) && ev.button === 0) {
      dragging = true;
      canvas.setPointerCapture?.(ev.pointerId);
    }
  });

  /** Selects the cell, row or column at a point; `true` for a cell, from which a drag goes on selecting. */
  function pressCell(xCss: number, yCss: number, button: number, extend: boolean): boolean {
    if (!engine) return false;
    const sb = getScrollbarLayout();
    const hit = engine.hit_test(activeSheet, xCss / zoom, yCss / zoom, scrollX, scrollY, sb.gridLogicalW, sb.gridLogicalH);
    const kind = hit[0] ?? -1;
    const r = hit[1] ?? -1;
    const c = hit[2] ?? -1;

    if (kind === 0 && r >= 0 && c >= 0) {
      // Right-click inside existing selection keeps selection intact for Copy!
      if (
        button === 2 &&
        selection &&
        r >= selection.r1 &&
        r <= selection.r2 &&
        c >= selection.c1 &&
        c <= selection.c2
      ) {
        return true;
      }
      if (extend && anchorCell) {
        extendSelectionTo(r, c);
      } else {
        selectSingleCell(r, c);
      }
      return true;
    } else if (kind === 1 && c >= 0) {
      activeCell = { row: 0, col: c };
      anchorCell = { row: 0, col: c };
      selection = { r1: 0, c1: c, r2: metrics.rowCount - 1, c2: c };
      syncEngineSelection();
      scheduleRender();
    } else if (kind === 2 && r >= 0) {
      activeCell = { row: r, col: 0 };
      anchorCell = { row: r, col: 0 };
      selection = { r1: r, c1: 0, r2: r, c2: metrics.colCount - 1 };
      syncEngineSelection();
      scheduleRender();
    } else if (kind === 3) {
      activeCell = { row: 0, col: 0 };
      anchorCell = { row: 0, col: 0 };
      selection = { r1: 0, c1: 0, r2: metrics.rowCount - 1, c2: metrics.colCount - 1 };
      syncEngineSelection();
      scheduleRender();
    }
    return false;
  }

  /** Takes hold of the thumb of a scrollbar, which `dragThumb` then moves. */
  function grabThumb(sbHit: Extract<ViewerScrollbarHit, { zone: 'thumb' }>, xCss: number, yCss: number): void {
    const axis = sbHit.axis;
    const al = sbHit.axisLayout;
    const cur = axis === 'y' ? scrollY : scrollX;
    thumbDragState = {
      axis,
      grabOffsetCss: sbHit.grabOffsetCss,
      trackStartCss: al.trackStart,
      trackLenCss: al.trackLen,
      thumbLenCss: al.thumbLen,
      maxScrollPx: al.maxScrollPx,
      startPosCss: axis === 'y' ? yCss : xCss,
      startedAtEnd: al.maxScrollPx > 0 && cur >= al.maxScrollPx - 0.5,
    };
    hoverScrollAxis = axis;
    activeScrollAxis = axis;
    scheduleRender();
  }

  function dragThumb(xCss: number, yCss: number): void {
    if (!thumbDragState) return;
    const d = thumbDragState;
    const posCss = d.axis === 'y' ? yCss : xCss;
    if (d.startedAtEnd && posCss - d.startPosCss > 8) {
      const grew =
        d.axis === 'y'
          ? tryExpandGrid(metrics.rowCount + 100, metrics.colCount)
          : tryExpandGrid(metrics.rowCount, metrics.colCount + 10);
      if (grew) {
        const al2 = d.axis === 'y' ? getScrollbarLayout().vertical : getScrollbarLayout().horizontal;
        d.maxScrollPx = al2.maxScrollPx;
        d.trackStartCss = al2.trackStart;
        d.trackLenCss = al2.trackLen;
        d.thumbLenCss = al2.thumbLen;
        d.grabOffsetCss = posCss - al2.thumbStart;
        d.startPosCss = posCss;
      }
    }
    const travel = Math.max(1, d.trackLenCss - d.thumbLenCss);
    const ratio = Math.min(1, Math.max(0, (posCss - d.grabOffsetCss - d.trackStartCss) / travel));
    if (d.axis === 'y') scrollY = ratio * d.maxScrollPx;
    else scrollX = ratio * d.maxScrollPx;
    clampScroll();
    if (canvas.style) canvas.style.cursor = 'default';
    scheduleRender();
  }

  listen(canvas, 'pointermove', (rawEv) => {
    const ev = rawEv as PointerEvent;
    if (!engine || ev.pointerType === 'touch') return;
    const { xCss, yCss } = pointerToCss(ev);

    if (thumbDragState) {
      dragThumb(xCss, yCss);
      return;
    }

    if (trackDragState) {
      trackDragState.pointerPosCss = trackDragState.axis === 'y' ? yCss : xCss;
      if (canvas.style) canvas.style.cursor = 'default';
      return;
    }

    if (!dragging) {
      const sb = getScrollbarLayout();
      const sbHit = hitTestViewerScrollbar(sb, xCss, yCss);
      const nextHover =
        sbHit && (sbHit.zone === 'thumb' || sbHit.zone === 'track') ? sbHit.axis : null;
      if (canvas.style) {
        canvas.style.cursor = sbHit ? 'default' : 'cell';
      }
      if (nextHover !== hoverScrollAxis) {
        hoverScrollAxis = nextHover;
        scheduleRender();
      }
      return;
    }

    const pt = pointerToLogical(ev);
    const sb = getScrollbarLayout();
    const hit = engine.hit_test(activeSheet, pt.x, pt.y, scrollX, scrollY, sb.gridLogicalW, sb.gridLogicalH);
    if (hit[0] === 0 && hit[1]! >= 0 && hit[2]! >= 0) {
      extendSelectionTo(hit[1]!, hit[2]!);
    }
  });

  const endDrag = (rawEv?: Event): void => {
    clearTrackRepeatTimers();
    const wasScrollInteraction = thumbDragState !== null || trackDragState !== null;
    dragging = false;
    thumbDragState = null;
    trackDragState = null;
    if (activeScrollAxis !== null) {
      activeScrollAxis = null;
      scheduleRender();
    }
    if (wasScrollInteraction && rawEv) {
      const { xCss, yCss } = pointerToCss(rawEv as PointerEvent);
      const sbHit = hitTestViewerScrollbar(getScrollbarLayout(), xCss, yCss);
      const nextHover =
        sbHit && (sbHit.zone === 'thumb' || sbHit.zone === 'track') ? sbHit.axis : null;
      if (canvas.style) canvas.style.cursor = sbHit ? 'default' : 'cell';
      if (nextHover !== hoverScrollAxis) {
        hoverScrollAxis = nextHover;
        scheduleRender();
      }
    }
  };
  listen(canvas, 'pointerup', endDrag);
  listen(canvas, 'pointercancel', endDrag);
  listen(canvas, 'lostpointercapture', endDrag);
  if (typeof window !== 'undefined' && typeof window.addEventListener === 'function') {
    listen(window, 'blur', () => endDrag());
  }
  listen(canvas, 'pointerleave', () => {
    if (!thumbDragState && !trackDragState) {
      if (canvas.style) canvas.style.cursor = 'cell';
      if (hoverScrollAxis !== null) {
        hoverScrollAxis = null;
        scheduleRender();
      }
    }
  });

  /** Moves the sheet by CSS pixels, adding rows and columns past the last one; `false` at its edge. */
  function scrollGridBy(dxCss: number, dyCss: number): boolean {
    const [dx, dy] = [dxCss / zoom, dyCss / zoom];
    let sb = getScrollbarLayout();
    const pushRight = dx > 0 && scrollX + dx > sb.horizontal.maxScrollPx && metrics.colCount < EXCEL_MAX_COLS;
    const pushBottom = dy > 0 && scrollY + dy > sb.vertical.maxScrollPx && metrics.rowCount < EXCEL_MAX_ROWS;
    if (pushRight || pushBottom) {
      const extraR = pushBottom
        ? Math.max(40, Math.ceil((scrollY + dy - sb.vertical.maxScrollPx) / Math.max(1, metrics.defaultRowHeightPx)) + 20)
        : 0;
      const extraC = pushRight
        ? Math.max(6, Math.ceil((scrollX + dx - sb.horizontal.maxScrollPx) / Math.max(1, metrics.defaultColWidthPx)) + 4)
        : 0;
      if (tryExpandGrid(metrics.rowCount + extraR, metrics.colCount + extraC)) {
        sb = getScrollbarLayout();
      }
    }
    const prevX = scrollX;
    const prevY = scrollY;
    scrollX = Math.max(0, Math.min(sb.horizontal.maxScrollPx, scrollX + dx));
    scrollY = Math.max(0, Math.min(sb.vertical.maxScrollPx, scrollY + dy));
    if (scrollX === prevX && scrollY === prevY) return false;
    scheduleRender();
    return true;
  }

  cleanups.push(
    bindTouchGestures(canvas, {
      scrollBy: scrollGridBy,
      zoomPercent: () => Math.round(zoom * 100),
      zoomTo: (percent, at) => {
        const before = zoom;
        setZoom(percent / 100);
        scrollGridBy(at.x * (zoom / before - 1), at.y * (zoom / before - 1));
      },
      tap: (at) => {
        pressCell(at.x, at.y, 0, false);
      },
      hold: (at) => {
        if (pressCell(at.x, at.y, 2, false)) openMenuAt(at.x, at.y);
      },
      grab: (at) => {
        const sbHit = hitTestViewerScrollbar(getScrollbarLayout(), at.x, at.y);
        if (sbHit?.zone !== 'thumb') return null;
        grabThumb(sbHit, at.x, at.y);
        return { move: (p) => dragThumb(p.x, p.y), end: () => endDrag(), cancel: () => endDrag() };
      },
    }),
  );

  function openMenuAt(xCss: number, yCss: number): void {
    const rect = stage.getBoundingClientRect();
    menu.style.left = `${Math.min(Math.max(4, xCss), Math.max(4, rect.width - 156))}px`;
    menu.style.top = `${Math.min(Math.max(4, yCss), Math.max(4, rect.height - 76))}px`;
    menu.dataset['open'] = 'true';
  }

  listen(
    canvas,
    'wheel',
    (rawEv) => {
      const ev = rawEv as WheelEvent;
      if (ev.ctrlKey || ev.metaKey) {
        ev.preventDefault();
        setZoom(zoom + (ev.deltaY < 0 ? 0.1 : -0.1));
        return;
      }
      const sideways = ev.shiftKey && ev.deltaX === 0;
      if (scrollGridBy(sideways ? ev.deltaY : ev.deltaX, sideways ? 0 : ev.deltaY)) ev.preventDefault();
    },
    { passive: false },
  );

  listen(canvas, 'contextmenu', (rawEv) => {
    const ev = rawEv as MouseEvent;
    ev.preventDefault();
    const { xCss, yCss } = pointerToCss(ev);
    if (hitTestViewerScrollbar(getScrollbarLayout(), xCss, yCss) !== null) {
      return;
    }
    openMenuAt(xCss, yCss);
  });

  // Native `copy` event handler ensures Ctrl+C ALWAYS works even in strict HTTP iframes!
  const isFindInputFocused = (ev?: Event): boolean => {
    if (ev?.target === findInput) return true;
    const rootNode = typeof root.getRootNode === 'function' ? root.getRootNode() : doc;
    const active =
      rootNode && 'activeElement' in rootNode
        ? (rootNode as Document | ShadowRoot).activeElement
        : doc.activeElement;
    return active === findInput;
  };

  listen(root, 'copy', (rawEv) => {
    const ev = rawEv as ClipboardEvent;
    if (isFindInputFocused(ev)) return;
    const payload = getSelectionClipboardPayload();
    if (!payload || !ev.clipboardData) return;
    ev.preventDefault();
    ev.clipboardData.setData('text/plain', payload.tsv);
    if (payload.html) ev.clipboardData.setData('text/html', payload.html);
    showToast(getViewerStrings(locale).copiedToast, false);
  });

  listen(root, 'keydown', (rawEv) => {
    const ev = rawEv as KeyboardEvent;
    const mod = ev.ctrlKey || ev.metaKey;
    if (mod && ev.key.toLowerCase() === 'f') {
      ev.preventDefault();
      openFind();
      return;
    }
    if (ev.key === 'Escape') {
      const menuWasOpen = menu.dataset['open'] === 'true';
      const findWasOpen = findOpen;
      if (menuWasOpen) closeMenu();
      if (findWasOpen) closeFind();
      if (menuWasOpen || findWasOpen) {
        ev.preventDefault();
        ev.stopPropagation();
      }
      return;
    }
    if (isFindInputFocused(ev)) return;

    if (mod && ev.key.toLowerCase() === 'c') {
      ev.preventDefault();
      void copySelection();
      return;
    }
    if (mod && ev.key.toLowerCase() === 'a') {
      ev.preventDefault();
      activeCell = { row: 0, col: 0 };
      anchorCell = { row: 0, col: 0 };
      selection = { r1: 0, c1: 0, r2: metrics.rowCount - 1, c2: metrics.colCount - 1 };
      syncEngineSelection();
      scheduleRender();
      return;
    }

    const cur = activeCell ?? { row: 0, col: 0 };
    let nextR = cur.row;
    let nextC = cur.col;
    let moved = false;
    switch (ev.key) {
      case 'ArrowUp':
        nextR = Math.max(0, cur.row - 1);
        moved = true;
        break;
      case 'ArrowDown':
        nextR = Math.min(metrics.rowCount - 1, cur.row + 1);
        moved = true;
        break;
      case 'ArrowLeft':
        nextC = Math.max(0, cur.col - 1);
        moved = true;
        break;
      case 'ArrowRight':
        nextC = Math.min(metrics.colCount - 1, cur.col + 1);
        moved = true;
        break;
      case 'PageDown':
        nextR = Math.min(metrics.rowCount - 1, cur.row + 20);
        moved = true;
        break;
      case 'PageUp':
        nextR = Math.max(0, cur.row - 20);
        moved = true;
        break;
      case 'Home':
        nextC = 0;
        if (mod) nextR = 0;
        moved = true;
        break;
    }
    if (moved) {
      ev.preventDefault();
      if (ev.shiftKey) {
        extendSelectionTo(nextR, nextC);
        ensureCellVisible(nextR, nextC);
      } else {
        selectSingleCell(nextR, nextC, true);
      }
    }
  });

  listen(menuCopyBtn, 'click', () => {
    void copySelection();
  });
  listen(menuFindBtn, 'click', () => openFind());
  listen(findToggleBtn, 'click', () => (findOpen ? closeFind() : openFind()));
  listen(findInput, 'input', () => runFind());
  listen(findInput, 'keydown', (rawEv) => {
    const ev = rawEv as KeyboardEvent;
    if (ev.key === 'Enter') {
      ev.preventDefault();
      stepFind(ev.shiftKey ? -1 : 1);
    } else if (ev.key === 'Escape') {
      ev.preventDefault();
      ev.stopPropagation();
      closeFind();
    }
  });
  listen(findCaseBtn, 'click', () => {
    findMatchCase = !findMatchCase;
    findCaseBtn.dataset['on'] = String(findMatchCase);
    runFind();
  });
  listen(findPrevBtn, 'click', () => stepFind(-1));
  listen(findNextBtn, 'click', () => stepFind(1));
  listen(findCloseBtn, 'click', () => closeFind());
  listen(zoomOutBtn, 'click', () => setZoom(zoom - 0.1));
  listen(zoomInBtn, 'click', () => setZoom(zoom + 0.1));
  listen(zoomLabelBtn, 'click', () => setZoom(1));
  listen(doc, 'pointerdown', (rawEv) => {
    if (!menu.contains(rawEv.target as Node | null)) closeMenu();
  });

  let resizeObserver: ResizeObserver | null = null;
  if (typeof ResizeObserver === 'function') {
    resizeObserver = new ResizeObserver(() => scheduleRender());
    resizeObserver.observe(stage);
  }
  listen(window, 'resize', () => scheduleRender());
  listen(window, 'focus', () => {
    if (engine && syncViewerTimezone(engine, true)) {
      scheduleRender();
    }
  });

  function setLocale(next: ViewerLocale): void {
    locale = resolveViewerLocale(next);
    if (engine) {
      try {
        engine.set_locale(locale);
      } catch (err) {
        handlePossibleTrap(err);
      }
    }
    updateLocalizedUi();
    scheduleRender();
  }

  function setTheme(next: ViewerTheme): void {
    theme = next === 'dark' ? 'dark' : 'light';
    root.dataset['theme'] = theme;
    syncEngineTheme();
    renderNow();
  }

  function setZoom(next: number): void {
    zoom = clampZoom(next);
    zoomLabelBtn.textContent = `${Math.round(zoom * 100)}%`;
    clampScroll();
    scheduleRender();
  }

  updateLocalizedUi();

  return {
    load,
    preview: load,
    setLocale,
    setTheme,
    setZoom,
    selectSheet,
    openFind,
    closeFind,
    copySelection,
    getSheets: () => [...sheets],
    getActiveSheetIndex: () => activeSheet,
    on(event, listener) {
      (listeners[event] as Set<(p: ViewerEventMap[typeof event]) => void>).add(listener);
      return () => {
        (listeners[event] as Set<(p: ViewerEventMap[typeof event]) => void>).delete(listener);
      };
    },
    off(event, listener) {
      (listeners[event] as Set<(p: ViewerEventMap[typeof event]) => void>).delete(listener);
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      loadToken += 1;
      clearTrackRepeatTimers();
      if (rafId !== null) {
        cancelAnimationFrame(rafId);
        rafId = null;
      }
      if (toastTimer !== null) {
        clearTimeout(toastTimer);
        toastTimer = null;
      }
      resizeObserver?.disconnect();
      for (const fn of cleanups) fn();
      cleanups.length = 0;
      drawingLayer.clear();
      tryViewerOp(() => engine?.free());
      engine = null;
      root.remove();
      listeners.ready.clear();
      listeners.error.clear();
      listeners.sheetChange.clear();
    },
  };
}

/**
 * Drop-in `jsPreviewExcel.init(container, options)` compatible factory: mounts the viewer in
 * `container` (ignoring unknown legacy options such as `showContextmenu`) and returns an instance
 * exposing `.preview(source)`, `.load(source)`, and `.destroy()`.
 */
export function init(
  container: string | HTMLElement,
  options: ViewerInitOptions = {},
): ViewerInstance {
  return mount(container, options);
}

/**
 * One-line convenience helper: mounts the viewer in `container` and immediately loads `source`.
 */
export async function preview(
  container: string | HTMLElement,
  source: ViewerSource,
  options: ViewerOptions = {},
): Promise<ViewerInstance> {
  const instance = mount(container, options);
  await instance.load(source);
  return instance;
}

function clampZoom(z: number): number {
  if (!Number.isFinite(z)) return 1;
  return Math.round(Math.min(4, Math.max(0.25, z)) * 100) / 100;
}
