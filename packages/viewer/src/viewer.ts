/**
 * `@rspreadsheet/viewer` — Mountable Ultra-Light Spreadsheet Viewer (`mount` & `preview`).
 *
 * - Chromeless full-grid layout (NO toolbar, NO formula bar — Criterion #13).
 * - Sheet tabs (hiding hidden sheets — Criterion #12), zoom controls, Ctrl+F find bar,
 *   Ctrl+C + right-click Copy over HTTP LAN/iframe (Criterion #5), full `vi-VN`/`en-US`/`zh-CN`
 *   localization (Criterion #14), auto `.xls` OLE2 detection (Criterion #16), uncached-formula
 *   lazy recalculation, WASM trap recovery, and clean error banners (Criterion #17).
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
import { getViewerStrings, resolveViewerLocale } from './i18n.js';
import { CodedViewerError, normalizeViewerSource, sniffSpreadsheetBytes } from './sniff.js';
import {
  initViewerWasm,
  isWasmTrapError,
  lazyConvertXlsToXlsx,
  lazyRecalculateUncachedXlsx,
  resetViewerWasmRuntime,
  type RawViewerEngine,
  type ViewerWasmBinding,
} from './wasm-loader.js';
import { Rsf1LiteView } from './rsf1-lite.js';
import { ViewerDrawingLayer } from './drawings-lite.js';
import {
  DARK_PALETTE,
  LIGHT_PALETTE,
  paintViewerFrame,
  type ViewerSelectionRect,
} from './renderer-lite.js';
import { writeClipboardPayload, type ClipboardPayload } from './clipboard-http.js';

const STYLE_ID = 'rspreadsheet-viewer-styles';
const VIEWER_CSS = `
.rsv-root{position:relative;display:flex;flex-direction:column;width:100%;height:100%;min-height:160px;overflow:hidden;box-sizing:border-box;font-family:'Inter','Be Vietnam Pro','Segoe UI',system-ui,-apple-system,'Microsoft YaHei UI','PingFang SC','Noto Sans SC',sans-serif;font-size:12px;line-height:1.4;text-align:left;letter-spacing:normal;user-select:none;-webkit-user-select:none;outline:none;background:#FAF8F5;color:#22252A}
.rsv-root *{box-sizing:border-box}
.rsv-root[data-theme="dark"]{background:#221F1C;color:#EDE9E4}
.rsv-stage{position:relative;flex:1 1 auto;min-height:0;overflow:hidden}
.rsv-canvas{display:block;width:100%;height:100%;cursor:cell;touch-action:none}
.rsv-footer{display:flex;align-items:center;justify-content:space-between;gap:8px;height:32px;padding:0 8px;border-top:1px solid #E8E4DE;background:#FBFAF8;flex:0 0 auto}
.rsv-root[data-theme="dark"] .rsv-footer{border-top-color:#3B362F;background:#262320}
.rsv-tabs{display:flex;align-items:stretch;gap:2px;overflow-x:auto;overflow-y:hidden;height:100%;flex:1 1 auto;scrollbar-width:none}
.rsv-tabs::-webkit-scrollbar{display:none}
.rsv-tab{position:relative;display:inline-flex;align-items:center;padding:0 12px;border:none;border-bottom:2px solid transparent;background:transparent;color:#565B62;font:500 12px/1 inherit;cursor:pointer;white-space:nowrap;border-radius:4px 4px 0 0;transition:background .12s,color .12s}
.rsv-tab:hover{background:#F4F1EC;color:#22252A}
.rsv-tab[data-active="true"]{background:#FFFFFF;color:#1D6AD0;border-bottom-color:#2E7DE0;font-weight:600}
.rsv-root[data-theme="dark"] .rsv-tab{color:#B3ACA3}
.rsv-root[data-theme="dark"] .rsv-tab:hover{background:#332E2A;color:#EDE9E4}
.rsv-root[data-theme="dark"] .rsv-tab[data-active="true"]{background:#2B2724;color:#6EB0F8;border-bottom-color:#4295F5}
.rsv-controls{display:flex;align-items:center;gap:4px;flex:0 0 auto}
.rsv-btn{display:inline-flex;align-items:center;justify-content:center;height:22px;min-width:24px;padding:0 6px;border:1px solid transparent;border-radius:4px;background:transparent;color:inherit;font:500 11px/1 inherit;cursor:pointer}
.rsv-btn:hover{background:#EDE9E2}
.rsv-root[data-theme="dark"] .rsv-btn:hover{background:#3B362F}
.rsv-find{position:absolute;top:8px;right:14px;z-index:20;display:none;align-items:center;gap:4px;padding:5px 7px;border:1px solid #D8D2C9;border-radius:6px;background:#FFFFFF;box-shadow:0 4px 14px rgba(0,0,0,.12)}
.rsv-root[data-theme="dark"] .rsv-find{border-color:#4A443C;background:#2B2724;box-shadow:0 4px 16px rgba(0,0,0,.4)}
.rsv-find[data-open="true"]{display:flex}
.rsv-find-input{width:170px;height:24px;padding:0 6px;border:1px solid #D8D2C9;border-radius:4px;background:transparent;color:inherit;font:400 12px/1 inherit;outline:none}
.rsv-find-input:focus{border-color:#4295F5}
.rsv-root[data-theme="dark"] .rsv-find-input{border-color:#4A443C}
.rsv-find-count{min-width:34px;text-align:center;color:#6B6F76;font-variant-numeric:tabular-nums}
.rsv-root[data-theme="dark"] .rsv-find-count{color:#A49E96}
.rsv-find-case[data-on="true"]{background:#EAF3FE;color:#1D6AD0;border-color:#4295F5}
.rsv-root[data-theme="dark"] .rsv-find-case[data-on="true"]{background:#303D4E;color:#6EB0F8;border-color:#4295F5}
.rsv-menu{position:absolute;z-index:30;display:none;min-width:144px;padding:4px;border:1px solid #D8D2C9;border-radius:6px;background:#FFFFFF;box-shadow:0 6px 20px rgba(0,0,0,.14)}
.rsv-root[data-theme="dark"] .rsv-menu{border-color:#4A443C;background:#2B2724;box-shadow:0 6px 20px rgba(0,0,0,.45)}
.rsv-menu[data-open="true"]{display:block}
.rsv-menu-item{display:flex;align-items:center;justify-content:space-between;width:100%;padding:6px 10px;border:none;border-radius:4px;background:transparent;color:inherit;font:400 12px/1.2 inherit;cursor:pointer;text-align:left}
.rsv-menu-item:hover{background:#F4F1EC}
.rsv-root[data-theme="dark"] .rsv-menu-item:hover{background:#3B362F}
.rsv-menu-kbd{font-size:11px;color:#6B6F76}
.rsv-root[data-theme="dark"] .rsv-menu-kbd{color:#A49E96}
.rsv-overlay{position:absolute;inset:0;z-index:15;display:none;align-items:center;justify-content:center;padding:24px;background:rgba(250,248,245,.92);text-align:center}
.rsv-root[data-theme="dark"] .rsv-overlay{background:rgba(34,31,28,.92)}
.rsv-overlay[data-open="true"]{display:flex}
.rsv-card{max-width:420px;padding:16px 20px;border:1px solid #D8D2C9;border-radius:8px;background:#FFFFFF;box-shadow:0 2px 10px rgba(0,0,0,.06)}
.rsv-root[data-theme="dark"] .rsv-card{border-color:#4A443C;background:#2B2724}
.rsv-card[data-kind="error"]{border-color:#BE3B3B;background:#FAE8E8;color:#7F1D1D}
.rsv-root[data-theme="dark"] .rsv-card[data-kind="error"]{border-color:#E5766B;background:#3A2626;color:#FCA5A5}
.rsv-toast{position:absolute;bottom:42px;left:50%;transform:translateX(-50%);z-index:25;display:none;padding:6px 12px;border-radius:6px;background:#22252A;color:#FFFFFF;font-size:12px;box-shadow:0 4px 12px rgba(0,0,0,.2)}
.rsv-toast[data-kind="error"]{background:#BE3B3B}
.rsv-toast[data-open="true"]{display:block}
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

function resolveContainer(container: string | HTMLElement): HTMLElement {
  if (typeof container === 'string') {
    const el = document.querySelector<HTMLElement>(container);
    if (!el) {
      throw new Error(`RSpreadsheetViewer: container "${container}" not found.`);
    }
    return el;
  }
  if (!container || typeof container.appendChild !== 'function') {
    throw new Error('RSpreadsheetViewer: invalid container element.');
  }
  return container;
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
  rowCount: 100,
  colCount: 26,
  defaultRowHeightPx: 24,
  defaultColWidthPx: 100,
  rowHeaderWidthPx: 44,
  colHeaderHeightPx: 28,
  frozenRows: 0,
  frozenCols: 0,
  frozenWidthPx: 0,
  frozenHeightPx: 0,
  totalWidth: 2600,
  totalHeight: 2400,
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
  const host = resolveContainer(container);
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
      } catch {
        // Isolate user listener errors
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
  menuCopyKbd.textContent = 'Ctrl+C';
  menuCopyBtn.append(menuCopyLabel, menuCopyKbd);

  const menuFindBtn = doc.createElement('button');
  menuFindBtn.type = 'button';
  menuFindBtn.className = 'rsv-menu-item';
  const menuFindLabel = doc.createElement('span');
  const menuFindKbd = doc.createElement('span');
  menuFindKbd.className = 'rsv-menu-kbd';
  menuFindKbd.textContent = 'Ctrl+F';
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
  let dragScrollAxis: 'x' | 'y' | null = null;
  let dragScrollStartPos = 0;
  let dragScrollStartVal = 0;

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
    menuFindLabel.textContent = s.find;
    findToggleBtn.textContent = s.find;
    findToggleBtn.title = `${s.find} (Ctrl+F)`;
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

  function clampScroll(): void {
    const { width, height } = getStageRect();
    const logicalW = width / zoom;
    const logicalH = height / zoom;
    const viewW = Math.max(1, logicalW - metrics.rowHeaderWidthPx - metrics.frozenWidthPx);
    const viewH = Math.max(1, logicalH - metrics.colHeaderHeightPx - metrics.frozenHeightPx);
    const maxX = Math.max(0, metrics.totalWidth - metrics.frozenWidthPx - viewW);
    const maxY = Math.max(0, metrics.totalHeight - metrics.frozenHeightPx - viewH);
    scrollX = Math.max(0, Math.min(maxX, scrollX));
    scrollY = Math.max(0, Math.min(maxY, scrollY));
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
        theme === 'dark' ? 0xffede9e4 : 0xff22252a,
        theme === 'dark' ? 0xff3b362f : 0xffefece7,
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
    const dpr = Math.max(1, window.devicePixelRatio || 1);
    const backingW = Math.max(1, Math.round(width * dpr));
    const backingH = Math.max(1, Math.round(height * dpr));
    if (canvas.width !== backingW || canvas.height !== backingH) {
      canvas.width = backingW;
      canvas.height = backingH;
    }

    clampScroll();
    const logicalW = width / zoom;
    const logicalH = height / zoom;
    const effScale = dpr * zoom;

    try {
      // Prefetch axis layout BEFORE taking zero-copy linear memory view so memory.grow() cannot detach it!
      const axisLayout = engine.visible_axis_layout(activeSheet, scrollX, scrollY, logicalW, logicalH);
      const byteLen = engine.render_viewport(activeSheet, scrollX, scrollY, width, height, dpr, zoom);
      const ptr = engine.render_buffer_ptr();
      const viewBytes = new Uint8Array(binding.memory.buffer, ptr, byteLen);
      const frame = new Rsf1LiteView(viewBytes);
      const strings = getViewerStrings(locale);

      paintViewerFrame({
        ctx,
        canvasW: backingW,
        canvasH: backingH,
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
        drawings: sheetDrawings,
        drawingLayer,
        chartFallbackLabel: strings.chartLabel,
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
      // Criterion #12: Hidden sheets MUST stay hidden!
      if (sh.hidden) continue;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rsv-tab';
      btn.textContent = sh.name;
      btn.dataset['active'] = String(sh.index === activeSheet);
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
    const { width, height } = getStageRect();
    const logicalW = width / zoom;
    const logicalH = height / zoom;
    const viewW = Math.max(1, logicalW - metrics.rowHeaderWidthPx - metrics.frozenWidthPx);
    const viewH = Math.max(1, logicalH - metrics.colHeaderHeightPx - metrics.frozenHeightPx);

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
    showToast(strings.errors.COPY_FAILED, true);
    emit('error', { code: 'COPY_FAILED', message: strings.errors.COPY_FAILED, cause: res.error });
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

  /* ============================================================================
   * DOM Event Wiring (Selection, Scroll, Zoom, Context Menu, Ctrl+C, Ctrl+F)
   * ============================================================================ */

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

  function pointerToLogical(ev: MouseEvent | PointerEvent): { x: number; y: number } {
    const rect = canvas.getBoundingClientRect();
    return {
      x: (ev.clientX - rect.left) / zoom,
      y: (ev.clientY - rect.top) / zoom,
    };
  }

  listen(canvas, 'pointerdown', (rawEv) => {
    const ev = rawEv as PointerEvent;
    closeMenu();
    root.focus({ preventScroll: true });
    if (!engine) return;
    const pt = pointerToLogical(ev);
    const { width, height } = getStageRect();
    const logicalW = width / zoom;
    const logicalH = height / zoom;

    // Check floating scrollbar thumb drag
    if (ev.button === 0 && pt.x >= logicalW - 12 && pt.y >= metrics.colHeaderHeightPx) {
      dragScrollAxis = 'y';
      dragScrollStartPos = ev.clientY;
      dragScrollStartVal = scrollY;
      canvas.setPointerCapture?.(ev.pointerId);
      return;
    }
    if (ev.button === 0 && pt.y >= logicalH - 12 && pt.x >= metrics.rowHeaderWidthPx) {
      dragScrollAxis = 'x';
      dragScrollStartPos = ev.clientX;
      dragScrollStartVal = scrollX;
      canvas.setPointerCapture?.(ev.pointerId);
      return;
    }

    const hit = engine.hit_test(activeSheet, pt.x, pt.y, scrollX, scrollY, logicalW, logicalH);
    const kind = hit[0] ?? -1;
    const r = hit[1] ?? -1;
    const c = hit[2] ?? -1;

    if (kind === 0 && r >= 0 && c >= 0) {
      // Right-click inside existing selection keeps selection intact for Copy!
      if (
        ev.button === 2 &&
        selection &&
        r >= selection.r1 &&
        r <= selection.r2 &&
        c >= selection.c1 &&
        c <= selection.c2
      ) {
        return;
      }
      if (ev.shiftKey && anchorCell) {
        extendSelectionTo(r, c);
      } else {
        selectSingleCell(r, c);
      }
      if (ev.button === 0) {
        dragging = true;
        canvas.setPointerCapture?.(ev.pointerId);
      }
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
  });

  listen(canvas, 'pointermove', (rawEv) => {
    const ev = rawEv as PointerEvent;
    if (!engine) return;
    if (dragScrollAxis) {
      const { width, height } = getStageRect();
      const logicalW = width / zoom;
      const logicalH = height / zoom;
      if (dragScrollAxis === 'y') {
        const viewH = Math.max(1, logicalH - metrics.colHeaderHeightPx - metrics.frozenHeightPx);
        const scrollH = Math.max(1, metrics.totalHeight - metrics.frozenHeightPx);
        const trackH = Math.max(1, logicalH - metrics.colHeaderHeightPx - 14);
        const dy = (ev.clientY - dragScrollStartPos) / zoom;
        scrollY = dragScrollStartVal + (dy / trackH) * Math.max(1, scrollH - viewH);
      } else {
        const viewW = Math.max(1, logicalW - metrics.rowHeaderWidthPx - metrics.frozenWidthPx);
        const scrollW = Math.max(1, metrics.totalWidth - metrics.frozenWidthPx);
        const trackW = Math.max(1, logicalW - metrics.rowHeaderWidthPx - 14);
        const dx = (ev.clientX - dragScrollStartPos) / zoom;
        scrollX = dragScrollStartVal + (dx / trackW) * Math.max(1, scrollW - viewW);
      }
      clampScroll();
      scheduleRender();
      return;
    }
    if (!dragging) return;
    const pt = pointerToLogical(ev);
    const { width, height } = getStageRect();
    const hit = engine.hit_test(activeSheet, pt.x, pt.y, scrollX, scrollY, width / zoom, height / zoom);
    if (hit[0] === 0 && hit[1]! >= 0 && hit[2]! >= 0) {
      extendSelectionTo(hit[1]!, hit[2]!);
    }
  });

  const endDrag = (): void => {
    dragging = false;
    dragScrollAxis = null;
  };
  listen(canvas, 'pointerup', endDrag);
  listen(canvas, 'pointercancel', endDrag);

  listen(
    canvas,
    'wheel',
    (rawEv) => {
      const ev = rawEv as WheelEvent;
      ev.preventDefault();
      if (ev.ctrlKey || ev.metaKey) {
        setZoom(zoom + (ev.deltaY < 0 ? 0.1 : -0.1));
        return;
      }
      const dx = ev.shiftKey && ev.deltaX === 0 ? ev.deltaY : ev.deltaX;
      const dy = ev.shiftKey && ev.deltaX === 0 ? 0 : ev.deltaY;
      scrollX += dx / zoom;
      scrollY += dy / zoom;
      clampScroll();
      scheduleRender();
    },
    { passive: false },
  );

  listen(canvas, 'contextmenu', (rawEv) => {
    const ev = rawEv as MouseEvent;
    ev.preventDefault();
    const rect = stage.getBoundingClientRect();
    const x = Math.min(Math.max(4, ev.clientX - rect.left), Math.max(4, rect.width - 156));
    const y = Math.min(Math.max(4, ev.clientY - rect.top), Math.max(4, rect.height - 76));
    menu.style.left = `${x}px`;
    menu.style.top = `${y}px`;
    menu.dataset['open'] = 'true';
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
      try {
        engine?.free();
      } catch {
        // ignore trap on free
      }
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
