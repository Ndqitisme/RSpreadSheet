/**
 * RSpreadsheet.WinForms WebView2 Host Bridge
 *
 * Connects `<r-spreadsheet>` (`@rspreadsheet/core`) to C# WinForms over
 * `window.chrome.webview` JSON-RPC + zero-copy `CoreWebView2SharedBuffer`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  WasmBackendAdapter,
  defineSpreadsheetElement,
  formatCellAddress,
  formatRangeAddress,
} from '@rspreadsheet/core';
import { LanCollabClient } from '@rspreadsheet/collab';

const DEFAULT_MAX_TRANSFER_BYTES = 64 * 1024 * 1024;
const webview = window.chrome?.webview ?? null;

function postToHost(message) {
  if (!webview) {
    return;
  }
  webview.postMessage(message);
}

function postEvent(eventName, payload) {
  postToHost({
    type: 'event',
    event: eventName,
    payload,
  });
}

function postResponseOk(requestId, result) {
  postToHost({
    type: 'response',
    requestId,
    ok: true,
    result: result ?? null,
  });
}

function postResponseError(requestId, err, source = 'bridge') {
  const code =
    err && typeof err === 'object' && 'code' in err && err.code !== undefined
      ? String(err.code)
      : 'BRIDGE_ERROR';
  const message =
    err instanceof Error && err.message
      ? err.message
      : typeof err === 'string' && err.length > 0
        ? err
        : String(err ?? 'Unknown host bridge error');
  const retryable = Boolean(err && typeof err === 'object' && 'retryable' in err && err.retryable);
  postToHost({
    type: 'response',
    requestId,
    ok: false,
    error: {
      code,
      message,
      source,
      retryable,
    },
  });
}

function uint8ToBase64(bytes) {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(bytes.length, i + chunkSize));
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

function estimateBase64DecodedBytes(base64) {
  if (!base64) {
    return 0;
  }
  const len = base64.length;
  let padding = 0;
  if (len >= 2 && base64.charCodeAt(len - 1) === 61) padding += 1;
  if (len >= 2 && base64.charCodeAt(len - 2) === 61) padding += 1;
  return Math.max(0, Math.floor((len * 3) / 4) - padding);
}

function base64ToUint8(base64) {
  if (!base64) {
    return new Uint8Array(0);
  }
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

function serializeSheets(backend) {
  return backend.listSheets().map((s) => ({
    id: s.id,
    index: s.index,
    name: s.name,
    tabColor: s.tabColor ?? null,
  }));
}

function serializeSnapshot(snap) {
  return {
    row: snap.row,
    col: snap.col,
    rawInput: snap.rawInput ?? '',
    editText: snap.editText ?? '',
    displayText: snap.displayText ?? '',
    formula: snap.formula ?? null,
    valueKind: snap.valueKind ?? 'empty',
    rawValue: snap.rawValue ?? null,
    comment: snap.comment ?? null,
    style: snap.style ?? null,
  };
}

function resolveAddressLabel(activeCell, primaryRange) {
  if (primaryRange) {
    return formatRangeAddress(primaryRange);
  }
  if (activeCell) {
    return formatCellAddress(activeCell.row, activeCell.col);
  }
  return '';
}

/**
 * Probes for optional Wave 4 `@rspreadsheet/wasm` (and lazy `@rspreadsheet/wasm-xls`)
 * assets without requiring any C# code changes when dropped into `wwwroot/assets/wasm/`.
 */
async function tryCreateOptionalWasmBackend(localeId) {
  try {
    const probe = await fetch('/assets/wasm/index.js', { method: 'HEAD' });
    if (!probe.ok) {
      return null;
    }

    const wasmMod = await import('@rspreadsheet/wasm');
    const initOut = typeof wasmMod.default === 'function' ? await wasmMod.default() : null;
    const memory = wasmMod?.memory ?? initOut?.memory ?? null;
    if (!wasmMod?.WorkbookEngine || !memory) {
      return null;
    }

    const xlsLazyLoader = async (ole2Bytes) => {
      const xlsProbe = await fetch('/assets/wasm-xls/index.js', { method: 'HEAD' });
      if (!xlsProbe.ok) {
        throw Object.assign(
          new Error('Legacy .xls WASM module (@rspreadsheet/wasm-xls) is not bundled.'),
          { code: 'XLS_LOADER_UNAVAILABLE' },
        );
      }
      const xlsMod = await import('@rspreadsheet/wasm-xls');
      if (typeof xlsMod.default === 'function') {
        await xlsMod.default();
      }
      if (typeof xlsMod.convertXlsToXlsx === 'function') {
        const bytes = await xlsMod.convertXlsToXlsx(ole2Bytes);
        return { kind: 'xlsx-bytes', bytes };
      }
      if (typeof xlsMod.decodeXlsSheetsTsv === 'function') {
        const sheets = await xlsMod.decodeXlsSheetsTsv(ole2Bytes);
        return { kind: 'sheets-tsv', sheets };
      }
      throw Object.assign(
        new Error('Incompatible @rspreadsheet/wasm-xls module exports (expected convertXlsToXlsx or decodeXlsSheetsTsv).'),
        { code: 'XLS_CONVERT_FAILED' },
      );
    };

    const adapter = new WasmBackendAdapter({
      localeId,
      wasmModule: {
        WorkbookEngine: wasmMod.WorkbookEngine,
        memory,
      },
      xlsLazyLoader,
    });
    await adapter.init();
    return adapter;
  } catch {
    return null;
  }
}

/**
 * Injects a dedicated `<style>` inside `<r-spreadsheet>`'s open Shadow DOM to control
 * chrome section visibility (`ShowToolbar`, `ShowFormulaBar`, `ShowSheetTabs`, `ShowStatusBar`)
 * without mutating core component internals.
 */
function ensureChromeVisibilityStyle(el) {
  const shadow = el.shadowRoot;
  if (!shadow) return null;
  let styleEl = shadow.getElementById('rs-winforms-visibility');
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = 'rs-winforms-visibility';
    shadow.appendChild(styleEl);
  }
  return styleEl;
}

function applyChromeVisibility(el, cfg) {
  const styleEl = ensureChromeVisibilityStyle(el);
  if (!styleEl) return;

  const rules = [];
  if (cfg.showToolbar === false) {
    rules.push('.rs-toolbar { display: none !important; }');
  }
  if (cfg.showFormulaBar === false) {
    rules.push('.rs-formula-bar { display: none !important; }');
  }
  if (cfg.showSheetTabs === false) {
    rules.push('.rs-tabs-strip { display: none !important; }');
  }
  if (cfg.showStatusBar === false) {
    rules.push('.rs-status-right { display: none !important; }');
  }
  if (cfg.showSheetTabs === false && cfg.showStatusBar === false) {
    rules.push('.rs-footer { display: none !important; }');
  }
  styleEl.textContent = rules.join('\n');

  window.dispatchEvent(new Event('resize'));
}

function installBackendObserver(el, nativeSeqByKind, isBridgeReady) {
  const raw = el.backend;
  if (!raw) return;

  let deleteDepth = 0;

  const emitSheetIfNotNative = (kind, seqBefore) => {
    if (!isBridgeReady()) return;
    const seqAfter = nativeSeqByKind[kind] ?? 0;
    if (seqAfter === seqBefore) {
      postEvent('rs-sheet-change', {
        kind,
        activeSheetIndex: raw.getActiveSheetIndex(),
        sheets: serializeSheets(raw),
      });
    }
  };

  const proxy = new Proxy(raw, {
    get(target, prop) {
      const value = Reflect.get(target, prop, target);
      if (typeof value !== 'function') {
        return value;
      }

      switch (prop) {
        case 'setCellInput':
          return (sheet, row, col, input, nowMs) => {
            target.setCellInput(sheet, row, col, input, nowMs);
            if (!isBridgeReady()) return;
            const snap = target.getCellSnapshot(sheet, row, col);
            postEvent('rs-cell-change', {
              kind: 'cell-input',
              sheetIndex: sheet,
              row,
              col,
              input,
              snapshot: serializeSnapshot(snap),
            });
          };

        case 'applyBatchTsv':
          return (sheet, startRow, startCol, tsv, nowMs) => {
            target.applyBatchTsv(sheet, startRow, startCol, tsv, nowMs);
            if (!isBridgeReady()) return;
            postEvent('rs-cell-change', {
              kind: 'batch-tsv',
              sheetIndex: sheet,
              row: startRow,
              col: startCol,
              input: tsv,
            });
          };

        case 'clearRangeContents':
          return (sheet, range, nowMs) => {
            target.clearRangeContents(sheet, range, nowMs);
            if (!isBridgeReady()) return;
            postEvent('rs-cell-change', {
              kind: 'clear',
              sheetIndex: sheet,
              range,
            });
          };

        case 'setRangeStyle':
          return (sheet, range, patch, nowMs) => {
            target.setRangeStyle(sheet, range, patch, nowMs);
            if (!isBridgeReady()) return;
            postEvent('rs-cell-change', {
              kind: 'style',
              sheetIndex: sheet,
              range,
            });
          };

        case 'applyParsedClipboard':
          return (sheet, startRow, startCol, parsed, nowMs) => {
            const pastedRange = target.applyParsedClipboard(sheet, startRow, startCol, parsed, nowMs);
            if (isBridgeReady()) {
              postEvent('rs-cell-change', {
                kind: 'paste',
                sheetIndex: sheet,
                row: startRow,
                col: startCol,
                range: pastedRange,
              });
            }
            return pastedRange;
          };

        case 'replaceMatches':
          return (sheet, query, replacement, all, cellTarget, matchCase) => {
            const count = target.replaceMatches(sheet, query, replacement, all, cellTarget, matchCase);
            if (count > 0 && isBridgeReady()) {
              postEvent('rs-cell-change', {
                kind: 'replace',
                sheetIndex: sheet,
                row: cellTarget?.row ?? null,
                col: cellTarget?.col ?? null,
              });
            }
            return count;
          };

        case 'undo':
          return (nowMs) => {
            const changed = target.undo(nowMs);
            if (changed && isBridgeReady()) {
              postEvent('rs-cell-change', {
                kind: 'undo',
                sheetIndex: target.getActiveSheetIndex(),
              });
            }
            return changed;
          };

        case 'redo':
          return (nowMs) => {
            const changed = target.redo(nowMs);
            if (changed && isBridgeReady()) {
              postEvent('rs-cell-change', {
                kind: 'redo',
                sheetIndex: target.getActiveSheetIndex(),
              });
            }
            return changed;
          };

        case 'collabImportDelta':
          return (delta, nowMs) => {
            const applied = target.collabImportDelta(delta, nowMs);
            if (applied > 0 && isBridgeReady()) {
              postEvent('rs-cell-change', {
                kind: 'remote-delta',
                sheetIndex: target.getActiveSheetIndex(),
              });
            }
            return applied;
          };

        case 'loadBytes':
          return async (bytes, recalculate) => {
            const seqBefore = nativeSeqByKind.load ?? 0;
            await target.loadBytes(bytes, recalculate);
            emitSheetIfNotNative('load', seqBefore);
            if (isBridgeReady()) {
              postEvent('rs-cell-change', {
                kind: 'load',
                sheetIndex: target.getActiveSheetIndex(),
              });
            }
          };

        case 'setSelectionState':
          return (state) => {
            target.setSelectionState(state);
            if (!isBridgeReady()) return;
            const sheetIndex = target.getActiveSheetIndex();
            const sheets = target.listSheets();
            const sheetName = sheets[sheetIndex]?.name ?? '';
            postEvent('rs-selection-change', {
              activeCell: state.activeCell ? { row: state.activeCell.row, col: state.activeCell.col } : null,
              primaryRange: state.primaryRange ? { ...state.primaryRange } : null,
              extraRanges: Array.isArray(state.extraRanges)
                ? state.extraRanges.map((r) => ({ ...r }))
                : [],
              addressLabel: resolveAddressLabel(state.activeCell, state.primaryRange),
              sheetIndex,
              sheetName,
            });
          };

        case 'setActiveSheetIndex':
          return (index) => {
            const prev = target.getActiveSheetIndex();
            const seqBefore = nativeSeqByKind.switch ?? 0;
            target.setActiveSheetIndex(index);
            if (target.getActiveSheetIndex() !== prev) {
              emitSheetIfNotNative('switch', seqBefore);
            }
          };

        case 'addSheet':
          return (name) => {
            const seqBefore = nativeSeqByKind.add ?? 0;
            const idx = target.addSheet(name);
            emitSheetIfNotNative('add', seqBefore);
            return idx;
          };

        case 'renameSheet':
          return (sheet, newName) => {
            const prevName = target.listSheets()[sheet]?.name;
            const seqBefore = nativeSeqByKind.rename ?? 0;
            target.renameSheet(sheet, newName);
            const nextName = target.listSheets()[sheet]?.name;
            if (nextName !== prevName) {
              emitSheetIfNotNative('rename', seqBefore);
            }
          };

        case 'deleteSheet':
          return (sheet) => {
            const seqBefore = nativeSeqByKind.delete ?? 0;
            deleteDepth += 1;
            let deleted = false;
            try {
              deleted = target.deleteSheet(sheet);
            } finally {
              deleteDepth -= 1;
            }
            if (deleted && deleteDepth === 0) {
              emitSheetIfNotNative('delete', seqBefore);
            }
            return deleted;
          };

        default:
          return value.bind(target);
      }
    },
  });

  el.backend = proxy;
}

async function bootstrap() {
  defineSpreadsheetElement('r-spreadsheet');

  const el = document.getElementById('rs-host');
  const printHost = document.getElementById('rs-print-host');
  if (!el || !printHost) {
    throw new Error('Host DOM elements (#rs-host / #rs-print-host) are missing.');
  }

  let bridgeReady = false;
  let maxTransferBytes = DEFAULT_MAX_TRANSFER_BYTES;

  // Optional Wave 4 WASM drop-in detection
  let hasWasm = false;
  const wasmBackend = await tryCreateOptionalWasmBackend(el.getAttribute('locale') || 'vi-VN');
  if (wasmBackend) {
    el.backend = wasmBackend;
    hasWasm = true;
  }

  const nativeSeqByKind = Object.create(null);

  // Forward native <r-spreadsheet> CustomEvents (suppress grid/selection chatter before `ready`)
  el.addEventListener('rs-cell-change', (ev) => {
    if (bridgeReady && ev.detail) {
      postEvent('rs-cell-change', ev.detail);
    }
  });

  el.addEventListener('rs-selection-change', (ev) => {
    if (bridgeReady && ev.detail) {
      postEvent('rs-selection-change', ev.detail);
    }
  });

  el.addEventListener('rs-sheet-change', (ev) => {
    if (ev.detail) {
      const k = ev.detail.kind || 'switch';
      nativeSeqByKind[k] = (nativeSeqByKind[k] ?? 0) + 1;
      if (bridgeReady) {
        postEvent('rs-sheet-change', {
          kind: ev.detail.kind,
          activeSheetIndex: ev.detail.activeSheetIndex,
          sheets: Array.isArray(ev.detail.sheets) ? ev.detail.sheets : serializeSheets(el.backend),
        });
      }
    }
  });

  el.addEventListener('rs-error', (ev) => {
    const d = ev.detail || {};
    postEvent('rs-error', {
      source: d.source || 'element',
      code: d.code !== undefined ? String(d.code) : null,
      message: d.message || 'Spreadsheet error',
      retryable: Boolean(d.retryable),
    });
  });

  installBackendObserver(el, nativeSeqByKind, () => bridgeReady);

  let activeCollabSession = null;
  let detachCollabFromElement = null;
  let unsubCollabCallbacks = null;
  let collabGeneration = 0;
  let abortPendingCollabConnect = null;

  let currentVisibility = {
    showToolbar: true,
    showFormulaBar: true,
    showSheetTabs: true,
    showStatusBar: true,
  };

  let hasSavedThemeBeforePrint = false;
  let savedThemeAttrBeforePrint = null;

  function assertWithinTransferLimit(byteLength, operation) {
    if (typeof byteLength !== 'number' || !Number.isFinite(byteLength) || byteLength < 0 || byteLength > maxTransferBytes) {
      throw Object.assign(
        new Error(`${operation} payload size (${byteLength} bytes) exceeds maxTransferBytes (${maxTransferBytes} bytes).`),
        { code: 'BUFFER_LIMIT_EXCEEDED', retryable: false },
      );
    }
  }

  function resolveEffectiveThemeMode() {
    const controllerTheme = el.controller?.effectiveThemeMode;
    if (controllerTheme === 'dark' || controllerTheme === 'light') {
      return controllerTheme;
    }
    const attr = el.getAttribute('theme');
    if (attr === 'dark') return 'dark';
    if (attr === 'auto') {
      return window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
    }
    return 'light';
  }

  function syncDocumentThemeFromElement() {
    const effective = resolveEffectiveThemeMode();
    if (document.documentElement.classList.contains('rs-print-mode')) {
      if (hasSavedThemeBeforePrint) {
        savedThemeAttrBeforePrint = effective;
      }
      return;
    }
    document.documentElement.setAttribute('data-rs-theme', effective);
  }

  const darkMediaQuery = window.matchMedia?.('(prefers-color-scheme: dark)') ?? null;
  if (darkMediaQuery) {
    const onSchemeChange = () => {
      if (el.getAttribute('theme') === 'auto') {
        syncDocumentThemeFromElement();
      }
    };
    if (typeof darkMediaQuery.addEventListener === 'function') {
      darkMediaQuery.addEventListener('change', onSchemeChange);
    } else if (typeof darkMediaQuery.addListener === 'function') {
      darkMediaQuery.addListener(onSchemeChange);
    }
  }

  async function cleanupCollabSession(client, unsub, detach, emitDisconnected) {
    const isCurrent = client && activeCollabSession === client;
    if (isCurrent) {
      activeCollabSession = null;
      unsubCollabCallbacks = null;
      detachCollabFromElement = null;
    }

    if (unsub) {
      try {
        unsub();
      } catch {
        // Best-effort unsubscribe
      }
    }

    // Only detach from <r-spreadsheet> if this session was still the active one
    if (isCurrent && detach) {
      try {
        detach();
      } catch {
        // Best-effort detach
      }
    }

    if (client) {
      try {
        await client.disconnect();
      } catch {
        // Ignore transport error during teardown
      } finally {
        if (typeof client.dispose === 'function') {
          try {
            await client.dispose();
          } catch {
            // Ignore disposal error during teardown
          }
        }
      }
    }

    if (emitDisconnected) {
      postEvent('rs-collab-state-change', {
        state: 'disconnected',
        peerCount: 0,
        errorMessage: null,
      });
    }
  }

  async function disconnectCollabInternal(emitDisconnected = true) {
    const client = activeCollabSession;
    const unsub = unsubCollabCallbacks;
    const detach = detachCollabFromElement;
    activeCollabSession = null;
    unsubCollabCallbacks = null;
    detachCollabFromElement = null;

    if (unsub) {
      try {
        unsub();
      } catch {
        // Best-effort unsubscribe
      }
    }
    if (detach) {
      try {
        detach();
      } catch {
        // Best-effort detach
      }
    }
    if (client) {
      try {
        await client.disconnect();
      } catch {
        // Ignore transport error during teardown
      } finally {
        if (typeof client.dispose === 'function') {
          try {
            await client.dispose();
          } catch {
            // Ignore disposal error during teardown
          }
        }
      }
    }

    if (emitDisconnected) {
      postEvent('rs-collab-state-change', {
        state: 'disconnected',
        peerCount: 0,
        errorMessage: null,
      });
    }
  }

  function applyConfig(params) {
    if (!params || typeof params !== 'object') return;

    if (typeof params.maxTransferBytes === 'number' && Number.isFinite(params.maxTransferBytes) && params.maxTransferBytes > 0) {
      maxTransferBytes = Math.floor(params.maxTransferBytes);
    }
    if (typeof params.theme === 'string') {
      el.setAttribute('theme', params.theme);
      syncDocumentThemeFromElement();
    }
    if (typeof params.culture === 'string' && params.culture.trim().length > 0) {
      el.setAttribute('locale', params.culture.trim());
    }
    if (typeof params.displayMode === 'string') {
      el.setAttribute('mode', params.displayMode);
    }
    if (typeof params.readOnly === 'boolean') {
      if (params.readOnly) {
        el.setAttribute('readonly', '');
      } else {
        el.removeAttribute('readonly');
      }
    }
    if (typeof params.compactToolbar === 'boolean') {
      if (params.compactToolbar) {
        el.setAttribute('compact-toolbar', '');
      } else {
        el.removeAttribute('compact-toolbar');
      }
    }

    currentVisibility = {
      showToolbar: params.showToolbar ?? currentVisibility.showToolbar,
      showFormulaBar: params.showFormulaBar ?? currentVisibility.showFormulaBar,
      showSheetTabs: params.showSheetTabs ?? currentVisibility.showSheetTabs,
      showStatusBar: params.showStatusBar ?? currentVisibility.showStatusBar,
    };
    applyChromeVisibility(el, currentVisibility);

    if (typeof params.activeSheetIndex === 'number' && Number.isInteger(params.activeSheetIndex)) {
      const sheets = el.backend.listSheets();
      if (params.activeSheetIndex >= 0 && params.activeSheetIndex < sheets.length) {
        el.backend.setActiveSheetIndex(params.activeSheetIndex);
      }
    }
  }

  function buildPrintSetupOverride(params) {
    if (!params || typeof params !== 'object') return undefined;
    const override = {
      paperSize: params.paperSize || 'A4',
      orientation: params.orientation || 'portrait',
      fitMode: params.fitMode || 'actual',
      scalePercent: typeof params.scalePercent === 'number' ? params.scalePercent : 100,
      marginsMm: {
        top: params.marginTopMm ?? 12.7,
        right: params.marginRightMm ?? 12.7,
        bottom: params.marginBottomMm ?? 12.7,
        left: params.marginLeftMm ?? 12.7,
        header: params.marginHeaderMm ?? 8.0,
        footer: params.marginFooterMm ?? 8.0,
      },
      repeatHeaderRows: params.repeatHeaderRows ?? 0,
      repeatHeaderCols: params.repeatHeaderCols ?? 0,
      showGridlines: params.showGridlines ?? true,
      showHeadings: params.showHeadings ?? false,
    };
    if (params.headerTemplate !== null && params.headerTemplate !== undefined) {
      override.headerTemplate = params.headerTemplate;
    }
    if (params.footerTemplate !== null && params.footerTemplate !== undefined) {
      override.footerTemplate = params.footerTemplate;
    }
    return override;
  }

  function syncUiAfterProgrammaticMutation(broadcastCollab = false) {
    if (typeof el.syncDomChrome === 'function') {
      el.syncDomChrome();
    }
    if (typeof el.renderer?.invalidate === 'function') {
      el.renderer.invalidate();
    } else if (typeof el.renderer?.renderNow === 'function') {
      el.renderer.renderNow();
    }
    if (broadcastCollab) {
      void el.controller?.broadcastLocalChanges?.();
    }
  }

  function preparePrintDocument(params) {
    const setupOverride = buildPrintSetupOverride(params);
    const title = params?.workbookTitle || el.getAttribute('title') || 'RSpreadsheet';
    const html = el.controller.generatePrintHtml(title, setupOverride);

    // Extract styles & body from generated vector print HTML (always Light Paper #FFFFFF / #22252A)
    const parser = new DOMParser();
    const doc = parser.parseFromString(html, 'text/html');

    printHost.innerHTML = '';
    for (const styleNode of doc.querySelectorAll('style')) {
      const cloned = document.createElement('style');
      cloned.textContent = styleNode.textContent;
      printHost.appendChild(cloned);
    }
    const contentWrap = document.createElement('div');
    contentWrap.className = 'rs-print-content-wrap';
    contentWrap.innerHTML = doc.body ? doc.body.innerHTML : html;
    printHost.appendChild(contentWrap);

    const forceLight = params?.forceLightTheme !== false;
    if (forceLight) {
      document.documentElement.setAttribute('data-rs-print-light', 'true');
    } else {
      document.documentElement.removeAttribute('data-rs-print-light');
    }

    const hideAppShellOnScreen = params?.hideAppShellOnScreen !== false;
    if (hideAppShellOnScreen) {
      // Snapshot theme ONLY once before entering rs-print-mode so repeated calls never clobber Dark Mode
      if (!document.documentElement.classList.contains('rs-print-mode') && !hasSavedThemeBeforePrint) {
        savedThemeAttrBeforePrint = document.documentElement.getAttribute('data-rs-theme');
        hasSavedThemeBeforePrint = true;
      }
      if (forceLight) {
        document.documentElement.setAttribute('data-rs-theme', 'light');
      }
      document.documentElement.classList.add('rs-print-mode');
    }

    if (params?.autoCleanupAfterPrint) {
      window.addEventListener('afterprint', () => {
        cleanupPrintDocument();
      }, { once: true });
    }
    return { ready: true };
  }

  function cleanupPrintDocument() {
    document.documentElement.classList.remove('rs-print-mode');
    document.documentElement.removeAttribute('data-rs-print-light');
    if (hasSavedThemeBeforePrint) {
      if (savedThemeAttrBeforePrint === null) {
        document.documentElement.removeAttribute('data-rs-theme');
      } else {
        document.documentElement.setAttribute('data-rs-theme', savedThemeAttrBeforePrint);
      }
      savedThemeAttrBeforePrint = null;
      hasSavedThemeBeforePrint = false;
    }
    printHost.innerHTML = '';
    return { cleaned: true };
  }

  async function handleRpcRequest(msg) {
    const { requestId, method, params } = msg;
    try {
      switch (method) {
        case 'applyConfig': {
          applyConfig(params);
          postResponseOk(requestId, {
            activeSheetIndex: el.backend.getActiveSheetIndex(),
            sheets: serializeSheets(el.backend),
          });
          return;
        }

        case 'loadBytesBase64': {
          const rawBase64 = typeof params?.base64 === 'string' ? params.base64 : '';
          assertWithinTransferLimit(estimateBase64DecodedBytes(rawBase64), 'loadBytesBase64');
          const bytes = base64ToUint8(rawBase64);
          assertWithinTransferLimit(bytes.byteLength, 'loadBytesBase64');
          await el.loadBytes(bytes, Boolean(params?.recalculate));
          postResponseOk(requestId, {
            activeSheetIndex: el.backend.getActiveSheetIndex(),
            sheets: serializeSheets(el.backend),
          });
          return;
        }

        case 'exportXlsx': {
          const bytes = await el.saveXlsx();
          assertWithinTransferLimit(bytes.byteLength, 'exportXlsx');
          postResponseOk(requestId, {
            base64: uint8ToBase64(bytes),
            byteLength: bytes.byteLength,
          });
          return;
        }

        case 'exportCsv': {
          const sheetIdx =
            typeof params?.sheetIndex === 'number'
              ? params.sheetIndex
              : el.backend.getActiveSheetIndex();
          const delimiter = typeof params?.delimiter === 'number' ? params.delimiter : 0x2c;
          const utf8Bom = params?.includeUtf8Bom !== false;
          const bytes = await el.saveCsv(sheetIdx, delimiter, utf8Bom);
          assertWithinTransferLimit(bytes.byteLength, 'exportCsv');
          // TextDecoder strips BOM by default (ignoreBOM: false); pass ignoreBOM: true to preserve \uFEFF.
          const decoder = new TextDecoder('utf-8', { ignoreBOM: utf8Bom });
          postResponseOk(requestId, {
            csv: decoder.decode(bytes),
            byteLength: bytes.byteLength,
          });
          return;
        }

        case 'setCellInput': {
          const sheet = params.sheet;
          const row = params.row;
          const col = params.col;
          const input = params.input ?? '';
          el.backend.setCellInput(sheet, row, col, input, Date.now());
          syncUiAfterProgrammaticMutation(true);
          const snap = el.backend.getCellSnapshot(sheet, row, col);
          postResponseOk(requestId, serializeSnapshot(snap));
          return;
        }

        case 'getCellSnapshot': {
          const snap = el.backend.getCellSnapshot(params.sheet, params.row, params.col);
          postResponseOk(requestId, serializeSnapshot(snap));
          return;
        }

        case 'undo': {
          const changed = el.backend.undo(Date.now());
          if (changed) {
            syncUiAfterProgrammaticMutation(true);
          }
          postResponseOk(requestId, { changed });
          return;
        }

        case 'redo': {
          const changed = el.backend.redo(Date.now());
          if (changed) {
            syncUiAfterProgrammaticMutation(true);
          }
          postResponseOk(requestId, { changed });
          return;
        }

        case 'addSheet': {
          const idx = el.backend.addSheet(params?.name || undefined);
          syncUiAfterProgrammaticMutation(false);
          postResponseOk(requestId, {
            sheetIndex: idx,
            activeSheetIndex: el.backend.getActiveSheetIndex(),
            sheets: serializeSheets(el.backend),
          });
          return;
        }

        case 'setActiveSheet': {
          el.backend.setActiveSheetIndex(params.sheetIndex);
          syncUiAfterProgrammaticMutation(false);
          postResponseOk(requestId, {
            activeSheetIndex: el.backend.getActiveSheetIndex(),
          });
          return;
        }

        case 'getSheets': {
          postResponseOk(requestId, {
            activeSheetIndex: el.backend.getActiveSheetIndex(),
            sheets: serializeSheets(el.backend),
          });
          return;
        }

        case 'preparePrintDocument': {
          const res = preparePrintDocument(params);
          postResponseOk(requestId, res);
          return;
        }

        case 'cleanupPrintDocument': {
          const res = cleanupPrintDocument();
          postResponseOk(requestId, res);
          return;
        }

        case 'connectCollab': {
          const gen = ++collabGeneration;
          if (abortPendingCollabConnect) {
            abortPendingCollabConnect(Object.assign(
              new Error('Previous collaboration connect superseded by a new connectCollab request.'),
              { code: 'COLLAB_SUPERSEDED', retryable: true },
            ));
            abortPendingCollabConnect = null;
          }

          await disconnectCollabInternal(false);

          if (gen !== collabGeneration) {
            throw Object.assign(
              new Error('Collaboration connect superseded before socket creation.'),
              { code: 'COLLAB_SUPERSEDED', retryable: true },
            );
          }

          const handshakeTimeoutMs =
            typeof params.handshakeTimeoutMs === 'number' && params.handshakeTimeoutMs > 0
              ? params.handshakeTimeoutMs
              : 10000;

          const sessionConfig = {
            endpointUrl: params.endpointUrl,
            roomId: params.roomId,
            displayName: params.displayName,
            auth:
              params.authKind && params.authKind !== 'none'
                ? {
                    kind: params.authKind,
                    token: params.authToken || undefined,
                  }
                : { kind: 'none' },
            reconnect: {
              enabled: params.autoReconnect !== false,
            },
          };

          const client = new LanCollabClient(sessionConfig, { handshakeTimeoutMs });
          activeCollabSession = client;

          const unsubCallbacks = client.subscribe({
            onStateChange: (state) => {
              if (activeCollabSession !== client) return;
              postEvent('rs-collab-state-change', {
                state,
                peerCount: client.activePeers.length,
                errorMessage: null,
              });
            },
            onPresence: (peers) => {
              if (activeCollabSession !== client) return;
              postEvent('rs-collab-state-change', {
                state: client.state,
                peerCount: peers.length,
                errorMessage: null,
              });
            },
            onError: (syncErr) => {
              if (activeCollabSession !== client) return;
              postEvent('rs-collab-state-change', {
                state: client.state,
                peerCount: client.activePeers.length,
                errorMessage: syncErr.message,
              });
              postEvent('rs-error', {
                source: 'collab',
                code: String(syncErr.code),
                message: syncErr.message,
                retryable: Boolean(syncErr.retryable),
              });
            },
          });
          unsubCollabCallbacks = unsubCallbacks;

          const detachElement = el.attachCollabSession(client, params.displayName);
          detachCollabFromElement = detachElement;

          // Fail fast if initial handshake drops into reconnecting/error/disconnected or times out
          // (mirrors packages/core/src/element.ts connectViaRegisteredSyncPlugin).
          let reachedConnected = false;
          let initialFailure = null;
          let rejectHandshake = null;

          const handshakeAbortPromise = new Promise((_resolve, reject) => {
            rejectHandshake = reject;
          });

          const abortCurrent = (reason) => {
            rejectHandshake?.(reason instanceof Error ? reason : new Error(String(reason)));
          };
          abortPendingCollabConnect = abortCurrent;

          const unsubHandshakeWatch = client.subscribe({
            onStateChange: (st) => {
              if (st === 'connected') {
                reachedConnected = true;
              } else if (!reachedConnected && (st === 'reconnecting' || st === 'error' || st === 'disconnected')) {
                const err = initialFailure ?? Object.assign(
                  new Error('Collaboration handshake failed before reaching connected state.'),
                  { code: 'COLLAB_HANDSHAKE_FAILED', retryable: true },
                );
                rejectHandshake?.(err);
              }
            },
            onError: (syncErr) => {
              if (!reachedConnected) {
                initialFailure = Object.assign(
                  new Error(syncErr?.message || 'Collaboration handshake error.'),
                  {
                    code: syncErr?.code !== undefined ? String(syncErr.code) : 'COLLAB_HANDSHAKE_FAILED',
                    retryable: Boolean(syncErr?.retryable),
                  },
                );
                if (!syncErr?.retryable) {
                  rejectHandshake?.(initialFailure);
                }
              }
            },
          });

          const handshakeTimer = setTimeout(() => {
            if (!reachedConnected) {
              rejectHandshake?.(Object.assign(
                new Error(`Collaboration handshake timed out after ${handshakeTimeoutMs} ms.`),
                { code: 'COLLAB_HANDSHAKE_TIMEOUT', retryable: true },
              ));
            }
          }, handshakeTimeoutMs);

          const connectPromise = client.connect(el.backend.collabStateVector());
          connectPromise.catch(() => {});

          try {
            await Promise.race([connectPromise, handshakeAbortPromise]);
            if (gen !== collabGeneration || client.state !== 'connected') {
              throw Object.assign(
                new Error(
                  gen !== collabGeneration
                    ? 'Collaboration connect superseded by a newer request.'
                    : 'Collaboration session did not reach connected state.',
                ),
                {
                  code: gen !== collabGeneration ? 'COLLAB_SUPERSEDED' : 'COLLAB_HANDSHAKE_FAILED',
                  retryable: true,
                },
              );
            }
          } catch (err) {
            await cleanupCollabSession(client, unsubCallbacks, detachElement, activeCollabSession === client);
            throw err;
          } finally {
            clearTimeout(handshakeTimer);
            unsubHandshakeWatch();
            if (abortPendingCollabConnect === abortCurrent) {
              abortPendingCollabConnect = null;
            }
          }

          postResponseOk(requestId, {
            state: client.state,
            peerCount: client.activePeers.length,
          });
          return;
        }

        case 'disconnectCollab': {
          collabGeneration += 1;
          if (abortPendingCollabConnect) {
            abortPendingCollabConnect(Object.assign(
              new Error('Collaboration connect cancelled by disconnectCollab.'),
              { code: 'COLLAB_DISCONNECTED', retryable: false },
            ));
            abortPendingCollabConnect = null;
          }
          await disconnectCollabInternal(true);
          postResponseOk(requestId, { state: 'disconnected' });
          return;
        }

        default:
          postResponseError(requestId, new Error(`Unsupported bridge method: ${method}`), 'bridge');
      }
    } catch (err) {
      postResponseError(requestId, err, method === 'connectCollab' || method === 'disconnectCollab' ? 'collab' : 'bridge');
    }
  }

  if (webview) {
    webview.addEventListener('message', (event) => {
      let msg = event.data;
      if (typeof msg === 'string') {
        try {
          msg = JSON.parse(msg);
        } catch (err) {
          postEvent('rs-error', {
            source: 'bridge',
            code: 'INVALID_JSON',
            message: err instanceof Error ? err.message : 'Invalid JSON from host',
            retryable: false,
          });
          return;
        }
      }
      if (msg && msg.type === 'request' && typeof msg.requestId === 'string') {
        void handleRpcRequest(msg);
      }
    });

    // Zero-copy CoreWebView2SharedBuffer receiver for large .csv / .xls / .xlsx files
    webview.addEventListener('sharedbufferreceived', async (event) => {
      let meta = event.additionalData;
      if (typeof meta === 'string') {
        try {
          meta = JSON.parse(meta);
        } catch {
          meta = {};
        }
      }
      const transferId = typeof meta?.transferId === 'string' ? meta.transferId : '';
      const sharedBuf = event.getBuffer();
      let copiedBytes;
      let copyErr = null;

      try {
        const expectedLen =
          typeof meta?.byteLength === 'number' && meta.byteLength >= 0
            ? Math.min(meta.byteLength, sharedBuf.byteLength)
            : sharedBuf.byteLength;
        assertWithinTransferLimit(expectedLen, 'sharedBufferReceived');
        // Copy out of shared memory before releasing buffer back to host
        copiedBytes = new Uint8Array(expectedLen);
        copiedBytes.set(new Uint8Array(sharedBuf, 0, expectedLen));
      } catch (err) {
        copyErr = err;
      } finally {
        try {
          webview.releaseBuffer(sharedBuf);
        } catch {
          // Ignore if host already closed buffer
        }
      }

      if (copyErr) {
        if (transferId) {
          postResponseError(transferId, copyErr, 'shared-buffer');
        }
        return;
      }

      try {
        await el.loadBytes(copiedBytes, Boolean(meta?.recalculate));
        if (transferId) {
          postResponseOk(transferId, {
            activeSheetIndex: el.backend.getActiveSheetIndex(),
            sheets: serializeSheets(el.backend),
            byteLength: copiedBytes.byteLength,
          });
        }
      } catch (err) {
        if (transferId) {
          postResponseError(transferId, err, 'data');
        } else {
          postEvent('rs-error', {
            source: 'data',
            code: err?.code ? String(err.code) : 'LOAD_FAILED',
            message: err instanceof Error ? err.message : String(err),
            retryable: false,
          });
        }
      }
    });
  }

  postEvent('ready', {
    backendKind: el.backend.kind,
    hasWasm,
    activeSheetIndex: el.backend.getActiveSheetIndex(),
    sheets: serializeSheets(el.backend),
  });
  bridgeReady = true;
}

bootstrap().catch((err) => {
  postEvent('rs-error', {
    source: 'bootstrap',
    code: 'BOOTSTRAP_FAILED',
    message: err instanceof Error ? err.message : String(err),
    retryable: false,
  });
});
