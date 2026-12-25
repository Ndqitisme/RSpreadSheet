/**
 * RSpreadsheet Standalone Desktop UI Bridge (`apps/desktop/ui/desktop-bridge.js`)
 *
 * Connects the Warm Stone multi-tab Desktop shell + `<r-spreadsheet>` (`@rspreadsheet/core` +
 * `@rspreadsheet/wasm` 303 Excel 365 functions + `@rspreadsheet/collab` LAN CRDT) to the native
 * Rust `wry`/`tao` host over `window.ipc.postMessage(JSON.stringify(...))` and zero-copy
 * WebView2 `CoreWebView2SharedBuffer` (`sharedbufferreceived`), with automatic Web-Colleague
 * join fallback when opened over `http://<lan-ip>:<port>/s/<room>`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  WasmBackendAdapter,
  defineSpreadsheetElement,
} from '@rspreadsheet/core';
import { LanCollabClient } from '@rspreadsheet/collab';

const nativeIpc = window.ipc ?? null;
const webview = window.chrome?.webview ?? null;
const isNativeDesktopHost = Boolean(nativeIpc && typeof nativeIpc.postMessage === 'function');

let rpcSeq = 0;
const pendingRequests = new Map();

function uint8ToBase64(bytes) {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(bytes.length, i + chunkSize));
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

function base64ToUint8(base64) {
  if (!base64) return new Uint8Array(0);
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

/**
 * Calls a JSON-RPC method on the Rust `IpcRouter`.
 * IMPORTANT: `wry` on Windows reads `TryGetWebMessageAsString`, so we MUST always pass a JSON string!
 */
function callHostRpc(method, params = {}, timeoutMs = 30000) {
  if (!isNativeDesktopHost) {
    return Promise.reject(new Error('Chế độ trình duyệt web không có kênh IPC Desktop gốc.'));
  }
  rpcSeq += 1;
  const requestId = `req-${rpcSeq}`;
  const payload = JSON.stringify({ requestId, method, params });

  return new Promise((resolve, reject) => {
    const timer =
      timeoutMs > 0
        ? setTimeout(() => {
            if (pendingRequests.delete(requestId)) {
              reject(new Error(`Quá thời gian phản hồi cho thao tác '${method}'.`));
            }
          }, timeoutMs)
        : null;

    pendingRequests.set(requestId, { resolve, reject, timer });
    nativeIpc.postMessage(payload);
  });
}

async function createDesktopWasmBackend(localeId) {
  try {
    const wasmMod = await import('@rspreadsheet/wasm');
    const initOut = typeof wasmMod.default === 'function' ? await wasmMod.default() : null;
    const memory = wasmMod?.memory ?? initOut?.memory ?? null;
    if (!wasmMod?.WorkbookEngine || !memory) {
      return null;
    }

    // Legacy `.xls` BIFF8/BIFF5 conversion runs in native Rust (`rspreadsheet-io-xls`) on Desktop
    // and falls back to the lazy `@rspreadsheet/wasm-xls` WASM chunk for browser LAN colleagues.
    const xlsLazyLoader = async (ole2Bytes) => {
      if (isNativeDesktopHost) {
        const res = await callHostRpc('file.convertXlsBase64', {
          base64: uint8ToBase64(ole2Bytes),
        });
        return {
          kind: 'xlsx-bytes',
          bytes: base64ToUint8(res.xlsxBase64),
        };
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
      throw new Error('Không nạp được bộ giải mã tệp .xls (@rspreadsheet/wasm-xls).');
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

async function bootstrap() {
  defineSpreadsheetElement('r-spreadsheet');

  const el = document.getElementById('rs-host');
  const printHost = document.getElementById('rs-print-host');
  const tabListEl = document.getElementById('rs-doc-tabs');
  const toastEl = document.getElementById('rs-toast');

  const recoveryBanner = document.getElementById('rs-recovery-banner');
  const recoverySummary = document.getElementById('rs-recovery-summary');

  const lanDialog = document.getElementById('rs-lan-dialog');
  const lanInactivePanel = document.getElementById('lan-inactive-panel');
  const lanActivePanel = document.getElementById('lan-active-panel');
  const lanQrBox = document.getElementById('lan-qr-box');
  const lanUrlInput = document.getElementById('lan-url-input');
  const lanPinDisplay = document.getElementById('lan-pin-display');
  const lanPeerSummary = document.getElementById('lan-peer-summary');
  const lanBtn = document.getElementById('btn-share-lan');
  const lanBtnLabel = document.getElementById('lan-btn-label');
  const lanLiveDot = document.getElementById('lan-live-dot');

  const printDialog = document.getElementById('rs-print-dialog');
  const printPreviewFrame = document.getElementById('rs-print-preview-frame');

  let currentTheme = 'light';
  let tabs = [];
  let activeTabId = null;
  let suppressDirtyMark = false;
  let autosaveTimer = null;
  let toastTimer = null;
  let lanPollTimer = null;
  let activeCollabClient = null;
  let detachCollabFn = null;
  let lanSharedSession = null;
  let closeInFlight = false;
  let recoverableSessions = [];

  // Initialize @rspreadsheet/wasm engine (303 Excel 365 functions + 60 FPS RSF1)
  const wasmBackend = await createDesktopWasmBackend(el.getAttribute('locale') || 'vi-VN');
  if (wasmBackend) {
    el.backend = wasmBackend;
  }

  function showToast(message, tone = 'info', durationMs = 3800) {
    if (!toastEl) return;
    if (toastTimer) clearTimeout(toastTimer);
    toastEl.textContent = message;
    toastEl.dataset.tone = tone;
    toastEl.hidden = false;
    toastTimer = setTimeout(() => {
      toastEl.hidden = true;
    }, durationMs);
  }

  function applyTheme(nextTheme, notifyHost = true) {
    currentTheme = nextTheme === 'dark' ? 'dark' : 'light';
    if (!document.documentElement.classList.contains('rs-print-mode')) {
      document.documentElement.setAttribute('data-rs-theme', currentTheme);
    }
    el.setAttribute('theme', currentTheme);

    const sun = document.getElementById('icon-theme-sun');
    const moon = document.getElementById('icon-theme-moon');
    if (sun && moon) {
      sun.hidden = currentTheme !== 'dark';
      moon.hidden = currentTheme === 'dark';
    }

    if (notifyHost && isNativeDesktopHost) {
      void callHostRpc('app.setTheme', { theme: currentTheme }).catch(() => {});
    }
  }

  function renderTabBar() {
    if (!tabListEl) return;
    tabListEl.innerHTML = '';

    for (const tab of tabs) {
      const isSelected = tab.tabId === activeTabId;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-doc-tab';
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-selected', isSelected ? 'true' : 'false');
      btn.dataset.tabId = String(tab.tabId);
      btn.title = tab.filePath || tab.title;

      const badge = document.createElement('span');
      badge.className = 'rs-tab-badge';
      badge.textContent = tab.formatBadge || 'XLSX';

      const titleSpan = document.createElement('span');
      titleSpan.className = 'rs-tab-title';
      titleSpan.textContent = tab.title;

      btn.append(badge, titleSpan);

      if (tab.dirty) {
        const dot = document.createElement('span');
        dot.className = 'rs-tab-dirty';
        dot.title = 'Có thay đổi chưa lưu';
        btn.appendChild(dot);
      }

      const closeSpan = document.createElement('span');
      closeSpan.className = 'rs-tab-close';
      closeSpan.setAttribute('role', 'button');
      closeSpan.setAttribute('tabindex', '0');
      closeSpan.setAttribute('aria-label', `Đóng thẻ ${tab.title}`);
      closeSpan.innerHTML =
        '<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';

      closeSpan.addEventListener('click', (ev) => {
        ev.stopPropagation();
        void closeTab(tab.tabId);
      });
      closeSpan.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          ev.stopPropagation();
          void closeTab(tab.tabId);
        }
      });

      btn.addEventListener('click', () => {
        if (tab.tabId !== activeTabId) {
          void switchToTab(tab.tabId);
        }
      });

      tabListEl.appendChild(btn);
    }
  }

  async function loadWorkbookBytesIntoGrid(bytes, tabId) {
    // Preserve unsaved edits of the previously active tab before swapping workbook bytes (GD6)
    if (
      isNativeDesktopHost &&
      activeTabId !== null &&
      typeof tabId === 'number' &&
      tabId !== activeTabId
    ) {
      const prevTab = tabs.find((t) => t.tabId === activeTabId);
      if (prevTab && prevTab.dirty) {
        if (autosaveTimer) {
          clearTimeout(autosaveTimer);
          autosaveTimer = null;
        }
        try {
          const prevB64 = await exportCurrentXlsxBase64();
          await callHostRpc('recovery.save', {
            tabId: activeTabId,
            xlsxBase64: prevB64,
          });
        } catch {
          // Best-effort snapshot flush before tab transition
        }
      }
    }

    // If switching away from a LAN-shared tab on Desktop, detach the grid's live WS binding
    // so remote deltas for the shared tab never mutate another tab's view!
    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      typeof tabId === 'number' &&
      tabId !== lanSharedSession.tabId &&
      activeCollabClient
    ) {
      await disconnectLocalCollabClient();
    }

    suppressDirtyMark = true;
    try {
      await el.loadBytes(bytes, false);
      if (typeof tabId === 'number') {
        activeTabId = tabId;
      }
      renderTabBar();
    } finally {
      suppressDirtyMark = false;
    }

    // Re-attach live LAN session when switching back to the actively shared tab
    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      activeTabId === lanSharedSession.tabId &&
      !activeCollabClient &&
      lanSharedSession.localWsUrl &&
      lanSharedSession.roomId &&
      lanSharedSession.pin
    ) {
      try {
        await connectGridToLanRoom(
          lanSharedSession.localWsUrl,
          lanSharedSession.roomId,
          lanSharedSession.pin,
          'Chủ phòng (Desktop)',
        );
      } catch {
        // Best-effort live reconnect
      }
    }
  }

  async function exportCurrentXlsxBase64() {
    const bytes = await el.saveXlsx();
    return uint8ToBase64(bytes);
  }

  async function switchToTab(nextTabId) {
    try {
      let prevB64 = null;
      const prevTab = tabs.find((t) => t.tabId === activeTabId);
      if (prevTab && prevTab.dirty) {
        prevB64 = await exportCurrentXlsxBase64();
      }
      const res = await callHostRpc('tab.switch', {
        tabId: nextTabId,
        previousTabId: activeTabId,
        previousXlsxBase64: prevB64,
      });
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
    } catch (err) {
      showToast(err.message || 'Không chuyển được thẻ tài liệu.', 'error');
    }
  }

  async function closeTab(targetTabId) {
    const tab = tabs.find((t) => t.tabId === targetTabId);
    if (tab && tab.dirty) {
      const ok = window.confirm(
        `Bảng tính "${tab.title}" có thay đổi chưa lưu. Đóng thẻ này và bỏ các thay đổi chưa lưu?`,
      );
      if (!ok) return;
    }
    try {
      const closingLanSharedTab =
        Boolean(lanSharedSession && lanSharedSession.tabId === targetTabId);
      if (closingLanSharedTab) {
        lanSharedSession = null;
        await disconnectLocalCollabClient();
      }
      const res = await callHostRpc('tab.close', {
        tabId: targetTabId,
        discardRecovery: true,
      });
      if (closingLanSharedTab) {
        updateLanUi({ active: false });
      }
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
    } catch (err) {
      showToast(err.message || 'Không đóng được thẻ tài liệu.', 'error');
    }
  }

  function syncTabStateFromResult(res) {
    if (!res || typeof res !== 'object') return;
    if (Array.isArray(res.tabs)) {
      tabs = res.tabs;
    }
    if (typeof res.activeTabId === 'number') {
      activeTabId = res.activeTabId;
    } else if (res.tab && typeof res.tab.tabId === 'number') {
      activeTabId = res.tab.tabId;
    }
    renderTabBar();
  }

  function scheduleCrashRecoveryAutosave() {
    if (!isNativeDesktopHost || activeTabId === null) return;
    if (autosaveTimer) clearTimeout(autosaveTimer);
    const scheduledTabId = activeTabId;
    autosaveTimer = setTimeout(async () => {
      autosaveTimer = null;
      if (activeTabId !== scheduledTabId) return;
      try {
        const b64 = await exportCurrentXlsxBase64();
        await callHostRpc('recovery.save', {
          tabId: scheduledTabId,
          xlsxBase64: b64,
        });
      } catch {
        // Silent background recovery checkpoint
      }
    }, 1800);
  }

  async function handleHostCloseRequested() {
    if (!isNativeDesktopHost || closeInFlight) return;
    closeInFlight = true;
    try {
      const hadPendingDebounce = autosaveTimer !== null;
      if (autosaveTimer) {
        clearTimeout(autosaveTimer);
        autosaveTimer = null;
      }

      const currentTab = tabs.find((t) => t.tabId === activeTabId);
      const activeIsDirty = Boolean((currentTab && currentTab.dirty) || hadPendingDebounce);
      let latestB64 = null;
      if (activeIsDirty && activeTabId !== null) {
        try {
          latestB64 = await exportCurrentXlsxBase64();
        } catch {
          latestB64 = null;
        }
      }

      const prep = await callHostRpc('app.prepareClose', {
        tabId: activeTabId,
        dirty: activeIsDirty,
        xlsxBase64: latestB64,
      });

      if (prep?.canCloseImmediately) {
        await callHostRpc('app.confirmClose', { confirm: true, discardRecovery: false });
        return;
      }

      const dirtyList = Array.isArray(prep?.dirtyTabs)
        ? prep.dirtyTabs
        : tabs.filter((t) => t.dirty);
      const previewNames = dirtyList
        .slice(0, 3)
        .map((t) => `"${t.title}"`)
        .join(', ');
      const extraSuffix =
        dirtyList.length > 3 ? ` và ${dirtyList.length - 3} bảng tính khác` : '';
      const confirmed = window.confirm(
        `Có ${dirtyList.length} bảng tính chưa lưu (${previewNames}${extraSuffix}). Bản sao tự động đã được lưu tại thư mục phục hồi. Đóng ứng dụng ngay bây giờ?`,
      );
      await callHostRpc('app.confirmClose', {
        confirm: Boolean(confirmed),
        discardRecovery: false,
      });
    } catch {
      try {
        const anyDirty = tabs.some((t) => t.dirty);
        const ok =
          !anyDirty ||
          window.confirm('Có thay đổi chưa lưu trong bảng tính. Đóng ứng dụng ngay bây giờ?');
        await callHostRpc('app.confirmClose', {
          confirm: Boolean(ok),
          discardRecovery: false,
        });
      } catch {
        // Host watchdog handles fatal transport disconnect
      }
    } finally {
      closeInFlight = false;
    }
  }

  // Mark active tab dirty & schedule %LOCALAPPDATA%\RSpreadsheet\recovery checkpoint on user edits
  el.addEventListener('rs-cell-change', (ev) => {
    if (suppressDirtyMark || !isNativeDesktopHost || activeTabId === null) return;
    if (ev.detail?.kind === 'load') return;

    const current = tabs.find((t) => t.tabId === activeTabId);
    if (current && !current.dirty) {
      current.dirty = true;
      renderTabBar();
      void callHostRpc('tab.markDirty', {
        tabId: activeTabId,
        dirty: true,
        activeSheetIndex: el.backend.getActiveSheetIndex(),
      }).catch(() => {});
    }
    scheduleCrashRecoveryAutosave();
  });

  /* --- File Operations --- */

  async function handleNewTab() {
    try {
      let prevB64 = null;
      const prevTab = tabs.find((t) => t.tabId === activeTabId);
      if (prevTab && prevTab.dirty) {
        prevB64 = await exportCurrentXlsxBase64();
        await callHostRpc('recovery.save', { tabId: activeTabId, xlsxBase64: prevB64 });
      }
      const res = await callHostRpc('tab.new', {});
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
    } catch (err) {
      showToast(err.message || 'Không tạo được bảng tính mới.', 'error');
    }
  }

  async function handleOpenDialog() {
    try {
      const res = await callHostRpc('file.openDialog', {}, 0);
      if (!res.cancelled) {
        syncTabStateFromResult(res);
      }
    } catch (err) {
      showToast(err.message || 'Không mở được tệp.', 'error');
    }
  }

  async function handleSave(forceSaveAs = false) {
    if (!isNativeDesktopHost || activeTabId === null) return;
    try {
      const xlsxBase64 = await exportCurrentXlsxBase64();
      const method = forceSaveAs ? 'file.saveAs' : 'file.save';
      const params = forceSaveAs
        ? { tabId: activeTabId, xlsxBase64 }
        : { tabId: activeTabId, xlsxBase64, promptIfSaveAsRequired: true };
      const res = await callHostRpc(method, params, 0);
      if (res && res.saved) {
        syncTabStateFromResult(res);
        showToast(`Đã lưu "${res.tab?.title || 'bảng tính'}".`, 'success');
      }
    } catch (err) {
      showToast(err.message || 'Không lưu được tệp bảng tính.', 'error');
    }
  }

  /* --- Vector Print Preview & Light-Paper PDF Export --- */

  function readPrintSetupControls() {
    const paperSize = document.getElementById('print-paper-size')?.value || 'A4';
    const orientation = document.getElementById('print-orientation')?.value || 'portrait';
    const fitMode = document.getElementById('print-fit-mode')?.value || 'fit-columns';
    const repeatRowsRaw = Number(document.getElementById('print-repeat-rows')?.value || 0);
    const repeatHeaderRows = Number.isFinite(repeatRowsRaw) ? Math.max(0, Math.min(20, Math.trunc(repeatRowsRaw))) : 0;
    const showGridlines = Boolean(document.getElementById('print-gridlines')?.checked);
    const showHeadings = Boolean(document.getElementById('print-headings')?.checked);

    return {
      paperSize,
      orientation,
      fitMode,
      scalePercent: 100,
      marginsMm: {
        top: 19.05,
        right: 17.78,
        bottom: 19.05,
        left: 17.78,
        header: 7.62,
        footer: 7.62,
      },
      repeatHeaderRows,
      repeatHeaderCols: 0,
      showGridlines,
      showHeadings,
    };
  }

  function renderCurrentPrintHtml() {
    const setup = readPrintSetupControls();
    const activeTab = tabs.find((t) => t.tabId === activeTabId);
    const title = activeTab?.title || 'RSpreadsheet';
    return {
      setup,
      html: el.controller.generatePrintHtml(title, setup),
    };
  }

  function refreshPrintPreviewIframe() {
    if (!printPreviewFrame) return;
    const { html } = renderCurrentPrintHtml();
    printPreviewFrame.srcdoc = html;
  }

  function enterLightPaperPrintDom(html, options = {}) {
    const showEscapeBar = Boolean(options.showEscapeBar);
    const parser = new DOMParser();
    const doc = parser.parseFromString(html, 'text/html');
    printHost.innerHTML = '';

    for (const st of doc.querySelectorAll('style')) {
      const cloned = document.createElement('style');
      cloned.textContent = st.textContent;
      printHost.appendChild(cloned);
    }

    if (showEscapeBar) {
      const escapeBar = document.createElement('div');
      escapeBar.id = 'rs-print-escape-bar';
      escapeBar.className = 'rs-print-escape-bar rs-no-print';
      escapeBar.setAttribute('role', 'region');
      escapeBar.setAttribute('aria-label', 'Điều khiển chế độ in');

      const label = document.createElement('span');
      label.className = 'rs-print-escape-text';
      label.textContent =
        'Chế độ trang in giấy trắng đang hiển thị. Sau khi hoàn tất hoặc hủy hộp thoại in, nhấn Esc hoặc bấm nút bên phải để quay lại bảng tính.';

      const exitBtn = document.createElement('button');
      exitBtn.type = 'button';
      exitBtn.id = 'btn-exit-print-mode';
      exitBtn.className = 'rs-primary-btn rs-btn-sm';
      exitBtn.textContent = 'Quay lại bảng tính (Esc)';
      exitBtn.addEventListener('click', () => exitLightPaperPrintDom());

      escapeBar.append(label, exitBtn);
      printHost.appendChild(escapeBar);
    }

    const wrap = document.createElement('div');
    wrap.className = 'rs-print-document-body';
    wrap.innerHTML = doc.body ? doc.body.innerHTML : html;
    printHost.appendChild(wrap);

    document.documentElement.setAttribute('data-rs-theme', 'light');
    document.documentElement.classList.add('rs-print-mode');
    printHost.setAttribute('aria-hidden', 'false');

    if (showEscapeBar) {
      document.getElementById('btn-exit-print-mode')?.focus();
    }
  }

  function exitLightPaperPrintDom() {
    document.documentElement.classList.remove('rs-print-mode');
    document.documentElement.setAttribute('data-rs-theme', currentTheme);
    if (printHost) {
      printHost.setAttribute('aria-hidden', 'true');
      printHost.innerHTML = '';
    }
  }

  window.addEventListener(
    'keydown',
    (ev) => {
      if (
        ev.key === 'Escape' &&
        document.documentElement.classList.contains('rs-print-mode')
      ) {
        ev.preventDefault();
        ev.stopPropagation();
        exitLightPaperPrintDom();
      }
    },
    true,
  );

  window.addEventListener('beforeprint', () => {
    if (
      !document.documentElement.classList.contains('rs-print-mode') &&
      printHost &&
      printHost.innerHTML.trim().length === 0
    ) {
      try {
        const { html } = renderCurrentPrintHtml();
        enterLightPaperPrintDom(html, { showEscapeBar: true });
      } catch {
        // Ignore if spreadsheet controller is still initializing
      }
    }
  });

  window.addEventListener('afterprint', () => {
    if (document.documentElement.classList.contains('rs-print-mode')) {
      exitLightPaperPrintDom();
    }
  });

  function openPrintDialog() {
    refreshPrintPreviewIframe();
    printDialog?.showModal();
  }

  async function handleExportPdf() {
    const { setup, html } = renderCurrentPrintHtml();
    printDialog?.close();
    enterLightPaperPrintDom(html, { showEscapeBar: false });
    // Allow 1 layout frame so WebView2 renders the Light-Paper vector table before PrintToPdf
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    try {
      const res = await callHostRpc('print.exportPdf', {
        tabId: activeTabId,
        setup,
      }, 0);
      if (res?.exported) {
        showToast(`Đã xuất PDF Vector: ${res.path}`, 'success');
      }
    } catch (err) {
      showToast(err.message || 'Không xuất được tệp PDF.', 'error');
    } finally {
      exitLightPaperPrintDom();
    }
  }

  async function handleSystemPrint() {
    const { html } = renderCurrentPrintHtml();
    printDialog?.close();
    // Populate `#rs-print-host` synchronously BEFORE `window.print()` / `ShowPrintUI` so both
    // LAN browser colleagues (`/s/<room>`) and Desktop WebView2 render full vector Light-Paper output!
    enterLightPaperPrintDom(html, { showEscapeBar: true });

    if (!isNativeDesktopHost) {
      try {
        window.print();
      } catch (err) {
        exitLightPaperPrintDom();
        showToast(err.message || 'Không mở được hộp thoại in của trình duyệt.', 'error');
      }
      return;
    }

    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    try {
      await callHostRpc('print.showSystemDialog', {}, 0);
    } catch (err) {
      exitLightPaperPrintDom();
      showToast(err.message || 'Không mở được hộp thoại in hệ thống.', 'error');
    }
  }

  /* --- 1-Click LAN Collaboration --- */

  async function disconnectLocalCollabClient() {
    if (detachCollabFn) {
      try {
        detachCollabFn();
      } catch {
        // Ignore
      }
      detachCollabFn = null;
    }
    if (activeCollabClient) {
      try {
        await activeCollabClient.disconnect();
      } catch {
        // Ignore
      }
      activeCollabClient = null;
    }
  }

  async function connectGridToLanRoom(wsUrl, roomId, pin, displayName) {
    await disconnectLocalCollabClient();
    const client = new LanCollabClient(
      {
        endpointUrl: wsUrl,
        roomId,
        displayName,
        auth: { kind: 'pin', token: pin },
        reconnect: { enabled: true },
      },
      { handshakeTimeoutMs: 6000 },
    );
    activeCollabClient = client;
    detachCollabFn = el.attachCollabSession(client, displayName);
    await client.connect(el.backend.collabStateVector());
  }

  function updateLanUi(status) {
    const isActive = Boolean(status?.active);
    if (lanBtn) {
      lanBtn.dataset.lanActive = isActive ? 'true' : 'false';
    }
    if (lanLiveDot) {
      lanLiveDot.hidden = !isActive;
    }
    if (lanBtnLabel) {
      lanBtnLabel.textContent = isActive
        ? `Đang chia sẻ (${status.activePeers ?? 0})`
        : 'Chia sẻ LAN';
    }

    if (!isActive) {
      if (lanInactivePanel) lanInactivePanel.hidden = false;
      if (lanActivePanel) lanActivePanel.hidden = true;
      if (lanPollTimer) {
        clearInterval(lanPollTimer);
        lanPollTimer = null;
      }
      return;
    }

    if (lanInactivePanel) lanInactivePanel.hidden = true;
    if (lanActivePanel) lanActivePanel.hidden = false;
    if (lanUrlInput) lanUrlInput.value = status.primaryHttpUrl || '';
    if (lanPinDisplay) lanPinDisplay.textContent = status.pin || '------';
    if (lanQrBox && status.qrSvg) {
      // `qrSvg` is generated deterministically in Rust `lan_server.rs` (`<svg ...><rect .../><path .../></svg>`)
      lanQrBox.innerHTML = status.qrSvg;
    }
    if (lanPeerSummary) {
      const peers = status.activePeers ?? 0;
      lanPeerSummary.textContent = `Đang mở trên mạng nội bộ · ${peers} kết nối đang hoạt động`;
    }

    if (!lanPollTimer && isNativeDesktopHost) {
      lanPollTimer = setInterval(async () => {
        try {
          const latest = await callHostRpc('lan.status', {});
          updateLanUi(latest);
        } catch {
          // Ignore transient poll error
        }
      }, 3000);
    }
  }

  async function handleLanStart() {
    const startBtn = document.getElementById('btn-lan-start');
    if (startBtn) startBtn.disabled = true;
    try {
      const xlsxBase64 = await exportCurrentXlsxBase64();
      const sharedTabId = activeTabId;
      const status = await callHostRpc('lan.start', {
        tabId: sharedTabId,
        xlsxBase64,
      });
      lanSharedSession = status?.active
        ? {
            tabId: status.tabId ?? sharedTabId,
            localWsUrl: status.localWsUrl,
            roomId: status.roomId,
            pin: status.pin,
          }
        : null;
      updateLanUi(status);
      if (status.localWsUrl && status.roomId && status.pin) {
        await connectGridToLanRoom(status.localWsUrl, status.roomId, status.pin, 'Chủ phòng (Desktop)');
        const refreshed = await callHostRpc('lan.status', {});
        updateLanUi(refreshed);
      }
      showToast('Đã bật máy chủ chia sẻ mạng LAN kèm mã PIN 6 số.', 'success');
    } catch (err) {
      showToast(err.message || 'Không bật được máy chủ chia sẻ LAN.', 'error');
    } finally {
      if (startBtn) startBtn.disabled = false;
    }
  }

  async function handleLanStop() {
    const stopBtn = document.getElementById('btn-lan-stop');
    if (stopBtn) stopBtn.disabled = true;
    try {
      lanSharedSession = null;
      await disconnectLocalCollabClient();
      const res = await callHostRpc('lan.stop', {});
      syncTabStateFromResult(res);
      if (res?.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
      updateLanUi(res);
      showToast('Đã dừng chia sẻ LAN và lưu tệp .xlsx nguyên tử.', 'success');
    } catch (err) {
      showToast(err.message || 'Không dừng được máy chủ chia sẻ LAN.', 'error');
    } finally {
      if (stopBtn) stopBtn.disabled = false;
    }
  }

  /* --- Host -> JS Event & Zero-Copy SharedBuffer Receivers --- */

  function handleIncomingHostMessage(rawMsg) {
    let msg = rawMsg;
    if (typeof msg === 'string') {
      try {
        msg = JSON.parse(msg);
      } catch {
        return;
      }
    }
    if (!msg || typeof msg !== 'object') return;

    if (msg.type === 'response' && typeof msg.requestId === 'string') {
      const entry = pendingRequests.get(msg.requestId);
      if (entry) {
        pendingRequests.delete(msg.requestId);
        if (entry.timer) clearTimeout(entry.timer);
        if (msg.ok) {
          entry.resolve(msg.result);
        } else {
          const err = new Error(msg.error?.message || 'Lỗi xử lý lệnh IPC từ Host.');
          err.code = msg.error?.code;
          entry.reject(err);
        }
      }
      return;
    }

    if (msg.type === 'event') {
      switch (msg.event) {
        case 'desktop-tabs-changed':
          syncTabStateFromResult(msg.payload);
          break;
        case 'desktop-tab-bytes':
          if (msg.payload?.xlsxBase64) {
            void loadWorkbookBytesIntoGrid(
              base64ToUint8(msg.payload.xlsxBase64),
              msg.payload.tabId,
            );
          }
          break;
        case 'desktop-error':
          showToast(msg.payload?.message || 'Đã xảy ra lỗi trên ứng dụng.', 'error');
          break;
        case 'desktop-window-close-requested':
          void handleHostCloseRequested();
          break;
        default:
          break;
      }
    }
  }

  window.__RS_DESKTOP_ON_HOST_MESSAGE__ = handleIncomingHostMessage;

  if (webview) {
    webview.addEventListener('message', (ev) => {
      handleIncomingHostMessage(ev.data);
    });

    // Zero-copy WebView2 SharedBuffer receiver — immediately releases & ACKs buffer so Rust `.Close()`s the OS handle!
    webview.addEventListener('sharedbufferreceived', async (ev) => {
      let meta = ev.additionalData;
      if (typeof meta === 'string') {
        try {
          meta = JSON.parse(meta);
        } catch {
          meta = {};
        }
      }
      const transferId = typeof meta?.transferId === 'string' ? meta.transferId : '';
      const tabId = typeof meta?.tabId === 'number' ? meta.tabId : activeTabId;
      const sharedBuf = ev.getBuffer();
      let copied = null;

      try {
        const len =
          typeof meta?.byteLength === 'number' && meta.byteLength >= 0
            ? Math.min(meta.byteLength, sharedBuf.byteLength)
            : sharedBuf.byteLength;
        copied = new Uint8Array(len);
        copied.set(new Uint8Array(sharedBuf, 0, len));
      } finally {
        try {
          webview.releaseBuffer(sharedBuf);
        } catch {
          // Ignore if already closed
        }
        if (transferId && isNativeDesktopHost) {
          void callHostRpc('file.ackSharedBuffer', { transferId }).catch(() => {});
        }
      }

      if (copied && copied.byteLength > 0) {
        try {
          await loadWorkbookBytesIntoGrid(copied, tabId);
        } catch (err) {
          showToast(err.message || 'Không nạp được dữ liệu bảng tính từ bộ đệm chia sẻ.', 'error');
        }
      }
    });
  }

  /* --- UI Event Listeners & Keyboard Shortcuts --- */

  document.getElementById('btn-new-tab')?.addEventListener('click', () => void handleNewTab());
  document.getElementById('btn-open-file')?.addEventListener('click', () => void handleOpenDialog());
  document.getElementById('btn-save-file')?.addEventListener('click', () => void handleSave(false));
  document.getElementById('btn-save-as')?.addEventListener('click', () => void handleSave(true));
  document.getElementById('btn-print-pdf')?.addEventListener('click', () => openPrintDialog());
  document.getElementById('btn-share-lan')?.addEventListener('click', () => lanDialog?.showModal());
  document.getElementById('btn-toggle-theme')?.addEventListener('click', () => {
    applyTheme(currentTheme === 'dark' ? 'light' : 'dark', true);
  });

  document.getElementById('btn-lan-start')?.addEventListener('click', () => void handleLanStart());
  document.getElementById('btn-lan-stop')?.addEventListener('click', () => void handleLanStop());

  document.getElementById('btn-copy-lan-url')?.addEventListener('click', async () => {
    if (lanUrlInput?.value) {
      await navigator.clipboard.writeText(lanUrlInput.value);
      showToast('Đã sao chép địa chỉ phòng chia sẻ LAN.', 'success', 2200);
    }
  });
  document.getElementById('btn-copy-lan-pin')?.addEventListener('click', async () => {
    const pin = lanPinDisplay?.textContent?.trim();
    if (pin && pin !== '------') {
      await navigator.clipboard.writeText(pin);
      showToast('Đã sao chép mã PIN 6 số.', 'success', 2200);
    }
  });

  for (const id of [
    'print-paper-size',
    'print-orientation',
    'print-fit-mode',
    'print-repeat-rows',
    'print-gridlines',
    'print-headings',
  ]) {
    document.getElementById(id)?.addEventListener('change', () => refreshPrintPreviewIframe());
  }
  document.getElementById('btn-export-pdf')?.addEventListener('click', () => void handleExportPdf());
  document.getElementById('btn-system-print')?.addEventListener('click', () => void handleSystemPrint());

  for (const closeBtn of document.querySelectorAll('[data-close-dialog]')) {
    closeBtn.addEventListener('click', () => {
      const targetId = closeBtn.getAttribute('data-close-dialog');
      if (targetId) {
        document.getElementById(targetId)?.close();
      }
    });
  }

  document.getElementById('btn-recovery-restore')?.addEventListener('click', async () => {
    const first = recoverableSessions[0];
    if (!first) return;
    try {
      const res = await callHostRpc('recovery.restore', { tabId: first.tabId });
      syncTabStateFromResult(res);
      if (res.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
      recoverableSessions.shift();
      updateRecoveryBanner();
      showToast(`Đã khôi phục "${first.title}". Bấm Lưu để ghi tệp chính thức.`, 'success');
    } catch (err) {
      showToast(err.message || 'Không khôi phục được bản sao tự động.', 'error');
    }
  });

  document.getElementById('btn-recovery-discard')?.addEventListener('click', async () => {
    for (const s of recoverableSessions) {
      try {
        await callHostRpc('recovery.discard', { tabId: s.tabId });
      } catch {
        // Best effort
      }
    }
    recoverableSessions = [];
    updateRecoveryBanner();
  });

  function updateRecoveryBanner() {
    if (!recoveryBanner || !recoverySummary) return;
    if (recoverableSessions.length === 0) {
      recoveryBanner.hidden = true;
      return;
    }
    const first = recoverableSessions[0];
    recoverySummary.textContent = `"${first.title}" (${recoverableSessions.length} bản chưa lưu trong %LOCALAPPDATA%\\RSpreadsheet\\recovery).`;
    recoveryBanner.hidden = false;
  }

  // Global Desktop Keyboard Accelerators (Ctrl+O, Ctrl+S, Ctrl+Shift+S, Ctrl+N, Ctrl+P, Ctrl+W, Ctrl+Tab)
  window.addEventListener('keydown', (ev) => {
    const ctrl = ev.ctrlKey || ev.metaKey;
    if (!ctrl) return;
    const key = ev.key.toLowerCase();

    if (key === 'o' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleOpenDialog();
    } else if (key === 's' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleSave(ev.shiftKey);
    } else if (key === 'n' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleNewTab();
    } else if (key === 'p') {
      ev.preventDefault();
      openPrintDialog();
    } else if (key === 'w' && isNativeDesktopHost && activeTabId !== null) {
      ev.preventDefault();
      void closeTab(activeTabId);
    } else if (ev.key === 'Tab' && isNativeDesktopHost && tabs.length > 1) {
      ev.preventDefault();
      const idx = tabs.findIndex((t) => t.tabId === activeTabId);
      const step = ev.shiftKey ? -1 : 1;
      const next = tabs[(idx + step + tabs.length) % tabs.length];
      if (next) {
        void switchToTab(next.tabId);
      }
    }
  });

  /* --- Startup Handshake: Native Desktop Host vs Browser LAN Colleague --- */

  if (isNativeDesktopHost) {
    const envInfo = await callHostRpc('app.getEnv', {});
    applyTheme(envInfo.theme || 'light', false);
    syncTabStateFromResult(envInfo);
    recoverableSessions = Array.isArray(envInfo.recoverableSessions)
      ? envInfo.recoverableSessions
      : [];
    updateRecoveryBanner();
    updateLanUi(envInfo.lanStatus);
  } else if (window.location.pathname.startsWith('/s/')) {
    // Colleague opened `http://<lan-ip>:<port>/s/<room>` in Chrome / Edge / Safari
    const roomId = decodeURIComponent(window.location.pathname.slice(3)).split('/')[0];
    for (const id of ['btn-new-tab', 'btn-open-file', 'btn-save-file', 'btn-save-as', 'btn-share-lan']) {
      const btn = document.getElementById(id);
      if (btn) btn.hidden = true;
    }
    tabs = [{ tabId: 1, title: `Phòng LAN: ${roomId}`, formatBadge: 'LAN', dirty: false }];
    activeTabId = 1;
    renderTabBar();

    const joinDialog = document.getElementById('rs-join-lan-dialog');
    const joinForm = document.getElementById('form-join-lan');
    const joinErr = document.getElementById('join-lan-error');
    joinDialog?.showModal();

    joinForm?.addEventListener('submit', async (ev) => {
      ev.preventDefault();
      if (joinErr) joinErr.hidden = true;
      const nameVal = document.getElementById('join-display-name')?.value?.trim() || 'Đồng nghiệp';
      const pinVal = document.getElementById('join-pin-input')?.value?.trim() || '';
      const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const wsUrl = `${proto}//${window.location.host}/ws/${encodeURIComponent(roomId)}`;
      try {
        await connectGridToLanRoom(wsUrl, roomId, pinVal, nameVal);
        joinDialog?.close();
        showToast(`Đã kết nối phòng cộng tác "${roomId}".`, 'success');
      } catch (err) {
        if (joinErr) {
          joinErr.textContent = err.message || 'Mã PIN không đúng hoặc phòng đã đóng. Kiểm tra lại mã PIN 6 số.';
          joinErr.hidden = false;
        }
      }
    });
  }
}

bootstrap().catch((err) => {
  const toastEl = document.getElementById('rs-toast');
  if (toastEl) {
    toastEl.textContent = `Không khởi tạo được giao diện bảng tính: ${err instanceof Error ? err.message : String(err)}`;
    toastEl.dataset.tone = 'error';
    toastEl.hidden = false;
  }
});
