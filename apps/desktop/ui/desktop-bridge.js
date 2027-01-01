/**
 * RSpreadsheet Standalone Desktop UI Bridge (`apps/desktop/ui/desktop-bridge.js`)
 *
 * Connects the Warm Stone multi-tab Desktop shell + `<r-spreadsheet>` (`@rspreadsheet/core` +
 * `@rspreadsheet/wasm` 506 Excel 365 functions + `@rspreadsheet/collab` LAN CRDT) to the native
 * Rust `wry`/`tao` host over `window.ipc.postMessage(JSON.stringify(...))` and zero-copy
 * WebView2 `CoreWebView2SharedBuffer` (`sharedbufferreceived`), with automatic Web-Colleague
 * join fallback when opened over `http://<lan-ip>:<port>/s/<room>`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  SUPPORTED_LOCALES,
  applyWorkbookTemplate,
  defineSpreadsheetElement,
  formatCollabProtocolMismatchError,
  getChromeMessages,
  normalizeSupportedLocale,
} from '@rspreadsheet/core';
import { LanCollabClient } from '@rspreadsheet/collab';
import { formatDesktopError } from './errors.js';
import {
  callHostRpc,
  canManagePerTabWasmSessions,
  createDesktopWasmBackend,
  createPlaceholderBackend,
  ensurePerTabWasmSupport,
  isDesktopWasmLoaded,
  isNativeDesktopHost,
  listWorkbookTemplates,
  pendingRequests,
  resolveLocalizedTemplateCopy,
  webview,
} from './host.js';
import {
  DESKTOP_LOCALE_STORAGE_KEY,
  DESKTOP_MESSAGES,
  detectInitialDesktopLocaleInfo,
  loadDesktopLocalePack,
} from './messages.js';
import { createPrintDialog } from './print-dialog.js';
import { createRecoveryBanners } from './recovery-banners.js';
import { createSaveDialogs, mergeUnsupportedReports } from './save-dialogs.js';
import { createStartScreen } from './start-screen.js';
import { applyStaticTexts } from './static-texts.js';
import {
  base64ToUint8,
  copyTextToClipboard,
  normalizeDesktopDisplayPath,
  setElementText,
  tryAsyncBestEffort,
  tryDesktopProbe,
  uint8ToBase64,
} from './util.js';

async function bootstrap() {
  defineSpreadsheetElement('r-spreadsheet');

  const el = document.getElementById('rs-host');
  const tabListEl = document.getElementById('rs-doc-tabs');
  const toastEl = document.getElementById('rs-toast');

  const lanDialog = document.getElementById('rs-lan-dialog');
  const lanInactivePanel = document.getElementById('lan-inactive-panel');
  const lanActivePanel = document.getElementById('lan-active-panel');
  const lanQrBox = document.getElementById('lan-qr-box');
  const lanUrlInput = document.getElementById('lan-url-input');
  const lanPinDisplay = document.getElementById('lan-pin-display');
  const lanPeerSummary = document.getElementById('lan-peer-summary');

  const printDialog = document.getElementById('rs-print-dialog');
  const saveWarningDialog = document.getElementById('rs-save-warning-dialog');
  const confirmDialog = document.getElementById('rs-confirm-dialog');
  const localeSelectEl = document.getElementById('rs-locale-select');
  const startScreenEl = document.getElementById('rs-start-screen');
  const templateTriggerBtn = document.getElementById('btn-template-gallery');
  const startErrorEl = document.getElementById('rs-start-error');
  const startBackBtn = document.getElementById('btn-start-back');
  const startDonateBtn = document.getElementById('btn-start-donate');
  const donateDialog = document.getElementById('rs-donate-dialog');
  const donateQrBox = document.getElementById('donate-vietqr-box');

  const initialLocaleInfo = detectInitialDesktopLocaleInfo(el);
  let currentLocale = initialLocaleInfo.locale;
  const hasExplicitInitialLocale = initialLocaleInfo.explicit;
  const l10n = () => DESKTOP_MESSAGES[currentLocale] || DESKTOP_MESSAGES['en-US'];

  const supportedLocaleList =
    typeof SUPPORTED_LOCALES !== 'undefined' && Array.isArray(SUPPORTED_LOCALES)
      ? SUPPORTED_LOCALES
      : null;
  if (localeSelectEl && typeof document.createElement === 'function' && supportedLocaleList) {
    const existingValues = new Set(
      Array.from(localeSelectEl.options ?? []).map((opt) => opt.value),
    );
    if (existingValues.size < supportedLocaleList.length) {
      localeSelectEl.innerHTML = '';
      for (const entry of supportedLocaleList) {
        const opt = document.createElement('option');
        opt.value = entry.code;
        opt.textContent = entry.nativeName;
        localeSelectEl.appendChild(opt);
      }
    }
  }

  let currentTheme = 'light';
  let lastLanStatus = null;
  let tabs = [];
  /** Tab currently selected in the top tab bar (`DocumentManager.active_tab`). */
  let selectedTabId = null;
  /** Tab whose backend is ACTUALLY attached and fully hydrated on `<r-spreadsheet>`. */
  let mountedTabId = null;
  /** Latest tab targeted by an explicit user/host focus transition after initial boot. */
  let desiredSelectedTabId = null;
  let pendingSwitchTargetTabId = null;
  let pendingSwitchGen = 0;
  let hasExplicitSelectionAfterBoot = false;
  const closingTabsInFlight = new Set();
  /** Tab currently running async `loadBytes` / `loadSharedBufferChunks` hydration, if any. */
  let hydratingTabId = null;
  const activeHydrationByTab = new Map();
  let hydrationLockedReadOnly = false;
  let externalReadOnlyPreserved = Boolean(el?.hasAttribute?.('readonly'));
  let suppressDirtyDepth = 0;
  let tabTransitionChain = Promise.resolve();
  let tabLoadGeneration = 0;
  const TAB_ANNOUNCEMENT_TIMEOUT_MS = 10_000;
  const tabAnnouncementChecks = new Set();
  let consecutiveAutosaveFailures = 0;
  let autosaveTimer = null;
  let autosaveIdleId = null;
  let toastTimer = null;
  let lastPersistentErrorPayload = null;
  let hostLoadingDepth = 0;
  let lanPollTimer = null;
  let lanPollInFlight = false;
  let dialogInFlight = false;
  const savingTabsInFlight = new Set();
  let hostWindowFocused = true;
  let activeCollabClient = null;
  let detachCollabFn = null;
  let lanSharedSession = null;
  let closeInFlight = false;
  let recentFiles = [];
  let startScreenOverlayOpen = false;
  let templateCreationBusy = false;
  let ipcToken = null;
  let lastExportMs = 0;
  const tabSavedContentVersion = new Map();
  const tabEditSeq = new Map();
  const tabSavedEditSeq = new Map();
  const tabFlushedRecoveryEditSeq = new Map();
  const tabNeedsFullRecoverySnapshot = new Set();
  // Positions in the undo history (`undoDepth`) that replaying the journal over its base can reach:
  // `low` where the base was taken, `high` after the last edit; `at` is the current one.
  const tabJournalHistory = new Map();
  const tabPendingJournaledUndoRedo = new Set();
  const tabSnapshotSeq = new Map();
  const tabUnsupportedReports = new Map();
  const tabViewFlagsSnapshot = new Map();
  const tabStagedJournalOps = new Map();
  /** Live per-tab `{ tabId, backend: WasmBackendAdapter, viewState, unsubEdits, hasDirectEditSub }` registry. */
  const tabSessions = new Map();
  let disposedTabEngineCount = 0;
  let inFlightRecoveryUpload = null; // { tabId, seq, versionAtExport, editSeqAtExport, controller, promise }

  const setDialogBusy = (busy) => {
    dialogInFlight = busy;
    syncAnimationsPaused();
  };
  const locale = () => currentLocale;
  const startScreen = createStartScreen({
    l10n,
    locale,
    isBusy: () => dialogInFlight,
    openRecentFile: handleOpenRecentFile,
    removeRecentFile: handleRemoveRecentFile,
    createFromTemplate: handleCreateFromTemplate,
  });
  const { promptSaveWarning, confirmCloseUnsaved, ...saveDialogs } = createSaveDialogs({
    l10n,
    formatBadgeOf: (tabId) => tabs.find((t) => t.tabId === tabId)?.formatBadge,
  });
  const recovery = createRecoveryBanners({
    l10n,
    openDelivery,
    openRecentFile: handleOpenRecentFile,
    showToast,
    presentError: presentDesktopError,
    focusGrid: focusMountedSpreadsheetGrid,
  });
  const printing = createPrintDialog({
    el,
    l10n,
    locale,
    theme: () => currentTheme,
    selectedTabId: () => selectedTabId,
    documentTitle: () => tabs.find((t) => t.tabId === selectedTabId)?.title || 'RSpreadsheet',
    isBusy: () => dialogInFlight,
    setBusy: setDialogBusy,
    onPrintModeChange: syncAnimationsPaused,
    focusGrid: focusMountedSpreadsheetGrid,
    showToast,
    presentError: presentDesktopError,
  });

  /**
   * `PostSharedBufferToScript` and `PostWebMessageAsJson` have no order between them: the bytes of a
   * newly opened tab can arrive before the message that lists it. Resolves once the tab is listed, or
   * after `TAB_ANNOUNCEMENT_TIMEOUT_MS` for a tab that no longer exists.
   */
  function waitForTabAnnouncement(tabId) {
    if (tabs.some((t) => t?.tabId === tabId)) return Promise.resolve();
    return new Promise((resolve) => {
      const done = () => {
        clearTimeout(timer);
        tabAnnouncementChecks.delete(check);
        resolve();
      };
      const check = () => {
        if (tabs.some((t) => t?.tabId === tabId)) done();
      };
      const timer = setTimeout(done, TAB_ANNOUNCEMENT_TIMEOUT_MS);
      tabAnnouncementChecks.add(check);
    });
  }

  function isStaleHostTabDelivery(incomingTabId) {
    if (typeof incomingTabId !== 'number') return true;
    if (closingTabsInFlight.has(incomingTabId)) return true;
    if (!tabs.some((t) => t?.tabId === incomingTabId)) return true;
    if (pendingSwitchTargetTabId !== null && incomingTabId !== pendingSwitchTargetTabId) {
      return true;
    }
    if (
      hasExplicitSelectionAfterBoot &&
      desiredSelectedTabId !== null &&
      incomingTabId !== desiredSelectedTabId
    ) {
      return true;
    }
    return false;
  }

  function isTabHydrating() {
    return Boolean(
      hydratingTabId !== null ||
        activeHydrationByTab.size > 0 ||
        (selectedTabId !== null && mountedTabId !== selectedTabId),
    );
  }

  function syncGridHydrationLock() {
    if (!el) return;
    const shouldLock = Boolean(
      selectedTabId !== null &&
        (mountedTabId !== selectedTabId ||
          hydratingTabId !== null ||
          activeHydrationByTab.has(selectedTabId)),
    );
    if (shouldLock) {
      if (!hydrationLockedReadOnly) {
        externalReadOnlyPreserved = Boolean(el.hasAttribute?.('readonly'));
        hydrationLockedReadOnly = true;
      }
      if (!el.hasAttribute?.('readonly')) {
        el.setAttribute?.('readonly', '');
      }
    } else if (hydrationLockedReadOnly) {
      hydrationLockedReadOnly = false;
      if (!externalReadOnlyPreserved) {
        el.removeAttribute?.('readonly');
      }
    }
  }

  function trackTabHydration(tabId, promise) {
    if (typeof tabId !== 'number') return promise;
    hydratingTabId = tabId;
    activeHydrationByTab.set(tabId, promise);
    syncGridHydrationLock();
    const cleanup = () => {
      if (activeHydrationByTab.get(tabId) === promise) {
        activeHydrationByTab.delete(tabId);
      }
      if (hydratingTabId === tabId) {
        hydratingTabId = null;
      }
      syncGridHydrationLock();
      if (tabId === mountedTabId) {
        focusMountedSpreadsheetGrid();
      }
    };
    promise.then(cleanup, cleanup);
    return promise;
  }

  function isAnyModalDialogOpen() {
    if (dialogInFlight) return true;
    if (
      lanDialog?.open ||
      printDialog?.open ||
      saveWarningDialog?.open ||
      confirmDialog?.open ||
      donateDialog?.open ||
      document.getElementById('rs-join-lan-dialog')?.open
    ) {
      return true;
    }
    return Boolean(document.querySelector?.('dialog[open]'));
  }

  function focusMountedSpreadsheetGrid() {
    if (
      !el ||
      startScreenOverlayOpen ||
      printing.isPrinting() ||
      isAnyModalDialogOpen() ||
      selectedTabId === null ||
      mountedTabId !== selectedTabId ||
      isTabHydrating()
    ) {
      return;
    }
    tryDesktopProbe(() => el.focus?.({ preventScroll: true }));
    tryDesktopProbe(() => el.cellMirrorElement?.focus?.({ preventScroll: true }));
  }

  function tryCommitMountedGridEdit() {
    if (mountedTabId === null || mountedTabId !== selectedTabId || isTabHydrating()) {
      return true;
    }
    if (typeof el?.commitActiveEdit === 'function') {
      return el.commitActiveEdit() !== false;
    }
    const ic = el?.inputController;
    if (ic?.isEditing) {
      ic.commitEdit?.();
      return !ic.isEditing;
    }
    return true;
  }

  function findOwnerTabIdForBackend(backendInstance) {
    if (!backendInstance) return null;
    for (const [tid, session] of tabSessions.entries()) {
      if (session?.backend === backendInstance) {
        return tid;
      }
    }
    return null;
  }

  function registerTabSession(tabId, backendInstance, viewState = null) {
    const prev = tabSessions.get(tabId);
    if (prev?.unsubEdits) {
      tryDesktopProbe(() => prev.unsubEdits());
    }
    let unsubEdits = null;
    let hasDirectEditSub = false;
    if (backendInstance && typeof backendInstance.subscribeEdits === 'function') {
      hasDirectEditSub = true;
      unsubEdits = backendInstance.subscribeEdits((edit) => {
        handleTabBackendEdit(tabId, backendInstance, edit);
      });
    }
    tabSessions.set(tabId, {
      tabId,
      backend: backendInstance,
      viewState,
      unsubEdits,
      hasDirectEditSub,
    });
    return prev;
  }

  function unmountGridTabImmediate(closingTabId) {
    if (mountedTabId !== closingTabId) return;
    tryDesktopProbe(() => el?.inputController?.cancelEdit?.());
    mountedTabId = null;
    const placeholder = createPlaceholderBackend(currentLocale);
    if (placeholder) {
      attachElementToBackend(placeholder, null);
    } else if (el) {
      el.backend = null;
    }
    syncGridHydrationLock();
  }

  function getBackendForTab(tabId = mountedTabId) {
    if (typeof tabId !== 'number') {
      return null;
    }
    const session = tabSessions.get(tabId);
    if (session?.backend && !session.backend.isDisposed) {
      return session.backend;
    }
    if (
      mountedTabId === tabId &&
      tabSessions.size === 0 &&
      el?.backend &&
      el.backend.kind !== 'standalone-light'
    ) {
      return el.backend;
    }
    return null;
  }

  function getTabStagedOps(tabId) {
    if (typeof tabId !== 'number') return [];
    let list = tabStagedJournalOps.get(tabId);
    if (!list) {
      list = [];
      tabStagedJournalOps.set(tabId, list);
    }
    return list;
  }

  function clearTabStagedOps(tabId) {
    if (typeof tabId === 'number') {
      tabStagedJournalOps.delete(tabId);
    }
  }

  function saveActiveTabViewState(targetTabId = mountedTabId) {
    if (typeof targetTabId !== 'number') return;
    const session = tabSessions.get(targetTabId);
    if (!session || el?.backend !== session.backend) return;
    if (typeof el?.captureViewState === 'function') {
      session.viewState = el.captureViewState();
    }
  }

  function isBackendTrackedByLiveTabSession(backendInstance) {
    if (!backendInstance) return false;
    for (const session of tabSessions.values()) {
      if (session?.backend === backendInstance) {
        return true;
      }
    }
    return false;
  }

  function attachElementToBackend(nextBackend, viewState = null) {
    if (!el || !nextBackend) return;
    const prevMounted = el.backend ?? null;
    if (typeof el.attachBackend === 'function') {
      el.attachBackend(nextBackend, viewState);
    } else {
      el.backend = nextBackend;
    }
    if (
      prevMounted &&
      prevMounted !== nextBackend &&
      !isBackendTrackedByLiveTabSession(prevMounted)
    ) {
      disposeBackendInstanceSafely(prevMounted);
    }
  }

  let reclaimMemoryTimer = null;
  function scheduleHostMemoryReclaim() {
    if (reclaimMemoryTimer !== null) return;
    reclaimMemoryTimer = setTimeout(() => {
      reclaimMemoryTimer = null;
      if (typeof window.gc === 'function') {
        tryDesktopProbe(() => window.gc());
      }
      if (isNativeDesktopHost) {
        void callHostRpc('app.reclaimMemory', {}, 0).catch(() => {});
      }
    }, 60);
  }

  function disposeBackendInstanceSafely(backendInstance) {
    if (!backendInstance || backendInstance.isDisposed) return;
    if (el?.backend === backendInstance) return;
    if (typeof backendInstance.dispose === 'function') {
      backendInstance.dispose();
      disposedTabEngineCount += 1;
    }
  }

  function disposeTabSession(targetTabId) {
    if (typeof targetTabId !== 'number') return;
    const session = tabSessions.get(targetTabId);
    if (session?.unsubEdits) {
      tryDesktopProbe(() => session.unsubEdits());
    }
    tabSessions.delete(targetTabId);
    clearTabStagedOps(targetTabId);
    tabSavedContentVersion.delete(targetTabId);
    tabEditSeq.delete(targetTabId);
    tabSavedEditSeq.delete(targetTabId);
    tabFlushedRecoveryEditSeq.delete(targetTabId);
    tabNeedsFullRecoverySnapshot.delete(targetTabId);
    tabJournalHistory.delete(targetTabId);
    tabPendingJournaledUndoRedo.delete(targetTabId);
    tabSnapshotSeq.delete(targetTabId);
    tabUnsupportedReports.delete(targetTabId);
    tabViewFlagsSnapshot.delete(targetTabId);
    savingTabsInFlight.delete(targetTabId);
    if (session?.backend) {
      disposeBackendInstanceSafely(session.backend);
      scheduleHostMemoryReclaim();
    }
  }

  function pruneOrphanedTabSessions() {
    if (!Array.isArray(tabs) || tabSessions.size === 0) return;
    const liveIds = new Set(
      tabs.map((t) => t?.tabId).filter((id) => typeof id === 'number'),
    );
    for (const [tid, session] of [...tabSessions.entries()]) {
      if (!liveIds.has(tid) && el?.backend !== session?.backend) {
        disposeTabSession(tid);
      }
    }
  }

  function isStartScreenVisible() {
    return Boolean(startScreenEl && !startScreenEl.hidden);
  }

  window.__rsGetMultiTabDiagnostics = () => ({
    activeTabId: selectedTabId,
    loadedTabId: mountedTabId,
    selectedTabId,
    mountedTabId,
    hydratingTabId,
    isHydrating: isTabHydrating(),
    liveSessionTabIds: [...tabSessions.keys()],
    liveSessionCount: tabSessions.size,
    disposedTabEngineCount,
    wasmLoaded: isDesktopWasmLoaded(),
    startScreenVisible: isStartScreenVisible(),
    recentCount: recentFiles.length,
  });

  function syncWorkspaceChromeState() {
    const hasOpenTabs = tabs.length > 0 && selectedTabId !== null;
    if (!hasOpenTabs) {
      startScreenOverlayOpen = false;
    }
    const showStart = !hasOpenTabs || startScreenOverlayOpen;
    const topbarEl = document.getElementById('rs-desktop-topbar');
    if (topbarEl) {
      topbarEl.setAttribute?.('data-has-tabs', hasOpenTabs ? 'true' : 'false');
    }
    if (startScreenEl) {
      startScreenEl.hidden = !showStart;
    }
    if (startErrorEl && !showStart) {
      startErrorEl.hidden = true;
    }
    if (startBackBtn) {
      startBackBtn.hidden = !hasOpenTabs;
    }
    if (templateTriggerBtn) {
      templateTriggerBtn.dataset.active = showStart ? 'true' : 'false';
      templateTriggerBtn.setAttribute?.('aria-expanded', showStart ? 'true' : 'false');
    }
    if (el) {
      if (showStart) {
        el.setAttribute?.('aria-hidden', 'true');
      } else {
        el.removeAttribute?.('aria-hidden');
      }
    }
  }

  function snapshotTabUnsupportedReport(tabId) {
    if (typeof tabId !== 'number') return;
    const targetBackend = getBackendForTab(tabId);
    const live =
      targetBackend && typeof targetBackend.getUnsupportedContent === 'function'
        ? targetBackend.getUnsupportedContent()
        : tabId === mountedTabId
          ? el.getUnsupportedContent?.()
          : null;
    if (live?.hasUnsupported) {
      const merged = mergeUnsupportedReports(tabUnsupportedReports.get(tabId) || null, live);
      if (merged?.hasUnsupported) {
        tabUnsupportedReports.set(tabId, merged);
      }
    }
  }

  function snapshotActiveViewFlags(tabId = mountedTabId) {
    try {
      const targetBackend = getBackendForTab(tabId);
      const sheets = targetBackend?.listSheets?.();
      if (!Array.isArray(sheets)) return '';
      return sheets
        .map((s) => {
          const flags = targetBackend?.getSheetViewFlags?.(s.index) || {
            showGridlines: true,
            showFormulas: false,
          };
          return `${s.id}:${flags.showGridlines ? 1 : 0}:${flags.showFormulas ? 1 : 0}`;
        })
        .join('|');
    } catch {
      return '';
    }
  }

  function syncAnimationsPaused() {
    const paused = dialogInFlight || !hostWindowFocused || printing.isPrinting();
    el.setAnimationsPaused?.(paused);
  }

  window.__rsHostSetFocused = (focused) => {
    hostWindowFocused = Boolean(focused);
    if (!hostWindowFocused) {
      tryDesktopProbe(() => el?.cancelActivePointerInteraction?.());
      tryDesktopProbe(() => el?.inputController?.cancelActivePointerInteraction?.());
    }
    syncAnimationsPaused();
  };

  function currentContentVersion(tabId = mountedTabId) {
    const targetBackend = getBackendForTab(tabId);
    const v = targetBackend?.getContentVersion?.();
    return typeof v === 'number' && Number.isFinite(v) ? v : null;
  }

  function advanceTabSavedContentVersion(tabId, version) {
    if (typeof tabId !== 'number' || typeof version !== 'number' || !Number.isFinite(version)) {
      return;
    }
    const prev = tabSavedContentVersion.get(tabId);
    if (prev === undefined || version > prev) {
      tabSavedContentVersion.set(tabId, version);
    }
  }

  function advanceTabFlushedRecoverySeq(tabId, editSeq) {
    if (typeof tabId !== 'number' || typeof editSeq !== 'number' || !Number.isFinite(editSeq)) {
      return;
    }
    const prev = tabFlushedRecoveryEditSeq.get(tabId) || 0;
    if (editSeq > prev) {
      tabFlushedRecoveryEditSeq.set(tabId, editSeq);
    }
  }

  function isTabDirtyByEditSeq(tabId) {
    if (typeof tabId !== 'number') return false;
    return (tabEditSeq.get(tabId) || 0) !== (tabSavedEditSeq.get(tabId) || 0);
  }

  function hasUnflushedRecoveryEditSeq(tabId) {
    if (typeof tabId !== 'number') return false;
    if (tabNeedsFullRecoverySnapshot.has(tabId)) return true;
    return (tabFlushedRecoveryEditSeq.get(tabId) || 0) < (tabEditSeq.get(tabId) || 0);
  }

  function nextTabSnapshotSeq(tabId) {
    const next = (tabSnapshotSeq.get(tabId) || 0) + 1;
    tabSnapshotSeq.set(tabId, next);
    return next;
  }

  async function settleInFlightRecoveryUpload({ tabId = null, abort = false } = {}) {
    const active = inFlightRecoveryUpload;
    if (!active) return;
    if (tabId !== null && active.tabId !== tabId) return;
    if (abort) {
      tryDesktopProbe(() => active.controller?.abort());
    }
    await tryAsyncBestEffort(() => active.promise);
  }

  function hasUnsavedVersionChange(tabId) {
    if (hasUnflushedRecoveryEditSeq(tabId)) return true;
    const ver = currentContentVersion(tabId);
    if (ver === null) return true;
    return tabSavedContentVersion.get(tabId) !== ver;
  }

  function cancelScheduledAutosave() {
    if (autosaveTimer !== null) {
      clearTimeout(autosaveTimer);
      autosaveTimer = null;
    }
    if (autosaveIdleId !== null) {
      if (typeof window.cancelIdleCallback === 'function') {
        window.cancelIdleCallback(autosaveIdleId);
      } else {
        clearTimeout(autosaveIdleId);
      }
      autosaveIdleId = null;
    }
  }

  function isSuppressingDirty() {
    return suppressDirtyDepth > 0;
  }

  function enqueueTabTransition(task) {
    const run = tabTransitionChain.then(task, task);
    tabTransitionChain = run.catch(() => {});
    return run;
  }

  function applyLocale(nextLocale, persist = true, notifyHost = true) {
    currentLocale = normalizeSupportedLocale(nextLocale);
    if (!DESKTOP_MESSAGES[currentLocale]) {
      const targetLocale = currentLocale;
      void loadDesktopLocalePack(targetLocale).then(() => {
        if (currentLocale === targetLocale && DESKTOP_MESSAGES[targetLocale]) {
          applyLocale(targetLocale, false, false);
        }
      });
    }
    const m = l10n();
    if (el && el.getAttribute?.('locale') !== currentLocale) {
      el.setAttribute('locale', currentLocale);
    }
    for (const session of tabSessions.values()) {
      if (session?.backend && session.backend !== el?.backend) {
        session.backend.setLocale?.(currentLocale);
      }
    }
    if (document.documentElement) {
      document.documentElement.lang = currentLocale;
    }
    if (localeSelectEl) {
      localeSelectEl.value = currentLocale;
      localeSelectEl.setAttribute?.('aria-label', m.localeAria);
      localeSelectEl.title = m.localeAria;
    }
    if (persist) {
      tryDesktopProbe(() => window.localStorage?.setItem(DESKTOP_LOCALE_STORAGE_KEY, currentLocale));
    }
    if (notifyHost && isNativeDesktopHost) {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    }

    applyStaticTexts(m);
    if (el && !window.location?.pathname?.startsWith?.('/s/')) {
      el.hostFileMenuItems = [
        { action: 'about-donate', label: m.aboutDonateMenu, icon: 'heart' },
      ];
    }
    printing.refreshTexts();
    saveDialogs.refreshTexts();

    renderTabBar();
    startScreen.renderRecentFiles(recentFiles);
    startScreen.renderTemplateGallery();
    syncWorkspaceChromeState();
    recovery.render();
    updateLanUi(lastLanStatus || { active: false });
    hideToast();
    if (lastPersistentErrorPayload) {
      const bannerVisible =
        startErrorEl?.hidden === false ||
        el?.shadowRoot?.querySelector?.('.rs-error-banner')?.hidden === false;
      if (bannerVisible) {
        const formatted = formatDesktopError(lastPersistentErrorPayload, l10n().errGenericApp, l10n());
        if (formatted.persistent) {
          showPersistentError(formatted.text);
        }
      } else {
        lastPersistentErrorPayload = null;
      }
    }
  }

  if (el && el.getAttribute?.('locale') !== currentLocale) {
    el.setAttribute('locale', currentLocale);
  }
  const initialPlaceholder = createPlaceholderBackend(currentLocale);
  if (initialPlaceholder && !el?.backend) {
    el.backend = initialPlaceholder;
  }
  applyLocale(currentLocale, false, false);
  syncAnimationsPaused();

  function hideToast() {
    if (toastTimer) {
      clearTimeout(toastTimer);
      toastTimer = null;
    }
    if (toastEl) {
      toastEl.hidden = true;
    }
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

  function beginHostLoadingIndicator(fileName) {
    hostLoadingDepth += 1;
    el.beginLoadingIndicator?.(fileName);
  }

  function releaseHostLoadingIndicator(all = false) {
    if (all) {
      while (hostLoadingDepth > 0) {
        hostLoadingDepth -= 1;
        el.endLoadingIndicator?.(false);
      }
      return;
    }
    if (hostLoadingDepth > 0) {
      hostLoadingDepth -= 1;
      el.endLoadingIndicator?.(false);
    }
  }

  function showPersistentError(text) {
    if (startErrorEl && isStartScreenVisible()) {
      setElementText('rs-start-error-text', text);
      startErrorEl.hidden = false;
    } else {
      el.showErrorMessage?.(text);
    }
  }

  function presentDesktopError(payloadOrErr, fallback) {
    const formatted = formatDesktopError(payloadOrErr, fallback, l10n());
    if (formatted.persistent) {
      lastPersistentErrorPayload = {
        code: payloadOrErr?.code,
        details: payloadOrErr?.details,
        message: payloadOrErr?.message,
      };
      hideToast();
      showPersistentError(formatted.text);
    } else {
      showToast(formatted.text, 'error');
    }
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
      const hideSun = currentTheme !== 'dark';
      const hideMoon = currentTheme === 'dark';
      sun.hidden = hideSun;
      moon.hidden = hideMoon;
      if (hideSun) sun.setAttribute('hidden', '');
      else if (typeof sun.removeAttribute === 'function') sun.removeAttribute('hidden');
      if (hideMoon) moon.setAttribute('hidden', '');
      else if (typeof moon.removeAttribute === 'function') moon.removeAttribute('hidden');
    }

    if (notifyHost && isNativeDesktopHost) {
      void callHostRpc('app.setTheme', { theme: currentTheme }).catch(() => {});
    }
  }

  function renderTabBar() {
    if (!tabListEl) return;
    tabListEl.innerHTML = '';
    let activeBtn = null;

    for (const tab of tabs) {
      const isSelected = tab.tabId === selectedTabId;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rs-doc-tab';
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-selected', isSelected ? 'true' : 'false');
      btn.dataset.tabId = String(tab.tabId);
      btn.title = tab.filePath ? normalizeDesktopDisplayPath(tab.filePath) : tab.title;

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
        dot.title = l10n().dirtyTooltip;
        btn.appendChild(dot);
      }

      const closeSpan = document.createElement('span');
      closeSpan.className = 'rs-tab-close';
      closeSpan.setAttribute('role', 'button');
      closeSpan.setAttribute('tabindex', '0');
      closeSpan.setAttribute('aria-label', l10n().closeTabAria(tab.title));
      closeSpan.innerHTML =
        '<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';

      closeSpan.addEventListener('click', (ev) => {
        ev.stopPropagation();
        if (dialogInFlight) return;
        void closeTab(tab.tabId);
      });
      closeSpan.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          ev.stopPropagation();
          if (dialogInFlight) return;
          void closeTab(tab.tabId);
        }
      });

      btn.addEventListener('click', () => {
        if (dialogInFlight) return;
        if (tab.tabId !== selectedTabId) {
          void switchToTab(tab.tabId);
        } else {
          focusMountedSpreadsheetGrid();
        }
      });

      btn.appendChild(closeSpan);
      tabListEl.appendChild(btn);
      if (isSelected) {
        activeBtn = btn;
      }
    }

    activeBtn?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
  }

  function canUseIncrementalJournal(tabId = mountedTabId) {
    const targetBackend = getBackendForTab(tabId);
    return typeof targetBackend?.drainRecoveryJournal === 'function';
  }

  function canUseHydratedRswbExport(tabId = mountedTabId) {
    const targetBackend = getBackendForTab(tabId);
    const hasExporter =
      typeof targetBackend?.exportRswb === 'function' ||
      (tabId === mountedTabId &&
        tabSessions.size === 0 &&
        el?.backend?.kind !== 'standalone-light' &&
        typeof el.exportRswb === 'function');
    return Boolean(
      ipcToken &&
        typeof fetch === 'function' &&
        window.location?.protocol !== 'file:' &&
        hasExporter,
    );
  }

  function createUnmountedTabExportError(tabId) {
    const err = new Error(`Tab #${tabId ?? 'none'} is not hydrated on the grid yet.`);
    err.code = 'TAB_HYDRATING';
    return err;
  }

  async function exportCurrentXlsxBytes(tabId = mountedTabId) {
    if (typeof tabId !== 'number') {
      throw createUnmountedTabExportError(tabId);
    }
    const now =
      typeof performance !== 'undefined' && typeof performance.now === 'function'
        ? () => performance.now()
        : () => Date.now();
    const t0 = now();
    const targetBackend = getBackendForTab(tabId);
    let bytes;
    if (targetBackend && typeof targetBackend.saveXlsx === 'function') {
      bytes = await targetBackend.saveXlsx();
    } else if (
      mountedTabId === tabId &&
      tabSessions.size === 0 &&
      el?.backend?.kind !== 'standalone-light' &&
      typeof el?.saveXlsx === 'function'
    ) {
      bytes = await el.saveXlsx();
    } else {
      throw createUnmountedTabExportError(tabId);
    }
    lastExportMs = Math.max(0, now() - t0);
    return bytes;
  }

  async function exportCurrentRswbOrXlsxBytes(tabId = mountedTabId) {
    if (typeof tabId !== 'number') {
      throw createUnmountedTabExportError(tabId);
    }
    const now =
      typeof performance !== 'undefined' && typeof performance.now === 'function'
        ? () => performance.now()
        : () => Date.now();
    const t0 = now();
    const targetBackend = getBackendForTab(tabId);
    let bytes;
    if (targetBackend && (typeof targetBackend.exportRswb === 'function' || typeof targetBackend.saveXlsx === 'function')) {
      bytes =
        typeof targetBackend.exportRswb === 'function'
          ? await targetBackend.exportRswb()
          : await targetBackend.saveXlsx();
    } else if (
      mountedTabId === tabId &&
      tabSessions.size === 0 &&
      el?.backend?.kind !== 'standalone-light'
    ) {
      bytes =
        typeof el.exportRswb === 'function' ? await el.exportRswb() : await el.saveXlsx();
    } else {
      throw createUnmountedTabExportError(tabId);
    }
    lastExportMs = Math.max(0, now() - t0);
    return bytes;
  }

  async function exportCurrentXlsxBase64(tabId = mountedTabId) {
    const bytes = await exportCurrentXlsxBytes(tabId);
    return uint8ToBase64(bytes);
  }

  /**
   * Exports flat hydrated `RSWB\x01` bytes (0 DEFLATE on UI thread!) and stages them via binary
   * `POST /__ipc/stage-payload` (0 Base64 / 0 JSON-RPC bloat!), falling back to `xlsxBase64`
   * automatically in headless/mock environments.
   */
  async function exportRpcWorkbookPayloadParams(tabId, seq) {
    if (canUseHydratedRswbExport(tabId)) {
      try {
        const rswbBytes = await exportCurrentRswbOrXlsxBytes(tabId);
        const url = `/__ipc/stage-payload?tabId=${encodeURIComponent(String(tabId))}&seq=${encodeURIComponent(String(seq))}`;
        const resp = await fetch(url, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/octet-stream',
            'X-RS-IPC-Token': ipcToken,
          },
          body: rswbBytes,
        });
        if (resp.ok) {
          return { useStagedPayload: true };
        }
      } catch {
        return { xlsxBase64: await exportCurrentXlsxBase64(tabId) };
      }
    }
    return { xlsxBase64: await exportCurrentXlsxBase64(tabId) };
  }

  function resetTabJournalHistory(tabId, replayedOps = null) {
    if (typeof tabId !== 'number') return;
    const at = getBackendForTab(tabId)?.undoDepth?.();
    // After a replay everything the engine can undo or redo came from the journal itself.
    const replayed = Array.isArray(replayedOps) && replayedOps.length > 0;
    tabJournalHistory.set(tabId, replayed ? { low: 0, high: Infinity, at } : { low: at, high: at, at });
    tabPendingJournaledUndoRedo.delete(tabId);
  }

  async function flushIncrementalOrSnapshotRecovery(tabId, seq, versionAtExport = null) {
    const targetBackend = getBackendForTab(tabId);
    const editSeqAtExport = tabEditSeq.get(tabId) || 0;
    if (!canUseIncrementalJournal(tabId) || !targetBackend) {
      const bytes = await exportCurrentXlsxBytes(tabId);
      if (seq < (tabSnapshotSeq.get(tabId) || 0)) {
        return { staleIgnored: true };
      }
      return uploadRecoveryBytes(tabId, bytes, seq, versionAtExport);
    }

    const drained = targetBackend.drainRecoveryJournal();
    const stagedOps = getTabStagedOps(tabId);
    if (drained.ops?.length > 0) {
      stagedOps.push(...drained.ops);
    }
    // In-journal Undo/Redo (`{ m: 'undo' }`, `{ m: 'redo' }`) replays deterministically in < 0.05 ms
    // via `recovery.appendJournal` without dumping 115 MB RSWB! Full snapshot is only needed when the
    // journal ring buffer overflowed (`!drained.complete`), when undoing/redoing across a prior save/snapshot
    // boundary (`tabNeedsFullRecoverySnapshot`), or if a mock backend omitted journal ops for undo/redo.
    const missingUndoRedoJournalOp =
      tabPendingJournaledUndoRedo.has(tabId) && stagedOps.length === 0;
    const forceFullSnapshot =
      !drained.complete ||
      tabNeedsFullRecoverySnapshot.has(tabId) ||
      missingUndoRedoJournalOp;

    if (forceFullSnapshot) {
      clearTabStagedOps(tabId);
      tabPendingJournaledUndoRedo.delete(tabId);
      const bytes = await exportCurrentRswbOrXlsxBytes(tabId);
      if (seq < (tabSnapshotSeq.get(tabId) || 0)) {
        tabNeedsFullRecoverySnapshot.add(tabId);
        return { staleIgnored: true };
      }
      const res = await uploadRecoveryBytes(tabId, bytes, seq, versionAtExport);
      if (!res?.staleIgnored) {
        if ((tabEditSeq.get(tabId) || 0) === editSeqAtExport) {
          tabNeedsFullRecoverySnapshot.delete(tabId);
          targetBackend.resetRecoveryJournal?.();
          resetTabJournalHistory(tabId);
        }
      } else {
        tabNeedsFullRecoverySnapshot.add(tabId);
      }
      return res;
    }

    tabPendingJournaledUndoRedo.delete(tabId);
    if (stagedOps.length === 0) {
      return { ok: true, staleIgnored: false, emptyIgnored: true };
    }

    const batchToSend = stagedOps.slice();
    clearTabStagedOps(tabId);
    const activeSheetIndex =
      typeof targetBackend.getActiveSheetIndex === 'function'
        ? targetBackend.getActiveSheetIndex()
        : 0;

    const uploadPromise = callHostRpc('recovery.appendJournal', {
      tabId,
      snapshotSeq: seq,
      activeSheetIndex,
      ops: batchToSend,
    }).catch((err) => {
      if (tabs.some((t) => t.tabId === tabId) && err?.code !== 'TAB_NOT_FOUND') {
        const existing = getTabStagedOps(tabId);
        tabStagedJournalOps.set(tabId, batchToSend.concat(existing));
      }
      throw err;
    });

    const entry = {
      tabId,
      seq,
      versionAtExport,
      editSeqAtExport,
      controller: null,
      promise: uploadPromise,
    };
    inFlightRecoveryUpload = entry;
    try {
      return await uploadPromise;
    } finally {
      if (inFlightRecoveryUpload === entry) {
        inFlightRecoveryUpload = null;
      }
    }
  }

  async function uploadRecoveryBytes(tabId, bytes, seq, versionAtExport = null) {
    if (inFlightRecoveryUpload && inFlightRecoveryUpload.tabId === tabId) {
      await settleInFlightRecoveryUpload({ tabId, abort: true });
    }
    const controller = typeof AbortController === 'function' ? new AbortController() : null;
    const signal = controller ? controller.signal : undefined;

    const runUpload = async () => {
      if (ipcToken && typeof fetch === 'function' && window.location?.protocol !== 'file:') {
        try {
          const url = `/__ipc/recovery-save?tabId=${encodeURIComponent(String(tabId))}&seq=${encodeURIComponent(String(seq))}`;
          const fetchOpts = {
            method: 'POST',
            headers: {
              'Content-Type': 'application/octet-stream',
              'X-RS-IPC-Token': ipcToken,
            },
            body: bytes,
          };
          if (signal) {
            fetchOpts.signal = signal;
          }
          const resp = await fetch(url, fetchOpts);
          if (resp.ok) {
            return await resp.json().catch(() => ({ ok: true }));
          }
          const errBody = await resp.json().catch(() => null);
          const errCode = typeof errBody?.error?.code === 'string' ? errBody.error.code : null;
          if (errCode === 'TAB_NOT_FOUND' || resp.status === 410) {
            const tabGoneErr = new Error(errBody?.error?.message || `Không tìm thấy thẻ #${tabId}.`);
            tabGoneErr.code = 'TAB_NOT_FOUND';
            tabGoneErr.isHttpFailure = true;
            throw tabGoneErr;
          }
          // Fall back to JSON-RPC `recovery.save` only when the binary endpoint itself is absent
          // (plain non-IPC 404/405/501 without a structured IPC error code).
          const isMissingEndpoint =
            !errCode && (resp.status === 404 || resp.status === 405 || resp.status === 501);
          if (!isMissingEndpoint) {
            const msg = errBody?.error?.message || `Recovery upload failed (${resp.status})`;
            const uploadErr = new Error(msg);
            uploadErr.code = errCode || 'RECOVERY_UPLOAD_FAILED';
            uploadErr.isHttpFailure = true;
            throw uploadErr;
          }
        } catch (err) {
          if (err && (err.isHttpFailure || err.name === 'AbortError' || signal?.aborted)) {
            throw err;
          }
          // Fallback to JSON-RPC when custom-protocol binary endpoint is unavailable (e.g. headless harness)
        }
      }
      if (signal?.aborted) {
        const abortErr = new Error('Recovery upload aborted');
        abortErr.name = 'AbortError';
        throw abortErr;
      }
      return callHostRpc('recovery.save', {
        tabId,
        snapshotSeq: seq,
        xlsxBase64: uint8ToBase64(bytes),
      });
    };

    const uploadPromise = runUpload();
    const entry = { tabId, seq, versionAtExport, controller, promise: uploadPromise };
    inFlightRecoveryUpload = entry;
    try {
      return await uploadPromise;
    } finally {
      if (inFlightRecoveryUpload === entry) {
        inFlightRecoveryUpload = null;
      }
    }
  }

  async function flushActiveTabRecoveryIfChanged(targetTabId) {
    if (!isNativeDesktopHost || targetTabId === null || !getBackendForTab(targetTabId)) {
      return false;
    }
    snapshotTabUnsupportedReport(targetTabId);
    if (targetTabId === mountedTabId || targetTabId === selectedTabId) {
      cancelScheduledAutosave();
    }
    if (inFlightRecoveryUpload && inFlightRecoveryUpload.tabId === targetTabId) {
      const sameVersion =
        inFlightRecoveryUpload.versionAtExport !== null &&
        inFlightRecoveryUpload.versionAtExport === currentContentVersion(targetTabId) &&
        inFlightRecoveryUpload.editSeqAtExport === (tabEditSeq.get(targetTabId) || 0);
      await settleInFlightRecoveryUpload({ tabId: targetTabId, abort: !sameVersion });
    }
    const tab = tabs.find((t) => t.tabId === targetTabId);
    const hasPendingStaged = (tabStagedJournalOps.get(targetTabId)?.length ?? 0) > 0;
    const isDirty = Boolean(tab?.dirty || isTabDirtyByEditSeq(targetTabId) || hasPendingStaged);
    if (!tab || !isDirty || (!hasUnsavedVersionChange(targetTabId) && !hasPendingStaged)) {
      return false;
    }
    const versionAtExport = currentContentVersion(targetTabId);
    const editSeqAtExport = tabEditSeq.get(targetTabId) || 0;
    const seq = nextTabSnapshotSeq(targetTabId);
    const res = await flushIncrementalOrSnapshotRecovery(targetTabId, seq, versionAtExport);
    if (!res?.staleIgnored) {
      if (versionAtExport !== null) {
        advanceTabSavedContentVersion(targetTabId, versionAtExport);
      }
      advanceTabFlushedRecoverySeq(targetTabId, editSeqAtExport);
    }
    return true;
  }

  function applyLoadedTabPostState(tabId, journalOps, options = {}) {
    clearTabStagedOps(tabId);
    tabNeedsFullRecoverySnapshot.delete(tabId);
    if (Array.isArray(journalOps) && journalOps.length > 0) {
      if (typeof el.replayRecoveryJournal === 'function') {
        el.replayRecoveryJournal(journalOps);
      } else {
        el.backend?.replayRecoveryJournal?.(journalOps);
      }
    } else {
      el.backend?.resetRecoveryJournal?.();
    }
    resetTabJournalHistory(tabId, journalOps);
    lastPersistentErrorPayload = null;
    if (typeof tabId === 'number') {
      selectedTabId = tabId;
      if (pendingSwitchTargetTabId === null || pendingSwitchTargetTabId === tabId) {
        desiredSelectedTabId = tabId;
      }
      mountedTabId = tabId;
      hydratingTabId = null;
      const tabInfo = tabs.find((t) => t.tabId === tabId);
      const startsDirty = Boolean(options.startsDirty ?? tabInfo?.dirty);
      tabEditSeq.set(tabId, startsDirty ? 1 : 0);
      tabSavedEditSeq.set(tabId, 0);
      tabFlushedRecoveryEditSeq.set(tabId, startsDirty && !options.needsInitialRecoverySeed ? 1 : 0);
      const ver = currentContentVersion(tabId);
      if (ver !== null) {
        tabSavedContentVersion.set(tabId, ver);
      }
      snapshotTabUnsupportedReport(tabId);
      tabViewFlagsSnapshot.set(tabId, snapshotActiveViewFlags(tabId));
    }
    syncGridHydrationLock();
    renderTabBar();
  }

  function activateLiveTabSession(nextTabId) {
    if (typeof nextTabId !== 'number') return false;
    const session = tabSessions.get(nextTabId);
    if (!session || !session.backend || session.backend.isDisposed) return false;
    suppressDirtyDepth += 1;
    try {
      if (el.backend !== session.backend) {
        attachElementToBackend(session.backend, session.viewState);
      }
      lastPersistentErrorPayload = null;
      selectedTabId = nextTabId;
      if (pendingSwitchTargetTabId === null || pendingSwitchTargetTabId === nextTabId) {
        desiredSelectedTabId = nextTabId;
      }
      mountedTabId = nextTabId;
      hydratingTabId = null;
      if (!tabEditSeq.has(nextTabId)) {
        const startsDirty = Boolean(tabs.find((t) => t.tabId === nextTabId)?.dirty);
        tabEditSeq.set(nextTabId, startsDirty ? 1 : 0);
        tabSavedEditSeq.set(nextTabId, 0);
        tabFlushedRecoveryEditSeq.set(nextTabId, startsDirty ? 1 : 0);
      }
      if (!tabSavedContentVersion.has(nextTabId)) {
        const ver = currentContentVersion(nextTabId);
        if (ver !== null) {
          tabSavedContentVersion.set(nextTabId, ver);
        }
      }
      if (!tabViewFlagsSnapshot.has(nextTabId)) {
        tabViewFlagsSnapshot.set(nextTabId, snapshotActiveViewFlags(nextTabId));
      }
      syncGridHydrationLock();
      renderTabBar();
      focusMountedSpreadsheetGrid();
      return true;
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
  }

  async function seedTemplateRecoveryCheckpoint(tabId) {
    if (!isNativeDesktopHost || typeof tabId !== 'number') return;
    const tab = tabs.find((t) => t.tabId === tabId);
    if (tab) {
      tab.dirty = true;
      renderTabBar();
    }
    tabEditSeq.set(tabId, Math.max(1, tabEditSeq.get(tabId) || 0));
    tabSavedEditSeq.set(tabId, 0);
    try {
      const editSeqAtSeed = tabEditSeq.get(tabId) || 1;
      const ver = currentContentVersion(tabId);
      const seq = nextTabSnapshotSeq(tabId);
      const seedBytes = await exportCurrentRswbOrXlsxBytes(tabId);
      const res = await uploadRecoveryBytes(tabId, seedBytes, seq, ver);
      if (!res?.staleIgnored) {
        if (ver !== null) {
          advanceTabSavedContentVersion(tabId, ver);
        }
        advanceTabFlushedRecoverySeq(tabId, editSeqAtSeed);
        if ((tabEditSeq.get(tabId) || 1) === editSeqAtSeed) {
          getBackendForTab(tabId)?.resetRecoveryJournal?.();
          resetTabJournalHistory(tabId);
        }
      }
    } catch (err) {
      console.warn('[desktop-bridge] immediate template recovery seed failed', err);
    }
  }

  async function attachFreshBlankTabSession(nextTabId, templateId = 'blank') {
    await ensurePerTabWasmSupport();
    if (typeof nextTabId !== 'number' || !canManagePerTabWasmSessions()) return false;
    const freshBackend = await createDesktopWasmBackend(currentLocale);
    if (!freshBackend) return false;
    const isTemplate = Boolean(templateId && templateId !== 'blank');
    const prevSameTab = registerTabSession(nextTabId, freshBackend, null);
    suppressDirtyDepth += 1;
    try {
      let targetCell = null;
      if (isTemplate && typeof applyWorkbookTemplate === 'function') {
        applyWorkbookTemplate(freshBackend, templateId, currentLocale);
        targetCell = freshBackend.getOverlayState?.()?.selection?.activeCell ?? null;
      }
      attachElementToBackend(freshBackend, null);
      if (targetCell && (targetCell.row !== 0 || targetCell.col !== 0)) {
        el?.inputController?.selectCell?.(targetCell.row, targetCell.col);
      }
      applyLoadedTabPostState(nextTabId, null, {
        startsDirty: isTemplate,
        needsInitialRecoverySeed: isTemplate,
      });
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
    if (prevSameTab?.backend && prevSameTab.backend !== freshBackend) {
      disposeBackendInstanceSafely(prevSameTab.backend);
    }
    if (isTemplate) {
      await seedTemplateRecoveryCheckpoint(nextTabId);
    }
    startScreenOverlayOpen = false;
    syncWorkspaceChromeState();
    pruneOrphanedTabSessions();
    focusMountedSpreadsheetGrid();
    return true;
  }

  async function prepareGridBeforeSwappingTab(tabId, expectedGen) {
    if (
      typeof tabId === 'number' &&
      (tabId !== selectedTabId || (mountedTabId !== null && tabId !== mountedTabId))
    ) {
      saveDialogs.cancelSaveWarning();
    }
    const prevLoadedId = mountedTabId;
    if (prevLoadedId !== null && typeof tabId === 'number' && tabId !== prevLoadedId) {
      saveActiveTabViewState(prevLoadedId);
    }
    if (
      isNativeDesktopHost &&
      prevLoadedId !== null &&
      typeof tabId === 'number' &&
      tabId !== prevLoadedId
    ) {
      snapshotTabUnsupportedReport(prevLoadedId);
      try {
        await flushActiveTabRecoveryIfChanged(prevLoadedId);
      } catch (flushErr) {
        console.warn('[desktop-bridge] recovery flush failed before loading new tab bytes', flushErr);
        presentDesktopError(flushErr, l10n().errSaveRecovery);
      }
      if (expectedGen !== tabLoadGeneration) {
        return false;
      }
    }

    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      typeof tabId === 'number' &&
      tabId !== lanSharedSession.tabId &&
      activeCollabClient
    ) {
      await disconnectLocalCollabClient();
      if (expectedGen !== tabLoadGeneration) {
        return false;
      }
    }
    return true;
  }

  async function reconnectLanIfActiveSharedTab() {
    if (
      isNativeDesktopHost &&
      lanSharedSession &&
      mountedTabId === lanSharedSession.tabId &&
      selectedTabId === lanSharedSession.tabId &&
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
          l10n().hostDisplayName,
        );
      } catch (err) {
        console.warn('[desktop-bridge] LAN live reconnect failed after tab switch', err);
        presentDesktopError(err, l10n().errLanReconnect);
      }
    }
  }

  function discardTabEngine(backend) {
    backend.dispose?.();
    disposedTabEngineCount += 1;
  }

  function loadProgressOf(expectedGen) {
    return {
      onProgress: (info) => {
        if (expectedGen === tabLoadGeneration) {
          el.updateLoadingProgress?.(info.progress, info.phase);
        }
      },
    };
  }

  /** Puts a loaded engine on the grid in place of the one the tab had. */
  function showTabEngine(tabId, targetBackend, journalOps) {
    const prevSameTab = registerTabSession(tabId, targetBackend, null);
    suppressDirtyDepth += 1;
    try {
      attachElementToBackend(targetBackend, null);
      applyLoadedTabPostState(tabId, journalOps);
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
    if (prevSameTab?.backend && prevSameTab.backend !== targetBackend) {
      disposeBackendInstanceSafely(prevSameTab.backend);
    }
    pruneOrphanedTabSessions();
  }

  async function finishTabLoad() {
    startScreenOverlayOpen = false;
    syncWorkspaceChromeState();
    await reconnectLanIfActiveSharedTab();
  }

  async function performLoadWorkbookBytesIntoGrid(bytes, tabId, expectedGen, journalOps = null) {
    if (expectedGen !== tabLoadGeneration) {
      return;
    }
    if (!(await prepareGridBeforeSwappingTab(tabId, expectedGen))) {
      return;
    }
    await ensurePerTabWasmSupport();
    if (expectedGen !== tabLoadGeneration) {
      return;
    }

    if (typeof tabId === 'number' && canManagePerTabWasmSessions()) {
      const targetBackend = await createDesktopWasmBackend(currentLocale);
      if (targetBackend) {
        if (expectedGen !== tabLoadGeneration) {
          discardTabEngine(targetBackend);
          return;
        }
        el.beginLoadingIndicator?.();
        try {
          await targetBackend.loadBytes(bytes, false, loadProgressOf(expectedGen));
        } catch (err) {
          discardTabEngine(targetBackend);
          throw err;
        } finally {
          el.endLoadingIndicator?.(false);
        }
        if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
          discardTabEngine(targetBackend);
          return;
        }
        showTabEngine(tabId, targetBackend, journalOps);
        await finishTabLoad();
        return;
      }
    }

    suppressDirtyDepth += 1;
    try {
      await el.loadBytes(bytes, false);
      if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
        return;
      }
      applyLoadedTabPostState(tabId, journalOps);
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }

    await finishTabLoad();
  }

  async function performLoadSharedBufferIntoGrid(
    sharedBuf,
    byteLength,
    releaseOnce,
    tabId,
    expectedGen,
    journalOps = null,
  ) {
    try {
      if (expectedGen !== tabLoadGeneration) {
        sharedBuf = null;
        releaseOnce();
        return;
      }
      if (!(await prepareGridBeforeSwappingTab(tabId, expectedGen))) {
        sharedBuf = null;
        releaseOnce();
        return;
      }
      await ensurePerTabWasmSupport();
      if (expectedGen !== tabLoadGeneration) {
        sharedBuf = null;
        releaseOnce();
        return;
      }

      if (typeof tabId === 'number' && canManagePerTabWasmSessions()) {
        const targetBackend = await createDesktopWasmBackend(currentLocale);
        if (targetBackend && typeof targetBackend.loadSharedBufferChunks === 'function') {
          if (expectedGen !== tabLoadGeneration) {
            sharedBuf = null;
            releaseOnce();
            discardTabEngine(targetBackend);
            return;
          }
          el.beginLoadingIndicator?.();
          try {
            const bufToConsume = sharedBuf;
            sharedBuf = null;
            await targetBackend.loadSharedBufferChunks(
              bufToConsume,
              byteLength,
              releaseOnce,
              false,
              loadProgressOf(expectedGen),
            );
          } catch (err) {
            releaseOnce();
            discardTabEngine(targetBackend);
            throw err;
          } finally {
            // Guarantee OS SharedBuffer section + Host ICoreWebView2SharedBuffer handle are released
            // BEFORE attaching UI state or awaiting LAN reconnection!
            releaseOnce();
            el.endLoadingIndicator?.(false);
          }
          if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
            discardTabEngine(targetBackend);
            return;
          }
          showTabEngine(tabId, targetBackend, journalOps);
          await finishTabLoad();
          return;
        }
      }

      suppressDirtyDepth += 1;
      try {
        const bufToConsume = sharedBuf;
        sharedBuf = null;
        try {
          await el.loadSharedBufferChunks(bufToConsume, byteLength, releaseOnce, false);
        } finally {
          releaseOnce();
        }
        if (expectedGen !== tabLoadGeneration || isStaleHostTabDelivery(tabId)) {
          return;
        }
        applyLoadedTabPostState(tabId, journalOps);
      } finally {
        suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
      }

      await finishTabLoad();
    } finally {
      releaseOnce();
    }
  }

  /** Fetches a workbook from the host and shows it, where the WebView shares no memory with the host. */
  async function loadParkedWorkbook({ parkedId, tabId, journalOps, fromAsyncOpen }) {
    try {
      const resp = await fetch(`/__ipc/workbook?id=${parkedId}`, {
        headers: { 'X-RS-IPC-Token': ipcToken },
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const bytes = await resp.arrayBuffer();
      if (typeof tabId === 'number') await waitForTabAnnouncement(tabId);
      if (isStaleHostTabDelivery(tabId)) return;
      await loadSharedBufferIntoGrid(bytes, bytes.byteLength, () => {}, tabId, journalOps ?? null);
    } catch (err) {
      presentDesktopError(err, l10n().errOpenFile);
    } finally {
      if (fromAsyncOpen) releaseHostLoadingIndicator(false);
    }
  }

  function loadWorkbookBytesIntoGrid(bytes, tabId, journalOps = null) {
    const gen = ++tabLoadGeneration;
    return trackTabHydration(
      tabId,
      enqueueTabTransition(() =>
        performLoadWorkbookBytesIntoGrid(bytes, tabId, gen, journalOps),
      ),
    );
  }

  function loadSharedBufferIntoGrid(sharedBuf, byteLength, releaseOnce, tabId, journalOps = null) {
    const gen = ++tabLoadGeneration;
    return trackTabHydration(
      tabId,
      enqueueTabTransition(() =>
        performLoadSharedBufferIntoGrid(sharedBuf, byteLength, releaseOnce, tabId, gen, journalOps),
      ),
    );
  }

  function switchToTab(nextTabId) {
    if (dialogInFlight) return Promise.resolve();
    const switchGen = ++tabLoadGeneration;
    hasExplicitSelectionAfterBoot = true;
    pendingSwitchTargetTabId = nextTabId;
    pendingSwitchGen = switchGen;
    desiredSelectedTabId = nextTabId;
    return enqueueTabTransition(async () => {
      try {
        if (dialogInFlight || switchGen !== tabLoadGeneration) return;
        const prevTabId = mountedTabId !== null ? mountedTabId : selectedTabId;
        if (
          selectedTabId === nextTabId &&
          mountedTabId === nextTabId &&
          typeof nextTabId === 'number' &&
          tabSessions.has(nextTabId) &&
          el.backend === tabSessions.get(nextTabId)?.backend
        ) {
          focusMountedSpreadsheetGrid();
          return;
        }
        if (prevTabId !== null && prevTabId !== nextTabId) {
          saveActiveTabViewState(prevTabId);
          snapshotTabUnsupportedReport(prevTabId);
          try {
            await flushActiveTabRecoveryIfChanged(prevTabId);
            await settleInFlightRecoveryUpload({ tabId: prevTabId, abort: false });
          } catch (flushErr) {
            if (switchGen === tabLoadGeneration) {
              desiredSelectedTabId = selectedTabId;
            }
            console.warn('[desktop-bridge] recovery flush failed on tab switch; aborting switch', flushErr);
            presentDesktopError(flushErr, l10n().errSaveRecovery);
            return;
          }
          if (switchGen !== tabLoadGeneration) return;
          if (
            lanSharedSession &&
            typeof nextTabId === 'number' &&
            nextTabId !== lanSharedSession.tabId &&
            activeCollabClient
          ) {
            await disconnectLocalCollabClient();
            if (switchGen !== tabLoadGeneration) return;
          }
        }
        const hasLiveSession = typeof nextTabId === 'number' && tabSessions.has(nextTabId);
        const switchParams = { tabId: nextTabId };
        if (hasLiveSession) {
          switchParams.clientHasLiveSession = true;
        }
        if (prevTabId !== null && prevTabId !== nextTabId && tabSnapshotSeq.has(prevTabId)) {
          switchParams.previousTabId = prevTabId;
          switchParams.previousSnapshotSeq = tabSnapshotSeq.get(prevTabId);
        }
        const res = await callHostRpc('tab.switch', switchParams);
        if (switchGen !== tabLoadGeneration) return;
        startScreenOverlayOpen = false;
        syncTabStateFromResult(res);
        if (res.delivery === 'already-loaded' && typeof res.activeTabId === 'number') {
          if (activateLiveTabSession(res.activeTabId)) {
            await reconnectLanIfActiveSharedTab();
          }
          return;
        }
        if (res.delivery === 'inline-base64' && res.xlsxBase64) {
          await trackTabHydration(
            res.activeTabId,
            performLoadWorkbookBytesIntoGrid(
              base64ToUint8(res.xlsxBase64),
              res.activeTabId,
              switchGen,
              res.journalOps,
            ),
          );
        }
      } catch (err) {
        if (switchGen === tabLoadGeneration) {
          desiredSelectedTabId = selectedTabId;
        }
        presentDesktopError(err, l10n().errSwitchTab);
      } finally {
        if (pendingSwitchGen === switchGen) {
          pendingSwitchTargetTabId = null;
        }
      }
    });
  }

  async function applyTabCloseDeliveryOutcome(
    res,
    targetTabId,
    closeGen,
    prevSelectedTabId,
    closingMounted,
    closingSelected,
  ) {
    if (res.delivery === 'already-loaded' && typeof res.activeTabId === 'number') {
      if (!closingMounted && !closingSelected && res.activeTabId === prevSelectedTabId) {
        // Closed a background tab: keep active screen/scroll/edit 100% undisturbed (`0 ms`)!
        disposeTabSession(targetTabId);
      } else {
        activateLiveTabSession(res.activeTabId);
        disposeTabSession(targetTabId);
        await reconnectLanIfActiveSharedTab();
      }
      pruneOrphanedTabSessions();
      return;
    }

    if (res.delivery === 'no-tabs' || tabs.length === 0) {
      selectedTabId = null;
      desiredSelectedTabId = null;
      mountedTabId = null;
      hydratingTabId = null;
      startScreenOverlayOpen = false;
      const placeholder = createPlaceholderBackend(currentLocale);
      if (placeholder) {
        attachElementToBackend(placeholder, null);
      } else if (el) {
        el.backend = null;
      }
      disposeTabSession(targetTabId);
      pruneOrphanedTabSessions();
      syncGridHydrationLock();
      syncWorkspaceChromeState();
      document.getElementById('rs-template-card-blank')?.focus?.();
      return;
    }

    if (res.delivery === 'client-blank' && typeof res.activeTabId === 'number') {
      await attachFreshBlankTabSession(res.activeTabId);
      disposeTabSession(targetTabId);
      pruneOrphanedTabSessions();
      return;
    }

    if (res.delivery === 'inline-base64' && res.xlsxBase64) {
      await trackTabHydration(
        res.activeTabId,
        performLoadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          closeGen,
          res.journalOps,
        ),
      );
    }
    disposeTabSession(targetTabId);
    pruneOrphanedTabSessions();
  }

  async function closeTab(targetTabId) {
    if (dialogInFlight) return;
    if (targetTabId === mountedTabId && !tryCommitMountedGridEdit()) {
      return;
    }
    const tab = tabs.find((t) => t.tabId === targetTabId);
    const tabIsDirty = Boolean(tab && (tab.dirty || isTabDirtyByEditSeq(targetTabId)));
    if (tab && tabIsDirty) {
      const ok = await confirmCloseUnsaved([tab], {
        title: l10n().closeTabTitle,
        hint: l10n().closeTabHint,
        accept: l10n().closeTabAccept,
        discards: true,
      });
      if (!ok) {
        focusMountedSpreadsheetGrid();
        return;
      }
    }
    const closeGen = ++tabLoadGeneration;
    hasExplicitSelectionAfterBoot = true;
    closingTabsInFlight.add(targetTabId);
    pendingSwitchTargetTabId = null;
    pendingSwitchGen = closeGen;
    return enqueueTabTransition(async () => {
      if (dialogInFlight) {
        closingTabsInFlight.delete(targetTabId);
        return;
      }
      try {
        const prevSelectedTabId = selectedTabId;
        const closingSelected = targetTabId === prevSelectedTabId;
        const closingMounted = targetTabId === mountedTabId;
        if (closingSelected || closingMounted) {
          cancelScheduledAutosave();
        }
        clearTabStagedOps(targetTabId);
        tabNeedsFullRecoverySnapshot.delete(targetTabId);
        await settleInFlightRecoveryUpload({ tabId: targetTabId, abort: true });
        if (closingMounted) {
          // Immediately sever closed tab C's backend from `<r-spreadsheet>` BEFORE awaiting IPC
          // so `Ctrl+S` during Tab B hydration can NEVER export closed Tab C's grid bytes!
          unmountGridTabImmediate(targetTabId);
        }
        const closingLanSharedTab =
          Boolean(lanSharedSession && lanSharedSession.tabId === targetTabId);
        if (closingLanSharedTab) {
          lanSharedSession = null;
          await disconnectLocalCollabClient();
        }
        const loadedTabIds = [...tabSessions.keys()].filter((id) => id !== targetTabId);
        const closeParams = { tabId: targetTabId, discardRecovery: true };
        if (loadedTabIds.length > 0) closeParams.loadedTabIds = loadedTabIds;
        if (canManagePerTabWasmSessions()) closeParams.clientCreatesBlankSession = true;

        const res = await callHostRpc('tab.close', closeParams);
        if (closingLanSharedTab) updateLanUi({ active: false });
        syncTabStateFromResult(res, true);
        await applyTabCloseDeliveryOutcome(
          res,
          targetTabId,
          closeGen,
          prevSelectedTabId,
          closingMounted,
          closingSelected,
        );
      } catch (err) {
        presentDesktopError(err, l10n().errCloseTab);
      } finally {
        closingTabsInFlight.delete(targetTabId);
      }
    });
  }

  function syncTabStateFromResult(res, skipPrune = false, isInitialBoot = false) {
    if (!res || typeof res !== 'object') return;
    if (!isInitialBoot) {
      hasExplicitSelectionAfterBoot = true;
    }
    const prevSelected = selectedTabId;
    if (Array.isArray(res.recentFiles)) {
      recentFiles = res.recentFiles;
      startScreen.renderRecentFiles(recentFiles);
    }
    if (Array.isArray(res.tabs)) {
      for (const nextTab of res.tabs) {
        if (typeof nextTab?.tabId === 'number' && isTabDirtyByEditSeq(nextTab.tabId)) {
          nextTab.dirty = true;
        }
      }
      tabs = res.tabs;
    }
    if (res.activeTabId === null || tabs.length === 0) {
      selectedTabId = null;
    } else if (typeof res.activeTabId === 'number') {
      selectedTabId = res.activeTabId;
    } else if (res.tab && typeof res.tab.tabId === 'number') {
      selectedTabId = res.tab.tabId;
    }
    if (pendingSwitchTargetTabId === null || selectedTabId === pendingSwitchTargetTabId) {
      desiredSelectedTabId = selectedTabId;
    }
    if (selectedTabId !== prevSelected) {
      saveDialogs.cancelSaveWarning();
    }
    if (!skipPrune) {
      pruneOrphanedTabSessions();
    }
    syncGridHydrationLock();
    renderTabBar();
    syncWorkspaceChromeState();
    for (const check of [...tabAnnouncementChecks]) check();
  }

  function noteAutosaveFailure(err) {
    consecutiveAutosaveFailures += 1;
    console.warn('[desktop-bridge] background recovery autosave failed', err);
    if (consecutiveAutosaveFailures >= 2) {
      showToast(l10n().errAutosaveRecovery, 'error', 6000);
    }
  }

  /** The host writes to disk after it has answered, so a failed write arrives with the next answer. */
  function noteAutosaveResult(tabId, res) {
    if (!res?.previousWriteError) {
      consecutiveAutosaveFailures = 0;
      return;
    }
    tabNeedsFullRecoverySnapshot.add(tabId);
    noteAutosaveFailure(res.previousWriteError);
  }

  function scheduleCrashRecoveryAutosave(targetTabId = mountedTabId) {
    if (!isNativeDesktopHost || typeof targetTabId !== 'number') return;
    cancelScheduledAutosave();
    const scheduledTabId = targetTabId;
    const delayMs = canUseIncrementalJournal(scheduledTabId)
      ? 600
      : Math.min(10000, Math.max(1800, Math.round(lastExportMs * 25)));
    autosaveTimer = setTimeout(() => {
      autosaveTimer = null;
      const runCheckpoint = async () => {
        autosaveIdleId = null;
        if (closeInFlight || dialogInFlight || !tabs.some((t) => t.tabId === scheduledTabId)) {
          return;
        }
        if (savingTabsInFlight.has(scheduledTabId)) {
          scheduleCrashRecoveryAutosave(scheduledTabId);
          return;
        }
        if (!getBackendForTab(scheduledTabId)) return;
        const pendingStagedLen = tabStagedJournalOps.get(scheduledTabId)?.length ?? 0;
        if (!hasUnsavedVersionChange(scheduledTabId) && pendingStagedLen === 0) {
          return;
        }
        try {
          const versionAtExport = currentContentVersion(scheduledTabId);
          const editSeqAtExport = tabEditSeq.get(scheduledTabId) || 0;
          const seq = nextTabSnapshotSeq(scheduledTabId);
          if (!canUseIncrementalJournal(scheduledTabId)) {
            const bytes = await exportCurrentXlsxBytes(scheduledTabId);
            if (closeInFlight || dialogInFlight || !tabs.some((t) => t.tabId === scheduledTabId)) {
              return;
            }
            if (seq < (tabSnapshotSeq.get(scheduledTabId) || 0)) return;
            if (!hasUnsavedVersionChange(scheduledTabId)) return;
            const res = await uploadRecoveryBytes(scheduledTabId, bytes, seq, versionAtExport);
            noteAutosaveResult(scheduledTabId, res);
            if (!res?.staleIgnored) {
              if (versionAtExport !== null) {
                advanceTabSavedContentVersion(scheduledTabId, versionAtExport);
              }
              advanceTabFlushedRecoverySeq(scheduledTabId, editSeqAtExport);
            }
            return;
          }
          const res = await flushIncrementalOrSnapshotRecovery(
            scheduledTabId,
            seq,
            versionAtExport,
          );
          noteAutosaveResult(scheduledTabId, res);
          if (!res?.staleIgnored) {
            if (versionAtExport !== null) {
              advanceTabSavedContentVersion(scheduledTabId, versionAtExport);
            }
            advanceTabFlushedRecoverySeq(scheduledTabId, editSeqAtExport);
          }
        } catch (err) {
          if (
            err &&
            (err.name === 'AbortError' ||
              err.code === 'TAB_NOT_FOUND' ||
              err.code === 'TAB_HYDRATING')
          ) {
            return;
          }
          noteAutosaveFailure(err);
        }
      };
      if (typeof window.requestIdleCallback === 'function') {
        autosaveIdleId = window.requestIdleCallback(
          () => {
            void runCheckpoint();
          },
          { timeout: 600 },
        );
      } else {
        void runCheckpoint();
      }
    }, delayMs);
  }

  /** `latest` is false when the last edits could not be exported, so the copy of the host lacks them. */
  async function buildActiveClosePrepareParams(closingTabId, activeIsDirty) {
    const snapshotSeq = closingTabId !== null ? nextTabSnapshotSeq(closingTabId) : null;
    const prepParams = { tabId: closingTabId, dirty: activeIsDirty };
    if (snapshotSeq !== null) {
      prepParams.snapshotSeq = snapshotSeq;
    }
    const closingBackend = closingTabId !== null ? getBackendForTab(closingTabId) : null;
    if (!activeIsDirty || closingTabId === null || !closingBackend) {
      prepParams.xlsxBase64 = null;
      return { prepParams, latest: true };
    }
    if (!canUseIncrementalJournal(closingTabId)) {
      try {
        prepParams.xlsxBase64 = await exportCurrentXlsxBase64(closingTabId);
        return { prepParams, latest: true };
      } catch {
        prepParams.xlsxBase64 = null;
        return { prepParams, latest: false };
      }
    }

    const drained = closingBackend.drainRecoveryJournal();
    const opsToClose = getTabStagedOps(closingTabId).concat(drained.ops || []);
    const missingUndoRedoOp =
      tabPendingJournaledUndoRedo.has(closingTabId) && opsToClose.length === 0;
    const forceFull =
      !drained.complete ||
      tabNeedsFullRecoverySnapshot.has(closingTabId) ||
      missingUndoRedoOp;
    clearTabStagedOps(closingTabId);
    tabPendingJournaledUndoRedo.delete(closingTabId);

    if (!forceFull) {
      if (opsToClose.length > 0) {
        prepParams.journalOps = opsToClose;
        prepParams.activeSheetIndex =
          typeof closingBackend.getActiveSheetIndex === 'function'
            ? closingBackend.getActiveSheetIndex()
            : 0;
      }
      return { prepParams, latest: true };
    }

    try {
      Object.assign(
        prepParams,
        await exportRpcWorkbookPayloadParams(closingTabId, snapshotSeq || 1),
      );
      tabNeedsFullRecoverySnapshot.delete(closingTabId);
      resetTabJournalHistory(closingTabId);
      return { prepParams, latest: true };
    } catch {
      tabNeedsFullRecoverySnapshot.add(closingTabId);
      prepParams.xlsxBase64 = null;
      return { prepParams, latest: false };
    }
  }

  async function handleHostCloseRequested() {
    if (!isNativeDesktopHost || closeInFlight) return;
    closeInFlight = true;
    try {
      if (!tryCommitMountedGridEdit()) {
        await tryAsyncBestEffort(() =>
          callHostRpc('app.confirmClose', { confirm: false, discardRecovery: false }),
        );
        focusMountedSpreadsheetGrid();
        return;
      }
      const hadPendingUpload = inFlightRecoveryUpload !== null;
      const closingTabId = mountedTabId !== null ? mountedTabId : selectedTabId;
      const activeStagedLen =
        typeof closingTabId === 'number' ? (tabStagedJournalOps.get(closingTabId)?.length ?? 0) : 0;
      const hadPendingDebounce =
        autosaveTimer !== null ||
        autosaveIdleId !== null ||
        hadPendingUpload ||
        activeStagedLen > 0;
      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ abort: true });

      let othersLatest = true;
      for (const otherTabId of [...tabSessions.keys()]) {
        if (otherTabId !== closingTabId) {
          const flushed = await tryAsyncBestEffort(() => flushActiveTabRecoveryIfChanged(otherTabId));
          othersLatest &&= flushed;
        }
      }

      const currentTab = tabs.find((t) => t.tabId === closingTabId);
      const activeIsDirty = Boolean(
        (currentTab && (currentTab.dirty || isTabDirtyByEditSeq(closingTabId))) ||
          hadPendingDebounce,
      );
      const { prepParams, latest } = await buildActiveClosePrepareParams(closingTabId, activeIsDirty);
      const prep = await callHostRpc('app.prepareClose', prepParams);

      if (prep?.canCloseImmediately) {
        await callHostRpc('app.confirmClose', { confirm: true, discardRecovery: false });
        return;
      }

      const dirtyList = Array.isArray(prep?.dirtyTabs)
        ? prep.dirtyTabs
        : tabs.filter((t) => t.dirty || isTabDirtyByEditSeq(t.tabId));
      const allCopiesKept =
        latest && othersLatest && prep?.flushedRecoveryCount >= dirtyList.length;
      const confirmed = await confirmCloseUnsaved(dirtyList, {
        title: l10n().closeAppTitle,
        hint: allCopiesKept ? l10n().closeAppHint : '',
        accept: l10n().closeAppTitle,
      });
      await callHostRpc('app.confirmClose', {
        confirm: confirmed,
        discardRecovery: false,
      });
      if (!confirmed) {
        focusMountedSpreadsheetGrid();
      }
    } catch {
      await tryAsyncBestEffort(async () => {
        const dirtyList = tabs.filter((t) => t.dirty || isTabDirtyByEditSeq(t.tabId));
        const ok =
          dirtyList.length === 0 ||
          (await confirmCloseUnsaved(dirtyList, {
            title: l10n().closeAppTitle,
            hint: '',
            accept: l10n().closeAppTitle,
          }));
        await callHostRpc('app.confirmClose', {
          confirm: ok,
          discardRecovery: false,
        });
      });
    } finally {
      closeInFlight = false;
    }
  }

  function recordTabMutationAndMarkDirty(ownerTabId, ownerBackend = null) {
    if (isSuppressingDirty() || !isNativeDesktopHost || typeof ownerTabId !== 'number') return;
    const ownerTab = tabs.find((t) => t.tabId === ownerTabId);
    if (!ownerTab) return;
    const nextEditSeq = (tabEditSeq.get(ownerTabId) || 0) + 1;
    tabEditSeq.set(ownerTabId, nextEditSeq);

    const backendRef = ownerBackend || getBackendForTab(ownerTabId);
    const activeSheetIndex =
      typeof backendRef?.getActiveSheetIndex === 'function'
        ? backendRef.getActiveSheetIndex()
        : 0;
    if (!ownerTab.dirty) {
      ownerTab.dirty = true;
      renderTabBar();
      const markSeq = nextTabSnapshotSeq(ownerTabId);
      void callHostRpc('tab.markDirty', {
        tabId: ownerTabId,
        dirty: true,
        snapshotSeq: markSeq,
        activeSheetIndex,
      }).catch((err) => {
        console.warn('[desktop-bridge] tab.markDirty failed', err);
      });
    }
    scheduleCrashRecoveryAutosave(ownerTabId);
  }

  function handleTabBackendEdit(ownerTabId, ownerBackend, detail) {
    if (isSuppressingDirty() || !isNativeDesktopHost || typeof ownerTabId !== 'number') return;
    if (detail?.kind === 'load') return;
    if (detail?.kind !== 'remote-delta') {
      const history = tabJournalHistory.get(ownerTabId) ?? { low: 0, high: 0, at: 0 };
      const at = ownerBackend?.undoDepth?.();
      if (detail?.kind === 'undo' || detail?.kind === 'redo') {
        if (at >= history.low && at <= history.high) {
          tabPendingJournaledUndoRedo.add(ownerTabId);
        } else {
          tabNeedsFullRecoverySnapshot.add(ownerTabId);
        }
      } else if (at !== history.at) {
        history.high = at;
      }
      tabJournalHistory.set(ownerTabId, { ...history, at });
    }
    if (
      detail?.kind === 'sheet' ||
      detail?.kind === 'undo' ||
      detail?.kind === 'redo' ||
      detail?.kind === 'remote-delta'
    ) {
      tabViewFlagsSnapshot.set(ownerTabId, snapshotActiveViewFlags(ownerTabId));
    }
    recordTabMutationAndMarkDirty(ownerTabId, ownerBackend);
  }

  // Fallback edit listener for single-element/mocked backends without direct `subscribeEdits`
  el.addEventListener('rs-cell-change', (ev) => {
    if (isSuppressingDirty() || !isNativeDesktopHost) return;
    const directOwnerId = findOwnerTabIdForBackend(el?.backend);
    if (directOwnerId !== null && tabSessions.get(directOwnerId)?.hasDirectEditSub) {
      return;
    }
    const ownerTabId = directOwnerId ?? mountedTabId;
    if (ownerTabId === null || el?.backend?.kind === 'standalone-light') return;
    handleTabBackendEdit(ownerTabId, el?.backend, ev.detail);
  });

  // Persisted sheet view flags (`showGridlines`, `showFormulas`) also mark the owning tab dirty & autosave
  el.addEventListener('rs-view-change', () => {
    if (isSuppressingDirty() || !isNativeDesktopHost) return;
    const ownerTabId = findOwnerTabIdForBackend(el?.backend) ?? mountedTabId;
    if (ownerTabId === null || el?.backend?.kind === 'standalone-light') return;
    const nextSnap = snapshotActiveViewFlags(ownerTabId);
    const prevSnap = tabViewFlagsSnapshot.get(ownerTabId);
    if (prevSnap === undefined || nextSnap === prevSnap) return;
    tabViewFlagsSnapshot.set(ownerTabId, nextSnap);
    recordTabMutationAndMarkDirty(ownerTabId, el?.backend);
  });

  /* --- File Operations --- */

  async function applyInlineTemplateFallbackIfNeeded(templateId, targetTabId = mountedTabId) {
    if (templateId === 'blank' || typeof applyWorkbookTemplate !== 'function' || !el?.backend) {
      return;
    }
    suppressDirtyDepth += 1;
    try {
      applyWorkbookTemplate(el.backend, templateId, currentLocale);
    } finally {
      suppressDirtyDepth = Math.max(0, suppressDirtyDepth - 1);
    }
    if (typeof targetTabId === 'number') {
      await seedTemplateRecoveryCheckpoint(targetTabId);
    }
  }

  async function executeCreateFromTemplate(templateId, newGen) {
    if (dialogInFlight || newGen !== tabLoadGeneration) return;
    if (mountedTabId !== null) {
      saveActiveTabViewState(mountedTabId);
      await flushActiveTabRecoveryIfChanged(mountedTabId);
    }
    if (lanSharedSession && activeCollabClient) {
      await disconnectLocalCollabClient();
    }
    await ensurePerTabWasmSupport();
    const spec = listWorkbookTemplates().find((t) => t.id === templateId) || null;
    const customTitle =
      spec && templateId !== 'blank'
        ? resolveLocalizedTemplateCopy(spec.suggestedFileName, currentLocale)
        : null;
    const newParams = {};
    if (canManagePerTabWasmSessions()) {
      newParams.clientCreatesBlankSession = true;
    }
    if (customTitle) {
      newParams.title = customTitle;
    }
    const res = await callHostRpc('tab.new', newParams);
    if (newGen !== tabLoadGeneration) return;
    if (typeof res?.activeTabId === 'number') {
      desiredSelectedTabId = res.activeTabId;
      if (pendingSwitchGen === newGen) {
        pendingSwitchTargetTabId = res.activeTabId;
      }
    } else if (pendingSwitchGen === newGen) {
      pendingSwitchTargetTabId = null;
    }
    startScreenOverlayOpen = false;
    syncTabStateFromResult(res);
    if (res.delivery === 'client-blank' && typeof res.activeTabId === 'number') {
      await attachFreshBlankTabSession(res.activeTabId, templateId);
      return;
    }
    if (res.delivery === 'inline-base64' && res.xlsxBase64) {
      await trackTabHydration(
        res.activeTabId,
        performLoadWorkbookBytesIntoGrid(
          base64ToUint8(res.xlsxBase64),
          res.activeTabId,
          newGen,
          res.journalOps,
        ),
      );
      await applyInlineTemplateFallbackIfNeeded(templateId, res.activeTabId);
    }
  }

  async function handleCreateFromTemplate(templateId = 'blank') {
    if (dialogInFlight || templateCreationBusy) return;
    templateCreationBusy = true;
    const newGen = ++tabLoadGeneration;
    hasExplicitSelectionAfterBoot = true;
    pendingSwitchTargetTabId = -1;
    pendingSwitchGen = newGen;
    try {
      await enqueueTabTransition(async () => {
        try {
          await executeCreateFromTemplate(templateId, newGen);
        } catch (err) {
          if (newGen === tabLoadGeneration) {
            desiredSelectedTabId = selectedTabId;
          }
          presentDesktopError(err, l10n().errNewTab);
        }
      });
    } finally {
      if (pendingSwitchGen === newGen) {
        pendingSwitchTargetTabId = null;
      }
      templateCreationBusy = false;
    }
  }

  async function handleNewTab() {
    return handleCreateFromTemplate('blank');
  }

  /** Shows the tab the host opened, with its content when the host sent it along. */
  async function openDelivery(res) {
    syncTabStateFromResult(res);
    if (res?.delivery === 'inline-base64' && res.xlsxBase64) {
      await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId, res.journalOps);
    }
  }

  async function handleOpenRecentFile(filePath) {
    if (!isNativeDesktopHost || dialogInFlight || !filePath) return;
    try {
      await ensurePerTabWasmSupport();
      const res = await callHostRpc('file.openRecent', { path: filePath });
      startScreenOverlayOpen = false;
      await openDelivery(res);
    } catch (err) {
      if (Array.isArray(err?.details?.recentFiles)) {
        recentFiles = err.details.recentFiles;
        startScreen.renderRecentFiles(recentFiles);
      }
      presentDesktopError(err, l10n().errOpenFile);
    }
  }

  async function handleRemoveRecentFile(filePath) {
    if (!isNativeDesktopHost || dialogInFlight || !filePath) return;
    try {
      const res = await callHostRpc('file.removeRecent', { path: filePath });
      if (Array.isArray(res?.recentFiles)) {
        recentFiles = res.recentFiles;
        startScreen.renderRecentFiles(recentFiles);
      }
    } catch (err) {
      presentDesktopError(err, l10n().errGenericApp);
    }
  }

  async function handleOpenDialog() {
    if (dialogInFlight) return;
    setDialogBusy(true);
    try {
      await ensurePerTabWasmSupport();
      const res = await callHostRpc('file.openDialog', {}, 0);
      if (!res?.cancelled) {
        startScreenOverlayOpen = false;
        await openDelivery(res);
      }
    } catch (err) {
      presentDesktopError(err, l10n().errOpenFile);
    } finally {
      setDialogBusy(false);
      focusMountedSpreadsheetGrid();
    }
  }

  function drainPreSaveJournalOps(savingTabId, savingBackend) {
    if (!canUseIncrementalJournal(savingTabId) || !savingBackend) {
      return null;
    }
    const drained = savingBackend.drainRecoveryJournal();
    const ops = getTabStagedOps(savingTabId).concat(drained?.ops || []);
    clearTabStagedOps(savingTabId);
    return { complete: Boolean(drained?.complete), ops };
  }

  function restorePreSaveJournalOps(savingTabId, drainedState) {
    if (!drainedState) return;
    if (!drainedState.complete) {
      tabNeedsFullRecoverySnapshot.add(savingTabId);
    } else if (drainedState.ops.length > 0) {
      tabStagedJournalOps.set(
        savingTabId,
        drainedState.ops.concat(getTabStagedOps(savingTabId)),
      );
    }
  }

  async function applyCompletedSaveState(
    savingTabId,
    savingBackend,
    savingEditSeq,
    versionAtExport,
    hadUndoSnapshotFlag,
    res,
  ) {
    tabSavedEditSeq.set(savingTabId, savingEditSeq);
    advanceTabFlushedRecoverySeq(savingTabId, savingEditSeq);
    if (versionAtExport !== null) {
      advanceTabSavedContentVersion(savingTabId, versionAtExport);
    }
    el.clearUnsupportedContent?.();
    tabUnsupportedReports.delete(savingTabId);

    const currentEditSeq = tabEditSeq.get(savingTabId) || 0;
    const concurrentEditsOccurred = currentEditSeq !== savingEditSeq;
    if (!concurrentEditsOccurred) {
      clearTabStagedOps(savingTabId);
      savingBackend?.resetRecoveryJournal?.('file');
      resetTabJournalHistory(savingTabId);
      if (hadUndoSnapshotFlag) {
        tabNeedsFullRecoverySnapshot.delete(savingTabId);
      }
      tabViewFlagsSnapshot.set(savingTabId, snapshotActiveViewFlags(savingTabId));
    }
    syncTabStateFromResult(res);
    if (concurrentEditsOccurred) {
      const liveTab = tabs.find((t) => t.tabId === savingTabId);
      if (liveTab && !liveTab.dirty) {
        liveTab.dirty = true;
        renderTabBar();
      }
      await tryAsyncBestEffort(() =>
        callHostRpc('tab.markDirty', {
          tabId: savingTabId,
          dirty: true,
          snapshotSeq: nextTabSnapshotSeq(savingTabId),
          activeSheetIndex:
            typeof savingBackend?.getActiveSheetIndex === 'function'
              ? savingBackend.getActiveSheetIndex()
              : 0,
        }),
      );
      scheduleCrashRecoveryAutosave(savingTabId);
    }
  }

  async function confirmOverwriteUnsupportedIfNeeded(savingTabId, forceSaveAs) {
    const currentTab = tabs.find((t) => t.tabId === savingTabId);
    const liveReport = el.getUnsupportedContent?.();
    const unsupportedReport = mergeUnsupportedReports(
      tabUnsupportedReports.get(savingTabId) || null,
      liveReport?.hasUnsupported ? liveReport : null,
    );
    const isOverwriteXlsx =
      !forceSaveAs &&
      Boolean(currentTab?.filePath) &&
      (currentTab?.formatBadge === 'XLSX' || /\.xls[xm]$/i.test(String(currentTab?.filePath || '')));
    if (!isOverwriteXlsx || !unsupportedReport?.hasUnsupported) {
      return 'continue';
    }
    setDialogBusy(true);
    try {
      return await promptSaveWarning(unsupportedReport);
    } finally {
      setDialogBusy(false);
    }
  }

  async function handleSave(forceSaveAs = false, explicitTabId = null) {
    if (!isNativeDesktopHost || dialogInFlight) return false;
    const savingTabId = typeof explicitTabId === 'number' ? explicitTabId : selectedTabId;
    if (savingTabId === null || savingTabsInFlight.has(savingTabId)) return false;

    const pendingHydration = activeHydrationByTab.get(savingTabId);
    if (pendingHydration) {
      await tryAsyncBestEffort(() => pendingHydration);
    }
    if (
      selectedTabId !== savingTabId ||
      mountedTabId !== savingTabId ||
      !getBackendForTab(savingTabId) ||
      !tryCommitMountedGridEdit()
    ) {
      return false;
    }

    const decision = await confirmOverwriteUnsupportedIfNeeded(savingTabId, forceSaveAs);
    if (decision === 'cancel' || selectedTabId !== savingTabId || mountedTabId !== savingTabId) {
      focusMountedSpreadsheetGrid();
      return false;
    }
    if (decision === 'save-as') {
      return handleSave(true, savingTabId);
    }
    if (!getBackendForTab(savingTabId)) return false;

    const currentTab = tabs.find((t) => t.tabId === savingTabId);
    const opensSystemSaveDialog =
      forceSaveAs ||
      !currentTab?.filePath ||
      Boolean(currentTab?.requiresSaveAs) ||
      currentTab?.format === 'xls' ||
      currentTab?.formatBadge === 'XLS';

    savingTabsInFlight.add(savingTabId);
    if (opensSystemSaveDialog) {
      setDialogBusy(true);
    }
    let didSave = false;
    let drainedPreSave = null;
    try {
      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ tabId: savingTabId, abort: true });
      if (
        selectedTabId !== savingTabId ||
        mountedTabId !== savingTabId ||
        !getBackendForTab(savingTabId) ||
        !tryCommitMountedGridEdit()
      ) {
        return false;
      }

      const savingBackend = getBackendForTab(savingTabId);
      const savingEditSeq = tabEditSeq.get(savingTabId) || 0;
      const hadUndoSnapshotFlag = tabNeedsFullRecoverySnapshot.has(savingTabId);
      const versionAtExport = currentContentVersion(savingTabId);
      const snapshotSeq = nextTabSnapshotSeq(savingTabId);
      drainedPreSave = drainPreSaveJournalOps(savingTabId, savingBackend);

      const payloadParams = await exportRpcWorkbookPayloadParams(savingTabId, snapshotSeq);
      if (!tabs.some((t) => t.tabId === savingTabId)) {
        return false;
      }
      const method = forceSaveAs ? 'file.saveAs' : 'file.save';
      const params = forceSaveAs
        ? { tabId: savingTabId, ...payloadParams, snapshotSeq }
        : { tabId: savingTabId, ...payloadParams, snapshotSeq, promptIfSaveAsRequired: true };
      const res = await callHostRpc(method, params, 0);
      if (res && res.saved) {
        didSave = true;
        drainedPreSave = null;
        await applyCompletedSaveState(
          savingTabId,
          savingBackend,
          savingEditSeq,
          versionAtExport,
          hadUndoSnapshotFlag,
          res,
        );
        showToast(l10n().savedToast(res.tab?.title || l10n().defaultWorkbookName), 'success');
      } else {
        restorePreSaveJournalOps(savingTabId, drainedPreSave);
        drainedPreSave = null;
      }
    } catch (err) {
      restorePreSaveJournalOps(savingTabId, drainedPreSave);
      presentDesktopError(err, l10n().errSaveFile);
    } finally {
      savingTabsInFlight.delete(savingTabId);
      if (opensSystemSaveDialog) {
        setDialogBusy(false);
      }
      focusMountedSpreadsheetGrid();
    }
    return didSave;
  }

  window.__rsSaveActiveTabAsPath = async (destPath) => {
    if (!isNativeDesktopHost || selectedTabId === null || mountedTabId !== selectedTabId || !destPath) {
      return false;
    }
    if (!tryCommitMountedGridEdit()) return false;
    const savingTabId = mountedTabId;
    cancelScheduledAutosave();
    await settleInFlightRecoveryUpload({ tabId: savingTabId, abort: true });
    const savingBackend = getBackendForTab(savingTabId);
    const savingEditSeq = tabEditSeq.get(savingTabId) || 0;
    const hadUndoSnapshotFlag = tabNeedsFullRecoverySnapshot.has(savingTabId);
    const versionAtExport = currentContentVersion(savingTabId);
    const snapshotSeq = nextTabSnapshotSeq(savingTabId);
    let drainedPreSave = drainPreSaveJournalOps(savingTabId, savingBackend);
    try {
      const payloadParams = await exportRpcWorkbookPayloadParams(savingTabId, snapshotSeq);
      const res = await callHostRpc(
        'file.saveAs',
        { tabId: savingTabId, path: destPath, ...payloadParams, snapshotSeq },
        0,
      );
      if (res && res.saved) {
        drainedPreSave = null;
        await applyCompletedSaveState(
          savingTabId,
          savingBackend,
          savingEditSeq,
          versionAtExport,
          hadUndoSnapshotFlag,
          res,
        );
        return true;
      }
      restorePreSaveJournalOps(savingTabId, drainedPreSave);
      return false;
    } catch (err) {
      restorePreSaveJournalOps(savingTabId, drainedPreSave);
      throw err;
    }
  };

  function openPrintDialog() {
    if (!printDialog || selectedTabId === null || mountedTabId !== selectedTabId || isTabHydrating()) {
      return;
    }
    if (!tryCommitMountedGridEdit()) {
      return;
    }
    if (startScreenOverlayOpen) {
      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
    }
    printing.open();
  }

  async function disconnectLocalCollabClient() {
    if (detachCollabFn) {
      const detach = detachCollabFn;
      detachCollabFn = null;
      tryDesktopProbe(() => detach());
    }
    if (activeCollabClient) {
      const client = activeCollabClient;
      activeCollabClient = null;
      await tryAsyncBestEffort(() => client.disconnect());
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
    lastLanStatus = status || { active: false };
    const isActive = Boolean(status?.active);
    el?.setHostLanState?.({ active: isActive, peers: status?.activePeers ?? 0 });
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
      lanPeerSummary.textContent = l10n().lanPeerSummary(peers);
    }

    async function pollLanStatusOnce() {
      if (document.hidden || dialogInFlight || lanPollInFlight || !isNativeDesktopHost) {
        return;
      }
      lanPollInFlight = true;
      try {
        const latest = await callHostRpc('lan.status', {});
        updateLanUi(latest);
      } catch {
        // Ignore transient poll error
      } finally {
        lanPollInFlight = false;
      }
    }

    if (!lanPollTimer && isNativeDesktopHost) {
      lanPollTimer = setInterval(() => {
        void pollLanStatusOnce();
      }, 3000);
    }
  }

  if (typeof document.addEventListener === 'function') {
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden && lanPollTimer && !dialogInFlight && !lanPollInFlight && isNativeDesktopHost) {
        lanPollInFlight = true;
        void callHostRpc('lan.status', {})
          .then((latest) => updateLanUi(latest))
          .catch(() => {})
          .finally(() => {
            lanPollInFlight = false;
          });
      }
    });
  }

  async function handleLanStart() {
    if (!isNativeDesktopHost || dialogInFlight) return;
    const sharedTabId = selectedTabId;
    if (sharedTabId === null || mountedTabId !== sharedTabId || !getBackendForTab(sharedTabId)) {
      return;
    }
    if (!tryCommitMountedGridEdit()) return;
    const startBtn = document.getElementById('btn-lan-start');
    if (startBtn) startBtn.disabled = true;
    try {
      const currentTab = tabs.find((t) => t.tabId === sharedTabId);
      const liveReport = el.getUnsupportedContent?.();
      const unsupportedReport = mergeUnsupportedReports(
        tabUnsupportedReports.get(sharedTabId) || null,
        liveReport?.hasUnsupported ? liveReport : null,
      );
      const isExistingXlsx =
        Boolean(currentTab?.filePath) &&
        (currentTab?.formatBadge === 'XLSX' || /\.xls[xm]$/i.test(String(currentTab?.filePath || '')));

      if (isExistingXlsx && unsupportedReport?.hasUnsupported) {
        setDialogBusy(true);
        let decision = 'cancel';
        try {
          decision = await promptSaveWarning(unsupportedReport);
        } finally {
          setDialogBusy(false);
        }
        if (
          decision === 'cancel' ||
          selectedTabId !== sharedTabId ||
          mountedTabId !== sharedTabId
        ) {
          return;
        }
        if (decision === 'save-as') {
          const savedAs = await handleSave(true, sharedTabId);
          if (
            !savedAs ||
            selectedTabId !== sharedTabId ||
            mountedTabId !== sharedTabId
          ) {
            return;
          }
        } else {
          // User acknowledged overwriting original .xlsx during LAN autosave / stop flush
          el.clearUnsupportedContent?.();
          tabUnsupportedReports.delete(sharedTabId);
        }
      }

      if (selectedTabId !== sharedTabId || mountedTabId !== sharedTabId) {
        return;
      }

      cancelScheduledAutosave();
      await settleInFlightRecoveryUpload({ tabId: sharedTabId, abort: true });
      if (selectedTabId !== sharedTabId || mountedTabId !== sharedTabId) {
        return;
      }
      const snapshotSeq = nextTabSnapshotSeq(sharedTabId);
      const payloadParams = await exportRpcWorkbookPayloadParams(sharedTabId, snapshotSeq);
      if (selectedTabId !== sharedTabId || mountedTabId !== sharedTabId) {
        return;
      }
      const lanParams = {
        tabId: sharedTabId,
        ...payloadParams,
        snapshotSeq,
      };
      const status = await callHostRpc('lan.start', lanParams);
      clearTabStagedOps(sharedTabId);
      getBackendForTab(sharedTabId)?.resetRecoveryJournal?.();
      resetTabJournalHistory(sharedTabId);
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
        try {
          await connectGridToLanRoom(
            status.localWsUrl,
            status.roomId,
            status.pin,
            l10n().hostDisplayName,
          );
          const refreshed = await callHostRpc('lan.status', {});
          updateLanUi(refreshed);
        } catch (connectErr) {
          console.warn('[desktop-bridge] host WS connect failed after lan.start; rolling back LAN server', connectErr);
          lanSharedSession = null;
          await disconnectLocalCollabClient();
          await callHostRpc('lan.stop', {}).catch((stopErr) => {
            console.warn('[desktop-bridge] lan.stop rollback failed', stopErr);
          });
          updateLanUi({ active: false });
          throw connectErr;
        }
      }
      showToast(l10n().lanStarted, 'success');
    } catch (err) {
      presentDesktopError(err, l10n().errLanStart);
    } finally {
      if (startBtn) startBtn.disabled = false;
    }
  }

  async function handleLanStop() {
    const stopBtn = document.getElementById('btn-lan-stop');
    if (stopBtn) stopBtn.disabled = true;
    try {
      const prevLanTabId = lanSharedSession?.tabId ?? null;
      lanSharedSession = null;
      await disconnectLocalCollabClient();
      const res = await callHostRpc('lan.stop', {});
      syncTabStateFromResult(res);
      if (
        !res?.reloadFailed &&
        typeof prevLanTabId === 'number' &&
        prevLanTabId !== selectedTabId &&
        tabSessions.has(prevLanTabId)
      ) {
        // LAN session stopped while viewing another tab: drop the background tab's pre-stop
        // session so clicking back hydrates the final colleague-merged `.xlsx` cleanly.
        disposeTabSession(prevLanTabId);
      }
      if (res?.delivery === 'inline-base64' && res.xlsxBase64) {
        await loadWorkbookBytesIntoGrid(base64ToUint8(res.xlsxBase64), res.activeTabId);
      }
      updateLanUi(res);
      if (res?.reloadFailed) {
        showToast(l10n().errLanReload, 'error', 10000);
      } else {
        showToast(l10n().lanStopped, 'success');
      }
    } catch (err) {
      presentDesktopError(err, l10n().errLanStop);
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
          const err = new Error(msg.error?.message || l10n().errIpcGeneric);
          err.code = msg.error?.code;
          err.details = msg.error?.details;
          entry.reject(err);
        }
      }
      return;
    }

    if (msg.type === 'event') {
      switch (msg.event) {
        case 'desktop-load-start':
          beginHostLoadingIndicator(msg.payload?.fileName);
          break;
        case 'desktop-load-end':
          releaseHostLoadingIndicator(false);
          break;
        case 'desktop-focus-tab':
          if (Array.isArray(msg.payload?.recentFiles)) {
            recentFiles = msg.payload.recentFiles;
            startScreen.renderRecentFiles(recentFiles);
          }
          startScreenOverlayOpen = false;
          syncWorkspaceChromeState();
          void switchToTab(msg.payload?.tabId);
          break;
        case 'desktop-tabs-changed':
          syncTabStateFromResult(msg.payload);
          break;
        case 'desktop-tab-bytes': {
          const fromAsyncOpen = msg.payload?.fromAsyncOpen === true;
          const incomingTabId = msg.payload?.tabId;
          if (msg.payload?.parkedId) {
            void loadParkedWorkbook(msg.payload);
            break;
          }
          if (!msg.payload?.xlsxBase64 || isStaleHostTabDelivery(incomingTabId)) {
            if (fromAsyncOpen) releaseHostLoadingIndicator(false);
            break;
          }
          void loadWorkbookBytesIntoGrid(
            base64ToUint8(msg.payload.xlsxBase64),
            incomingTabId,
            msg.payload.journalOps,
          )
            .catch((err) => {
              presentDesktopError(err, l10n().errOpenFile);
            })
            .finally(() => {
              if (fromAsyncOpen) releaseHostLoadingIndicator(false);
            });
          break;
        }
        case 'desktop-error': {
          presentDesktopError(msg.payload, l10n().errGenericApp);
          break;
        }
        case 'desktop-window-close-requested':
          void handleHostCloseRequested();
          break;
        case 'desktop-window-focus':
          window.__rsHostSetFocused?.(Boolean(msg.payload?.focused));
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
      const tabId = typeof meta?.tabId === 'number' ? meta.tabId : selectedTabId;
      const fromAsyncOpen = meta?.fromAsyncOpen === true;
      const journalOps = Array.isArray(meta?.journalOps) ? meta.journalOps : null;
      let sharedBuf = ev.getBuffer();
      const len =
        typeof meta?.byteLength === 'number' && meta.byteLength >= 0
          ? Math.min(meta.byteLength, sharedBuf.byteLength)
          : sharedBuf.byteLength;

      let released = false;
      const releaseOnce = () => {
        if (released) return;
        released = true;
        const bufToRelease = sharedBuf;
        sharedBuf = null;
        if (bufToRelease) {
          tryDesktopProbe(() => webview.releaseBuffer(bufToRelease));
        }
        if (transferId && isNativeDesktopHost) {
          void callHostRpc('file.ackSharedBuffer', { transferId }).catch(() => {});
        }
      };

      if (len > 0 && typeof tabId === 'number') await waitForTabAnnouncement(tabId);
      if (len <= 0 || isStaleHostTabDelivery(tabId)) {
        releaseOnce();
        if (fromAsyncOpen) releaseHostLoadingIndicator(false);
        return;
      }

      if (typeof el.loadSharedBufferChunks === 'function') {
        try {
          const bufToPass = sharedBuf;
          await loadSharedBufferIntoGrid(bufToPass, len, releaseOnce, tabId, journalOps);
        } catch (err) {
          releaseOnce();
          presentDesktopError(err, l10n().errSharedBuf);
        } finally {
          releaseOnce();
          if (fromAsyncOpen) releaseHostLoadingIndicator(false);
        }
        return;
      }

      let copied = null;
      try {
        copied = new Uint8Array(len);
        copied.set(new Uint8Array(sharedBuf, 0, len));
      } finally {
        releaseOnce();
      }

      if (copied && copied.byteLength > 0) {
        try {
          await loadWorkbookBytesIntoGrid(copied, tabId, journalOps);
        } catch (err) {
          presentDesktopError(err, l10n().errSharedBuf);
        } finally {
          if (fromAsyncOpen) releaseHostLoadingIndicator(false);
        }
      } else if (fromAsyncOpen) {
        releaseHostLoadingIndicator(false);
      }
    });
  }

  /* --- UI Event Listeners & Keyboard Shortcuts --- */

  document.getElementById('btn-new-tab')?.addEventListener('click', () => void handleNewTab());
  const startOpenOtherBtn = document.getElementById('btn-start-open-other');
  startOpenOtherBtn?.addEventListener('click', () => void handleOpenDialog());
  document.getElementById('btn-start-error-close')?.addEventListener('click', () => {
    startErrorEl.hidden = true;
    startOpenOtherBtn?.focus();
  });

  function openDonateDialog() {
    if (!donateDialog || dialogInFlight) return;
    if (!donateDialog.open) {
      donateDialog.showModal?.();
    }
  }

  startDonateBtn?.addEventListener('click', () => openDonateDialog());
  donateDialog?.addEventListener('click', (ev) => {
    if (ev.target === donateDialog) {
      donateDialog.close?.();
    }
  });
  templateTriggerBtn?.addEventListener('click', () => {
    if (dialogInFlight) return;
    if (tabs.length === 0 || selectedTabId === null) {
      document.getElementById('rs-template-card-blank')?.focus?.();
      return;
    }
    startScreenOverlayOpen = !startScreenOverlayOpen;
    syncWorkspaceChromeState();
    if (startScreenOverlayOpen) {
      document.getElementById('rs-template-card-blank')?.focus?.();
    } else {
      focusMountedSpreadsheetGrid();
    }
  });
  startBackBtn?.addEventListener('click', () => {
    if (tabs.length > 0 && selectedTabId !== null) {
      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
      focusMountedSpreadsheetGrid();
    }
  });
  document.getElementById('btn-toggle-theme')?.addEventListener('click', (ev) => {
    applyTheme(currentTheme === 'dark' ? 'light' : 'dark', true);
    ev?.currentTarget?.blur?.();
    focusMountedSpreadsheetGrid();
  });
  localeSelectEl?.addEventListener('change', (ev) => {
    const next = ev?.target?.value;
    if (next) applyLocale(next, true);
    localeSelectEl?.blur?.();
    focusMountedSpreadsheetGrid();
  });
  el?.addEventListener?.('rs-locale-change', (ev) => {
    const next = ev?.detail?.locale;
    if (next && normalizeSupportedLocale(next) !== currentLocale) {
      applyLocale(next, true, true);
    }
  });

  for (const modalEl of [
    lanDialog,
    printDialog,
    saveWarningDialog,
    confirmDialog,
    donateDialog,
    document.getElementById('rs-join-lan-dialog'),
  ]) {
    modalEl?.addEventListener?.('close', () => {
      queueMicrotask(() => {
        focusMountedSpreadsheetGrid();
      });
    });
  }

  document.getElementById('btn-lan-start')?.addEventListener('click', () => void handleLanStart());
  document.getElementById('btn-lan-stop')?.addEventListener('click', () => void handleLanStop());

  document.getElementById('btn-copy-lan-url')?.addEventListener('click', () => {
    void (async () => {
      if (!lanUrlInput?.value) return;
      const ok = await copyTextToClipboard(lanUrlInput.value);
      showToast(ok ? l10n().copiedLanUrl : l10n().errCopyClipboard, ok ? 'success' : 'error', ok ? 2200 : 4000);
    })();
  });
  document.getElementById('btn-copy-lan-pin')?.addEventListener('click', () => {
    void (async () => {
      const pin = lanPinDisplay?.textContent?.trim();
      if (!pin || pin === '------') return;
      const ok = await copyTextToClipboard(pin);
      showToast(ok ? l10n().copiedLanPin : l10n().errCopyClipboard, ok ? 'success' : 'error', ok ? 2200 : 4000);
    })();
  });
  document.getElementById('btn-copy-donate-holder')?.addEventListener('click', () => {
    void (async () => {
      const ok = await copyTextToClipboard('NGUYEN DUC QUI');
      showToast(
        ok ? l10n().copiedAccountHolder : l10n().errCopyClipboard,
        ok ? 'success' : 'error',
        ok ? 2200 : 4000,
      );
    })();
  });
  document.getElementById('btn-copy-donate-account')?.addEventListener('click', () => {
    void (async () => {
      const ok = await copyTextToClipboard('106875866606');
      showToast(
        ok ? l10n().copiedAccountNumber : l10n().errCopyClipboard,
        ok ? 'success' : 'error',
        ok ? 2200 : 4000,
      );
    })();
  });

  for (const closeBtn of document.querySelectorAll('[data-close-dialog]')) {
    closeBtn.addEventListener('click', () => {
      const targetId = closeBtn.getAttribute('data-close-dialog');
      if (targetId) {
        document.getElementById(targetId)?.close();
      }
    });
  }

  // Intercept cancelable `rs-print-request` and `rs-host-action` from `<r-spreadsheet>` Tier 2 Ribbon
  // so Desktop routes File / Save / Print / LAN actions directly into native Rust IPC with 0 duplicate buttons.
  el.addEventListener('rs-print-request', (ev) => {
    ev.preventDefault();
    openPrintDialog();
  });

  el.addEventListener('rs-host-action', (ev) => {
    const action = ev?.detail?.action;
    if (!action) return;
    ev.preventDefault?.();
    if (isAnyModalDialogOpen()) return;
    if (action === 'new-workbook') {
      void handleNewTab();
    } else if (action === 'open-templates') {
      startScreenOverlayOpen = true;
      syncWorkspaceChromeState();
      document.getElementById('rs-template-card-blank')?.focus?.();
    } else if (action === 'open-file') {
      void handleOpenDialog();
    } else if (action === 'save-file') {
      if (selectedTabId !== null) void handleSave(false);
    } else if (action === 'save-as') {
      if (selectedTabId !== null) void handleSave(true);
    } else if (action === 'print') {
      if (selectedTabId !== null) openPrintDialog();
    } else if (action === 'share-lan') {
      if (selectedTabId !== null) lanDialog?.showModal();
    } else if (action === 'about-donate') {
      openDonateDialog();
    }
  });

  // Global Desktop Keyboard Accelerators (Ctrl+O, Ctrl+S, Ctrl+Shift+S, Ctrl+N, Ctrl+P, Ctrl+W, Ctrl+Tab, Esc)
  window.addEventListener('keydown', (ev) => {
    if (
      ev.key === 'Escape' &&
      !isAnyModalDialogOpen() &&
      startScreenOverlayOpen &&
      tabs.length > 0 &&
      selectedTabId !== null &&
      !document.documentElement.classList.contains('rs-print-mode')
    ) {
      ev.preventDefault();
      startScreenOverlayOpen = false;
      syncWorkspaceChromeState();
      focusMountedSpreadsheetGrid();
      return;
    }
    const ctrl = ev.ctrlKey || ev.metaKey;
    if (!ctrl) return;
    const key = ev.key.toLowerCase();
    if (isAnyModalDialogOpen()) {
      // Suppress global Desktop & Chromium browser accelerators while a modal <dialog> is open,
      // while leaving standard text-input clipboard/selection shortcuts (Ctrl+A/C/V/X/Z) intact.
      if (
        key === 'o' ||
        key === 's' ||
        key === 'n' ||
        key === 'p' ||
        key === 'w' ||
        ev.key === 'Tab'
      ) {
        ev.preventDefault();
      }
      return;
    }

    if (key === 'o' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleOpenDialog();
    } else if (key === 's' && isNativeDesktopHost && selectedTabId !== null && !startScreenOverlayOpen) {
      ev.preventDefault();
      void handleSave(ev.shiftKey);
    } else if (key === 'n' && isNativeDesktopHost) {
      ev.preventDefault();
      void handleNewTab();
    } else if (key === 'p' && selectedTabId !== null && !startScreenOverlayOpen) {
      ev.preventDefault();
      if (!printDialog?.open) {
        openPrintDialog();
      }
    } else if (key === 'w' && isNativeDesktopHost && selectedTabId !== null) {
      ev.preventDefault();
      void closeTab(selectedTabId);
    } else if (ev.key === 'Tab' && isNativeDesktopHost && tabs.length > 1) {
      ev.preventDefault();
      const idx = tabs.findIndex((t) => t.tabId === selectedTabId);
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
    ipcToken = typeof envInfo.ipcToken === 'string' && envInfo.ipcToken.length > 0
      ? envInfo.ipcToken
      : null;
    if (typeof envInfo.version === 'string' && envInfo.version.trim().length > 0) {
      setElementText('rs-about-version', `v${envInfo.version.trim()}`);
    }
    if (
      donateQrBox &&
      typeof envInfo.donateVietQrSvg === 'string' &&
      envInfo.donateVietQrSvg.startsWith('<svg')
    ) {
      donateQrBox.innerHTML = envInfo.donateVietQrSvg;
    }
    const hostLocale =
      typeof envInfo.systemLocale === 'string' && envInfo.systemLocale.trim().length > 0
        ? envInfo.systemLocale
        : typeof envInfo.locale === 'string' && envInfo.locale.trim().length > 0
          ? envInfo.locale
          : null;
    if (!hasExplicitInitialLocale && hostLocale) {
      applyLocale(hostLocale, false, false);
    } else if (hasExplicitInitialLocale) {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    } else if (typeof envInfo.locale === 'string' && envInfo.locale.trim().length > 0) {
      applyLocale(envInfo.locale, false, false);
    } else {
      void callHostRpc('app.setLocale', { locale: currentLocale }, 0).catch(() => {});
    }
    applyTheme(envInfo.theme || 'light', false);
    syncTabStateFromResult(envInfo, false, true);
    desiredSelectedTabId = selectedTabId;
    if (tabs.length > 0 && typeof selectedTabId === 'number' && !tabSessions.has(selectedTabId)) {
      const initWasmBackend = await createDesktopWasmBackend(currentLocale);
      if (initWasmBackend) {
        el.backend = initWasmBackend;
        registerTabSession(selectedTabId, initWasmBackend, null);
        mountedTabId = selectedTabId;
        const startsDirty = Boolean(tabs.find((t) => t.tabId === selectedTabId)?.dirty);
        tabEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        tabSavedEditSeq.set(selectedTabId, 0);
        tabFlushedRecoveryEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        const initVer = currentContentVersion(selectedTabId);
        if (initVer !== null) {
          tabSavedContentVersion.set(selectedTabId, initVer);
        }
        tabViewFlagsSnapshot.set(selectedTabId, snapshotActiveViewFlags(selectedTabId));
      } else if (el?.backend && el.backend.kind !== 'standalone-light') {
        mountedTabId = selectedTabId;
        const startsDirty = Boolean(tabs.find((t) => t.tabId === selectedTabId)?.dirty);
        tabEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        tabSavedEditSeq.set(selectedTabId, 0);
        tabFlushedRecoveryEditSeq.set(selectedTabId, startsDirty ? 1 : 0);
        const initVer = currentContentVersion(selectedTabId);
        if (initVer !== null) {
          tabSavedContentVersion.set(selectedTabId, initVer);
        }
        tabViewFlagsSnapshot.set(selectedTabId, snapshotActiveViewFlags(selectedTabId));
      }
      syncGridHydrationLock();
    }
    recovery.show(envInfo.recoverableSessions ?? [], envInfo.recoverableLanSessions ?? []);
    updateLanUi(envInfo.lanStatus);
  } else if (window.location.pathname.startsWith('/s/')) {
    // Colleague opened `http://<lan-ip>:<port>/s/<room>` in Chrome / Edge / Safari
    let roomId = '';
    try {
      roomId = decodeURIComponent(window.location.pathname.slice(3)).split('/')[0].trim();
    } catch {
      roomId = '';
    }
    if (!roomId) {
      showToast(l10n().errInvalidLanRoomUrl, 'error', 6000);
      return;
    }
    el?.removeAttribute?.('host-actions');
    if (el) el.hostFileMenuItems = [];
    for (const id of [
      'btn-template-gallery',
      'btn-new-tab',
      'btn-start-donate',
    ]) {
      const btn = document.getElementById(id);
      if (btn) btn.hidden = true;
    }
    const colleagueWasmBackend = await createDesktopWasmBackend(currentLocale);
    if (colleagueWasmBackend) {
      el.backend = colleagueWasmBackend;
      registerTabSession(1, colleagueWasmBackend, null);
    }
    tabs = [{ tabId: 1, title: l10n().lanRoomTitle(roomId), formatBadge: 'LAN', dirty: false }];
    selectedTabId = 1;
    mountedTabId = 1;
    syncGridHydrationLock();
    startScreenOverlayOpen = false;
    renderTabBar();
    syncWorkspaceChromeState();

    const joinDialog = document.getElementById('rs-join-lan-dialog');
    const joinForm = document.getElementById('form-join-lan');
    const joinErr = document.getElementById('join-lan-error');
    joinDialog?.showModal();

    joinForm?.addEventListener('submit', async (ev) => {
      ev.preventDefault();
      if (joinErr) joinErr.hidden = true;
      const nameVal = document.getElementById('join-display-name')?.value?.trim() || l10n().colleagueDefault;
      const pinVal = document.getElementById('join-pin-input')?.value?.trim() || '';
      const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const wsUrl = `${proto}//${window.location.host}/ws/${encodeURIComponent(roomId)}`;
      try {
        await connectGridToLanRoom(wsUrl, roomId, pinVal, nameVal);
        joinDialog?.close();
        showToast(l10n().joinedLan(roomId), 'success');
      } catch (err) {
        if (joinErr) {
          const localizedMismatch =
            typeof formatCollabProtocolMismatchError === 'function' &&
            typeof getChromeMessages === 'function'
              ? formatCollabProtocolMismatchError(err, getChromeMessages(currentLocale))
              : null;
          joinErr.textContent = localizedMismatch || err.message || l10n().errJoinLan;
          joinErr.hidden = false;
        }
      }
    });
  }
  if (document.documentElement?.dataset) {
    document.documentElement.dataset.rsDesktopReady = 'true';
  }
}

bootstrap().catch((err) => {
  const toastEl = document.getElementById('rs-toast');
  if (toastEl) {
    const loc = detectInitialDesktopLocaleInfo(document.getElementById('rs-host')).locale;
    const fallback = DESKTOP_MESSAGES[loc] || DESKTOP_MESSAGES['en-US'];
    toastEl.textContent = fallback.errBootstrap(err instanceof Error ? err.message : String(err));
    toastEl.dataset.tone = 'error';
    toastEl.hidden = false;
  }
});
