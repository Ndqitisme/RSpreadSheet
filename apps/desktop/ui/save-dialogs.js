import { setElementText } from './util.js';

function mergeSheetLists(a, b) {
  const out = [];
  const seen = new Set();
  for (const list of [a, b]) {
    if (!Array.isArray(list)) continue;
    for (const name of list) {
      const s = String(name || '');
      if (s && !seen.has(s)) {
        seen.add(s);
        out.push(s);
      }
    }
  }
  return out;
}

export function mergeUnsupportedReports(a, b) {
  if (!a?.hasUnsupported && !b?.hasUnsupported) return null;
  if (!a?.hasUnsupported) return b;
  if (!b?.hasUnsupported) return a;
  const protectedSheets = mergeSheetLists(a.protectedSheets, b.protectedSheets);
  const externalFormulaSheets = mergeSheetLists(a.externalFormulaSheets, b.externalFormulaSheets);
  const controlSheets = mergeSheetLists(a.controlSheets, b.controlSheets);
  const oleObjectSheets = mergeSheetLists(a.oleObjectSheets, b.oleObjectSheets);
  const unshiftedFormulaSheets = mergeSheetLists(a.unshiftedFormulaSheets, b.unshiftedFormulaSheets);
  const externalFormulaCount = Math.max(a.externalFormulaCount || 0, b.externalFormulaCount || 0);
  const controlCount = Math.max(a.controlCount || 0, b.controlCount || 0);
  const oleObjectCount = Math.max(a.oleObjectCount || 0, b.oleObjectCount || 0);
  const unshiftedFormulaCount = Math.max(a.unshiftedFormulaCount || 0, b.unshiftedFormulaCount || 0);
  return {
    hasUnsupported:
      protectedSheets.length > 0 ||
      externalFormulaCount > 0 ||
      controlCount > 0 ||
      oleObjectCount > 0 ||
      unshiftedFormulaCount > 0,
    protectedSheets,
    externalFormulaCount,
    externalFormulaSheets,
    controlCount,
    controlSheets,
    oleObjectCount,
    oleObjectSheets,
    unshiftedFormulaCount,
    unshiftedFormulaSheets,
  };
}

/** The questions asked before a save loses content and before unsaved workbooks are closed. */
export function createSaveDialogs({ l10n, formatBadgeOf }) {
  const saveWarningDialog = document.getElementById('rs-save-warning-dialog');
  const saveWarningList = document.getElementById('save-warning-list');
  const confirmDialog = document.getElementById('rs-confirm-dialog');
  let shownReport = null;
  let cancelShownWarning = null;
  let settleCloseConfirm = null;

  function formatSheetList(sheets, maxShown = 4) {
    if (!Array.isArray(sheets) || sheets.length === 0) return '—';
    if (sheets.length <= maxShown) return sheets.join(', ');
    return `${sheets.slice(0, maxShown).join(', ')} (+${sheets.length - maxShown})`;
  }

  function renderWarningItems(report) {
    if (!saveWarningList) return;
    const m = l10n();
    saveWarningList.innerHTML = '';
    const items = [];
    if (Array.isArray(report?.protectedSheets) && report.protectedSheets.length > 0) {
      items.push(
        m.saveWarningSheetProtection(
          report.protectedSheets.length,
          formatSheetList(report.protectedSheets),
        ),
      );
    }
    if (report?.externalFormulaCount > 0) {
      items.push(
        m.saveWarningExternalFormulas(
          report.externalFormulaCount,
          formatSheetList(report.externalFormulaSheets),
        ),
      );
    }
    if (report?.controlCount > 0) {
      items.push(
        m.saveWarningControls(
          report.controlCount,
          formatSheetList(report.controlSheets),
        ),
      );
    }
    if (report?.oleObjectCount > 0) {
      items.push(
        m.saveWarningOleObjects(
          report.oleObjectCount,
          formatSheetList(report.oleObjectSheets),
        ),
      );
    }
    if (report?.unshiftedFormulaCount > 0) {
      items.push(
        m.saveWarningUnshiftedFormulas(
          report.unshiftedFormulaCount,
          formatSheetList(report.unshiftedFormulaSheets),
        ),
      );
    }
    for (const line of items) {
      const li = document.createElement('li');
      li.textContent = line;
      saveWarningList.appendChild(li);
    }
  }

  function promptSaveWarning(report) {
    if (!saveWarningDialog || typeof saveWarningDialog.showModal !== 'function') {
      return Promise.resolve('cancel');
    }
    shownReport = report;
    renderWarningItems(report);

    return new Promise((resolve) => {
      let settled = false;
      const closeBtn = document.getElementById('btn-save-warning-close');
      const cancelBtn = document.getElementById('btn-save-warning-cancel');
      const continueBtn = document.getElementById('btn-save-warning-continue');
      const saveAsBtn = document.getElementById('btn-save-warning-save-as');

      const finish = (choice) => {
        if (settled) return;
        settled = true;
        shownReport = null;
        cancelShownWarning = null;
        closeBtn?.removeEventListener('click', onCancel);
        cancelBtn?.removeEventListener('click', onCancel);
        continueBtn?.removeEventListener('click', onContinue);
        saveAsBtn?.removeEventListener('click', onSaveAs);
        saveWarningDialog.removeEventListener('cancel', onDialogCancel);
        if (saveWarningDialog.open) {
          saveWarningDialog.close();
        }
        resolve(choice);
      };

      const onCancel = () => finish('cancel');
      const onContinue = () => finish('continue');
      const onSaveAs = () => finish('save-as');
      const onDialogCancel = (ev) => {
        ev.preventDefault();
        finish('cancel');
      };
      cancelShownWarning = onCancel;

      closeBtn?.addEventListener('click', onCancel);
      cancelBtn?.addEventListener('click', onCancel);
      continueBtn?.addEventListener('click', onContinue);
      saveAsBtn?.addEventListener('click', onSaveAs);
      saveWarningDialog.addEventListener('cancel', onDialogCancel);

      saveWarningDialog.showModal();
      saveAsBtn?.focus();
    });
  }

  /** Asks before closing unsaved workbooks. Closing the window while a tab is being asked about replaces that question. */
  function confirmCloseUnsaved(unsavedTabs, { title, hint, accept, discards }) {
    settleCloseConfirm?.(false);
    setElementText('confirm-dialog-title', title);
    setElementText('confirm-dialog-lead', l10n().closeUnsavedLead(unsavedTabs.length));
    setElementText('confirm-dialog-hint', hint);
    setElementText('btn-confirm-cancel', l10n().cancel);
    setElementText('btn-confirm-accept', accept);
    document.getElementById('btn-confirm-close').setAttribute('aria-label', l10n().closeDialogAria);
    const list = document.getElementById('confirm-dialog-list');
    list.innerHTML = '';
    for (const { tabId, title: fileName } of unsavedTabs) {
      const badge = document.createElement('span');
      badge.className = 'rs-tab-badge';
      badge.textContent = formatBadgeOf(tabId) || 'XLSX';
      const name = document.createElement('span');
      name.className = 'rs-confirm-file-name';
      name.textContent = fileName;
      name.title = fileName;
      const item = document.createElement('li');
      item.append(badge, name);
      list.appendChild(item);
    }
    const acceptBtn = document.getElementById('btn-confirm-accept');
    acceptBtn.className = discards ? 'rs-danger-btn' : 'rs-primary-btn';

    return new Promise((resolve) => {
      settleCloseConfirm = (accepted) => {
        settleCloseConfirm = null;
        if (confirmDialog.open) confirmDialog.close();
        resolve(accepted);
      };
      confirmDialog.showModal();
      (discards ? document.getElementById('btn-confirm-cancel') : acceptBtn).focus();
    });
  }

  document.getElementById('btn-confirm-accept')?.addEventListener('click', () => settleCloseConfirm?.(true));
  for (const id of ['btn-confirm-cancel', 'btn-confirm-close']) {
    document.getElementById(id)?.addEventListener('click', () => settleCloseConfirm?.(false));
  }
  // Chromium skips `cancel` and only fires `close` when Esc is pressed before any other input in the page.
  // The event is queued, so the dialog can already be open again for the next question.
  confirmDialog?.addEventListener('close', () => {
    if (!confirmDialog.open) settleCloseConfirm?.(false);
  });

  return {
    promptSaveWarning,
    confirmCloseUnsaved,
    cancelSaveWarning: () => cancelShownWarning?.(),
    refreshTexts() {
      if (shownReport && saveWarningDialog?.open) renderWarningItems(shownReport);
    },
  };
}
