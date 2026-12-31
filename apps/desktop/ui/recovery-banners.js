import { callHostRpc } from './host.js';
import { setElementText, tryAsyncBestEffort } from './util.js';

/** Banners that offer workbooks and LAN sessions left by a run that did not close normally. */
export function createRecoveryBanners({ l10n, openDelivery, openRecentFile, showToast, presentError, focusGrid }) {
  const recoveryBanner = document.getElementById('rs-recovery-banner');
  const recoverySummary = document.getElementById('rs-recovery-summary');
  const lanRecoveryBanner = document.getElementById('rs-lan-recovery-banner');
  const lanRecoverySummary = document.getElementById('rs-lan-recovery-summary');
  let sessions = [];
  let lanSessions = [];

  let recoveryActionBusy = false;

  document.getElementById('btn-recovery-restore')?.addEventListener('click', async () => {
    if (recoveryActionBusy) return;
    const first = sessions[0];
    if (!first) return;
    const isConflict = Boolean(first.sourceChangedOnDisk || first.sourceMissingOnDisk);
    recoveryActionBusy = true;
    try {
      const res = await callHostRpc(
        'recovery.restore',
        isConflict ? { tabId: first.tabId, restoreAsNew: true } : { tabId: first.tabId },
      );
      await openDelivery(res);
      sessions = sessions.filter((s) => s.tabId !== first.tabId);
      renderRecoveryBanner();
      showToast(
        isConflict
          ? l10n().conflictRestoredToast(first.title)
          : l10n().restoredToast(first.title),
        'success',
      );
      focusGrid();
    } catch (err) {
      presentError(err, l10n().errRestore);
    } finally {
      recoveryActionBusy = false;
    }
  });

  document.getElementById('btn-recovery-discard')?.addEventListener('click', async () => {
    if (recoveryActionBusy) return;
    const first = sessions[0];
    if (!first) return;
    const isConflict = Boolean(first.sourceChangedOnDisk || first.sourceMissingOnDisk);
    recoveryActionBusy = true;
    try {
      await tryAsyncBestEffort(() => callHostRpc('recovery.discard', { tabId: first.tabId }));
      sessions = sessions.filter((s) => s.tabId !== first.tabId);
      renderRecoveryBanner();
      if (isConflict && !first.sourceMissingOnDisk && first.originalPath) {
        await openRecentFile(first.originalPath);
      } else {
        focusGrid();
      }
    } finally {
      recoveryActionBusy = false;
    }
  });

  function renderRecoveryBanner() {
    if (!recoveryBanner || !recoverySummary) return;
    if (sessions.length === 0) {
      recoveryBanner.hidden = true;
      recoverySummary.textContent = l10n().recoveryDefault;
      return;
    }
    const m = l10n();
    const first = sessions[0];
    const isConflict = Boolean(first.sourceChangedOnDisk || first.sourceMissingOnDisk);
    const recoveryStrong = recoveryBanner.querySelector?.('strong');
    if (recoveryStrong) {
      recoveryStrong.textContent = isConflict ? m.recoveryConflictTitle : m.recoveryTitle;
    }
    if (recoveryBanner.dataset) {
      recoveryBanner.dataset.conflict = isConflict ? 'true' : 'false';
    }
    if (isConflict) {
      recoverySummary.textContent = m.recoveryConflictSummary(
        first.title,
        Boolean(first.sourceMissingOnDisk),
      );
      setElementText('btn-recovery-restore', m.recoveryConflictRestore);
      setElementText(
        'btn-recovery-discard',
        first.sourceMissingOnDisk || !first.originalPath
          ? m.recoveryConflictDiscardMissing
          : m.recoveryConflictDiscardOpen,
      );
    } else {
      recoverySummary.textContent = m.recoverySummary(first.title, sessions.length);
      setElementText('btn-recovery-restore', m.recoveryRestore);
      setElementText('btn-recovery-discard', m.recoveryDiscard);
    }
    recoveryBanner.hidden = false;
  }

  let lanRecoveryBusy = false;

  function setLanRecoveryButtonsBusy(busy) {
    lanRecoveryBusy = busy;
    const restoreBtn = document.getElementById('btn-lan-recovery-restore');
    const discardBtn = document.getElementById('btn-lan-recovery-discard');
    if (restoreBtn) restoreBtn.disabled = busy;
    if (discardBtn) discardBtn.disabled = busy;
  }

  document.getElementById('btn-lan-recovery-restore')?.addEventListener('click', async () => {
    if (lanRecoveryBusy) return;
    const target = lanSessions[0];
    if (!target) return;
    const targetSessionId = target.sessionId;
    setLanRecoveryButtonsBusy(true);
    try {
      const res = await callHostRpc('lanRecovery.restore', { sessionId: targetSessionId });
      await openDelivery(res);
      lanSessions = lanSessions.filter((s) => s.sessionId !== targetSessionId);
      renderLanRecoveryBanner();
      showToast(l10n().lanRestoredToast(target.title), 'success');
    } catch (err) {
      presentError(err, l10n().errLanRestore);
    } finally {
      setLanRecoveryButtonsBusy(false);
    }
  });

  document.getElementById('btn-lan-recovery-discard')?.addEventListener('click', async () => {
    if (lanRecoveryBusy) return;
    const target = lanSessions[0];
    if (!target) return;
    const targetSessionId = target.sessionId;
    setLanRecoveryButtonsBusy(true);
    try {
      await callHostRpc('lanRecovery.discard', { sessionId: targetSessionId });
      lanSessions = lanSessions.filter((s) => s.sessionId !== targetSessionId);
      renderLanRecoveryBanner();
      showToast(l10n().lanDiscardedToast, 'info');
    } catch (err) {
      presentError(err, l10n().errLanDiscard);
    } finally {
      setLanRecoveryButtonsBusy(false);
    }
  });

  function renderLanRecoveryBanner() {
    if (!lanRecoveryBanner || !lanRecoverySummary) return;
    if (lanSessions.length === 0) {
      lanRecoveryBanner.hidden = true;
      lanRecoverySummary.textContent = l10n().lanRecoveryDefault;
      return;
    }
    const first = lanSessions[0];
    lanRecoverySummary.textContent = l10n().lanRecoverySummary(
      first.title,
      lanSessions.length,
      Boolean(first.corrupt),
    );
    const restoreBtn = document.getElementById('btn-lan-recovery-restore');
    if (restoreBtn) {
      restoreBtn.hidden = Boolean(first.corrupt);
    }
    lanRecoveryBanner.hidden = false;
  }

  function render() {
    renderRecoveryBanner();
    renderLanRecoveryBanner();
  }

  return {
    render,
    show(nextSessions, nextLanSessions) {
      sessions = nextSessions;
      lanSessions = nextLanSessions;
      render();
    },
  };
}
