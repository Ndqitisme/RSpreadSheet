import { shortcutText } from '@rspreadsheet/core';
import { setElementText, setSelectOptionText } from './util.js';

function setForLabel(forId, text) {
  const label = document.querySelector?.(`label[for="${forId}"]`);
  if (label) label.textContent = text;
}

function setCbText(id, text) {
  const span = document.getElementById(id)?.parentElement?.querySelector?.('span');
  if (span) span.textContent = text;
}

/** Writes the texts of `index.html` that do not depend on the state of the app. */
export function applyStaticTexts(m) {
  document.getElementById('rs-doc-tabs')?.setAttribute?.('aria-label', m.tabsAria);
  document.getElementById('rs-desktop-actions')?.setAttribute?.('aria-label', m.actionsAria);
  const newTabBtn = document.getElementById('btn-new-tab');
  if (newTabBtn) {
    newTabBtn.title = m.newTabTitle;
    newTabBtn.setAttribute?.('aria-label', m.newTabAria);
  }
  const templateTriggerBtn = document.getElementById('btn-template-gallery');
  if (templateTriggerBtn) {
    templateTriggerBtn.title = m.templateBtnTitle;
    templateTriggerBtn.setAttribute?.('aria-label', m.templateBtnLabel);
  }
  setElementText('rs-template-trigger-label', m.templateBtnLabel);
  setElementText('rs-recent-heading', m.startRecentHeading);
  setElementText('rs-recent-empty-title', m.startRecentEmptyTitle);
  setElementText('rs-recent-empty-hint', m.startRecentEmptyHint);
  setElementText('rs-open-other-label', m.startOpenOtherLabel);
  const openOtherBtn = document.getElementById('btn-start-open-other');
  const openKeys = openOtherBtn?.querySelector?.('kbd');
  if (openKeys) openKeys.textContent = shortcutText('Ctrl+O');
  if (openOtherBtn) openOtherBtn.title = m.openTitle;
  const startErrorCloseBtn = document.getElementById('btn-start-error-close');
  if (startErrorCloseBtn) {
    startErrorCloseBtn.title = m.close;
    startErrorCloseBtn.setAttribute?.('aria-label', m.close);
  }
  setElementText('rs-start-donate-label', m.startDonateLabel);
  const startDonateBtn = document.getElementById('btn-start-donate');
  if (startDonateBtn) startDonateBtn.title = m.startDonateTitle;
  setElementText('donate-dialog-title', m.donateDialogTitle);
  setElementText('rs-about-desc', m.aboutDesc);
  setElementText('donate-section-heading', m.donateSectionHeading);
  setElementText('donate-lbl-currency', m.donateLblCurrency);
  setElementText('donate-currency-note', m.donateCurrencyNote);
  setElementText('donate-lbl-holder', m.donateLblHolder);
  setElementText('donate-lbl-bank', m.donateLblBank);
  setElementText('donate-bank-note', m.donateBankNote);
  setElementText('donate-lbl-account', m.donateLblAccount);
  setElementText('donate-lbl-ref', m.donateLblRef);
  setElementText('donate-val-ref', m.donateValRef);
  setElementText('btn-copy-donate-holder', m.copy);
  setElementText('btn-copy-donate-account', m.copy);
  setElementText('donate-vietqr-caption', m.vietQrCaption);
  setElementText('btn-donate-close', m.close);
  setElementText('rs-start-heading', m.startHeading);
  setElementText('rs-start-subtitle', m.startSubtitle);
  setElementText('rs-start-back-label', m.startBackLabel);
  const themeBtn = document.getElementById('btn-toggle-theme');
  if (themeBtn) {
    themeBtn.title = m.themeTitle;
    themeBtn.setAttribute?.('aria-label', m.themeTitle);
  }

  const recoveryBanner = document.getElementById('rs-recovery-banner');
  recoveryBanner?.setAttribute?.('aria-label', m.recoveryBannerAria);
  const recoveryStrong = recoveryBanner?.querySelector?.('strong');
  if (recoveryStrong) recoveryStrong.textContent = m.recoveryTitle;
  setElementText('btn-recovery-restore', m.recoveryRestore);
  setElementText('btn-recovery-discard', m.recoveryDiscard);

  document.getElementById('rs-lan-recovery-banner')?.setAttribute?.('aria-label', m.lanRecoveryBannerAria);
  setElementText('rs-lan-recovery-title', m.lanRecoveryTitle);
  setElementText('btn-lan-recovery-restore', m.lanRecoveryRestore);
  setElementText('btn-lan-recovery-discard', m.lanRecoveryDiscard);

  setElementText('lan-dialog-title', m.lanDialogTitle);
  const lanDesc = document.getElementById('lan-inactive-panel')?.querySelector?.('.rs-dialog-desc');
  if (lanDesc) lanDesc.textContent = m.lanInactiveDesc;
  setElementText('btn-lan-inactive-close', m.close);
  setElementText('btn-lan-start', m.lanStart);
  document.getElementById('lan-qr-box')?.setAttribute?.('aria-label', m.lanQrAria);
  const lanActivePanel = document.getElementById('lan-active-panel');
  const lanUrlLabel = lanActivePanel?.querySelector?.('label[for="lan-url-input"]');
  if (lanUrlLabel) lanUrlLabel.textContent = m.lanUrlLabel;
  setElementText('btn-copy-lan-url', m.copy);
  const lanPinLabel = lanActivePanel?.querySelectorAll?.('.rs-field-group label')?.[1];
  if (lanPinLabel) lanPinLabel.textContent = m.lanPinLabel;
  setElementText('btn-copy-lan-pin', m.copyPin);
  setElementText('btn-lan-active-collapse', m.collapse);
  setElementText('btn-lan-stop', m.lanStop);

  setElementText('print-dialog-title', m.printDialogTitle);
  setForLabel('print-scope', m.printScope);
  setSelectOptionText('print-scope', 'active-sheet', m.scopeActiveSheet);
  setSelectOptionText('print-scope', 'selection', m.scopeSelection(''));
  setSelectOptionText('print-scope', 'workbook', m.scopeWorkbook);
  setCbText('print-ignore-area', m.ignorePrintArea);
  setForLabel('print-pages-mode', m.printPagesMode);
  setSelectOptionText('print-pages-mode', 'all', m.printPagesAll(1));
  setSelectOptionText('print-pages-mode', 'range', m.printPagesRange);
  setForLabel('print-page-from', m.printPageFrom);
  setForLabel('print-page-to', m.printPageTo);
  setForLabel('print-paper-size', m.paperSize);
  setSelectOptionText('print-paper-size', 'A4', m.paperA4);
  setSelectOptionText('print-paper-size', 'Letter', m.paperLetter);
  setSelectOptionText('print-paper-size', 'A3', m.paperA3);
  setSelectOptionText('print-paper-size', 'Legal', m.paperLegal);
  setForLabel('print-orientation', m.orientation);
  setSelectOptionText('print-orientation', 'portrait', m.portrait);
  setSelectOptionText('print-orientation', 'landscape', m.landscape);
  setForLabel('print-fit-mode', m.fitMode);
  setSelectOptionText('print-fit-mode', 'fit-columns', m.fitColumns);
  setSelectOptionText('print-fit-mode', 'fit-rows', m.fitRows);
  setSelectOptionText('print-fit-mode', 'fit-sheet', m.fitSheet);
  setSelectOptionText('print-fit-mode', 'actual', m.fitActual);
  setSelectOptionText('print-fit-mode', 'fit-custom', m.fitCustom);
  setForLabel('print-scale-percent', m.scalePercent);
  setForLabel('print-fit-wide', m.fitWide);
  setForLabel('print-fit-tall', m.fitTall);
  setForLabel('print-margins-preset', m.marginsPreset);
  setSelectOptionText('print-margins-preset', 'normal', m.marginNormal);
  setSelectOptionText('print-margins-preset', 'narrow', m.marginNarrow);
  setSelectOptionText('print-margins-preset', 'wide', m.marginWide);
  setSelectOptionText('print-margins-preset', 'custom', m.marginCustom);
  setForLabel('print-margin-top', m.marginTop);
  setForLabel('print-margin-right', m.marginRight);
  setForLabel('print-margin-bottom', m.marginBottom);
  setForLabel('print-margin-left', m.marginLeft);
  setCbText('print-center-horiz', m.centerHoriz);
  setCbText('print-center-vert', m.centerVert);
  setForLabel('print-repeat-rows', m.repeatRows);
  setForLabel('print-repeat-cols', m.repeatCols);
  setForLabel('print-page-order', m.pageOrder);
  setSelectOptionText('print-page-order', 'down-then-over', m.orderDownOver);
  setSelectOptionText('print-page-order', 'over-then-down', m.orderOverDown);
  setCbText('print-gridlines', m.printGridlines);
  setCbText('print-headings', m.printHeadings);
  setCbText('print-black-white', m.printBlackWhite);
  for (const prefix of ['print-header-preset', 'print-footer-preset']) {
    setSelectOptionText(prefix, 'none', m.hfNone);
    setSelectOptionText(prefix, 'file-sheet', m.hfFileSheet);
    setSelectOptionText(prefix, 'sheet-date', m.hfSheetDate);
    setSelectOptionText(prefix, 'page-total', m.hfPageTotal);
    setSelectOptionText(prefix, 'custom', m.hfCustom);
  }
  setForLabel('print-header-preset', m.headerLabel);
  setForLabel('print-footer-preset', m.footerLabel);
  document.getElementById('btn-print-first')?.setAttribute?.('aria-label', m.firstPageAria);
  document.getElementById('btn-print-prev')?.setAttribute?.('aria-label', m.prevPageAria);
  document.getElementById('btn-print-next')?.setAttribute?.('aria-label', m.nextPageAria);
  document.getElementById('btn-print-last')?.setAttribute?.('aria-label', m.lastPageAria);
  const printNoteEl = document.getElementById('rs-print-dialog')?.querySelector?.('.rs-print-note');
  if (printNoteEl) printNoteEl.textContent = m.printNote;
  document.getElementById('rs-print-preview-pane')?.setAttribute?.('aria-label', m.printPreviewAria);
  const printPreviewFrame = document.getElementById('rs-print-preview-frame');
  if (printPreviewFrame) printPreviewFrame.title = m.printPreviewTitle;
  setElementText('btn-print-cancel', m.cancel);
  setElementText('btn-system-print', m.systemPrint);
  setElementText('btn-export-pdf', m.exportPdf);

  for (const closeBtn of document.querySelectorAll?.('[data-close-dialog]') ?? []) {
    if (closeBtn.classList?.contains?.('rs-icon-btn')) {
      closeBtn.setAttribute?.('aria-label', m.closeDialogAria);
    }
  }
  document.getElementById('btn-save-warning-close')?.setAttribute?.('aria-label', m.closeDialogAria);

  setElementText('join-lan-title', m.joinTitle);
  setForLabel('join-display-name', m.joinNameLabel);
  const joinNameInput = document.getElementById('join-display-name');
  if (joinNameInput) joinNameInput.placeholder = m.joinNamePlaceholder;
  setForLabel('join-pin-input', m.joinPinLabel);
  setElementText('btn-join-lan-submit', m.joinSubmit);

  setElementText('save-warning-title', m.saveWarningTitle);
  setElementText('save-warning-lead', m.saveWarningLead);
  setElementText('save-warning-hint', m.saveWarningHint);
  setElementText('btn-save-warning-cancel', m.cancel);
  setElementText('btn-save-warning-continue', m.saveWarningContinue);
  setElementText('btn-save-warning-save-as', m.saveWarningSaveAs);
}
