import { formatRangeAddress } from '@rspreadsheet/core';
import { callHostRpc, isNativeDesktopHost } from './host.js';
import { setElementText, setSelectOptionText } from './util.js';

const MARGIN_PRESETS_MM = {
  normal: { top: 19.05, right: 17.78, bottom: 19.05, left: 17.78, header: 7.62, footer: 7.62 },
  narrow: { top: 19.05, right: 6.35, bottom: 19.05, left: 6.35, header: 7.62, footer: 7.62 },
  wide: { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4, header: 12.7, footer: 12.7 },
};

/** Print dialog with its preview, PDF export and the printout page (`#rs-print-host`). */
export function createPrintDialog({
  el,
  l10n,
  locale,
  theme,
  selectedTabId,
  documentTitle,
  isBusy,
  setBusy,
  onPrintModeChange,
  focusGrid,
  showToast,
  presentError,
}) {
  const printHost = document.getElementById('rs-print-host');
  const printDialog = document.getElementById('rs-print-dialog');
  const printPreviewFrame = document.getElementById('rs-print-preview-frame');
  let inPrintMode = false;
  let activeCustomPaperMm = null;
  let printCurrentPage = 1;
  let printTotalPages = 1;

  function currentSelectionRange() {
    const ov = el?.backend?.getOverlayState?.();
    const sel = ov?.selection;
    if (sel?.ranges && sel.ranges.length > 0) return sel.ranges[0];
    if (sel?.activeCell) {
      return {
        startRow: sel.activeCell.row,
        startCol: sel.activeCell.col,
        endRow: sel.activeCell.row,
        endCol: sel.activeCell.col,
      };
    }
    return null;
  }

  function detectMarginPreset(m) {
    if (!m) return 'normal';
    const near = (a, b) => Math.abs(Number(a) - Number(b)) <= 0.2;
    for (const k of ['normal', 'narrow', 'wide']) {
      const p = MARGIN_PRESETS_MM[k];
      if (near(m.top, p.top) && near(m.right, p.right) && near(m.bottom, p.bottom) && near(m.left, p.left)) {
        return k;
      }
    }
    return 'custom';
  }

  function classifyHfPreset(tpl) {
    if (tpl === undefined || tpl === null || tpl === '') {
      return 'none';
    }
    if (tpl === '&F — &A') return 'file-sheet';
    if (tpl === '&A · &D') return 'sheet-date';
    if (
      tpl === l10n().printFooterTemplate ||
      tpl === 'Trang &P / &N' ||
      tpl === 'Page &P / &N' ||
      tpl === '第 &P / &N 页'
    ) {
      return 'page-total';
    }
    return 'custom';
  }

  function resolveHfTemplate(presetId, customId) {
    const preset = document.getElementById(presetId)?.value || 'none';
    if (preset === 'none') return '';
    if (preset === 'file-sheet') return '&F — &A';
    if (preset === 'sheet-date') return '&A · &D';
    if (preset === 'page-total') return l10n().printFooterTemplate;
    return document.getElementById(customId)?.value ?? '';
  }

  function syncConditionalFields() {
    const fitMode = document.getElementById('print-fit-mode')?.value || 'fit-columns';
    const scaleRow = document.getElementById('print-scale-row');
    if (scaleRow) scaleRow.hidden = fitMode !== 'actual';
    const fitCustomRow = document.getElementById('print-fit-custom-row');
    if (fitCustomRow) fitCustomRow.hidden = fitMode !== 'fit-custom';

    const mPreset = document.getElementById('print-margins-preset')?.value || 'normal';
    const mCustomRow = document.getElementById('print-margins-custom-row');
    if (mCustomRow) mCustomRow.hidden = mPreset !== 'custom';

    const pagesMode = document.getElementById('print-pages-mode')?.value || 'all';
    const pageRangeRow = document.getElementById('print-page-range-row');
    if (pageRangeRow) pageRangeRow.hidden = pagesMode !== 'range';

    const hdrPreset = document.getElementById('print-header-preset')?.value || 'none';
    const hdrCustom = document.getElementById('print-header-custom');
    if (hdrCustom) hdrCustom.hidden = hdrPreset !== 'custom';

    const ftrPreset = document.getElementById('print-footer-preset')?.value || 'none';
    const ftrCustom = document.getElementById('print-footer-custom');
    if (ftrCustom) ftrCustom.hidden = ftrPreset !== 'custom';

    const scope = document.getElementById('print-scope')?.value || 'active-sheet';
    const ignoreRow = document.getElementById('print-ignore-area-row');
    if (ignoreRow) {
      const hasPa = Boolean(el?.controller?.printSetup?.printArea);
      ignoreRow.hidden = !hasPa || scope === 'selection';
    }
  }

  function syncCustomPaperOptionInSelect(ps) {
    const paperSel = document.getElementById('print-paper-size');
    const rawPaper = ps?.paperSize || 'A4';
    const isCustom =
      rawPaper === 'Custom' || !['A4', 'Letter', 'A3', 'Legal'].includes(String(rawPaper));
    let customOpt = paperSel?.querySelector?.('option[value="Custom"]') || null;
    if (isCustom) {
      const cw = Number(
        ps?.customPaperWidthMm ?? ps?.customWidthMm ?? ps?.customPaperMm?.[0] ?? 210,
      );
      const ch = Number(
        ps?.customPaperHeightMm ?? ps?.customHeightMm ?? ps?.customPaperMm?.[1] ?? 297,
      );
      const safeW = Number.isFinite(cw) && cw >= 25 ? Number(cw.toFixed(1)) : 210;
      const safeH = Number.isFinite(ch) && ch >= 25 ? Number(ch.toFixed(1)) : 297;
      activeCustomPaperMm = [safeW, safeH];
      if (paperSel && !customOpt && typeof document.createElement === 'function') {
        customOpt = document.createElement('option');
        customOpt.value = 'Custom';
        paperSel.appendChild(customOpt);
      }
      if (customOpt) {
        customOpt.hidden = false;
        customOpt.textContent = l10n().paperCustom(safeW, safeH);
      }
      return 'Custom';
    }
    activeCustomPaperMm = null;
    if (customOpt) {
      customOpt.hidden = true;
    }
    return rawPaper;
  }

  function populateControls() {
    const ps = el?.controller?.printSetup;
    const setVal = (id, v) => {
      const node = document.getElementById(id);
      if (node && v !== undefined && v !== null) node.value = String(v);
    };
    const setChk = (id, v) => {
      const node = document.getElementById(id);
      if (node) node.checked = Boolean(v);
    };

    const selection = currentSelectionRange();
    const selA1 = selection ? formatRangeAddress(selection) : '';
    setSelectOptionText('print-scope', 'selection', l10n().scopeSelection(selA1));
    setVal('print-scope', 'active-sheet');
    setChk('print-ignore-area', false);
    setVal('print-pages-mode', 'all');
    setVal('print-page-from', 1);

    if (ps) {
      const effectivePaperVal = syncCustomPaperOptionInSelect(ps);
      setVal('print-paper-size', effectivePaperVal);
      setVal('print-orientation', ps.orientation || 'portrait');
      setVal('print-fit-mode', ps.fitMode || 'fit-columns');
      setVal('print-scale-percent', ps.scalePercent ?? 100);
      setVal('print-fit-wide', ps.fitToWidth ?? 1);
      setVal('print-fit-tall', ps.fitToHeight ?? 0);

      const m = ps.marginsMm || MARGIN_PRESETS_MM.normal;
      const preset = detectMarginPreset(m);
      setVal('print-margins-preset', preset);
      setVal('print-margin-top', Number(m.top.toFixed(1)));
      setVal('print-margin-right', Number(m.right.toFixed(1)));
      setVal('print-margin-bottom', Number(m.bottom.toFixed(1)));
      setVal('print-margin-left', Number(m.left.toFixed(1)));
      setChk('print-center-horiz', ps.centerHorizontally);
      setChk('print-center-vert', ps.centerVertically);

      setVal('print-repeat-rows', ps.repeatHeaderRows ?? 0);
      setVal('print-repeat-cols', ps.repeatHeaderCols ?? 0);
      setVal('print-page-order', ps.pageOrder || 'down-then-over');
      setChk('print-gridlines', ps.showGridlines);
      setChk('print-headings', ps.showHeadings);
      setChk('print-black-white', ps.blackAndWhite);

      const hPreset = classifyHfPreset(ps.headerTemplate);
      setVal('print-header-preset', hPreset);
      setVal('print-header-custom', ps.headerTemplate || '');

      const fPreset = classifyHfPreset(ps.footerTemplate);
      setVal('print-footer-preset', fPreset);
      setVal('print-footer-custom', ps.footerTemplate || '');
    } else {
      activeCustomPaperMm = null;
      setVal('print-header-preset', 'none');
      setVal('print-header-custom', '');
      setVal('print-footer-preset', 'none');
      setVal('print-footer-custom', '');
    }
    syncConditionalFields();
  }

  function readMarginsMm() {
    const mPreset = document.getElementById('print-margins-preset')?.value || 'normal';
    if (mPreset === 'narrow' || mPreset === 'wide' || mPreset === 'normal') {
      return MARGIN_PRESETS_MM[mPreset];
    }
    const readMm = (id, fb) => {
      const v = Number(document.getElementById(id)?.value);
      return Number.isFinite(v) ? Math.max(0, Math.min(120, v)) : fb;
    };
    const prevMargins = el?.controller?.printSetup?.marginsMm;
    const prevHeader = Number(prevMargins?.header);
    const prevFooter = Number(prevMargins?.footer);
    return {
      top: readMm('print-margin-top', 19.05),
      right: readMm('print-margin-right', 17.78),
      bottom: readMm('print-margin-bottom', 19.05),
      left: readMm('print-margin-left', 17.78),
      header: Number.isFinite(prevHeader) && prevHeader >= 0 ? prevHeader : 7.62,
      footer: Number.isFinite(prevFooter) && prevFooter >= 0 ? prevFooter : 7.62,
    };
  }

  function readSetupControls() {
    const paperSize = document.getElementById('print-paper-size')?.value || 'A4';
    const orientation = document.getElementById('print-orientation')?.value || 'portrait';
    const fitMode = document.getElementById('print-fit-mode')?.value || 'fit-columns';
    const scaleRaw = Number(document.getElementById('print-scale-percent')?.value || 100);
    const scalePercent = Number.isFinite(scaleRaw) ? Math.max(10, Math.min(400, Math.round(scaleRaw))) : 100;
    const fitWideRaw = Number(document.getElementById('print-fit-wide')?.value ?? 1);
    const fitToWidth = Number.isFinite(fitWideRaw) ? Math.max(0, Math.min(999, Math.trunc(fitWideRaw))) : 1;
    const fitTallRaw = Number(document.getElementById('print-fit-tall')?.value ?? 0);
    const fitToHeight = Number.isFinite(fitTallRaw) ? Math.max(0, Math.min(999, Math.trunc(fitTallRaw))) : 0;
    const marginsMm = readMarginsMm();

    const centerHorizontally = Boolean(document.getElementById('print-center-horiz')?.checked);
    const centerVertically = Boolean(document.getElementById('print-center-vert')?.checked);
    const repeatRowsRaw = Number(document.getElementById('print-repeat-rows')?.value || 0);
    const repeatHeaderRows = Number.isFinite(repeatRowsRaw) ? Math.max(0, Math.min(50, Math.trunc(repeatRowsRaw))) : 0;
    const repeatColsRaw = Number(document.getElementById('print-repeat-cols')?.value || 0);
    const repeatHeaderCols = Number.isFinite(repeatColsRaw) ? Math.max(0, Math.min(26, Math.trunc(repeatColsRaw))) : 0;
    const pageOrder = document.getElementById('print-page-order')?.value || 'down-then-over';
    const showGridlines = Boolean(document.getElementById('print-gridlines')?.checked);
    const showHeadings = Boolean(document.getElementById('print-headings')?.checked);
    const blackAndWhite = Boolean(document.getElementById('print-black-white')?.checked);
    const headerTemplate = resolveHfTemplate('print-header-preset', 'print-header-custom');
    const footerTemplate = resolveHfTemplate('print-footer-preset', 'print-footer-custom');
    const customDims =
      paperSize === 'Custom' && Array.isArray(activeCustomPaperMm)
        ? {
            customPaperMm: activeCustomPaperMm,
            customPaperWidthMm: activeCustomPaperMm[0],
            customPaperHeightMm: activeCustomPaperMm[1],
            customWidthMm: activeCustomPaperMm[0],
            customHeightMm: activeCustomPaperMm[1],
          }
        : {};

    return {
      paperSize,
      ...customDims,
      orientation,
      fitMode,
      scalePercent,
      fitToWidth,
      fitToHeight,
      marginsMm,
      centerHorizontally,
      centerVertically,
      pageOrder,
      repeatHeaderRows,
      repeatHeaderCols,
      showGridlines,
      showHeadings,
      blackAndWhite,
      locale: locale(),
      headerTemplate,
      footerTemplate,
    };
  }

  function readPrintOverride() {
    const scope = document.getElementById('print-scope')?.value || 'active-sheet';
    const ignorePrintArea = Boolean(document.getElementById('print-ignore-area')?.checked);
    const selRange = scope === 'selection' ? currentSelectionRange() : null;
    return {
      scope,
      ...(selRange ? { selectionRange: selRange } : {}),
      ignorePrintArea,
      locale: locale(),
    };
  }

  function marginsDifferMm(a, b) {
    if (!a || !b) return true;
    const diff = (x, y) => Math.abs(Number(x) - Number(y)) > 0.06;
    return (
      diff(a.top, b.top) ||
      diff(a.right, b.right) ||
      diff(a.bottom, b.bottom) ||
      diff(a.left, b.left)
    );
  }

  function persistSetup(setup) {
    if (typeof el?.controller?.updatePrintSetup !== 'function') return;
    const prev = el.controller.printSetup;
    const patch = {};
    if (setup.paperSize !== prev?.paperSize) {
      patch.paperSize = setup.paperSize;
      if (setup.paperSize === 'Custom' && Array.isArray(setup.customPaperMm)) {
        patch.customPaperWidthMm = setup.customPaperMm[0];
        patch.customPaperHeightMm = setup.customPaperMm[1];
        patch.customWidthMm = setup.customPaperMm[0];
        patch.customHeightMm = setup.customPaperMm[1];
      }
    }
    if (setup.orientation !== prev?.orientation) patch.orientation = setup.orientation;
    if (setup.fitMode !== prev?.fitMode) patch.fitMode = setup.fitMode;
    if (setup.scalePercent !== prev?.scalePercent) patch.scalePercent = setup.scalePercent;
    if (setup.fitToWidth !== prev?.fitToWidth) patch.fitToWidth = setup.fitToWidth;
    if (setup.fitToHeight !== prev?.fitToHeight) patch.fitToHeight = setup.fitToHeight;
    if (marginsDifferMm(setup.marginsMm, prev?.marginsMm)) {
      patch.marginsMm = setup.marginsMm;
    }
    if (setup.centerHorizontally !== Boolean(prev?.centerHorizontally)) {
      patch.centerHorizontally = setup.centerHorizontally;
    }
    if (setup.centerVertically !== Boolean(prev?.centerVertically)) {
      patch.centerVertically = setup.centerVertically;
    }
    if (setup.pageOrder !== prev?.pageOrder) patch.pageOrder = setup.pageOrder;
    if (setup.repeatHeaderRows !== (prev?.repeatHeaderRows ?? 0)) {
      patch.repeatHeaderRows = setup.repeatHeaderRows;
    }
    if (setup.repeatHeaderCols !== (prev?.repeatHeaderCols ?? 0)) {
      patch.repeatHeaderCols = setup.repeatHeaderCols;
    }
    if (setup.showGridlines !== Boolean(prev?.showGridlines)) {
      patch.showGridlines = setup.showGridlines;
    }
    if (setup.showHeadings !== Boolean(prev?.showHeadings)) {
      patch.showHeadings = setup.showHeadings;
    }
    if (setup.blackAndWhite !== Boolean(prev?.blackAndWhite)) {
      patch.blackAndWhite = setup.blackAndWhite;
    }
    if (setup.headerTemplate !== (prev?.headerTemplate ?? '')) {
      patch.headerTemplate = setup.headerTemplate;
    }
    if (setup.footerTemplate !== (prev?.footerTemplate ?? '')) {
      patch.footerTemplate = setup.footerTemplate;
    }
    if (Object.keys(patch).length > 0) {
      el.controller.updatePrintSetup(patch);
    }
  }

  function updatePaperCardAspect(paperWidthMm, paperHeightMm) {
    const stage = document.getElementById('rs-print-paper-stage');
    const card = document.getElementById('rs-print-paper-card');
    if (!stage || !card || typeof stage.getBoundingClientRect !== 'function') return;
    const rect = stage.getBoundingClientRect();
    if (!rect || !rect.width || !rect.height) return;
    const pw = Math.max(40, Number(paperWidthMm) || 210);
    const ph = Math.max(40, Number(paperHeightMm) || 297);
    const availW = Math.max(220, rect.width - 12);
    const availH = Math.max(220, rect.height - 12);
    const ratio = pw / ph;
    let w = availW;
    let h = w / ratio;
    if (h > availH) {
      h = availH;
      w = h * ratio;
    }
    if (card.style) {
      card.style.width = `${Math.round(w)}px`;
      card.style.height = `${Math.round(h)}px`;
    }
    if (printPreviewFrame?.style) {
      const pagePxW = pw * (96 / 25.4);
      const pagePxH = ph * (96 / 25.4);
      printPreviewFrame.style.width = `${pagePxW.toFixed(1)}px`;
      printPreviewFrame.style.height = `${pagePxH.toFixed(1)}px`;
      printPreviewFrame.style.transformOrigin = '0 0';
      printPreviewFrame.style.transform = `scale(${(w / pagePxW).toFixed(4)})`;
    }
  }

  function renderPrintHtml() {
    const setup = readSetupControls();
    const override = readPrintOverride();
    const title = documentTitle();

    const pagesMode = document.getElementById('print-pages-mode')?.value || 'all';
    let startPage = 1;
    let endPage = 0;
    if (pagesMode === 'range') {
      const f = Number(document.getElementById('print-page-from')?.value || 1);
      const t = Number(document.getElementById('print-page-to')?.value || printTotalPages);
      startPage = Math.max(1, Math.min(printTotalPages, Number.isFinite(f) ? Math.trunc(f) : 1));
      endPage = Math.max(
        startPage,
        Math.min(printTotalPages, Number.isFinite(t) ? Math.trunc(t) : printTotalPages),
      );
    }

    const html =
      typeof el?.controller?.renderPrintPagesHtml === 'function'
        ? el.controller.renderPrintPagesHtml(startPage, endPage, title, override)
        : el.controller.generatePrintHtml(title, { ...setup, ...override });

    return {
      setup,
      html,
    };
  }

  function refreshPreview(options = {}) {
    if (!printPreviewFrame) return;
    syncConditionalFields();
    const setup = readSetupControls();
    if (options.persistToSheet) {
      persistSetup(setup);
    }
    const override = readPrintOverride();
    const title = documentTitle();

    if (typeof el?.controller?.computePrintPlan === 'function') {
      const plan = el.controller.computePrintPlan(override);
      printTotalPages = Math.max(1, Math.trunc(plan.totalPages || 1));
      updatePaperCardAspect(plan.paperWidthMm, plan.paperHeightMm);
    } else {
      printTotalPages = 1;
    }

    if (printCurrentPage > printTotalPages) printCurrentPage = printTotalPages;
    if (printCurrentPage < 1) printCurrentPage = 1;

    setSelectOptionText('print-pages-mode', 'all', l10n().printPagesAll(printTotalPages));
    const toInput = document.getElementById('print-page-to');
    const fromInput = document.getElementById('print-page-from');
    if (fromInput) fromInput.max = String(printTotalPages);
    if (toInput) {
      toInput.max = String(printTotalPages);
      if (options.resetRangeEnd || (document.getElementById('print-pages-mode')?.value || 'all') === 'all') {
        toInput.value = String(printTotalPages);
      } else if (Number(toInput.value) > printTotalPages) {
        toInput.value = String(printTotalPages);
      }
    }

    const warnEl = document.getElementById('print-large-doc-warn');
    if (warnEl) {
      if (printTotalPages > 100) {
        warnEl.hidden = false;
        warnEl.textContent = l10n().printLargeDocWarn(printTotalPages);
      } else {
        warnEl.hidden = true;
      }
    }

    setElementText('print-page-indicator', l10n().pageIndicator(printCurrentPage, printTotalPages));
    const setDis = (id, dis) => {
      const btn = document.getElementById(id);
      if (btn) btn.disabled = dis;
    };
    setDis('btn-print-first', printCurrentPage <= 1);
    setDis('btn-print-prev', printCurrentPage <= 1);
    setDis('btn-print-next', printCurrentPage >= printTotalPages);
    setDis('btn-print-last', printCurrentPage >= printTotalPages);

    printPreviewFrame.srcdoc =
      typeof el?.controller?.renderPrintPagesHtml === 'function'
        ? el.controller.renderPrintPagesHtml(printCurrentPage, printCurrentPage, title, override)
        : el.controller.generatePrintHtml(title, { ...setup, ...override });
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
      escapeBar.setAttribute('aria-label', l10n().printEscapeRegion);

      const label = document.createElement('span');
      label.className = 'rs-print-escape-text';
      label.textContent = l10n().printEscapeText;

      const exitBtn = document.createElement('button');
      exitBtn.type = 'button';
      exitBtn.id = 'btn-exit-print-mode';
      exitBtn.className = 'rs-primary-btn rs-btn-sm';
      exitBtn.textContent = l10n().printExitBtn;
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
    inPrintMode = true;
    onPrintModeChange();

    if (showEscapeBar) {
      document.getElementById('btn-exit-print-mode')?.focus();
    }
  }

  function exitLightPaperPrintDom() {
    document.documentElement.classList.remove('rs-print-mode');
    document.documentElement.setAttribute('data-rs-theme', theme());
    if (printHost) {
      printHost.setAttribute('aria-hidden', 'true');
      printHost.innerHTML = '';
    }
    inPrintMode = false;
    onPrintModeChange();
    focusGrid();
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
        const { html } = renderPrintHtml();
        enterLightPaperPrintDom(html, { showEscapeBar: true });
      } catch (err) {
        console.warn('[desktop-bridge] beforeprint render failed', err);
      }
    }
  });

  window.addEventListener('afterprint', () => {
    if (document.documentElement.classList.contains('rs-print-mode')) {
      exitLightPaperPrintDom();
    }
  });

  function open() {
    printCurrentPage = 1;
    populateControls();
    if (!printDialog.open) {
      printDialog.showModal();
    }
    refreshPreview({ resetRangeEnd: true });
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(() => {
        if (typeof el?.controller?.computePrintPlan === 'function') {
          const plan = el.controller.computePrintPlan(readPrintOverride());
          updatePaperCardAspect(plan.paperWidthMm, plan.paperHeightMm);
        }
      });
    }
  }

  async function exportPdf() {
    if (isBusy()) return;
    setBusy(true);
    try {
      const { setup, html } = renderPrintHtml();
      printDialog?.close();
      enterLightPaperPrintDom(html, { showEscapeBar: false });
      // Allow 1 layout frame so WebView2 renders the Light-Paper vector table before PrintToPdf
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      const res = await callHostRpc('print.exportPdf', {
        tabId: selectedTabId(),
        setup,
      }, 0);
      if (res?.exported) {
        showToast(l10n().pdfExported(res.path), 'success');
      }
    } catch (err) {
      presentError(err, l10n().errExportPdf);
    } finally {
      setBusy(false);
      exitLightPaperPrintDom();
    }
  }

  async function systemPrint() {
    const { setup, html } = renderPrintHtml();
    printDialog?.close();
    // Populate `#rs-print-host` synchronously BEFORE `window.print()` / `ShowPrintUI` so both
    // LAN browser colleagues (`/s/<room>`) and Desktop WebView2 render full vector Light-Paper output!
    enterLightPaperPrintDom(html, { showEscapeBar: true });

    if (!isNativeDesktopHost) {
      try {
        window.print();
      } catch (err) {
        exitLightPaperPrintDom();
        presentError(err, l10n().errBrowserPrint);
      }
      return;
    }

    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    try {
      const res = await callHostRpc('print.showSystemDialog', { tabId: selectedTabId(), setup }, 0);
      // WebKit has no `afterprint` for a dialog that the host opened.
      if (res?.closed) exitLightPaperPrintDom();
    } catch (err) {
      exitLightPaperPrintDom();
      presentError(err, l10n().errSystemPrint);
    }
  }

  for (const id of [
    'print-paper-size',
    'print-orientation',
    'print-fit-mode',
    'print-scale-percent',
    'print-fit-wide',
    'print-fit-tall',
    'print-margins-preset',
    'print-margin-top',
    'print-margin-right',
    'print-margin-bottom',
    'print-margin-left',
    'print-center-horiz',
    'print-center-vert',
    'print-repeat-rows',
    'print-repeat-cols',
    'print-page-order',
    'print-gridlines',
    'print-headings',
    'print-black-white',
    'print-header-preset',
    'print-header-custom',
    'print-footer-preset',
    'print-footer-custom',
  ]) {
    document.getElementById(id)?.addEventListener('change', () => {
      if (id === 'print-margins-preset') {
        const p = document.getElementById('print-margins-preset')?.value;
        if (p === 'normal' || p === 'narrow' || p === 'wide') {
          const m = MARGIN_PRESETS_MM[p];
          const setV = (mid, val) => {
            const inp = document.getElementById(mid);
            if (inp) inp.value = String(Number(val.toFixed(1)));
          };
          setV('print-margin-top', m.top);
          setV('print-margin-right', m.right);
          setV('print-margin-bottom', m.bottom);
          setV('print-margin-left', m.left);
        }
      }
      refreshPreview({ persistToSheet: true });
    });
  }
  for (const id of ['print-scope', 'print-ignore-area']) {
    document.getElementById(id)?.addEventListener('change', () => {
      printCurrentPage = 1;
      refreshPreview({ resetRangeEnd: true });
    });
  }
  document.getElementById('print-pages-mode')?.addEventListener('change', () => {
    syncConditionalFields();
    if (document.getElementById('print-pages-mode')?.value === 'range') {
      printCurrentPage = Math.max(1, Number(document.getElementById('print-page-from')?.value || 1));
      refreshPreview();
    }
  });
  document.getElementById('print-page-from')?.addEventListener('change', () => {
    const fEl = document.getElementById('print-page-from');
    const tEl = document.getElementById('print-page-to');
    const f = Math.max(1, Math.min(printTotalPages, Math.trunc(Number(fEl?.value || 1))));
    if (fEl) fEl.value = String(f);
    if (tEl && Number(tEl.value) < f) tEl.value = String(f);
    printCurrentPage = f;
    refreshPreview();
  });
  document.getElementById('print-page-to')?.addEventListener('change', () => {
    const f = Math.max(1, Number(document.getElementById('print-page-from')?.value || 1));
    const tEl = document.getElementById('print-page-to');
    const t = Math.max(f, Math.min(printTotalPages, Math.trunc(Number(tEl?.value || printTotalPages))));
    if (tEl) tEl.value = String(t);
  });
  document.getElementById('btn-print-first')?.addEventListener('click', () => {
    printCurrentPage = 1;
    refreshPreview();
  });
  document.getElementById('btn-print-prev')?.addEventListener('click', () => {
    printCurrentPage = Math.max(1, printCurrentPage - 1);
    refreshPreview();
  });
  document.getElementById('btn-print-next')?.addEventListener('click', () => {
    printCurrentPage = Math.min(printTotalPages, printCurrentPage + 1);
    refreshPreview();
  });
  document.getElementById('btn-print-last')?.addEventListener('click', () => {
    printCurrentPage = printTotalPages;
    refreshPreview();
  });
  document.getElementById('btn-export-pdf')?.addEventListener('click', () => void exportPdf());
  document.getElementById('btn-system-print')?.addEventListener('click', () => void systemPrint());

  return {
    open,
    isPrinting: () => inPrintMode,
    refreshTexts() {
      if (activeCustomPaperMm) {
        setSelectOptionText('print-paper-size', 'Custom', l10n().paperCustom(...activeCustomPaperMm));
      }
    },
  };
}
