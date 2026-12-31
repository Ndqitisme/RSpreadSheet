/**
 * @rspreadsheet/core — Excel-Grade Page Setup & Lazy Per-Page Vector Print Preview Dialog.
 *
 * Uses `computePrintPlan` (`< 10 ms`, 0 cell JSON) + single-page `renderPrintPagesHtml(cur, cur)`
 * so 50,000-row / 3,000-page workbooks preview instantaneously in `< 50 KB` RAM.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import { renderIconSvg } from '@rspreadsheet/theme';
import type { ChromeMessages } from './chrome.js';
import {
  EXCEL_MARGIN_PRESETS_MM,
  PRINT_PAPER_SIZE_OPTIONS,
  defaultPrintFooterTemplate,
  detectPrintMarginPreset,
  formatPrintAreaA1,
  printVectorHtmlInIframe,
  type PrintFitMode,
  type PrintMarginPreset,
  type PrintMarginsMm,
  type PrintOrientation,
  type PrintPageOrder,
  type PrintPageSetup,
  type PrintPaperSize,
  type PrintPlanSummary,
  type PrintRenderOverride,
  type PrintScope,
} from './print.js';

export interface MountPrintDialogHost {
  readonly overlayLayerEl: HTMLElement;
  readonly messages: ChromeMessages;
  readonly locale: string;
  readonly workbookTitle: string;
  readonly selectionRange: CellRange | null;
  getPrintSetup(): PrintPageSetup;
  updatePrintSetup(patch: Partial<PrintPageSetup>): PrintPageSetup;
  computePrintPlan(override?: PrintRenderOverride): PrintPlanSummary;
  renderPrintPagesHtml(lo: number, hi: number, title: string, ov?: PrintRenderOverride): string;
  /** Set when the setup can be stored in the workbook, not only used for this print. */
  readonly canKeepSetup: boolean;
  onClose(restoreFocus: boolean): void;
  /** Takes back every change made through `updatePrintSetup`, then closes. */
  onCancel(): void;
  trapFocusOnTab(container: HTMLElement, ev: KeyboardEvent): void;
}

interface PrintDialogState {
  scope: PrintScope;
  ignorePrintArea: boolean;
  pagesMode: 'all' | 'range';
  fromPage: number;
  toPage: number;
  currentPage: number;
  totalPages: number;
}

interface PrintFormHelpers {
  readonly doc: Document;
  select(l: string, o: readonly (readonly [string, string])[], init: string, cb: (v: string) => void): { wrap: HTMLLabelElement; select: HTMLSelectElement };
  num(l: string, init: number, mn: number, mx: number, st: number, cb: (v: number) => void): { wrap: HTMLLabelElement; input: HTMLInputElement };
  check(l: string, init: boolean, cb: (v: boolean) => void): { wrap: HTMLLabelElement; input: HTMLInputElement };
  section(...nodes: HTMLElement[]): HTMLDivElement;
  grid(cols: 2 | 4, ...nodes: HTMLElement[]): HTMLDivElement;
}

const LARGE_PRINT_PAGE_WARN_THRESHOLD = 100;

function mkEl<K extends keyof HTMLElementTagNameMap>(doc: Document, tag: K, cls?: string, txt?: string): HTMLElementTagNameMap[K] {
  const el = doc.createElement(tag);
  if (cls) el.className = cls;
  if (txt !== undefined) el.textContent = txt;
  return el;
}

function createPrintFormHelpers(doc: Document): PrintFormHelpers {
  return {
    doc,
    select(label, opts, init, onChange) {
      const wrap = mkEl(doc, 'label', 'rs-field');
      const sel = mkEl(doc, 'select', 'rs-select');
      sel.style.width = '100%';
      for (const [val, txt] of opts) {
        const o = mkEl(doc, 'option', undefined, txt);
        o.value = val;
        if (val === init) o.selected = true;
        sel.appendChild(o);
      }
      sel.value = init;
      sel.addEventListener('change', () => onChange(sel.value));
      wrap.append(mkEl(doc, 'span', undefined, label), sel);
      return { wrap, select: sel };
    },
    num(label, init, min, max, step, onChange) {
      const wrap = mkEl(doc, 'label', 'rs-field');
      const inp = Object.assign(mkEl(doc, 'input', 'rs-input rs-tabular-nums'), { type: 'number', min: String(min), max: String(max), step: String(step), value: String(init) });
      inp.style.width = '100%';
      inp.addEventListener('change', () => {
        const raw = Number(inp.value);
        const clamped = Number.isFinite(raw) ? Math.min(max, Math.max(min, raw)) : init;
        inp.value = String(clamped);
        onChange(clamped);
      });
      wrap.append(mkEl(doc, 'span', undefined, label), inp);
      return { wrap, input: inp };
    },
    check(label, init, onChange) {
      const wrap = mkEl(doc, 'label', 'rs-filter-row');
      const cb = Object.assign(mkEl(doc, 'input', 'rs-filter-checkbox'), { type: 'checkbox', checked: init });
      cb.addEventListener('change', () => onChange(cb.checked));
      const left = mkEl(doc, 'span', 'rs-filter-row-left');
      left.append(cb, mkEl(doc, 'span', undefined, label));
      wrap.appendChild(left);
      return { wrap, input: cb };
    },
    section(...nodes) {
      const el = mkEl(doc, 'div', 'rs-print-section');
      el.append(...nodes);
      return el;
    },
    grid(cols, ...nodes) {
      const el = mkEl(doc, 'div', cols === 4 ? 'rs-print-grid-4' : 'rs-print-grid-2');
      el.append(...nodes);
      return el;
    },
  };
}

function buildScopeSection(
  f: PrintFormHelpers,
  host: MountPrintDialogHost,
  st: PrintDialogState,
  onRefresh: (resetRangeEnd: boolean) => void,
  onGoPage: (p: number) => void,
) {
  const msg = host.messages;
  const selA1 = formatPrintAreaA1(host.selectionRange) || 'A1';
  const scopeField = f.select(msg.printScope, [['active-sheet', msg.scopeActiveSheet], ['selection', msg.scopeSelection.replace('{0}', selA1)], ['workbook', msg.scopeWorkbook]], st.scope, (v) => { st.scope = v as PrintScope; st.currentPage = 1; onRefresh(true); });
  const ignorePa = f.check(msg.ignorePrintArea, st.ignorePrintArea, (checked) => { st.ignorePrintArea = checked; st.currentPage = 1; onRefresh(true); });
  ignorePa.wrap.hidden = !host.getPrintSetup().printArea;

  const fromF = f.num(msg.printPageFrom, 1, 1, 999999, 1, (v) => {
    st.fromPage = Math.max(1, Math.min(st.totalPages, Math.trunc(v)));
    fromF.input.value = String(st.fromPage);
    if (st.toPage < st.fromPage) { st.toPage = st.fromPage; toF.input.value = String(st.toPage); }
    onGoPage(st.fromPage);
  });
  const toF = f.num(msg.printPageTo, 1, 1, 999999, 1, (v) => {
    st.toPage = Math.max(st.fromPage, Math.min(st.totalPages, Math.trunc(v)));
    toF.input.value = String(st.toPage);
  });
  const rangeRow = f.grid(2, fromF.wrap, toF.wrap);
  rangeRow.hidden = true;
  const pagesMode = f.select(msg.printPagesMode, [['all', msg.printPagesAll.replace('{0}', '1')], ['range', msg.printPagesRange]], st.pagesMode, (v) => {
    st.pagesMode = v === 'range' ? 'range' : 'all';
    rangeRow.hidden = st.pagesMode !== 'range';
    if (st.pagesMode === 'range') onGoPage(st.fromPage);
  });
  const warnEl = f.doc.createElement('div');
  warnEl.className = 'rs-print-warn rs-tabular-nums';
  warnEl.hidden = true;
  return { el: f.section(f.grid(2, scopeField.wrap, pagesMode.wrap), ignorePa.wrap, rangeRow, warnEl), ignoreWrap: ignorePa.wrap, pagesSelect: pagesMode.select, fromInput: fromF.input, toInput: toF.input, warnEl };
}

function buildLayoutSection(f: PrintFormHelpers, host: MountPrintDialogHost, s0: PrintPageSetup, onRefresh: () => void): HTMLElement {
  const msg = host.messages;
  const cw = s0.customWidthMm ?? s0.customPaperWidthMm;
  const ch = s0.customHeightMm ?? s0.customPaperHeightMm;
  const paperOpts: readonly (readonly [PrintPaperSize, string])[] =
    s0.paperSize === 'Custom'
      ? [
          ...PRINT_PAPER_SIZE_OPTIONS,
          [
            'Custom',
            `Custom (${Math.round(cw ?? 210)} × ${Math.round(ch ?? 297)} mm)`,
          ],
        ]
      : PRINT_PAPER_SIZE_OPTIONS;
  const paper = f.select(msg.paperSize, paperOpts, s0.paperSize, (v) => (host.updatePrintSetup({ paperSize: v as PrintPaperSize }), onRefresh()));
  const orient = f.select(msg.orientation, [['portrait', msg.portrait], ['landscape', msg.landscape]], s0.orientation, (v) => (host.updatePrintSetup({ orientation: v as PrintOrientation }), onRefresh()));
  const scaleF = f.num(msg.scalePercentLabel, s0.scalePercent, 10, 400, 5, (v) => (host.updatePrintSetup({ scalePercent: Math.round(v) }), onRefresh()));
  const fitW = f.num(msg.fitPagesWide, s0.fitToWidth ?? 1, 0, 999, 1, (v) => (host.updatePrintSetup({ fitMode: 'fit-custom', fitToWidth: Math.trunc(v) }), onRefresh()));
  const fitH = f.num(msg.fitPagesTall, s0.fitToHeight ?? 1, 0, 999, 1, (v) => (host.updatePrintSetup({ fitMode: 'fit-custom', fitToHeight: Math.trunc(v) }), onRefresh()));
  const fitCustomRow = f.grid(2, fitW.wrap, fitH.wrap);
  const syncFitVis = (fm: PrintFitMode): void => { scaleF.wrap.hidden = fm !== 'actual'; fitCustomRow.hidden = fm !== 'fit-custom'; };
  syncFitVis(s0.fitMode);
  const fit = f.select(msg.fitMode, [['fit-columns', msg.fitColumns], ['fit-rows', msg.fitRows], ['fit-sheet', msg.fitSheet], ['actual', msg.actualSize], ['fit-custom', msg.fitCustom]], s0.fitMode, (v) => {
    const fm = v as PrintFitMode;
    syncFitVis(fm);
    host.updatePrintSetup({ fitMode: fm, ...(fm === 'fit-custom' ? { fitToWidth: Number(fitW.input.value) || 1, fitToHeight: Number(fitH.input.value) || 0 } : {}) });
    onRefresh();
  });
  return f.section(f.grid(2, paper.wrap, orient.wrap), fit.wrap, scaleF.wrap, fitCustomRow);
}

function buildMarginsSection(f: PrintFormHelpers, host: MountPrintDialogHost, s0: PrintPageSetup, onRefresh: () => void): HTMLElement {
  const msg = host.messages;
  const preset0 = detectPrintMarginPreset(s0.marginsMm);
  const patchM = (p: Partial<PrintMarginsMm>): void => { host.updatePrintSetup({ marginsMm: { ...host.getPrintSetup().marginsMm, ...p } }); onRefresh(); };
  const mT = f.num(msg.marginTop, Number(s0.marginsMm.top.toFixed(1)), 0, 120, 1, (v) => patchM({ top: v }));
  const mR = f.num(msg.marginRight, Number(s0.marginsMm.right.toFixed(1)), 0, 120, 1, (v) => patchM({ right: v }));
  const mB = f.num(msg.marginBottom, Number(s0.marginsMm.bottom.toFixed(1)), 0, 120, 1, (v) => patchM({ bottom: v }));
  const mL = f.num(msg.marginLeft, Number(s0.marginsMm.left.toFixed(1)), 0, 120, 1, (v) => patchM({ left: v }));
  const customMGrid = f.grid(2, mT.wrap, mB.wrap, mL.wrap, mR.wrap);
  customMGrid.hidden = preset0 !== 'custom';
  const mPreset = f.select(msg.marginsLabel, [['normal', msg.marginNormal], ['narrow', msg.marginNarrow], ['wide', msg.marginWide], ['custom', msg.marginCustom]], preset0, (v) => {
    const pr = v as PrintMarginPreset;
    customMGrid.hidden = pr !== 'custom';
    if (pr !== 'custom') {
      const nm = EXCEL_MARGIN_PRESETS_MM[pr];
      mT.input.value = String(Number(nm.top.toFixed(1)));
      mR.input.value = String(Number(nm.right.toFixed(1)));
      mB.input.value = String(Number(nm.bottom.toFixed(1)));
      mL.input.value = String(Number(nm.left.toFixed(1)));
      host.updatePrintSetup({ marginsMm: nm });
      onRefresh();
    }
  });
  const cH = f.check(msg.centerHoriz, Boolean(s0.centerHorizontally), (v) => (host.updatePrintSetup({ centerHorizontally: v }), onRefresh()));
  const cV = f.check(msg.centerVert, Boolean(s0.centerVertically), (v) => (host.updatePrintSetup({ centerVertically: v }), onRefresh()));
  return f.section(mPreset.wrap, customMGrid, f.grid(2, cH.wrap, cV.wrap));
}

function buildSheetSection(f: PrintFormHelpers, host: MountPrintDialogHost, s0: PrintPageSetup, onRefresh: () => void): HTMLElement {
  const msg = host.messages;
  const [firstTitle, lastTitle] = s0.titleRows ?? [0, s0.repeatHeaderRows - 1];
  const applyTitleRows = (): void => {
    const count = Math.trunc(Number(repR.input.value));
    const first = Math.trunc(Number(fromR.input.value)) - 1;
    host.updatePrintSetup({ titleRows: count > 0 ? [first, first + count - 1] : null });
    onRefresh();
  };
  const repR = f.num(msg.repeatRows, lastTitle - firstTitle + 1, 0, 50, 1, applyTitleRows);
  const fromR = f.num(msg.repeatRowsFrom, firstTitle + 1, 1, 1_048_576, 1, applyTitleRows);
  const repC = f.num(msg.repeatCols, s0.repeatHeaderCols, 0, 26, 1, (v) => (host.updatePrintSetup({ repeatHeaderCols: Math.trunc(v) }), onRefresh()));
  const order = f.select(msg.pageOrderLabel, [['down-then-over', msg.orderDownOver], ['over-then-down', msg.orderOverDown]], s0.pageOrder ?? 'down-then-over', (v) => (host.updatePrintSetup({ pageOrder: v as PrintPageOrder }), onRefresh()));
  const gCb = f.check(msg.showGridlines, s0.showGridlines, (v) => (host.updatePrintSetup({ showGridlines: v }), onRefresh()));
  const hCb = f.check(msg.showHeadings, s0.showHeadings, (v) => (host.updatePrintSetup({ showHeadings: v }), onRefresh()));
  const bwCb = f.check(msg.blackAndWhite, Boolean(s0.blackAndWhite), (v) => (host.updatePrintSetup({ blackAndWhite: v }), onRefresh()));
  return f.section(f.grid(2, repR.wrap, fromR.wrap), f.grid(2, repC.wrap, order.wrap), gCb.wrap, hCb.wrap, bwCb.wrap);
}

function buildHfSection(f: PrintFormHelpers, host: MountPrintDialogHost, s0: PrintPageSetup, onRefresh: () => void): HTMLElement {
  const msg = host.messages;
  const defFtr = defaultPrintFooterTemplate(host.locale);
  const makeHf = (lbl: string, initTpl: string | undefined, isFtr: boolean, apply: (t: string) => void): HTMLElement => {
    const mode =
      initTpl === undefined || initTpl === null || initTpl === ''
        ? 'none'
        : initTpl === '&F — &A'
          ? 'file-sheet'
          : initTpl === '&A · &D'
            ? 'sheet-date'
            : initTpl === defFtr || initTpl === 'Trang &P / &N' || initTpl === 'Page &P / &N' || initTpl === '第 &P / &N 页'
              ? 'page-total'
              : 'custom';
    const inp = f.doc.createElement('input');
    inp.type = 'text';
    inp.className = 'rs-input';
    inp.style.width = '100%';
    inp.value = mode === 'custom' ? (initTpl ?? '') : (isFtr ? defFtr : '&F — &A');
    inp.placeholder = isFtr ? defFtr : '&F — &A';
    inp.hidden = mode !== 'custom';
    inp.addEventListener('change', () => apply(inp.value));
    const sel = f.select(lbl, [['none', msg.hfNone], ['file-sheet', msg.hfFileSheet], ['sheet-date', msg.hfSheetDate], ['page-total', msg.hfPageOfTotal], ['custom', msg.hfCustom]], mode, (v) => {
      inp.hidden = v !== 'custom';
      apply(v === 'none' ? '' : v === 'file-sheet' ? '&F — &A' : v === 'sheet-date' ? '&A · &D' : v === 'page-total' ? defFtr : inp.value);
    });
    const box = f.doc.createElement('div');
    box.style.cssText = 'display:flex;flex-direction:column;gap:4px;';
    box.append(sel.wrap, inp);
    return box;
  };
  return f.section(f.grid(2, makeHf(msg.headerLabel, s0.headerTemplate, false, (t) => (host.updatePrintSetup({ headerTemplate: t }), onRefresh())), makeHf(msg.footerLabel, s0.footerTemplate, true, (t) => (host.updatePrintSetup({ footerTemplate: t }), onRefresh()))));
}

function buildPreviewStage(doc: Document, msg: ChromeMessages, onStep: (target: 'first' | 'prev' | 'next' | 'last') => void) {
  const pane = doc.createElement('div');
  pane.className = 'rs-print-preview-pane';
  const pager = doc.createElement('div');
  pager.className = 'rs-print-pager';
  const mkBtn = (txt: string, tip: string, key: 'first' | 'prev' | 'next' | 'last'): HTMLButtonElement => {
    const b = doc.createElement('button');
    b.type = 'button';
    b.className = 'rs-btn rs-print-pager-btn';
    b.textContent = txt;
    b.title = tip;
    b.setAttribute('aria-label', tip);
    b.addEventListener('click', () => onStep(key));
    return b;
  };
  const pageMeta = doc.createElement('div');
  pageMeta.className = 'rs-print-page-meta rs-tabular-nums';
  const btnFirst = mkBtn('|‹', msg.firstPage, 'first');
  const btnPrev = mkBtn('‹', msg.prevPage, 'prev');
  const btnNext = mkBtn('›', msg.nextPage, 'next');
  const btnLast = mkBtn('›|', msg.lastPage, 'last');
  pager.append(btnFirst, btnPrev, pageMeta, btnNext, btnLast);

  const stage = doc.createElement('div');
  stage.className = 'rs-print-paper-stage';
  const card = doc.createElement('div');
  card.className = 'rs-print-paper-card';
  const frame = doc.createElement('iframe');
  frame.className = 'rs-print-preview-frame';
  frame.title = msg.printTitle;
  frame.tabIndex = -1;
  frame.setAttribute('scrolling', 'no');
  frame.setAttribute('sandbox', 'allow-same-origin');
  card.appendChild(frame);
  stage.appendChild(card);
  pane.append(pager, stage);
  return { pane, stage, card, frame, pageMeta, btnFirst, btnPrev, btnNext, btnLast };
}

function mountDialogModalShell(
  doc: Document,
  host: MountPrintDialogHost,
  controls: HTMLElement,
  previewPane: HTMLElement,
  onPrintNow: () => void,
): HTMLButtonElement {
  const msg = host.messages;
  const scrim = doc.createElement('div');
  scrim.className = 'rs-modal-scrim';
  scrim.addEventListener('mousedown', (ev) => ev.target === scrim && host.onCancel());
  const dialog = doc.createElement('div');
  dialog.className = 'rs-dialog rs-dialog-print';
  dialog.setAttribute('role', 'dialog');
  dialog.tabIndex = -1;
  dialog.setAttribute('aria-modal', 'true');
  dialog.setAttribute('aria-label', msg.printTitle);

  const head = doc.createElement('div');
  head.className = 'rs-dialog-head';
  const titleSpan = doc.createElement('span');
  titleSpan.textContent = msg.printTitle;
  const closeBtn = doc.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'rs-btn';
  closeBtn.title = msg.close;
  closeBtn.setAttribute('aria-label', msg.close);
  closeBtn.innerHTML = renderIconSvg('x', { size: 15, strokeWidth: 1.5 });
  closeBtn.addEventListener('click', () => host.onCancel());
  head.append(titleSpan, closeBtn);

  const body = doc.createElement('div');
  body.className = 'rs-dialog-body';
  body.append(controls, previewPane);

  const foot = doc.createElement('div');
  foot.className = 'rs-dialog-foot';
  const cancelBtn = doc.createElement('button');
  cancelBtn.type = 'button';
  cancelBtn.className = 'rs-btn rs-btn-secondary';
  cancelBtn.textContent = msg.cancel;
  cancelBtn.addEventListener('click', () => host.onCancel());
  const printBtn = doc.createElement('button');
  printBtn.type = 'button';
  printBtn.className = 'rs-btn rs-btn-primary';
  printBtn.textContent = msg.printNow;
  printBtn.addEventListener('click', onPrintNow);
  const keepBtn = mkEl(doc, 'button', 'rs-btn rs-btn-secondary', msg.printKeepSetup);
  keepBtn.type = 'button';
  keepBtn.hidden = !host.canKeepSetup;
  keepBtn.addEventListener('click', () => host.onClose(true));
  foot.append(cancelBtn, keepBtn, printBtn);

  dialog.append(head, body, foot);
  dialog.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Escape') (e.preventDefault(), host.onCancel());
    else if (e.key === 'Tab') host.trapFocusOnTab(dialog, e);
  });
  scrim.appendChild(dialog);
  host.overlayLayerEl.appendChild(scrim);
  return printBtn;
}

function fitPaperCardAspect(stage: HTMLElement, card: HTMLElement, frame: HTMLIFrameElement, plan: PrintPlanSummary): void {
  const pwMm = Math.max(40, plan.paperWidthMm || 210);
  const phMm = Math.max(40, plan.paperHeightMm || 297);
  const ratio = pwMm / phMm;
  const rect = stage.getBoundingClientRect();
  const availW = Math.max(240, (rect.width || 560) - 16);
  const availH = Math.max(240, (rect.height || 520) - 16);
  let w = availW;
  let h = w / ratio;
  if (h > availH) { h = availH; w = h * ratio; }
  const pagePxW = pwMm * (96 / 25.4);
  const pagePxH = phMm * (96 / 25.4);
  card.style.width = `${Math.round(w)}px`;
  card.style.height = `${Math.round(h)}px`;
  frame.style.width = `${pagePxW.toFixed(1)}px`;
  frame.style.height = `${pagePxH.toFixed(1)}px`;
  frame.style.transformOrigin = '0 0';
  frame.style.transform = `scale(${(w / pagePxW).toFixed(4)})`;
}

export function mountExcelPrintPreviewDialog(host: MountPrintDialogHost): void {
  const msg = host.messages;
  const doc = host.overlayLayerEl.ownerDocument ?? document;
  const f = createPrintFormHelpers(doc);
  const st: PrintDialogState = { scope: 'active-sheet', ignorePrintArea: false, pagesMode: 'all', fromPage: 1, toPage: 1, currentPage: 1, totalPages: 1 };
  const buildOverride = (): PrintRenderOverride => ({
    scope: st.scope,
    ...(st.scope === 'selection' && host.selectionRange ? { selectionRange: host.selectionRange } : {}),
    ignorePrintArea: st.ignorePrintArea,
    locale: host.locale,
  });

  const pv = buildPreviewStage(doc, msg, (key) => {
    goToPage(key === 'first' ? 1 : key === 'prev' ? st.currentPage - 1 : key === 'next' ? st.currentPage + 1 : st.totalPages);
  });
  const renderPage = (): void => {
    pv.pageMeta.textContent = msg.pageIndicator.replace('{0}', String(st.currentPage)).replace('{1}', String(st.totalPages));
    pv.btnFirst.disabled = pv.btnPrev.disabled = st.currentPage <= 1;
    pv.btnNext.disabled = pv.btnLast.disabled = st.currentPage >= st.totalPages;
    pv.frame.srcdoc = host.renderPrintPagesHtml(st.currentPage, st.currentPage, host.workbookTitle, buildOverride());
  };
  const goToPage = (p: number): void => {
    const next = Math.max(1, Math.min(st.totalPages, Math.trunc(p)));
    if (next === st.currentPage && pv.frame.srcdoc) return;
    st.currentPage = next;
    renderPage();
  };

  const scopeSec = buildScopeSection(f, host, st, (reset) => refresh(reset), goToPage);
  const refresh = (resetEnd = false): void => {
    scopeSec.ignoreWrap.hidden = !host.getPrintSetup().printArea || st.scope === 'selection';
    const plan = host.computePrintPlan(buildOverride());
    st.totalPages = Math.max(1, plan.totalPages);
    st.currentPage = Math.min(st.currentPage, st.totalPages);
    st.fromPage = Math.min(st.fromPage, st.totalPages);
    if (resetEnd || st.toPage > st.totalPages || st.pagesMode === 'all') st.toPage = st.totalPages;
    scopeSec.fromInput.max = scopeSec.toInput.max = String(st.totalPages);
    scopeSec.fromInput.value = String(st.fromPage);
    scopeSec.toInput.value = String(st.toPage);
    if (scopeSec.pagesSelect.options[0]) scopeSec.pagesSelect.options[0].textContent = msg.printPagesAll.replace('{0}', String(st.totalPages));
    scopeSec.warnEl.hidden = st.totalPages <= LARGE_PRINT_PAGE_WARN_THRESHOLD;
    if (!scopeSec.warnEl.hidden) scopeSec.warnEl.textContent = msg.printLargeDocWarn.replace('{0}', String(st.totalPages));
    fitPaperCardAspect(pv.stage, pv.card, pv.frame, plan);
    renderPage();
  };

  const s0 = host.getPrintSetup();
  const controls = mkEl(doc, 'div', 'rs-print-controls');
  controls.append(scopeSec.el, buildLayoutSection(f, host, s0, () => refresh(false)), buildMarginsSection(f, host, s0, () => refresh(false)), buildSheetSection(f, host, s0, () => refresh(false)), buildHfSection(f, host, s0, () => refresh(false)));
  const printBtn = mountDialogModalShell(doc, host, controls, pv.pane, () => {
    const lo = st.pagesMode === 'range' ? Math.max(1, Math.min(st.totalPages, st.fromPage)) : 1;
    const hi = st.pagesMode === 'range' ? Math.max(lo, Math.min(st.totalPages, st.toPage)) : st.totalPages;
    const html = host.renderPrintPagesHtml(lo, hi, host.workbookTitle, buildOverride());
    host.onClose(true);
    printVectorHtmlInIframe(html, doc);
  });
  refresh(true);
  if (typeof requestAnimationFrame === 'function') requestAnimationFrame(() => fitPaperCardAspect(pv.stage, pv.card, pv.frame, host.computePrintPlan(buildOverride())));
  printBtn.focus();
}
