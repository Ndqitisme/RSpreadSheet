/**
 * @rspreadsheet/core — Shared Ribbon Types & Modular DOM Control Primitives.
 *
 * Centralizes button, vertical 60px tile, 2-row 60px matrix, select, font/number dropdowns,
 * LAN CTA state sync, and plugin toolbar item rendering for both Full Ribbon and Compact 40px modes.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg, type IconName, type ThemeMode } from '@rspreadsheet/theme';
import type { CellStylePatch, SheetBackend } from './backend.js';
import type { ChromeMessages } from './chrome.js';
import type { FeatureMenu } from './features/index.js';
import { EXCEL_FONT_SIZE_STEPS } from './number-format-step.js';
import type { PrintPageSetup } from './print.js';

export type RibbonTabId = 'home' | 'insert' | 'page-layout' | 'formulas' | 'data' | 'view';

export type HostActionId =
  | 'new-workbook'
  | 'open-templates'
  | 'open-file'
  | 'save-file'
  | 'save-as'
  | 'print'
  | 'share-lan';

export interface HostLanState {
  readonly active: boolean;
  readonly peers?: number;
}

export interface HostFileMenuItem {
  readonly action: string;
  readonly label: string;
  readonly icon?: IconName;
  readonly shortcut?: string;
}

export interface PluginToolbarButtonSpec {
  readonly id: string;
  readonly label: string;
  readonly tooltip?: string;
  readonly icon?: string;
  readonly disabled: boolean;
  readonly active: boolean;
  readonly onExecute: () => void;
}

export const RIBBON_TAB_ORDER: readonly RibbonTabId[] = [
  'home',
  'insert',
  'page-layout',
  'formulas',
  'data',
  'view',
];

export const FONT_FAMILIES = [
  'Inter',
  'Be Vietnam Pro',
  'Arial',
  'Calibri',
  'Times New Roman',
  'Segoe UI',
  'JetBrains Mono',
] as const;

export const FONT_SIZE_STEPS = EXCEL_FONT_SIZE_STEPS;

export interface RibbonRenderContext {
  readonly toolbarEl: HTMLDivElement;
  readonly backend: SheetBackend;
  readonly messages: ChromeMessages;
  readonly readOnly: boolean;
  readonly compact: boolean;
  readonly ribbonCollapsed: boolean;
  readonly hideAppActions: boolean;
  readonly hostActions: boolean;
  readonly activeTab: RibbonTabId;
  readonly themeMode: ThemeMode;
  readonly fillSwatchColor: string;
  readonly textSwatchColor: string;
  readonly printSetup: PrintPageSetup;
  readonly showPageBreaks: boolean;
  readonly zoomPercent: number;
  readonly toolbarCmdButtons: Map<string, HTMLButtonElement>;
  readonly toolbarCmdSelects: Map<string, HTMLSelectElement>;
  readonly editControls: (HTMLButtonElement | HTMLSelectElement)[];
  readonly pluginItems: readonly PluginToolbarButtonSpec[];
  onSelectRibbonTab(tab: RibbonTabId): void;
  onToggleRibbonCollapsed(collapsed: boolean): void;
  onToggleCompact(compact: boolean): void;
  onHostOrFallbackAction(action: HostActionId, triggerBtn: HTMLButtonElement): void;
  onOpenFileMenu(anchorBtn: HTMLButtonElement): void;
  onUndo(): void;
  onRedo(): void;
  onCopy(isCut: boolean): void;
  onPaste(): void;
  onFormatPainter(doubleClick: boolean): void;
  onApplyStyle(patch: CellStylePatch): void;
  onStepFontSize(deltaSteps: 1 | -1): void;
  onStepIndent(delta: 1 | -1): void;
  onStepDecimals(delta: 1 | -1): void;
  onToggleStyleBool(flag: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap' | 'checkbox'): void;
  onToggleMerge(): void;
  onOpenBordersMenu(anchorBtn: HTMLButtonElement): void;
  onApplyFillSwatchColor(): void;
  onOpenFillColorMenu(anchorEl: HTMLElement): void;
  onApplyTextSwatchColor(): void;
  onOpenTextColorMenu(anchorEl: HTMLElement): void;
  onOpenCondFormatMenu(anchorBtn: HTMLButtonElement): void;
  onOpenDeleteCellsMenu(anchorBtn: HTMLButtonElement): void;
  onToggleAutoFilter(): void;
  onQuickSort(descending: boolean): void;
  onQuickSum(): void;
  onBeginFormulaFunction(funcName: string): void;
  onOpenClearMenu(anchorBtn: HTMLButtonElement): void;
  onOpenFreezeMenu(anchorBtn: HTMLButtonElement): void;
  onOpenFeatureMenu(anchorBtn: HTMLButtonElement, menu: FeatureMenu): void;
  onRunFeature(featureId: string): void;
  onInsertRows(): void;
  onInsertCols(): void;
  onDeleteRows(): void;
  onDeleteCols(): void;
  onAddSheet(): void;
  onUpdatePrintSetup(patch: Partial<PrintPageSetup>): void;
  onOpenPrintAreaMenu(anchorBtn: HTMLButtonElement): void;
  onOpenPageBreaksMenu(btn: HTMLButtonElement): void;
  onRepeatSelectedRows(): void;
  onSetZoomPercent(pct: number): void;
  onTogglePrintGridlines(): void;
  onOpenFind(replaceMode: boolean): void;
  onToggleTheme(): void;
}

export interface TileBtnOptions {
  readonly icon: IconName;
  readonly caption: string;
  readonly ariaLabel: string;
  readonly onClick: (btn: HTMLButtonElement, event: MouseEvent) => void;
  readonly cmdId?: string;
  readonly hasPopup?: boolean;
  readonly extraClass?: string;
}

export interface PillBtnOptions {
  readonly icon?: IconName;
  readonly label: string;
  readonly title: string;
  readonly sizeClass: 'rs-rb-pill-sm' | 'rs-rb-pill-md' | 'rs-rb-pill-lg';
  readonly onClick: (btn: HTMLButtonElement, event: MouseEvent) => void;
  readonly cmdId?: string;
}

export interface MenuPillBtnOptions {
  readonly icon: IconName;
  readonly label: string;
  readonly cmdId: string;
  readonly onClick: (btn: HTMLButtonElement, event: MouseEvent) => void;
}

export interface RibbonDomHelpers {
  edits<T extends HTMLButtonElement | HTMLSelectElement>(control: T): T;
  iconBtn(
    icon: IconName,
    title: string,
    onClick: (btn: HTMLButtonElement, event: MouseEvent) => void,
    cmdId?: string,
    extraClass?: string,
  ): HTMLButtonElement;
  tileBtn(opts: TileBtnOptions): HTMLButtonElement;
  pillBtn(opts: PillBtnOptions): HTMLButtonElement;
  menuPillBtn(opts: MenuPillBtnOptions): HTMLButtonElement;
  pairStack(first: HTMLElement, second: HTMLElement): HTMLDivElement;
  swatchBtn(
    icon: IconName,
    title: string,
    color: string,
    onOpen: (btn: HTMLButtonElement) => void,
    extraClass?: string,
  ): HTMLButtonElement;
  swatchSplit(opts: {
    readonly icon: IconName;
    readonly applyTitle: string;
    readonly openTitle: string;
    readonly color: string;
    readonly onApply: () => void;
    readonly onOpen: (anchorEl: HTMLElement) => void;
    readonly extraClass?: string;
  }): HTMLDivElement;
  selectEl(
    title: string,
    options: readonly (readonly [string, string])[],
    initialValue: string,
    onChange: (val: string) => void,
    cmdId?: string,
    extraClass?: string,
  ): HTMLSelectElement;
  fontSelectPair(fontExtraClass?: string, sizeExtraClass?: string): [HTMLSelectElement, HTMLSelectElement];
  numberFormatSelect(extraClass?: string): HTMLSelectElement;
  matrix(rows: readonly [HTMLElement[], HTMLElement[]]): HTMLDivElement;
  /** `caption` names the group: shown along the foot of its card and read out with its buttons. */
  group(children: readonly HTMLElement[], caption?: string): HTMLDivElement;
  sep(): HTMLSpanElement;
}

function registerCmdBtn(
  ctx: RibbonRenderContext,
  cmdId: string | undefined,
  btn: HTMLButtonElement,
): void {
  if (!cmdId) return;
  btn.dataset['cmd'] = cmdId;
  ctx.toolbarCmdButtons.set(cmdId, btn);
}

function buildIconBtn(
  ctx: RibbonRenderContext,
  icon: IconName,
  title: string,
  onClick: (btn: HTMLButtonElement, event: MouseEvent) => void,
  cmdId?: string,
  extraClass?: string,
): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = extraClass ? `rs-btn ${extraClass}` : 'rs-btn';
  btn.title = title;
  btn.setAttribute('aria-label', title);
  registerCmdBtn(ctx, cmdId, btn);
  btn.innerHTML = renderIconSvg(icon, { size: 16, strokeWidth: 1.5 });
  btn.addEventListener('click', (ev) => onClick(btn, ev));
  return btn;
}

function buildTileBtn(ctx: RibbonRenderContext, opts: TileBtnOptions): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = opts.extraClass ? `rs-btn rs-rb-tile ${opts.extraClass}` : 'rs-btn rs-rb-tile';
  btn.title = opts.ariaLabel;
  btn.setAttribute('aria-label', opts.ariaLabel);
  if (opts.hasPopup) btn.setAttribute('aria-haspopup', 'menu');
  registerCmdBtn(ctx, opts.cmdId, btn);

  const iconWrap = document.createElement('span');
  iconWrap.className = 'rs-rb-tile-icon';
  iconWrap.setAttribute('aria-hidden', 'true');
  iconWrap.innerHTML = renderIconSvg(opts.icon, { size: 20, strokeWidth: 1.5 });

  const labelWrap = document.createElement('span');
  labelWrap.className = 'rs-rb-tile-label';
  const textSpan = document.createElement('span');
  textSpan.textContent = opts.caption;
  labelWrap.appendChild(textSpan);
  if (opts.hasPopup) {
    const chev = document.createElement('span');
    chev.setAttribute('aria-hidden', 'true');
    chev.innerHTML = renderIconSvg('chevron-down', { size: 11, strokeWidth: 1.5 });
    labelWrap.appendChild(chev);
  }
  btn.append(iconWrap, labelWrap);
  btn.addEventListener('click', (ev) => opts.onClick(btn, ev));
  return btn;
}

function buildPillBtn(ctx: RibbonRenderContext, opts: PillBtnOptions): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = `rs-btn ${opts.sizeClass}`;
  btn.title = opts.title;
  btn.setAttribute('aria-label', opts.title);
  registerCmdBtn(ctx, opts.cmdId, btn);
  if (opts.icon) {
    const ic = document.createElement('span');
    ic.setAttribute('aria-hidden', 'true');
    ic.innerHTML = renderIconSvg(opts.icon, { size: 15, strokeWidth: 1.5 });
    btn.appendChild(ic);
  }
  const lbl = document.createElement('span');
  lbl.className = 'rs-rb-pill-text';
  lbl.textContent = opts.label;
  btn.appendChild(lbl);
  btn.addEventListener('click', (ev) => opts.onClick(btn, ev));
  return btn;
}

function buildMenuPillBtn(
  ctx: RibbonRenderContext,
  opts: MenuPillBtnOptions,
): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'rs-btn rs-menu-btn rs-rb-menu-pill';
  btn.title = opts.label;
  btn.setAttribute('aria-label', opts.label);
  btn.setAttribute('aria-haspopup', 'menu');
  registerCmdBtn(ctx, opts.cmdId, btn);

  const ic = document.createElement('span');
  ic.className = 'rs-rb-menu-pill-icon';
  ic.setAttribute('aria-hidden', 'true');
  ic.innerHTML = renderIconSvg(opts.icon, { size: 14, strokeWidth: 1.5 });

  const lbl = document.createElement('span');
  lbl.className = 'rs-rb-menu-pill-text';
  lbl.textContent = opts.label;

  const chev = document.createElement('span');
  chev.className = 'rs-rb-menu-pill-chev';
  chev.setAttribute('aria-hidden', 'true');
  chev.innerHTML = renderIconSvg('chevron-down', { size: 11, strokeWidth: 1.5 });

  btn.append(ic, lbl, chev);
  btn.addEventListener('click', (ev) => opts.onClick(btn, ev));
  return btn;
}

function buildSwatchBtn(
  ctx: RibbonRenderContext,
  icon: IconName,
  title: string,
  color: string,
  onOpen: (btn: HTMLButtonElement) => void,
  extraClass?: string,
): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = extraClass ? `rs-btn rs-btn-swatch ${extraClass}` : 'rs-btn rs-btn-swatch';
  btn.title = title;
  btn.setAttribute('aria-label', title);
  registerCmdBtn(ctx, icon, btn);
  btn.innerHTML =
    renderIconSvg(icon, { size: 14, strokeWidth: 1.5 }) + '<span class="rs-swatch-bar"></span>';
  const bar = btn.querySelector<HTMLElement>('.rs-swatch-bar');
  if (bar) bar.style.background = color;
  btn.addEventListener('click', () => onOpen(btn));
  return btn;
}

function buildSwatchSplit(
  ctx: RibbonRenderContext,
  edits: RibbonDomHelpers['edits'],
  opts: {
    readonly icon: IconName;
    readonly applyTitle: string;
    readonly openTitle: string;
    readonly color: string;
    readonly onApply: () => void;
    readonly onOpen: (anchorEl: HTMLElement) => void;
    readonly extraClass?: string;
  },
): HTMLDivElement {
  const wrap = document.createElement('div');
  wrap.className = opts.extraClass ? `rs-swatch-split ${opts.extraClass}` : 'rs-swatch-split';

  const applyBtn = edits(document.createElement('button'));
  applyBtn.type = 'button';
  applyBtn.className = 'rs-btn rs-btn-swatch rs-swatch-apply';
  applyBtn.title = opts.applyTitle;
  applyBtn.setAttribute('aria-label', opts.applyTitle);
  registerCmdBtn(ctx, opts.icon, applyBtn);
  applyBtn.innerHTML =
    renderIconSvg(opts.icon, { size: 14, strokeWidth: 1.5 }) + '<span class="rs-swatch-bar"></span>';
  const bar = applyBtn.querySelector<HTMLElement>('.rs-swatch-bar');
  if (bar) bar.style.background = opts.color;
  applyBtn.addEventListener('click', () => opts.onApply());

  const arrowBtn = edits(document.createElement('button'));
  arrowBtn.type = 'button';
  arrowBtn.className = 'rs-btn rs-swatch-arrow';
  arrowBtn.title = opts.openTitle;
  arrowBtn.setAttribute('aria-label', opts.openTitle);
  arrowBtn.setAttribute('aria-haspopup', 'dialog');
  registerCmdBtn(ctx, `${opts.icon}-menu`, arrowBtn);
  arrowBtn.innerHTML = renderIconSvg('chevron-down', { size: 10, strokeWidth: 1.75 });
  arrowBtn.addEventListener('click', () => opts.onOpen(wrap));

  wrap.append(applyBtn, arrowBtn);
  return wrap;
}

function buildSelectEl(
  ctx: RibbonRenderContext,
  title: string,
  options: readonly (readonly [string, string])[],
  initialValue: string,
  onChange: (val: string) => void,
  cmdId?: string,
  extraClass?: string,
): HTMLSelectElement {
  const sel = document.createElement('select');
  sel.className = extraClass ? `rs-select ${extraClass}` : 'rs-select';
  sel.title = title;
  sel.setAttribute('aria-label', title);
  if (cmdId) {
    sel.dataset['cmd'] = cmdId;
    ctx.toolbarCmdSelects.set(cmdId, sel);
  }
  for (const [val, label] of options) {
    const opt = document.createElement('option');
    opt.value = val;
    opt.textContent = label;
    if (val === initialValue) opt.selected = true;
    sel.appendChild(opt);
  }
  sel.value = initialValue;
  sel.addEventListener('change', () => onChange(sel.value));
  return sel;
}

function buildFontSelectPair(
  ctx: RibbonRenderContext,
  edits: RibbonDomHelpers['edits'],
  fontExtraClass?: string,
  sizeExtraClass?: string,
): [HTMLSelectElement, HTMLSelectElement] {
  const msg = ctx.messages;
  const fontSel = edits(
    buildSelectEl(
      ctx,
      msg.fontFamily,
      FONT_FAMILIES.map((f) => [f, f] as const),
      'Inter',
      (val) => ctx.onApplyStyle({ fontFamily: val }),
      'font-family',
      fontExtraClass,
    ),
  );
  const sizeCls = sizeExtraClass ? `${sizeExtraClass} rs-tabular-nums` : 'rs-tabular-nums';
  const sizeSel = edits(
    buildSelectEl(
      ctx,
      msg.fontSize,
      FONT_SIZE_STEPS.map((s) => [String(s), String(s)] as const),
      '11',
      (val) => ctx.onApplyStyle({ fontSizePt: Number(val) }),
      'font-size',
      sizeCls,
    ),
  );
  return [fontSel, sizeSel];
}

function buildNumberFormatSelect(
  ctx: RibbonRenderContext,
  edits: RibbonDomHelpers['edits'],
  extraClass?: string,
): HTMLSelectElement {
  const msg = ctx.messages;
  return edits(
    buildSelectEl(
      ctx,
      msg.numberFormat,
      [
        ['general', msg.fmtGeneral],
        ['number', msg.fmtNumber],
        ['percent', msg.fmtPercent],
        ['currency', msg.fmtCurrency],
        ['date', msg.fmtDate],
        ['text', msg.fmtText],
        ['checkbox', msg.fmtCheckbox],
      ],
      'general',
      (val) => {
        if (val === 'checkbox') ctx.onApplyStyle({ checkbox: true });
        else {
          ctx.onApplyStyle({
            checkbox: false,
            numberFormat: val as NonNullable<CellStylePatch['numberFormat']>,
          });
        }
      },
      'number-format',
      extraClass,
    ),
  );
}

function buildMatrix([row1, row2]: readonly [HTMLElement[], HTMLElement[]]): HTMLDivElement {
  const box = document.createElement('div');
  box.className = 'rs-rb-matrix';
  const r1 = document.createElement('div');
  r1.className = 'rs-rb-row';
  r1.append(...row1);
  const r2 = document.createElement('div');
  r2.className = 'rs-rb-row';
  r2.append(...row2);
  box.append(r1, r2);
  return box;
}

export function createRibbonDomHelpers(ctx: RibbonRenderContext): RibbonDomHelpers {
  const edits = <T extends HTMLButtonElement | HTMLSelectElement>(control: T): T => {
    control.disabled = ctx.readOnly;
    ctx.editControls.push(control);
    return control;
  };
  return {
    edits,
    iconBtn: (icon, title, onClick, cmdId, extra) =>
      buildIconBtn(ctx, icon, title, onClick, cmdId, extra),
    tileBtn: (opts) => buildTileBtn(ctx, opts),
    pillBtn: (opts) => buildPillBtn(ctx, opts),
    menuPillBtn: (opts) => buildMenuPillBtn(ctx, opts),
    pairStack: (first, second) => {
      const pair = document.createElement('div');
      pair.className = 'rs-rb-pair-stack';
      pair.append(first, second);
      return pair;
    },
    swatchBtn: (icon, title, color, onOpen, extra) =>
      edits(buildSwatchBtn(ctx, icon, title, color, onOpen, extra)),
    swatchSplit: (opts) => buildSwatchSplit(ctx, edits, opts),
    selectEl: (title, opts, init, onChange, cmdId, extra) =>
      buildSelectEl(ctx, title, opts, init, onChange, cmdId, extra),
    fontSelectPair: (fontExtra, sizeExtra) => buildFontSelectPair(ctx, edits, fontExtra, sizeExtra),
    numberFormatSelect: (extra) => buildNumberFormatSelect(ctx, edits, extra),
    matrix: buildMatrix,
    group: (children, caption) => {
      const g = document.createElement('div');
      g.className = 'rs-ribbon-group';
      if (caption) {
        g.setAttribute('role', 'group');
        g.setAttribute('aria-label', caption);
      }
      g.append(...children);
      return g;
    },
    sep: () => {
      const s = document.createElement('span');
      s.className = 'rs-rb-sep';
      s.setAttribute('aria-hidden', 'true');
      return s;
    },
  };
}
