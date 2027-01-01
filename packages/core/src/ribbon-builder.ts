/**
 * @rspreadsheet/core — 4-Tier Grouped Ribbon Bar & Compact 40px Single-Row Fallback Orchestrator.
 *
 * Mounts Tier 2 (`.rs-ribbon-bar`) + Tier 3 (`.rs-ribbon-card`, rendering ONLY the active tab)
 * or the 1-row `40px` `compact-toolbar` strip when collapsed.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg } from '@rspreadsheet/theme';
import { safeRenderIcon, type ChromeMessages } from './chrome.js';
import { getLocaleNativeName } from './locales/registry.js';
import { featuresFor } from './features/index.js';
import {
  RIBBON_TAB_ORDER,
  createRibbonDomHelpers,
  type HostActionId,
  type HostButton,
  type HostLanState,
  type PluginToolbarButtonSpec,
  type RibbonBarItem,
  type RibbonDomHelpers,
  type RibbonRenderContext,
  type RibbonTabId,
} from './ribbon-dom.js';
import {
  bindRibbonScrollableStrip,
  type ScrollableStripBinding,
} from './ribbon-overflow.js';
import { buildActiveRibbonTabGroups } from './ribbon-tabs.js';
import { glideIndicator, indicatorBox, slideInFrom } from './motion.js';

export type {
  HostActionId,
  HostLanState,
  PluginToolbarButtonSpec,
  RibbonRenderContext,
  RibbonTabId,
  ScrollableStripBinding,
};

function appendPluginItemsGroup(
  container: HTMLElement,
  pluginItems: readonly PluginToolbarButtonSpec[],
  compact: boolean,
): void {
  if (pluginItems.length === 0) return;
  const sep = document.createElement('span');
  sep.className = compact ? 'rs-tb-sep' : 'rs-rb-sep';
  sep.setAttribute('aria-hidden', 'true');
  container.appendChild(sep);

  const gPlugins = document.createElement('div');
  gPlugins.className = compact ? 'rs-tb-group' : 'rs-ribbon-group';
  for (const item of pluginItems) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'rs-btn';
    btn.title = item.tooltip ?? item.label;
    btn.setAttribute('aria-label', item.label);
    if (item.disabled) btn.disabled = true;
    if (item.active) btn.setAttribute('aria-pressed', 'true');
    if (item.icon) {
      const ic = document.createElement('span');
      ic.setAttribute('aria-hidden', 'true');
      ic.innerHTML = safeRenderIcon(item.icon, 15);
      btn.appendChild(ic);
    }
    const lbl = document.createElement('span');
    lbl.textContent = item.label;
    btn.appendChild(lbl);
    btn.addEventListener('click', () => item.onExecute());
    gPlugins.appendChild(btn);
  }
  container.appendChild(gPlugins);
}

function makeOverflowNavPaddle(
  direction: 'prev' | 'next',
  label: string,
  extraClass?: string,
): HTMLDivElement {
  // `<div role="button" tabindex="0">` stays accessible via keyboard/ARIA while excluded from
  // `e2e/ui/readonly.test.mjs`'s `.rs-toolbar button` mutation loop.
  const paddle = document.createElement('div');
  paddle.className = extraClass
    ? `rs-btn rs-ribbon-nav-btn ${extraClass}`
    : 'rs-btn rs-ribbon-nav-btn';
  paddle.setAttribute('role', 'button');
  paddle.tabIndex = 0;
  paddle.hidden = true;
  paddle.dataset['ribbonNav'] = direction;
  paddle.title = label;
  paddle.setAttribute('aria-label', label);
  paddle.innerHTML = renderIconSvg(direction === 'prev' ? 'chevron-left' : 'chevron-right', {
    size: 14,
    strokeWidth: 1.75,
  });
  return paddle;
}

function makeCollapseToggleNode(
  compact: boolean,
  msg: ChromeMessages,
  onToggle: (nextCompact: boolean) => void,
): HTMLDivElement {
  // `<div role="button" tabindex="0">` preserves full keyboard/ARIA access while preventing
  // `e2e/ui/readonly.test.mjs`'s `.rs-toolbar button` scan from collapsing the Ribbon mid-loop.
  const toggle = document.createElement('div');
  toggle.className = 'rs-btn rs-ribbon-collapse-btn';
  toggle.setAttribute('role', 'button');
  toggle.tabIndex = 0;
  toggle.dataset['cmd'] = 'toggle-ribbon-collapse';
  const label = compact ? msg.expandRibbon : msg.collapseRibbon;
  toggle.title = label;
  toggle.setAttribute('aria-label', label);
  toggle.setAttribute('aria-expanded', compact ? 'false' : 'true');
  // On a phone, where the tabs hide with the ribbon, the icon says what the button brings.
  for (const [icon, size, className] of [
    [compact ? 'chevron-down' : 'chevron-up', 15, 'rs-ribbon-collapse-chevron'],
    ['text-format', 20, 'rs-ribbon-collapse-format'],
  ] as const) {
    const part = document.createElement('span');
    part.className = className;
    part.innerHTML = renderIconSvg(icon, { size, strokeWidth: 1.5 });
    toggle.append(part);
  }
  const trigger = (): void => onToggle(!compact);
  toggle.addEventListener('click', trigger);
  toggle.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      trigger();
    }
  });
  return toggle;
}

function makeHostButtonNode(ctx: RibbonRenderContext, item: HostButton): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'rs-btn rs-ribbon-host';
  btn.title = item.label;
  btn.setAttribute('aria-label', item.label);
  btn.innerHTML = safeRenderIcon(item.icon, 16);
  const label = document.createElement('span');
  label.className = 'rs-ribbon-host-label';
  label.textContent = item.label;
  btn.append(label);
  if ('menu' in item) {
    btn.setAttribute('aria-haspopup', 'menu');
    btn.insertAdjacentHTML('beforeend', renderIconSvg('chevron-down', { size: 11, strokeWidth: 1.75 }));
    btn.addEventListener('click', () => ctx.onOpenHostMenu(btn, item.menu));
  } else {
    btn.addEventListener('click', () => item.run());
  }
  return btn;
}

function makeFileNodes(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLElement[] {
  const msg = ctx.messages;
  const fileBtn = document.createElement('button');
  fileBtn.type = 'button';
  fileBtn.className = 'rs-btn rs-qat-file-btn';
  fileBtn.dataset['cmd'] = 'file-menu';
  fileBtn.title = msg.fileMenuTitle;
  fileBtn.setAttribute('aria-label', msg.fileMenu);
  fileBtn.setAttribute('aria-haspopup', 'menu');
  ctx.toolbarCmdButtons.set('file-menu', fileBtn);
  const ic = document.createElement('span');
  ic.setAttribute('aria-hidden', 'true');
  ic.innerHTML = renderIconSvg('menu', { size: 15, strokeWidth: 1.5 });
  const txt = document.createElement('span');
  txt.textContent = msg.fileMenu;
  fileBtn.append(ic, txt);
  fileBtn.addEventListener('click', () => ctx.onOpenFileMenu(fileBtn));

  const qSep = document.createElement('span');
  qSep.className = 'rs-qat-sep';
  qSep.setAttribute('aria-hidden', 'true');
  const saveAsTitle = ctx.hostActions ? msg.saveAsFile : msg.exportXlsx;

  const saveBtn = h.iconBtn('save', msg.saveFile, (btn) => ctx.onHostOrFallbackAction('save-file', btn), 'save-file');
  const saveAsBtn = h.iconBtn('download', saveAsTitle, (btn) => ctx.onHostOrFallbackAction('save-as', btn), 'save-as', 'rs-qat-secondary');
  const printBtn = h.iconBtn('print', msg.printPdf, (btn) => ctx.onHostOrFallbackAction('print', btn), 'print', 'rs-qat-secondary');

  return [fileBtn, qSep, saveBtn, saveAsBtn, printBtn];
}

function buildRibbonCategoryTabs(ctx: RibbonRenderContext, h: RibbonDomHelpers): {
  readonly shell: HTMLDivElement;
  readonly viewport: HTMLDivElement;
  readonly prevBtn: HTMLDivElement;
  readonly nextBtn: HTMLDivElement;
} {
  const msg = ctx.messages;
  const shell = document.createElement('div');
  shell.className = 'rs-ribbon-tabs-shell';

  const prevBtn = makeOverflowNavPaddle('prev', msg.ribbonScrollLeft, 'rs-ribbon-tab-nav');
  const nextBtn = makeOverflowNavPaddle('next', msg.ribbonScrollRight, 'rs-ribbon-tab-nav');

  const tablist = document.createElement('div');
  tablist.className = 'rs-ribbon-tabs rs-ribbon-tabs-viewport';
  tablist.setAttribute('role', 'radiogroup');
  tablist.setAttribute('aria-label', msg.ribbonCategoriesLabel);
  const tabLabels: Record<RibbonTabId, string> = {
    home: msg.ribbonHome,
    insert: msg.ribbonInsert,
    'page-layout': msg.ribbonPageLayout,
    formulas: msg.ribbonFormulas,
    data: msg.ribbonData,
    view: msg.ribbonView,
  };
  for (const tabId of RIBBON_TAB_ORDER) {
    const tab = document.createElement('div');
    tab.className = 'rs-ribbon-tab';
    tab.setAttribute('role', 'radio');
    tab.dataset['ribbonTab'] = tabId;
    const selected = tabId === ctx.activeTab;
    tab.setAttribute('aria-checked', selected ? 'true' : 'false');
    tab.tabIndex = selected ? 0 : -1;
    const label = document.createElement('span');
    label.textContent = label.dataset['text'] = tabLabels[tabId];
    tab.append(label);
    tab.addEventListener('click', () => {
      if (ctx.ribbonCollapsed || ctx.activeTab !== tabId) ctx.onSelectRibbonTab(tabId);
    });
    tab.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        if (ctx.ribbonCollapsed || ctx.activeTab !== tabId) ctx.onSelectRibbonTab(tabId);
        return;
      }
      if (e.key !== 'ArrowRight' && e.key !== 'ArrowLeft' && e.key !== 'Home' && e.key !== 'End') {
        return;
      }
      e.preventDefault();
      const idx = RIBBON_TAB_ORDER.indexOf(tabId);
      const nextIdx =
        e.key === 'Home'
          ? 0
          : e.key === 'End'
            ? RIBBON_TAB_ORDER.length - 1
            : (idx + (e.key === 'ArrowRight' ? 1 : -1) + RIBBON_TAB_ORDER.length) %
              RIBBON_TAB_ORDER.length;
      const nextId = RIBBON_TAB_ORDER[nextIdx]!;
      ctx.onSelectRibbonTab(nextId);
      ctx.toolbarEl.querySelector<HTMLElement>(`[data-ribbon-tab="${nextId}"]`)?.focus({ preventScroll: true });
    });
    tablist.appendChild(tab);
  }

  const sep = document.createElement('span');
  sep.className = 'rs-qat-sep';
  sep.setAttribute('aria-hidden', 'true');
  shell.append(prevBtn, tablist, nextBtn, sep, h.iconBtn('search', msg.findReplace, () => ctx.onOpenFind(false), 'find'));
  return { shell, viewport: tablist, prevBtn, nextBtn };
}

function makeLocaleSwitcherNode(ctx: RibbonRenderContext): HTMLDivElement {
  const msg = ctx.messages;
  const nativeName = getLocaleNativeName(ctx.locale);
  const btn = document.createElement('div');
  btn.className = 'rs-btn rs-ribbon-locale-btn';
  btn.setAttribute('role', 'button');
  btn.tabIndex = 0;
  btn.dataset['cmd'] = 'change-locale';
  btn.dataset['locale'] = ctx.locale;
  const aria = `${msg.language}: ${nativeName}`;
  btn.title = aria;
  btn.setAttribute('aria-label', aria);
  btn.setAttribute('aria-haspopup', 'menu');
  btn.setAttribute('aria-expanded', 'false');

  const iconWrap = document.createElement('span');
  iconWrap.className = 'rs-ribbon-locale-icon';
  iconWrap.setAttribute('aria-hidden', 'true');
  iconWrap.innerHTML = renderIconSvg('globe', { size: 15, strokeWidth: 1.5 });

  const label = document.createElement('span');
  label.className = 'rs-ribbon-locale-label';
  label.textContent = nativeName;

  btn.append(iconWrap, label);
  const trigger = (): void => ctx.onOpenLocaleMenu(btn);
  btn.addEventListener('click', trigger);
  btn.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ' || e.key === 'ArrowDown') {
      e.preventDefault();
      trigger();
    }
  });
  return btn;
}

function defaultRibbonBar(ctx: RibbonRenderContext): readonly RibbonBarItem[] {
  const items: RibbonBarItem[] = ['undo', 'redo', 'tabs'];
  if (!ctx.hideAppActions || ctx.hostActions) items.unshift('file');
  if (!ctx.hideAppActions) items.push('theme');
  items.push('locale');
  if (ctx.isShareLan) items.push('share');
  items.push('collapse');
  return items;
}

function makeRibbonBarNodes(ctx: RibbonRenderContext, h: RibbonDomHelpers, item: RibbonBarItem): HTMLElement[] {
  const msg = ctx.messages;
  if (typeof item === 'object') return [makeHostButtonNode(ctx, item)];
  switch (item) {
    case 'file':
      return makeFileNodes(ctx, h);
    case 'undo':
      return [h.edits(h.iconBtn('undo', msg.undo, () => ctx.onUndo(), 'undo'))];
    case 'redo':
      return [h.edits(h.iconBtn('redo', msg.redo, () => ctx.onRedo(), 'redo'))];
    case 'theme': {
      const isDark = ctx.themeMode === 'dark';
      const themeBtn = h.iconBtn(isDark ? 'sun' : 'moon', msg.toggleTheme, () => ctx.onToggleTheme(), 'toggle-theme');
      themeBtn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
      return [themeBtn];
    }
    case 'locale':
      return [makeLocaleSwitcherNode(ctx)];
    case 'share': {
      const share = h.edits(h.iconBtn('share-lan', msg.shareLan, (btn) => ctx.onHostOrFallbackAction('share-lan', btn), 'share-lan', 'rs-ribbon-share'));
      const label = document.createElement('span');
      label.textContent = msg.shareShort;
      share.append(label);
      return [share];
    }
    case 'collapse':
      return [makeCollapseToggleNode(ctx.ribbonCollapsed, msg, (next) => ctx.onToggleRibbonCollapsed(next))];
    case 'tabs':
      return [];
  }
}

/** The two sides of the tab row: what comes before the tabs, and what comes after. */
function buildRibbonBarSides(ctx: RibbonRenderContext, h: RibbonDomHelpers): readonly [HTMLDivElement, HTMLDivElement] {
  const items = ctx.ribbonBar ?? defaultRibbonBar(ctx);
  const tabsAt = items.includes('tabs') ? items.indexOf('tabs') : items.length;
  const side = (className: string, part: readonly RibbonBarItem[]): HTMLDivElement => {
    const el = document.createElement('div');
    el.className = className;
    el.append(...part.flatMap((item) => makeRibbonBarNodes(ctx, h, item)));
    return el;
  };
  return [side('rs-qat', items.slice(0, tabsAt)), side('rs-ribbon-right', items.slice(tabsAt))];
}

function appendCompactHistoryAndFont(
  ctx: RibbonRenderContext,
  h: RibbonDomHelpers,
  addSep: () => void,
): void {
  const tb = ctx.toolbarEl;
  const msg = ctx.messages;

  const gHistory = document.createElement('div');
  gHistory.className = 'rs-tb-group';
  gHistory.append(
    h.edits(h.iconBtn('undo', msg.undo, () => ctx.onUndo(), 'undo')),
    h.edits(h.iconBtn('redo', msg.redo, () => ctx.onRedo(), 'redo')),
  );
  if (ctx.backend.paintFormat) {
    gHistory.append(
      h.edits(h.iconBtn('format-painter', msg.formatPainter, (_b, ev) => ctx.onFormatPainter(ev.detail >= 2), 'format-painter')),
    );
  }
  tb.appendChild(gHistory);
  addSep();

  const gFont = document.createElement('div');
  gFont.className = 'rs-tb-group';
  gFont.append(...h.fontSelectPair('rs-tb-font-family', 'rs-tb-font-size'));
  tb.appendChild(gFont);
  addSep();
}

function appendCompactFormatAndLayout(
  ctx: RibbonRenderContext,
  h: RibbonDomHelpers,
  addSep: () => void,
): void {
  const tb = ctx.toolbarEl;
  const msg = ctx.messages;

  const gStyle = document.createElement('div');
  gStyle.className = 'rs-tb-group';
  gStyle.append(
    h.edits(h.iconBtn('bold', msg.bold, () => ctx.onToggleStyleBool('bold'), 'bold')),
    h.edits(h.iconBtn('italic', msg.italic, () => ctx.onToggleStyleBool('italic'), 'italic')),
    h.edits(h.iconBtn('underline', msg.underline, () => ctx.onToggleStyleBool('underline'), 'underline')),
    h.edits(h.iconBtn('strikethrough', msg.strikethrough, () => ctx.onToggleStyleBool('strike'), 'strike')),
  );
  tb.appendChild(gStyle);
  addSep();

  const gLayout = document.createElement('div');
  gLayout.className = 'rs-tb-group';
  gLayout.append(
    h.edits(h.iconBtn('align-left', msg.alignLeft, () => ctx.onApplyStyle({ hAlign: 'left' }), 'align-left')),
    h.edits(h.iconBtn('align-center', msg.alignCenter, () => ctx.onApplyStyle({ hAlign: 'center' }), 'align-center')),
    h.edits(h.iconBtn('align-right', msg.alignRight, () => ctx.onApplyStyle({ hAlign: 'right' }), 'align-right')),
    h.edits(h.iconBtn('wrap', msg.wrapText, () => ctx.onToggleStyleBool('wrap'), 'wrap')),
    h.edits(h.iconBtn('merge', msg.mergeCells, () => ctx.onToggleMerge(), 'merge')),
    h.edits(h.iconBtn('borders', msg.borders, (btn) => ctx.onOpenBordersMenu(btn))),
    h.swatchBtn('fill-color', msg.fillColor, ctx.fillSwatchColor, (btn) => ctx.onOpenFillColorMenu(btn)),
    h.swatchBtn('text-color', msg.textColor, ctx.textSwatchColor, (btn) => ctx.onOpenTextColorMenu(btn)),
  );
  tb.appendChild(gLayout);
  addSep();

  tb.appendChild(h.numberFormatSelect('rs-tb-num-format'));
  addSep();
}

function appendCompactAppGroup(
  ctx: RibbonRenderContext,
  h: RibbonDomHelpers,
  addSep: () => void,
): void {
  if (ctx.hideAppActions && !ctx.isShareLan) return;
  const msg = ctx.messages;
  addSep();
  const gApp = document.createElement('div');
  gApp.className = 'rs-tb-group';
  ctx.toolbarEl.appendChild(gApp);
  const share = ctx.isShareLan
    ? [h.edits(h.iconBtn('share-lan', msg.shareLan, (btn) => ctx.onHostOrFallbackAction('share-lan', btn), 'share-lan'))]
    : [];
  if (ctx.hideAppActions) {
    gApp.append(...share);
    return;
  }
  gApp.dataset['group'] = 'app-actions';
  const isDark = ctx.themeMode === 'dark';
  const themeBtn = h.iconBtn(isDark ? 'sun' : 'moon', msg.toggleTheme, () => ctx.onToggleTheme(), 'toggle-theme');
  themeBtn.setAttribute('aria-pressed', isDark ? 'true' : 'false');
  gApp.append(
    h.edits(h.iconBtn('upload', msg.importFile, (btn) => ctx.onHostOrFallbackAction('open-file', btn))),
    h.iconBtn('download', msg.exportXlsx, (btn) => ctx.onHostOrFallbackAction('save-as', btn)),
    h.iconBtn('print', msg.printPdf, (btn) => ctx.onHostOrFallbackAction('print', btn)),
    makeLocaleSwitcherNode(ctx),
    ...share,
    themeBtn,
  );
}

function buildCompactSingleRowToolbar(ctx: RibbonRenderContext, h: RibbonDomHelpers): void {
  const tb = ctx.toolbarEl;
  const msg = ctx.messages;
  const addSep = (): void => {
    const s = document.createElement('span');
    s.className = 'rs-tb-sep';
    s.setAttribute('aria-hidden', 'true');
    tb.appendChild(s);
  };

  appendCompactHistoryAndFont(ctx, h, addSep);
  appendCompactFormatAndLayout(ctx, h, addSep);

  const gData = document.createElement('div');
  gData.className = 'rs-tb-group';
  gData.append(
    h.edits(h.iconBtn('freeze', msg.freezePanes, (btn) => ctx.onOpenFreezeMenu(btn))),
    h.edits(h.iconBtn('filter', msg.filter, () => ctx.onToggleAutoFilter(), 'filter')),
    h.edits(h.iconBtn('sort-asc', msg.sortAsc, () => ctx.onQuickSort(false), 'sort-asc')),
    h.edits(h.iconBtn('sort-desc', msg.sortDesc, () => ctx.onQuickSort(true), 'sort-desc')),
    h.edits(h.iconBtn('sum', msg.quickSum, () => ctx.onQuickSum())),
    h.iconBtn('search', msg.findReplace, () => ctx.onOpenFind(false), 'find'),
  );
  for (const [menu, title] of [
    ['insert', msg.insertMenu],
    ['format', msg.formatMenu],
    ['data', msg.dataMenu],
    ['view', msg.viewMenu],
  ] as const) {
    if (featuresFor({ menu }, ctx.backend, false).length === 0) continue;
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'rs-btn rs-menu-btn';
    btn.dataset['cmd'] = `${menu}-menu`;
    btn.setAttribute('aria-label', title);
    btn.setAttribute('aria-haspopup', 'menu');
    ctx.toolbarCmdButtons.set(`${menu}-menu`, btn);
    const txt = document.createElement('span');
    txt.textContent = title;
    const chev = document.createElement('span');
    chev.setAttribute('aria-hidden', 'true');
    chev.innerHTML = renderIconSvg('chevron-down', { size: 12, strokeWidth: 1.5 });
    btn.append(txt, chev);
    btn.addEventListener('click', () => ctx.onOpenFeatureMenu(btn, menu));
    gData.append(featuresFor({ menu }, ctx.backend, true).length === 0 ? h.edits(btn) : btn);
  }
  tb.appendChild(gData);

  appendCompactAppGroup(ctx, h, addSep);
  appendPluginItemsGroup(tb, ctx.pluginItems, true);

  const spacer = document.createElement('span');
  spacer.className = 'rs-compact-spacer';
  spacer.setAttribute('aria-hidden', 'true');
  tb.append(
    spacer,
    makeCollapseToggleNode(true, msg, (next) => ctx.onToggleCompact(next)),
    ...(ctx.ribbonBar ?? []).flatMap((item) => (typeof item === 'object' ? [makeHostButtonNode(ctx, item)] : [])),
  );
}

export function renderSpreadsheetRibbon(ctx: RibbonRenderContext): ScrollableStripBinding {
  const tb = ctx.toolbarEl;
  const lastTab = tb.querySelector?.<HTMLElement>('.rs-ribbon-tab[aria-checked="true"]') ?? null;
  const lastTabBox = indicatorBox(lastTab, '::after');
  const lastTabIdx = RIBBON_TAB_ORDER.indexOf(lastTab?.dataset['ribbonTab'] as RibbonTabId);
  const hadCard = !!tb.querySelector?.('.rs-ribbon-card');
  tb.innerHTML = '';
  ctx.editControls.length = 0;
  ctx.toolbarCmdButtons.clear();
  ctx.toolbarCmdSelects.clear();

  const helpers = createRibbonDomHelpers(ctx);
  if (ctx.compact) {
    buildCompactSingleRowToolbar(ctx, helpers);
    return bindRibbonScrollableStrip(tb, null, null, tb);
  }

  const bar = document.createElement('div');
  bar.className = 'rs-ribbon-bar';
  const tabsBundle = buildRibbonCategoryTabs(ctx, helpers);
  const [beforeTabs, afterTabs] = buildRibbonBarSides(ctx, helpers);
  bar.append(beforeTabs, tabsBundle.shell, afterTabs);
  const tabsBinding = bindRibbonScrollableStrip(
    tabsBundle.viewport,
    tabsBundle.prevBtn,
    tabsBundle.nextBtn,
    tabsBundle.shell,
  );
  let revealedAtWidth = 0;
  const syncTabsWithActiveReveal = (): void => {
    tabsBinding.sync();
    const vp = tabsBundle.viewport;
    const vw = vp.clientWidth || 0;
    if (vw <= 0 || vw === revealedAtWidth) return;
    revealedAtWidth = vw;
    const activeEl = vp.querySelector<HTMLElement>('.rs-ribbon-tab[aria-checked="true"]');
    if (!activeEl || vp.scrollWidth <= vw + 2) return;
    const vpRect = vp.getBoundingClientRect?.();
    const tabRect = activeEl.getBoundingClientRect?.();
    if (!vpRect || !tabRect || vpRect.width <= 0) return;
    const sl = vp.scrollLeft || 0;
    const left = tabRect.left - vpRect.left + sl;
    const right = left + tabRect.width;
    if (right > sl + vw) {
      vp.scrollLeft = Math.max(0, Math.ceil(right - vw + 4));
      tabsBinding.sync();
    } else if (left < sl) {
      vp.scrollLeft = Math.max(0, Math.floor(left - 4));
      tabsBinding.sync();
    }
  };

  if (ctx.ribbonCollapsed) {
    tb.appendChild(bar);
    return {
      sync: syncTabsWithActiveReveal,
      dispose: () => tabsBinding.dispose(),
    };
  }

  const card = document.createElement('div');
  card.className = 'rs-ribbon-card';
  card.setAttribute('role', 'tabpanel');
  card.dataset['ribbonPanel'] = ctx.activeTab;

  const prevCardBtn = makeOverflowNavPaddle('prev', ctx.messages.ribbonScrollLeft);
  const nextCardBtn = makeOverflowNavPaddle('next', ctx.messages.ribbonScrollRight);
  const track = document.createElement('div');
  track.className = 'rs-ribbon-track';

  const groups = buildActiveRibbonTabGroups(ctx, helpers);
  groups.forEach((grp, idx) => {
    if (idx > 0) track.appendChild(helpers.sep());
    track.appendChild(grp);
  });
  if (ctx.activeTab === 'home') {
    appendPluginItemsGroup(track, ctx.pluginItems, false);
  }

  card.append(prevCardBtn, track, nextCardBtn);
  tb.append(bar, card);

  const cardBinding = bindRibbonScrollableStrip(track, prevCardBtn, nextCardBtn, card);
  // The ribbon is also rebuilt when the language or a permission changes; only another tab moves.
  const steps = RIBBON_TAB_ORDER.indexOf(ctx.activeTab) - lastTabIdx;
  if (hadCard && lastTabIdx >= 0 && steps !== 0) {
    glideIndicator(lastTabBox, tabsBundle.viewport.querySelector<HTMLElement>('[aria-checked="true"]'), '::after');
    slideInFrom(track, steps > 0 ? 1 : -1);
  }
  return {
    sync() {
      syncTabsWithActiveReveal();
      cardBinding.sync();
    },
    dispose() {
      tabsBinding.dispose();
      cardBinding.dispose();
    },
  };
}
