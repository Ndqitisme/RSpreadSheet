/**
 * @rspreadsheet/core — Tier 3 Grouped Ribbon Tab Builders (`Trang đầu`, `Chèn`, `Bố cục trang`, `Công thức`, `Dữ liệu`, `Xem`).
 *
 * Enforces the 60px Golden Symmetry Law (`60px` vertical tiles paired with `28px + 4px + 28px = 60px`
 * 2-row matrices with exact Row 1 == Row 2 width parity) and renders ONLY the active category tab.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { IconName } from '@rspreadsheet/theme';
import { shortcutText } from './chrome.js';
import { featuresFor } from './features/index.js';
import {
  PRINT_PAPER_SIZE_OPTIONS,
  formatPrintAreaA1,
  type PrintFitMode,
  type PrintOrientation,
  repeatedRowsChoice,
  type PrintPaperSize,
} from './print.js';
import type { SpreadsheetViewMode } from './element.js';
import type { RibbonDomHelpers, RibbonRenderContext } from './ribbon-dom.js';

function buildHomeClipboardAndFontGroups(
  ctx: RibbonRenderContext,
  h: RibbonDomHelpers,
): HTMLDivElement[] {
  const msg = ctx.messages;
  const painterBtn = h.edits(
    h.iconBtn('format-painter', msg.formatPainter, (_b, ev) => ctx.onFormatPainter(ev.detail >= 2), 'format-painter', 'rs-rb-icon-cell'),
  );
  if (!ctx.backend.paintFormat) painterBtn.disabled = true;

  const clipboardGroup = h.group([
    h.edits(h.tileBtn({ icon: 'paste', caption: msg.tilePaste, ariaLabel: msg.paste, onClick: () => ctx.onPaste() })),
    h.matrix([
      [
        h.edits(h.iconBtn('cut', msg.cut, () => ctx.onCopy(true), undefined, 'rs-rb-icon-cell')),
        h.iconBtn('copy', msg.copy, () => ctx.onCopy(false), undefined, 'rs-rb-icon-cell'),
      ],
      [
        painterBtn,
        h.edits(h.iconBtn('paste', shortcutText(`${msg.tilePaste} (Ctrl+Alt+V)`), () => ctx.onRunFeature('paste-special'), undefined, 'rs-rb-icon-cell')),
      ],
    ]),
  ], msg.groupClipboard);

  const [fontSel, sizeSel] = h.fontSelectPair('rs-rb-font-family', 'rs-rb-font-size');
  const fontGroup = h.group([
    h.matrix([
      [
        fontSel,
        sizeSel,
        h.edits(h.iconBtn('a-arrow-up', msg.fontGrow, () => ctx.onStepFontSize(1), 'font-grow', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('a-arrow-down', msg.fontShrink, () => ctx.onStepFontSize(-1), 'font-shrink', 'rs-rb-icon-cell')),
      ],
      [
        h.edits(h.iconBtn('bold', msg.bold, () => ctx.onToggleStyleBool('bold'), 'bold', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('italic', msg.italic, () => ctx.onToggleStyleBool('italic'), 'italic', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('underline', msg.underline, () => ctx.onToggleStyleBool('underline'), 'underline', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('strikethrough', msg.strikethrough, () => ctx.onToggleStyleBool('strike'), 'strike', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('borders', msg.borders, (btn) => ctx.onOpenBordersMenu(btn), undefined, 'rs-rb-icon-cell')),
        h.swatchSplit({
          icon: 'fill-color',
          applyTitle: msg.fillColor,
          openTitle: msg.swatchOpenFill,
          color: ctx.fillSwatchColor,
          onApply: () => ctx.onApplyFillSwatchColor(),
          onOpen: (anchorEl) => ctx.onOpenFillColorMenu(anchorEl),
        }),
        h.swatchSplit({
          icon: 'text-color',
          applyTitle: msg.textColor,
          openTitle: msg.swatchOpenText,
          color: ctx.textSwatchColor,
          onApply: () => ctx.onApplyTextSwatchColor(),
          onOpen: (anchorEl) => ctx.onOpenTextColorMenu(anchorEl),
        }),
      ],
    ]),
  ], msg.groupFont);

  return [clipboardGroup, fontGroup];
}

function buildHomeAlignAndNumberGroups(
  ctx: RibbonRenderContext,
  h: RibbonDomHelpers,
): HTMLDivElement[] {
  const msg = ctx.messages;
  const alignGroup = h.group([
    h.matrix([
      [
        h.edits(h.iconBtn('valign-top', msg.vAlignTop, () => ctx.onApplyStyle({ vAlign: 'top' }), 'valign-top', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('valign-middle', msg.vAlignMiddle, () => ctx.onApplyStyle({ vAlign: 'middle' }), 'valign-middle', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('valign-bottom', msg.vAlignBottom, () => ctx.onApplyStyle({ vAlign: 'bottom' }), 'valign-bottom', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('indent-decrease', msg.indentDec, () => ctx.onStepIndent(-1), undefined, 'rs-rb-icon-cell')),
      ],
      [
        h.edits(h.iconBtn('align-left', msg.alignLeft, () => ctx.onApplyStyle({ hAlign: 'left' }), 'align-left', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('align-center', msg.alignCenter, () => ctx.onApplyStyle({ hAlign: 'center' }), 'align-center', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('align-right', msg.alignRight, () => ctx.onApplyStyle({ hAlign: 'right' }), 'align-right', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('indent-increase', msg.indentInc, () => ctx.onStepIndent(1), undefined, 'rs-rb-icon-cell')),
      ],
    ]),
    h.pairStack(
      h.edits(h.tileBtn({ icon: 'wrap', caption: msg.tileWrap, ariaLabel: msg.wrapText, cmdId: 'wrap', onClick: () => ctx.onToggleStyleBool('wrap') })),
      h.edits(h.tileBtn({ icon: 'merge', caption: msg.tileMerge, ariaLabel: msg.mergeCells, cmdId: 'merge', onClick: () => ctx.onToggleMerge() })),
      3,
    ),
  ], msg.groupAlign);

  const numberGroup = h.group([
    h.matrix([
      [h.numberFormatSelect('rs-rb-num-format')],
      [
        h.edits(h.iconBtn('currency', msg.quickCurrency, () => ctx.onApplyStyle({ checkbox: false, numberFormat: 'currency' }), undefined, 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('percent', msg.quickPercent, () => ctx.onApplyStyle({ checkbox: false, numberFormat: 'percent' }), undefined, 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('hash', msg.quickThousands, () => ctx.onApplyStyle({ checkbox: false, numberFormat: 'number' }), undefined, 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('decimal-inc', msg.decimalInc, () => ctx.onStepDecimals(1), 'decimal-inc', 'rs-rb-icon-cell')),
        h.edits(h.iconBtn('decimal-dec', msg.decimalDec, () => ctx.onStepDecimals(-1), 'decimal-dec', 'rs-rb-icon-cell')),
      ],
    ]),
  ], msg.groupNumber);

  return [alignGroup, numberGroup];
}

function buildHomeEditingGroups(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement[] {
  const msg = ctx.messages;
  const stylesGroup = h.group([
    h.edits(
      h.tileBtn({
        icon: 'rule-format',
        caption: msg.tileCondFormat,
        ariaLabel: msg.condFormatTitle,
        cmdId: 'conditional-format-tile',
        hasPopup: true,
        onClick: (btn) => ctx.onOpenCondFormatMenu(btn),
      }),
    ),
    h.textStack(
      h.edits(h.menuPillBtn({ icon: 'eraser', label: msg.btnClearCells, title: msg.clearMenuTitle, cmdId: 'clear', onClick: (btn) => ctx.onOpenClearMenu(btn) })),
      h.edits(h.menuPillBtn({ icon: 'delete', label: msg.deleteCellsMenu, cmdId: 'delete-cells-menu', onClick: (btn) => ctx.onOpenDeleteCellsMenu(btn) })),
    ),
  ], msg.groupStyles);

  const editingGroup = h.group([
    h.textStack(
      h.edits(h.pillBtn({ icon: 'sort-asc', label: 'A → Z', title: msg.sortAsc, cmdId: 'sort-asc', onClick: () => ctx.onQuickSort(false) })),
      h.edits(h.pillBtn({ icon: 'sort-desc', label: 'Z → A', title: msg.sortDesc, cmdId: 'sort-desc', onClick: () => ctx.onQuickSort(true) })),
    ),
    h.pairStack(
      h.edits(h.tileBtn({ icon: 'freeze', caption: msg.tileFreeze, ariaLabel: msg.freezePanes, cmdId: 'freeze', hasPopup: true, onClick: (btn) => ctx.onOpenFreezeMenu(btn) })),
      h.tileBtn({ icon: 'search', caption: msg.findOnly, ariaLabel: msg.findReplace, cmdId: 'find-replace', onClick: () => ctx.onOpenFind(!ctx.readOnly) }),
      2,
    ),
    h.pairStack(
      h.edits(h.tileBtn({ icon: 'sum', caption: msg.tileAutoSum, ariaLabel: msg.quickSum, onClick: () => ctx.onQuickSum() })),
      h.edits(h.tileBtn({ icon: 'filter', caption: msg.tileFilter, ariaLabel: msg.filter, cmdId: 'filter', onClick: () => ctx.onToggleAutoFilter() })),
      4,
    ),
  ], msg.groupEditing);

  const menuDefs: readonly [menu: 'insert' | 'format' | 'data' | 'view', icon: IconName, title: string][] = [
    ['insert', 'plus', msg.insertMenu],
    ['format', 'sparkles', msg.formatMenu],
    ['data', 'layers', msg.dataMenu],
    ['view', 'eye', msg.viewMenu],
  ];
  const menuBtns: HTMLButtonElement[] = [];
  for (const [menu, icon, title] of menuDefs) {
    if (featuresFor({ menu }, ctx.backend, false).length === 0) continue;
    const pill = h.menuPillBtn({
      icon,
      label: title,
      cmdId: `${menu}-menu`,
      onClick: (btn) => ctx.onOpenFeatureMenu(btn, menu),
    });
    menuBtns.push(featuresFor({ menu }, ctx.backend, true).length === 0 ? h.edits(pill) : pill);
  }
  if (menuBtns.length === 0) return [stylesGroup, editingGroup];
  return [h.group([h.textGrid(...menuBtns)], msg.groupMore), stylesGroup, editingGroup];
}

function buildInsertTabGroups(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement[] {
  const msg = ctx.messages;
  const text = (icon: IconName, label: string, onClick: () => void, cmdId?: string): HTMLButtonElement =>
    h.edits(h.pillBtn({ icon, label, title: label, ...(cmdId ? { cmdId } : {}), onClick }));
  return [
    h.group([
      h.edits(h.tileBtn({ icon: 'table', caption: msg.tilePivot, ariaLabel: msg.tilePivot, onClick: () => ctx.onRunFeature('pivot') })),
      h.edits(h.tileBtn({ icon: 'chart', caption: msg.tileChart, ariaLabel: msg.tileChart, cmdId: 'chart', onClick: () => ctx.onRunFeature('chart') })),
      h.edits(h.tileBtn({ icon: 'check-square', caption: msg.tileCheckbox, ariaLabel: msg.toggleCheckbox, cmdId: 'checkbox', onClick: () => ctx.onToggleStyleBool('checkbox') })),
    ], msg.groupTables),
    h.group([
      h.edits(h.tileBtn({ icon: 'insert-row', caption: msg.tileInsertRow, ariaLabel: msg.insertRowAbove, cmdId: 'insert-row', onClick: () => ctx.onInsertRows() })),
      h.edits(h.tileBtn({ icon: 'insert-col', caption: msg.tileInsertCol, ariaLabel: msg.insertColLeft, cmdId: 'insert-col', onClick: () => ctx.onInsertCols() })),
      h.textStack(
        text('delete', msg.btnDeleteRows, () => ctx.onDeleteRows()),
        text('delete', msg.btnDeleteCols, () => ctx.onDeleteCols()),
      ),
    ], msg.groupCells),
    h.group([
      h.edits(h.tileBtn({ icon: 'paste', caption: msg.btnPasteSpecial, ariaLabel: msg.btnPasteSpecial, onClick: () => ctx.onRunFeature('paste-special') })),
      h.textStack(
        text('insert-row', msg.btnFillDown, () => ctx.onRunFeature('fill-down')),
        text('insert-col', msg.btnFillRight, () => ctx.onRunFeature('fill-right')),
      ),
    ], msg.groupEditing),
    h.group([
      h.edits(h.tileBtn({ icon: 'link', caption: msg.tileLink, ariaLabel: msg.tileLink, onClick: () => ctx.onRunFeature('edit-link') })),
      h.edits(h.tileBtn({ icon: 'comment', caption: msg.tileNote, ariaLabel: msg.tileNote, onClick: () => ctx.onRunFeature('edit-note') })),
    ], msg.groupLinks),
    h.group([
      h.edits(h.tileBtn({ icon: 'file-spreadsheet', caption: msg.tileNewSheet, ariaLabel: msg.addSheet, onClick: () => ctx.onAddSheet() })),
      h.edits(h.tileBtn({ icon: 'copy', caption: msg.tileDuplicateSheet, ariaLabel: msg.tileDuplicateSheet, onClick: () => ctx.onRunFeature('duplicate-sheet') })),
      h.textStack(
        text('fill-color', msg.tileTabColor, () => ctx.onRunFeature('sheet-color')),
        text('eye-off', msg.btnHideSheet, () => ctx.onRunFeature('hide-sheet'), 'hide-sheet'),
      ),
    ], msg.groupSheet),
  ];
}

function buildPageSetupMatrix(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement {
  const msg = ctx.messages;
  const setup = ctx.printSetup;
  const baseFits: readonly (readonly [string, string])[] = [
    ['fit-columns', msg.fitColumns],
    ['fit-rows', msg.fitRows],
    ['fit-sheet', msg.fitSheet],
    ['actual', msg.actualSize],
  ];
  const fitOpts = setup.fitMode === 'fit-custom' ? [...baseFits, ['fit-custom', msg.fitCustom] as const] : baseFits;
  const repeated = repeatedRowsChoice(setup);
  const baseReps: readonly (readonly [string, string])[] = [
    ['0', `${msg.repeatRows}: 0`],
    ['1', `${msg.repeatRows}: 1`],
    ['2', `${msg.repeatRows}: 1–2`],
    ['selection', msg.repeatSelectedRows],
  ];
  const isListed = baseReps.some(([value]) => value === repeated.value);
  const repOpts = isListed ? baseReps : [...baseReps, [repeated.value, `${msg.repeatRows}: ${repeated.label}`] as const];
  const pickRepeat = (val: string): void => {
    if (val === 'selection') ctx.onRepeatSelectedRows();
    else if (/^\d+$/.test(val)) ctx.onUpdatePrintSetup({ repeatHeaderRows: Number(val) });
  };
  return h.matrix([
    [
      h.selectEl(msg.paperSize, PRINT_PAPER_SIZE_OPTIONS, setup.paperSize, (val) => ctx.onUpdatePrintSetup({ paperSize: val as PrintPaperSize }), 'ribbon-paper-size', 'rs-rb-page-sel-a'),
      h.selectEl(msg.orientation, [['portrait', msg.portrait], ['landscape', msg.landscape]], setup.orientation, (val) => ctx.onUpdatePrintSetup({ orientation: val as PrintOrientation }), 'ribbon-orientation', 'rs-rb-page-sel-b'),
    ],
    [
      h.selectEl(msg.fitMode, fitOpts, setup.fitMode, (val) => ctx.onUpdatePrintSetup({ fitMode: val as PrintFitMode }), 'ribbon-fit-mode', 'rs-rb-page-sel-a'),
      h.selectEl(msg.repeatRows, repOpts, repeated.value, pickRepeat, 'ribbon-repeat-rows', 'rs-rb-page-sel-b'),
    ],
  ]);
}

function buildPageLayoutTabGroups(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement[] {
  const msg = ctx.messages;
  const paText = formatPrintAreaA1(ctx.printSetup.printArea);
  const paTip = paText ? `${msg.tilePrintArea}: ${paText}` : msg.tilePrintArea;
  const printAreaBtn = h.edits(
    h.tileBtn({
      icon: 'layout-template',
      caption: msg.tilePrintArea,
      ariaLabel: paTip,
      cmdId: 'print-area',
      hasPopup: true,
      onClick: (btn) => ctx.onOpenPrintAreaMenu(btn),
    }),
  );
  if (paText) {
    printAreaBtn.setAttribute('aria-pressed', 'true');
  }
  const pageBreaksBtn = h.tileBtn({
    icon: 'columns-2',
    caption: msg.tilePageBreaks,
    ariaLabel: msg.tilePageBreaks,
    cmdId: 'toggle-page-breaks',
    hasPopup: true,
    onClick: (btn) => ctx.onOpenPageBreaksMenu(btn),
  });
  pageBreaksBtn.setAttribute('aria-pressed', ctx.showPageBreaks ? 'true' : 'false');

  return [
    h.group([
      h.tileBtn({
        icon: 'print',
        caption: msg.tilePrintSetup,
        ariaLabel: msg.printPdf,
        onClick: (btn) => ctx.onHostOrFallbackAction('print', btn),
      }),
      printAreaBtn,
      pageBreaksBtn,
      buildPageSetupMatrix(ctx, h),
    ], msg.groupPrint),
    h.group([
      h.pairStack(
        h.tileBtn({ icon: 'grid-3x3', caption: msg.tileGridlines, ariaLabel: msg.tileGridlines, cmdId: 'toggle-gridlines', onClick: () => ctx.onRunFeature('toggle-gridlines') }),
        h.tileBtn({ icon: 'borders', caption: msg.tilePrintGridlines, ariaLabel: msg.showGridlines, cmdId: 'print-gridlines', onClick: () => ctx.onTogglePrintGridlines() }),
      ),
      h.edits(
        h.tileBtn({
          icon: 'fill-color',
          caption: msg.tileTabColor,
          ariaLabel: msg.tileTabColor,
          cmdId: 'tab-color-tile',
          hasPopup: true,
          onClick: () => ctx.onRunFeature('sheet-color'),
        }),
      ),
    ], msg.groupSheet),
    h.group([
      h.textGrid(
        h.edits(h.pillBtn({ icon: 'insert-row', label: msg.btnRowHeight, title: msg.btnRowHeight, onClick: () => ctx.onRunFeature('row-height') })),
        h.edits(h.pillBtn({ icon: 'wrap', label: msg.btnFitRows, title: msg.btnFitRows, onClick: () => ctx.onRunFeature('fit-rows') })),
        h.edits(h.pillBtn({ icon: 'insert-col', label: msg.btnColWidth, title: msg.btnColWidth, onClick: () => ctx.onRunFeature('col-width') })),
        h.edits(h.pillBtn({ icon: 'wrap', label: msg.btnFitCols, title: msg.btnFitCols, onClick: () => ctx.onRunFeature('fit-cols') })),
      ),
    ], msg.groupCells),
  ];
}

function buildFormulasTabGroups(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement[] {
  const msg = ctx.messages;
  const fnPill = (fnName: string): HTMLButtonElement =>
    h.edits(
      h.pillBtn({
        label: fnName,
        title: msg.insertFuncTip.replace('{0}', fnName),
        onClick: () => ctx.onBeginFormulaFunction(fnName),
      }),
    );

  return [
    h.group([
      h.edits(h.tileBtn({ icon: 'sum', caption: msg.tileAutoSum, ariaLabel: msg.quickSum, onClick: () => ctx.onQuickSum() })),
      h.textGrid(...['AVERAGE', 'COUNT', 'MAX', 'SUMIFS', 'TEXT', 'IF', 'XLOOKUP', 'MIN', 'COUNTIFS', 'TODAY'].map(fnPill)),
    ], msg.groupFunctions),
    h.group([
      h.edits(h.tileBtn({ icon: 'layers', caption: msg.tileNameManager, ariaLabel: msg.tileNameManager, onClick: () => ctx.onRunFeature('names') })),
    ], msg.groupNames),
    h.group([
      h.tileBtn({ icon: 'eye', caption: msg.tileShowFormulas, ariaLabel: msg.tileShowFormulas, cmdId: 'toggle-show-formulas', onClick: () => ctx.onRunFeature('toggle-show-formulas') }),
      h.edits(h.tileBtn({ icon: 'calculator', caption: msg.tileGoalSeek, ariaLabel: msg.tileGoalSeek, onClick: () => ctx.onRunFeature('goal-seek') })),
      h.tileBtn({ icon: 'chart', caption: msg.tileColStats, ariaLabel: msg.tileColStats, onClick: () => ctx.onRunFeature('column-stats') }),
    ], msg.groupTools),
  ];
}

function buildDataTabGroups(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement[] {
  const msg = ctx.messages;
  return [
    h.group([
      h.pairStack(
        h.edits(h.tileBtn({ icon: 'filter', caption: msg.tileFilter, ariaLabel: msg.filter, cmdId: 'filter', onClick: () => ctx.onToggleAutoFilter() })),
        h.edits(h.tileBtn({ icon: 'sort-asc', caption: msg.tileCustomSort, ariaLabel: msg.tileCustomSort, onClick: () => ctx.onRunFeature('custom-sort') })),
      ),
      h.textGrid(
        h.edits(h.pillBtn({ icon: 'sort-asc', label: 'A → Z', title: msg.sortAsc, cmdId: 'sort-asc', onClick: () => ctx.onQuickSort(false) })),
        h.edits(h.pillBtn({ icon: 'sort-desc', label: 'Z → A', title: msg.sortDesc, cmdId: 'sort-desc', onClick: () => ctx.onQuickSort(true) })),
        h.edits(h.pillBtn({ icon: 'x', label: msg.btnClearFilter, title: msg.clearFilter, cmdId: 'clear-filters', onClick: () => ctx.onRunFeature('clear-filters') })),
        h.pillBtn({ icon: 'filter', label: msg.btnFilterViews, title: msg.btnFilterViews, onClick: () => ctx.onRunFeature('filter-views') }),
      ),
    ], msg.groupSortFilter),
    h.group([
      h.pairStack(
        h.edits(h.tileBtn({ icon: 'columns-2', caption: msg.tileTextToCols, ariaLabel: msg.tileTextToCols, onClick: () => ctx.onRunFeature('text-to-columns') })),
        h.edits(h.tileBtn({ icon: 'sparkles', caption: msg.tileFlashFill, ariaLabel: msg.tileFlashFill, onClick: () => ctx.onRunFeature('flash-fill') })),
      ),
      h.pairStack(
        h.edits(h.tileBtn({ icon: 'copy-x', caption: msg.tileRemoveDups, ariaLabel: msg.tileRemoveDups, onClick: () => ctx.onRunFeature('remove-duplicates') })),
        h.edits(h.tileBtn({ icon: 'check-square', caption: msg.tileValidation, ariaLabel: msg.tileValidation, onClick: () => ctx.onRunFeature('data-validation') })),
      ),
    ], msg.groupTools),
    h.group([
      h.edits(h.tileBtn({ icon: 'sparkles', caption: msg.tileCleanup, ariaLabel: msg.tileCleanup, onClick: () => ctx.onRunFeature('cleanup-suggestions') })),
      h.textGrid(
        h.edits(h.pillBtn({ icon: 'eraser', label: msg.btnTrimSpace, title: msg.btnTrimSpace, onClick: () => ctx.onRunFeature('trim-whitespace') })),
        h.edits(h.pillBtn({ icon: 'hash', label: msg.btnTextToNum, title: msg.btnTextToNum, onClick: () => ctx.onRunFeature('convert-text-to-numbers') })),
      ),
      h.pairStack(
        h.tileBtn({ icon: 'calculator', caption: msg.tileColStats, ariaLabel: msg.tileColStats, onClick: () => ctx.onRunFeature('column-stats') }),
        h.edits(h.tileBtn({ icon: 'layers', caption: msg.tileSubtotal, ariaLabel: msg.tileSubtotal, onClick: () => ctx.onRunFeature('subtotal') })),
      ),
      h.textStack(
        h.edits(h.pillBtn({ icon: 'indent-increase', label: msg.btnGroup, title: `${msg.btnGroup} (Shift+Alt+→)`, onClick: () => ctx.onRunFeature('group') })),
        h.edits(h.pillBtn({ icon: 'indent-decrease', label: msg.btnUngroup, title: `${msg.btnUngroup} (Shift+Alt+←)`, cmdId: 'ungroup', onClick: () => ctx.onRunFeature('ungroup') })),
      ),
    ], msg.groupCleanup),
  ];
}

function buildViewTabGroups(ctx: RibbonRenderContext, h: RibbonDomHelpers): HTMLDivElement[] {
  const msg = ctx.messages;
  const zoomPcts = [50, 75, 100, 125, 150, 200] as const;
  const modeTile = (mode: SpreadsheetViewMode, icon: IconName, label: string): HTMLButtonElement => {
    const btn = h.tileBtn({ icon, caption: label, ariaLabel: label, cmdId: `view-${mode}`, onClick: () => ctx.onSetViewMode(mode) });
    btn.setAttribute('aria-pressed', String(ctx.viewMode === mode));
    return btn;
  };
  return [
    h.group([
      modeTile('normal', 'file-spreadsheet', msg.viewModeNormal),
      modeTile('page-break', 'columns-2', msg.viewModePageBreak),
      modeTile('page-layout', 'layout-template', msg.viewModePageLayout),
    ], msg.viewModeGroupLabel),
    h.group([
      h.edits(h.tileBtn({ icon: 'freeze', caption: msg.tileFreeze, ariaLabel: msg.freezePanes, hasPopup: true, onClick: (btn) => ctx.onOpenFreezeMenu(btn) })),
      h.pairStack(
        h.tileBtn({ icon: 'grid-3x3', caption: msg.tileGridlines, ariaLabel: msg.tileGridlines, cmdId: 'toggle-gridlines', onClick: () => ctx.onRunFeature('toggle-gridlines') }),
        h.tileBtn({ icon: 'eye', caption: msg.tileShowFormulas, ariaLabel: msg.tileShowFormulas, cmdId: 'toggle-show-formulas', onClick: () => ctx.onRunFeature('toggle-show-formulas') }),
      ),
      h.tileBtn({ icon: 'crosshair', caption: msg.tileCrosshair, ariaLabel: msg.tileCrosshair, cmdId: 'toggle-focus-crosshair', onClick: () => ctx.onRunFeature('toggle-focus-crosshair') }),
    ], msg.groupShow),
    h.group([
      h.tileBtn({ icon: 'zoom-in', caption: msg.tileZoom100, ariaLabel: `${msg.zoomLabel} 100%`, onClick: () => ctx.onSetZoomPercent(100) }),
      h.matrix([
        [
          h.selectEl(
            msg.zoomLabel,
            zoomPcts.map((p) => [String(p), `${p}%`] as const),
            String(ctx.zoomPercent),
            (val) => ctx.onSetZoomPercent(Number(val)),
            'ribbon-zoom',
            'rs-rb-zoom-select rs-tabular-nums',
          ),
        ],
        [
          h.pillBtn({ icon: 'filter', label: msg.btnFilterViews, title: msg.btnFilterViews, onClick: () => ctx.onRunFeature('filter-views') }),
        ],
      ]),
    ], msg.zoomLabel),
    h.group([
      h.tileBtn({ icon: 'search', caption: msg.findOnly, ariaLabel: msg.findReplace, onClick: () => ctx.onOpenFind(!ctx.readOnly) }),
    ], msg.groupEditing),
  ];
}

export function buildActiveRibbonTabGroups(
  ctx: RibbonRenderContext,
  helpers: RibbonDomHelpers,
): HTMLDivElement[] {
  switch (ctx.activeTab) {
    case 'home':
      return [
        ...buildHomeClipboardAndFontGroups(ctx, helpers),
        ...buildHomeAlignAndNumberGroups(ctx, helpers),
        ...buildHomeEditingGroups(ctx, helpers),
      ];
    case 'insert':
      return buildInsertTabGroups(ctx, helpers);
    case 'page-layout':
      return buildPageLayoutTabGroups(ctx, helpers);
    case 'formulas':
      return buildFormulasTabGroups(ctx, helpers);
    case 'data':
      return buildDataTabGroups(ctx, helpers);
    case 'view':
      return buildViewTabGroups(ctx, helpers);
  }
}
