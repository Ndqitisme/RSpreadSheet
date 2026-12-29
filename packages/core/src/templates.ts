/**
 * Single source of truth for RSpreadsheet's 8 built-in enterprise workbook templates
 * (`vi-VN`, `en-US`, `zh-CN`), shared across the Desktop 0-Tab Start Screen, template gallery
 * overlay, and Web/Embed consumers.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { SheetBackend } from './backend.js';
import type { SupportedLocaleId } from './clipboard.js';
import {
  buildBillingBlueprint,
  buildBlankBlueprint,
  buildBudgetBlueprint,
  buildExpenseBlueprint,
  buildLoanBlueprint,
} from './template-blueprints-finance.js';
import {
  buildInventoryBlueprint,
  buildSalesBlueprint,
  buildTimeCardBlueprint,
} from './template-blueprints-ops.js';
import {
  normalizeTemplateLocale,
  pickLocalizedTemplateText,
  type CellScalarInput,
  type LocalizedTemplateText,
  type TemplateBlueprint,
  type TemplateMiniGridPreview,
  type TemplatePreviewCell,
  type WorkbookTemplateId,
  type WorkbookTemplateSpec,
} from './template-shared.js';

export {
  normalizeTemplateLocale,
  pickLocalizedTemplateText,
  type LocalizedTemplateText,
  type TemplateMiniGridPreview,
  type TemplatePreviewCell,
  type WorkbookTemplateId,
  type WorkbookTemplateSpec,
};

const TEMPLATE_BLUEPRINTS: readonly TemplateBlueprint[] = Object.freeze([
  buildBlankBlueprint(),
  buildBillingBlueprint(),
  buildExpenseBlueprint(),
  buildLoanBlueprint(),
  buildBudgetBlueprint(),
  buildSalesBlueprint(),
  buildTimeCardBlueprint(),
  buildInventoryBlueprint(),
]);

export const WORKBOOK_TEMPLATES: readonly WorkbookTemplateSpec[] = Object.freeze(
  TEMPLATE_BLUEPRINTS.map((b) => b.spec),
);

export function getWorkbookTemplate(templateId: string): WorkbookTemplateSpec | undefined {
  return WORKBOOK_TEMPLATES.find((t) => t.id === templateId);
}

function toCellRange(tuple: readonly [number, number, number, number]): CellRange {
  return {
    startRow: tuple[0],
    startCol: tuple[1],
    endRow: tuple[2],
    endCol: tuple[3],
  };
}

function localizeFormulaSeparatorsVi(formula: string): string {
  let out = '';
  let inQuotes = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (ch === '"') {
      inQuotes = !inQuotes;
      out += ch;
    } else if (!inQuotes && ch === ',') {
      out += ';';
    } else if (
      !inQuotes &&
      ch === '.' &&
      i > 0 &&
      /\d/.test(formula[i - 1]!) &&
      /\d/.test(formula[i + 1] ?? '')
    ) {
      out += ',';
    } else {
      out += ch;
    }
  }
  return out;
}

function formatCellValueForLocale(
  value: CellScalarInput,
  localeId: SupportedLocaleId,
  isFormula: boolean,
): string {
  if (typeof value === 'number') {
    const raw = String(value);
    return localeId === 'vi-VN' ? raw.replace('.', ',') : raw;
  }
  const str = typeof value === 'string' ? value : pickLocalizedTemplateText(value, localeId);
  if (isFormula && localeId === 'vi-VN') {
    return localizeFormulaSeparatorsVi(str);
  }
  return str;
}

function populateBlueprintSheet(
  backend: SheetBackend,
  sheetIdx: number,
  blueprint: TemplateBlueprint,
  localeId: SupportedLocaleId,
): void {
  blueprint.colWidths.forEach((widthPx, col) => {
    if (widthPx > 0) backend.setColWidth(sheetIdx, col, widthPx);
  });
  if (blueprint.rowHeights) {
    for (const [rowStr, heightPx] of Object.entries(blueprint.rowHeights)) {
      backend.setRowHeight(sheetIdx, Number(rowStr), heightPx);
    }
  }
  for (const m of blueprint.merges ?? []) {
    backend.mergeRange(sheetIdx, toCellRange(m));
  }
  for (const rs of blueprint.rangeStyles ?? []) {
    backend.setRangeStyle(sheetIdx, toCellRange(rs.range), rs.style);
  }
  for (const cell of blueprint.cells) {
    const formatted = formatCellValueForLocale(cell.value, localeId, Boolean(cell.formula));
    backend.setCellInput(sheetIdx, cell.row, cell.col, formatted);
    if (cell.style) {
      backend.setRangeStyle(
        sheetIdx,
        { startRow: cell.row, startCol: cell.col, endRow: cell.row, endCol: cell.col },
        cell.style,
      );
    }
  }
  if (blueprint.frozenRows || blueprint.frozenCols) {
    backend.setFreezePanes(sheetIdx, blueprint.frozenRows ?? 0, blueprint.frozenCols ?? 0);
  }
  if (blueprint.autoFilter) {
    backend.setAutoFilterRange(sheetIdx, toCellRange(blueprint.autoFilter));
  }
  if (blueprint.conditionalFormats && typeof backend.setConditionalFormat === 'function') {
    for (const cf of blueprint.conditionalFormats) {
      const range = toCellRange(cf.range);
      backend.setConditionalFormat(sheetIdx, null, [range], cf.rule, {
        row: range.startRow,
        col: range.startCol,
      });
    }
  }
}

/**
 * Populates `backend` (sheet 0) with the localized structure, styles, column widths, merges,
 * freeze panes, AutoFilter, conditional formatting, and live formulas of `templateId`.
 */
export function applyWorkbookTemplate(
  backend: SheetBackend,
  templateId: WorkbookTemplateId,
  localeOverride?: string,
): WorkbookTemplateSpec {
  const blueprint =
    TEMPLATE_BLUEPRINTS.find((b) => b.spec.id === templateId) ?? TEMPLATE_BLUEPRINTS[0]!;
  const localeId = normalizeTemplateLocale(localeOverride ?? backend.getLocale());
  backend.setLocale(localeId);

  const sheetIdx = 0;
  if (blueprint.spec.id !== 'blank') {
    backend.renameSheet(sheetIdx, pickLocalizedTemplateText(blueprint.spec.sheetName, localeId));
  }

  backend.batch(() => {
    populateBlueprintSheet(backend, sheetIdx, blueprint, localeId);
  });

  backend.recalculate?.();
  const [selRow, selCol] = blueprint.initialSelection ?? [0, 0];
  backend.setSelectionState({
    activeCell: { row: selRow, col: selCol },
    primaryRange: { startRow: selRow, startCol: selCol, endRow: selRow, endCol: selCol },
    extraRanges: [],
    copyRange: null,
    isCut: false,
  });
  return blueprint.spec;
}
