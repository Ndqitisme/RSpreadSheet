/**
 * Shared blueprint types, localized text helpers, and declarative table cell builders
 * for `@rspreadsheet/core` built-in workbook templates.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellStylePatch } from './backend.js';
import type { SupportedLocaleId } from './clipboard.js';
import { getLoadedLocalePack } from './locales/loader.js';
import { normalizeSupportedLocale } from './locales/registry.js';
import type { ConditionalFormatRule } from './rules.js';

export type WorkbookTemplateId =
  | 'blank'
  | 'billing-statement'
  | 'expense-report'
  | 'loan-amortization'
  | 'monthly-budget'
  | 'sales-report'
  | 'time-card'
  | 'order-inventory';

export interface LocalizedTemplateText {
  readonly vi: string;
  readonly en: string;
  readonly zh: string;
}

export interface TemplatePreviewCell {
  readonly text: string | LocalizedTemplateText;
  readonly align?: 'left' | 'center' | 'right';
  readonly tone?: 'title' | 'header' | 'muted' | 'total' | 'accent' | 'warn';
  readonly span?: number;
}

export interface TemplateMiniGridPreview {
  readonly columns: readonly string[];
  readonly featuredBlankFrame?: boolean;
  readonly activeCell?: readonly [row: number, col: number];
  readonly headerBg?: string;
  readonly headerFg?: string;
  readonly rows: readonly (readonly TemplatePreviewCell[])[];
}

export interface WorkbookTemplateSpec {
  readonly id: WorkbookTemplateId;
  readonly name: LocalizedTemplateText;
  readonly subtitle: LocalizedTemplateText;
  readonly suggestedFileName: LocalizedTemplateText;
  readonly sheetName: LocalizedTemplateText;
  readonly preview: TemplateMiniGridPreview;
}

export type CellScalarInput = LocalizedTemplateText | number | string;

export interface TemplateRangeStyleSpec {
  readonly range: readonly [r1: number, c1: number, r2: number, c2: number];
  readonly style: CellStylePatch;
}

export interface TemplateCellSpec {
  readonly row: number;
  readonly col: number;
  readonly value: CellScalarInput;
  readonly formula?: boolean;
  readonly style?: CellStylePatch;
}

export interface TemplateConditionalRuleSpec {
  readonly range: readonly [r1: number, c1: number, r2: number, c2: number];
  readonly rule: ConditionalFormatRule;
}

export interface TemplateBlueprint {
  readonly spec: WorkbookTemplateSpec;
  readonly colWidths: readonly number[];
  readonly rowHeights?: Readonly<Record<number, number>>;
  readonly frozenRows?: number;
  readonly frozenCols?: number;
  readonly merges?: readonly (readonly [r1: number, c1: number, r2: number, c2: number])[];
  readonly autoFilter?: readonly [r1: number, c1: number, r2: number, c2: number];
  readonly rangeStyles?: readonly TemplateRangeStyleSpec[];
  readonly cells: readonly TemplateCellSpec[];
  readonly conditionalFormats?: readonly TemplateConditionalRuleSpec[];
  readonly initialSelection?: readonly [row: number, col: number];
}

export const loc = (vi: string, en: string, zh: string): LocalizedTemplateText => ({
  vi,
  en,
  zh,
});

export function normalizeTemplateLocale(raw?: string): SupportedLocaleId {
  if (!raw || raw.trim().length === 0) return 'en-US';
  return normalizeSupportedLocale(raw);
}

export function pickLocalizedTemplateText(
  copy: string | LocalizedTemplateText,
  localeId?: string,
): string {
  if (typeof copy === 'string') return copy;
  const norm = normalizeTemplateLocale(localeId);
  if (norm === 'vi-VN') return copy.vi;
  if (norm === 'zh-CN') return copy.zh;
  if (norm === 'en-US') return copy.en;
  return getLoadedLocalePack(norm)?.features?.[copy.en] ?? copy.en;
}

const BORDER_THIN = { style: 'thin', color: '#D0D5DD' } as const;
const BORDER_TOTAL_TOP = { style: 'thin', color: '#1F2937' } as const;
const BORDER_TOTAL_BOTTOM = { style: 'double', color: '#1F2937' } as const;
const BOX_BORDERS = {
  top: BORDER_THIN,
  right: BORDER_THIN,
  bottom: BORDER_THIN,
  left: BORDER_THIN,
} as const;
const TOTAL_BORDERS = {
  top: BORDER_TOTAL_TOP,
  bottom: BORDER_TOTAL_BOTTOM,
  left: BORDER_THIN,
  right: BORDER_THIN,
} as const;

export const STYLE_DOC_TITLE: CellStylePatch = {
  bold: true,
  fontSizePt: 14,
  fgColor: '#1F2937',
  vAlign: 'middle',
};

export const STYLE_SUBTITLE: CellStylePatch = {
  fgColor: '#52606D',
  fontSizePt: 10,
  vAlign: 'middle',
};

export const STYLE_PARAM_LABEL: CellStylePatch = {
  bold: true,
  bgColor: '#F4F6F8',
  fgColor: '#334155',
  borders: BOX_BORDERS,
};

export const STYLE_PARAM_NUM: CellStylePatch = {
  hAlign: 'right',
  numberFormatCode: '#,##0.00',
  bgColor: '#FFFFFF',
  borders: BOX_BORDERS,
};

export const STYLE_PARAM_INT: CellStylePatch = {
  hAlign: 'right',
  numberFormatCode: '#,##0',
  bgColor: '#FFFFFF',
  borders: BOX_BORDERS,
};

export const STYLE_PARAM_PCT: CellStylePatch = {
  hAlign: 'right',
  numberFormatCode: '0.00%',
  bgColor: '#FFFFFF',
  borders: BOX_BORDERS,
};

export const STYLE_PARAM_DATE: CellStylePatch = {
  hAlign: 'center',
  numberFormat: 'date',
  bgColor: '#FFFFFF',
  borders: BOX_BORDERS,
};

export const STYLE_GRID_TEXT: CellStylePatch = { borders: BOX_BORDERS };
export const STYLE_GRID_CENTER: CellStylePatch = { hAlign: 'center', borders: BOX_BORDERS };
export const STYLE_GRID_INT: CellStylePatch = {
  hAlign: 'right',
  numberFormatCode: '#,##0',
  borders: BOX_BORDERS,
};
export const STYLE_GRID_MONEY: CellStylePatch = {
  hAlign: 'right',
  numberFormatCode: '#,##0.00',
  borders: BOX_BORDERS,
};
export const STYLE_GRID_PCT: CellStylePatch = {
  hAlign: 'right',
  numberFormatCode: '0.0%',
  borders: BOX_BORDERS,
};

export const STYLE_TOTAL_LABEL: CellStylePatch = {
  bold: true,
  bgColor: '#F4F6F8',
  fgColor: '#111827',
  borders: TOTAL_BORDERS,
};

export const STYLE_TOTAL_MONEY: CellStylePatch = {
  bold: true,
  hAlign: 'right',
  bgColor: '#F4F6F8',
  fgColor: '#111827',
  numberFormatCode: '#,##0.00',
  borders: TOTAL_BORDERS,
};

export const STYLE_TOTAL_INT: CellStylePatch = {
  bold: true,
  hAlign: 'right',
  bgColor: '#F4F6F8',
  fgColor: '#111827',
  numberFormatCode: '#,##0',
  borders: TOTAL_BORDERS,
};

export function makeTableHeaderStyle(bgColor: string, fgColor = '#FFFFFF'): CellStylePatch {
  return {
    bold: true,
    bgColor,
    fgColor,
    hAlign: 'center',
    vAlign: 'middle',
    borders: BOX_BORDERS,
  };
}

export function makeDataTemplateSpec(
  id: Exclude<WorkbookTemplateId, 'blank'>,
  name: LocalizedTemplateText,
  subtitle: LocalizedTemplateText,
  suggestedFileName: LocalizedTemplateText,
  sheetName: LocalizedTemplateText,
  headerBg: string,
  rows: readonly (readonly TemplatePreviewCell[])[],
): WorkbookTemplateSpec {
  return {
    id,
    name,
    subtitle,
    suggestedFileName,
    sheetName,
    preview: {
      columns: ['A', 'B', 'C', 'D'],
      headerBg,
      rows,
    },
  };
}

export function previewHeaderRow4(
  col0: LocalizedTemplateText,
  col1: LocalizedTemplateText,
  col2: string | LocalizedTemplateText,
  col3: LocalizedTemplateText,
  col1Right = true,
): readonly TemplatePreviewCell[] {
  return [
    { text: col0, tone: 'header' },
    { text: col1, ...(col1Right ? { align: 'right' } : {}), tone: 'header' },
    { text: col2, align: 'right', tone: 'header' },
    { text: col3, align: 'right', tone: 'header' },
  ];
}

export function previewMetricRow(
  col0: string | LocalizedTemplateText,
  col1: string,
  col2: string,
  col3: string,
  col3Tone?: TemplatePreviewCell['tone'],
): readonly TemplatePreviewCell[] {
  return [
    { text: col0 },
    { text: col1, align: 'right' },
    { text: col2, align: 'right' },
    { text: col3, align: 'right', ...(col3Tone ? { tone: col3Tone } : {}) },
  ];
}

export function makeColumnStyleRanges(
  headerRow: number,
  lastDataRow: number,
  headerBg: string,
  colStyles: readonly CellStylePatch[],
): TemplateRangeStyleSpec[] {
  const lastCol = colStyles.length - 1;
  return [
    { range: [headerRow, 0, headerRow, lastCol], style: makeTableHeaderStyle(headerBg) },
    ...colStyles.map((style, col) => ({
      range: [headerRow + 1, col, lastDataRow, col] as const,
      style,
    })),
  ];
}

function isFormulaInput(val: CellScalarInput): boolean {
  if (typeof val === 'number') return false;
  if (typeof val === 'string') return val.startsWith('=');
  return val.vi.startsWith('=');
}

export function docBannerCells(
  title: LocalizedTemplateText,
  subtitle: LocalizedTemplateText,
): TemplateCellSpec[] {
  return [
    { row: 0, col: 0, value: title, style: STYLE_DOC_TITLE },
    { row: 1, col: 0, value: subtitle, style: STYLE_SUBTITLE },
  ];
}

export function kvPairCells(
  row: number,
  labelCol: number,
  label: LocalizedTemplateText,
  value: CellScalarInput,
  valueStyle: CellStylePatch,
): TemplateCellSpec[] {
  return [
    { row, col: labelCol, value: label, style: STYLE_PARAM_LABEL },
    {
      row,
      col: labelCol + 1,
      value,
      formula: isFormulaInput(value),
      style: valueStyle,
    },
  ];
}

export function rowCells(
  row: number,
  startCol: number,
  values: readonly CellScalarInput[],
  style?: CellStylePatch,
): TemplateCellSpec[] {
  return values.map((value, offset) => ({
    row,
    col: startCol + offset,
    value,
    formula: isFormulaInput(value),
    ...(style ? { style } : {}),
  }));
}

export function matrixCells(
  startRow: number,
  startCol: number,
  rows: readonly (readonly CellScalarInput[])[],
): TemplateCellSpec[] {
  const specs: TemplateCellSpec[] = [];
  rows.forEach((values, rOffset) => {
    specs.push(...rowCells(startRow + rOffset, startCol, values));
  });
  return specs;
}
