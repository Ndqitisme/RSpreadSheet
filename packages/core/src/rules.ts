/**
 * Rules and links attached to a sheet: data validation, conditional formats, hyperlinks and defined
 * names. Licensed under MIT OR Apache-2.0.
 */

import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';

export type RuleOperator =
  | 'between'
  | 'notBetween'
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

/** Where a rule applies. Its formulas are written for the cell `at`, in the user's locale. */
export interface RulePlace {
  readonly id: string;
  readonly ranges: readonly CellRange[];
  readonly at: CellCoord;
}

export interface DataValidationRule {
  readonly kind: 'any' | 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom';
  readonly operator?: RuleOperator;
  /** The limit, the formula, or for a list its entries (`A; B`) or the range they are in (`=A1:A5`). */
  readonly formula1?: string;
  readonly formula2?: string;
  /** Shows the entries of a list below the cell. */
  readonly dropdown?: boolean;
  readonly allowBlank: boolean;
  readonly showInput: boolean;
  readonly inputTitle: string;
  readonly inputMessage: string;
  readonly showError: boolean;
  readonly errorStyle: 'stop' | 'warning' | 'information';
  readonly errorTitle: string;
  readonly errorMessage: string;
}
export type DataValidation = RulePlace & DataValidationRule;

/** What to tell the user about an entry that breaks a rule. Empty texts mean the standard ones. */
export interface ValidationAlert {
  readonly style: DataValidationRule['errorStyle'];
  readonly title: string;
  readonly message: string;
}

export interface ValidationListItem {
  readonly label: string;
  /** What to type to get this entry. */
  readonly input: string;
}

/** Formatting a conditional format adds; colors are `#RRGGBB`. */
export interface RuleStyle {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly fgColor?: string;
  readonly bgColor?: string;
}

export interface RulePoint {
  readonly type: 'min' | 'max' | 'number' | 'percent' | 'percentile' | 'formula';
  readonly value?: string;
  /** For a colour scale. */
  readonly color?: string;
  /** For an icon set: whether the icon starts at the value itself. */
  readonly orEqual?: boolean;
}

export type RuleIcons =
  | '3Arrows'
  | '3TrafficLights1'
  | '3Flags'
  | '3Symbols'
  | '4Arrows'
  | '4Rating'
  | '4TrafficLights'
  | '5Arrows'
  | '5Quarters'
  | '5Rating';

type RuleCondition =
  | {
      readonly kind: 'cellValue';
      readonly operator: RuleOperator;
      readonly formula1: string;
      readonly formula2?: string;
    }
  | { readonly kind: 'formula'; readonly formula1: string }
  | {
      readonly kind: 'text';
      readonly operator: 'contains' | 'notContains' | 'beginsWith' | 'endsWith';
      readonly text: string;
    }
  | { readonly kind: 'blanks' | 'noBlanks' | 'errors' | 'noErrors' | 'duplicates' | 'unique' }
  | {
      readonly kind: 'top';
      readonly rank: number;
      readonly percent: boolean;
      readonly bottom: boolean;
    }
  | {
      readonly kind: 'average';
      readonly below: boolean;
      readonly orEqual: boolean;
      /** Distance from the average in standard deviations; 0 for the average itself. */
      readonly stdDev: number;
    }
  | { readonly kind: 'timePeriod'; readonly period: string };

export type ConditionalFormatRule = { readonly stopIfTrue: boolean } & (
  | (RuleCondition & { readonly style: RuleStyle })
  | { readonly kind: 'colorScale'; readonly points: readonly RulePoint[] }
  | {
      readonly kind: 'dataBar';
      readonly color: string;
      readonly showValue: boolean;
      readonly points: readonly RulePoint[];
    }
  | {
      readonly kind: 'iconSet';
      readonly icons: RuleIcons;
      readonly reverse: boolean;
      readonly showValue: boolean;
      readonly points: readonly RulePoint[];
    }
);
export type ConditionalFormat = RulePlace & ConditionalFormatRule;

export interface HyperlinkTarget {
  /** Web address, mail address or file; empty for a place in this workbook. */
  readonly target: string;
  /** Place in the workbook, such as `Sheet2!A1`. */
  readonly location?: string;
  readonly tooltip?: string;
  readonly display?: string;
}
export type CellHyperlink = HyperlinkTarget & CellCoord;

export interface DefinedName {
  readonly name: string;
  /** The only sheet the name is known on, or `null` for the whole workbook. */
  readonly sheet: number | null;
  readonly formula: string;
  readonly comment: string;
  readonly hidden: boolean;
}

/** Encodes a record as `[path, text, …]` for the engine; `null` has no fields, which removes it. */
export function encodeFields(record: object | null): string[] {
  const out: string[] = [];
  const walk = (value: unknown, path: string): void => {
    if (value === undefined || value === null) return;
    if (typeof value !== 'object') {
      out.push(path, String(value));
      return;
    }
    for (const [key, part] of Object.entries(value)) walk(part, path ? `${path}.${key}` : key);
  };
  walk(record, '');
  return out;
}
