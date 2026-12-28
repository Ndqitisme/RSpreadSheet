import type { WasmInitInput } from '@rspreadsheet/wasm';

export type SupportedLocale = 'vi-VN' | 'en-US' | 'zh-CN' | (string & {});

export interface CellErrorValue {
  readonly error: string;
}

export type CellValue = number | string | boolean | null | CellErrorValue;

export type CellInput = number | string | boolean | null;

export function isCellError(value: CellValue): value is CellErrorValue {
  return (
    typeof value === 'object' &&
    value !== null &&
    'error' in value &&
    typeof value.error === 'string'
  );
}

export type HorizontalAlign = 'general' | 'left' | 'center' | 'right';
export type VerticalAlign = 'top' | 'middle' | 'bottom';
export type BorderLineStyle = 'none' | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';
export type BorderArea =
  | 'all'
  | 'inner'
  | 'outer'
  | 'top'
  | 'right'
  | 'bottom'
  | 'left'
  | 'centerH'
  | 'centerV'
  | 'none';

export interface CellBorderEdgeInfo {
  readonly style: string;
  readonly color?: string;
}

export interface CellStyleInfo {
  readonly fontFamily?: string;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly wrap?: boolean;
  readonly checkbox?: boolean;
  readonly fgColor?: string;
  readonly bgColor?: string;
  readonly hAlign?: string;
  readonly vAlign?: string;
  readonly indent?: number;
  readonly numberFormat?: string;
  readonly numberFormatCode?: string;
  readonly borders?: {
    readonly top?: CellBorderEdgeInfo;
    readonly right?: CellBorderEdgeInfo;
    readonly bottom?: CellBorderEdgeInfo;
    readonly left?: CellBorderEdgeInfo;
  };
}

export interface CellSnapshot {
  readonly address: string;
  readonly row: number;
  readonly col: number;
  readonly value: CellValue;
  readonly formatted: string;
  readonly formula?: string;
  readonly style: CellStyleInfo;
}

export interface StylePatch {
  readonly fontFamily?: string;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly fgColor?: string;
  readonly bgColor?: string;
  readonly hAlign?: HorizontalAlign;
  readonly vAlign?: VerticalAlign;
  readonly wrapText?: boolean;
  readonly indent?: number;
  readonly numberFormat?: string;
  readonly checkbox?: boolean;
}

export interface CreateOptions {
  readonly locale?: SupportedLocale;
  readonly sheetName?: string;
  readonly wasm?: WasmInitInput;
}

export interface LoadXlsxOptions {
  readonly locale?: SupportedLocale;
  readonly recalculate?: boolean;
  readonly wasm?: WasmInitInput;
}

export interface FromRowsOptions {
  readonly startCell?: string;
}

export interface ToObjectsOptions {
  readonly range?: string;
  readonly headerRow?: number;
  readonly skipBlankRows?: boolean;
}

export interface SaveWarnings {
  readonly controlCount: number;
  readonly controlSheets: readonly string[];
  readonly oleObjectCount: number;
  readonly oleObjectSheets: readonly string[];
  readonly unshiftedFormulaCount: number;
  readonly unshiftedFormulaSheets: readonly string[];
  readonly staleExternalFormulaCount: number;
  readonly hasWarnings: boolean;
}

export interface Rect {
  readonly topRow: number;
  readonly leftCol: number;
  readonly bottomRow: number;
  readonly rightCol: number;
}

export interface CellAddress {
  readonly sheet?: string;
  readonly row: number;
  readonly col: number;
}

export interface RangeAddress {
  readonly sheet?: string;
  readonly rect: Rect;
}
