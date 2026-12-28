/// <reference lib="esnext.disposable" preserve="true" />

export {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  colIndexToLetters,
  colLettersToIndex,
  formatA1,
  parseCellAddress,
  parseRangeAddress,
  quoteSheetName,
  unquoteSheetName,
} from './address.js';
export { Spreadsheet } from './spreadsheet.js';
export { isCellError } from './types.js';
export type {
  BorderArea,
  BorderLineStyle,
  CellAddress,
  CellBorderEdgeInfo,
  CellErrorValue,
  CellInput,
  CellSnapshot,
  CellStyleInfo,
  CellValue,
  CreateOptions,
  FromRowsOptions,
  HorizontalAlign,
  LoadXlsxOptions,
  RangeAddress,
  Rect,
  SaveWarnings,
  StylePatch,
  SupportedLocale,
  ToObjectsOptions,
  VerticalAlign,
} from './types.js';
