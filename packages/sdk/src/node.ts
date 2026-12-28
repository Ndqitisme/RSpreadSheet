import { Spreadsheet } from './spreadsheet.js';
import type { LoadXlsxOptions } from './types.js';

export * from './index.js';

export function openSpreadsheetFile(
  filePath: string,
  options?: LoadXlsxOptions,
): Promise<Spreadsheet> {
  return Spreadsheet.openFile(filePath, options);
}

export function saveSpreadsheetFile(sheet: Spreadsheet, filePath: string): Promise<void> {
  return sheet.saveFile(filePath);
}
