/** Cell ranges as commands take them from the selection or from a field. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  colIndexToLetters,
  getNumberCulture,
  parseRangeAddress,
} from '../clipboard.js';
import type { FeatureHost } from './feature.js';

const LAST_ROW = EXCEL_MAX_ROWS - 1;
const LAST_COL = EXCEL_MAX_COLS - 1;

/** The selection, with whole columns and rows reaching the end of the sheet and not of the grid shown. */
export function selectedRanges(host: FeatureHost): readonly CellRange[] {
  const { rowCount, colCount } = host.backend.getSheetMetrics(host.sheet);
  return host.selections.map((r) => ({
    ...r,
    endRow: r.startRow === 0 && r.endRow === rowCount - 1 ? LAST_ROW : r.endRow,
    endCol: r.startCol === 0 && r.endCol === colCount - 1 ? LAST_COL : r.endCol,
  }));
}

/** `=$A$1:$B$5; $D:$D` */
export function formatRanges(ranges: readonly CellRange[], locale: string): string {
  const texts = ranges.map((r) => {
    const [c1, c2] = [colIndexToLetters(r.startCol), colIndexToLetters(r.endCol)];
    if (r.startRow === 0 && r.endRow === LAST_ROW) return `$${c1}:$${c2}`;
    if (r.startCol === 0 && r.endCol === LAST_COL) return `$${r.startRow + 1}:$${r.endRow + 1}`;
    const first = `$${c1}$${r.startRow + 1}`;
    const last = `$${c2}$${r.endRow + 1}`;
    return first === last ? first : `${first}:${last}`;
  });
  return `=${texts.join(`${getNumberCulture(locale).listSep} `)}`;
}

/** Reads what {@link formatRanges} writes, with or without `=` and `$`. `null` when part of it is not a range. */
export function parseRanges(text: string): readonly CellRange[] | null {
  const ranges = text
    .trim()
    .replace(/^=/, '')
    .split(/[;,]/)
    .map((part) => {
      const columns = /^\s*(\$?[A-Z]+):(\$?[A-Z]+)\s*$/i.exec(part);
      if (columns) return parseRangeAddress(`${columns[1]}1:${columns[2]}${EXCEL_MAX_ROWS}`);
      const rows = /^\s*(\$?\d+):(\$?\d+)\s*$/.exec(part);
      if (rows) return parseRangeAddress(`A${rows[1]}:${colIndexToLetters(LAST_COL)}${rows[2]}`);
      return parseRangeAddress(part);
    });
  return ranges.every((range) => range !== null) ? (ranges as CellRange[]) : null;
}
