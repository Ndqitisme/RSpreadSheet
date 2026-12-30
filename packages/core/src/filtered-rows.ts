/** Edits on a filtered sheet touch only the rows still shown, as Excel does. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { SheetBackend } from './backend.js';
import { normalizeRange } from './clipboard.js';

function isFiltering(backend: SheetBackend, sheet: number): boolean {
  if (backend.listFilterViews?.(sheet).some((view) => view.active)) return true;
  const area = backend.getAutoFilterRange(sheet);
  if (!area) return false;
  for (let col = area.startCol; col <= area.endCol; col++) {
    if (backend.isColumnFiltered(sheet, col)) return true;
  }
  return false;
}

/** `ranges` cut into the runs of rows a filter leaves visible; unchanged when nothing is filtered. */
export function withoutFilteredRows(
  backend: SheetBackend,
  sheet: number,
  ranges: readonly CellRange[],
): readonly CellRange[] {
  if (!isFiltering(backend, sheet)) return ranges;
  const lastRow = backend.getLastUsedCell(sheet).row;
  return ranges.flatMap((raw) => {
    const range = normalizeRange(raw);
    const runs: CellRange[] = [];
    let start = range.startRow;
    for (let row = range.startRow; row <= Math.min(range.endRow, lastRow); row++) {
      if (!backend.isRowHidden(sheet, row)) continue;
      if (start < row) runs.push({ ...range, startRow: start, endRow: row - 1 });
      start = row + 1;
    }
    if (start <= range.endRow) runs.push({ ...range, startRow: start });
    return runs;
  });
}

/** Deletes the rows of `range` still shown. */
export function deleteVisibleRows(backend: SheetBackend, sheet: number, range: CellRange): void {
  const runs = withoutFilteredRows(backend, sheet, [range]);
  if (runs.length > 1 && backend.deleteRowRanges) {
    backend.deleteRowRanges(sheet, runs);
    return;
  }
  backend.batch(() => {
    for (const run of [...runs].reverse()) {
      backend.deleteRows(sheet, run.startRow, run.endRow - run.startRow + 1, Date.now());
    }
  });
}
