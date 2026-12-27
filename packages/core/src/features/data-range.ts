/** The table a data command works on, found the way Excel finds it. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { DataColumn, SheetBackend } from '../backend.js';
import { cellInRange, colIndexToLetters, formatRangeAddress } from '../clipboard.js';
import type { DialogForm } from './dialog.js';
import type { FeatureHost, Localized } from './feature.js';

/** Runs the change of a dialog. A refused change is thrown, so that the dialog stays open and explains it. */
export function editFromDialog<T>(host: FeatureHost, change: (backend: SheetBackend) => T): T | undefined {
  let refused: unknown;
  const result = host.edit((b) => {
    try {
      return change(b);
    } catch (error) {
      refused = error;
      return undefined;
    }
  });
  if (refused) throw refused;
  return result;
}

const NO_DATA: Localized = {
  vi: 'Chọn một ô trong bảng dữ liệu, sau đó chạy lại lệnh.',
  en: 'Select a cell in the data, then run the command again.',
  zh: '请在数据区域内选择一个单元格，然后重新执行该命令。',
};

const sameRange = (a: CellRange, b: CellRange): boolean =>
  a.startRow === b.startRow && a.startCol === b.startCol && a.endRow === b.endRow && a.endCol === b.endCol;

export interface DataTable {
  readonly range: CellRange;
  /** The rows of `range` with the columns beside it, when these hold data too. */
  readonly wider?: CellRange;
}

/**
 * One cell stands for the filter range or the block of data around it. A larger selection is taken as
 * it is, without the unused end of whole rows and columns.
 */
export function selectedTable(host: FeatureHost): DataTable {
  const { backend, sheet, selection } = host;
  const { row, col } = host.activeCell;
  const around = (r: number, c: number): CellRange => backend.getCurrentRegion!(sheet, r, c);
  const single =
    (selection.startRow === selection.endRow && selection.startCol === selection.endCol) ||
    backend.listMergedRegions(sheet).some((merge) => sameRange(merge, selection));
  if (single) {
    const filter = backend.getAutoFilterRange(sheet);
    return { range: filter && cellInRange(row, col, filter) ? filter : around(row, col) };
  }
  const last = backend.getLastUsedCell(sheet);
  const range = {
    ...selection,
    endRow: Math.max(selection.startRow, Math.min(selection.endRow, last.row)),
    endCol: Math.max(selection.startCol, Math.min(selection.endCol, last.col)),
  };
  const block = around(range.startRow, range.startCol);
  const wider = {
    ...range,
    startCol: Math.min(range.startCol, block.startCol),
    endCol: Math.max(range.endCol, block.endCol),
  };
  return sameRange(range, wider) ? { range } : { range, wider };
}

/** The table for a command that needs at least two rows. Tells the user when there is none. */
export function requireTable(host: FeatureHost): DataTable | null {
  const table = selectedTable(host);
  if (table.range.endRow > table.range.startRow) return table;
  host.notify(host.say(NO_DATA));
  return null;
}

/** Where to put the filter buttons: a selected row of titles covers the data below it. */
export function filterRange(host: FeatureHost): CellRange {
  const { range } = selectedTable(host);
  if (range.endRow > range.startRow) return range;
  return { ...range, endRow: host.backend.getCurrentRegion!(host.sheet, range.startRow, range.startCol).endRow };
}

export interface TableColumn extends DataColumn {
  readonly col: number;
}

export interface TableFields {
  /** Without the header row. */
  readonly rows: CellRange;
  readonly columns: readonly TableColumn[];
}

/** Text a user recognises a column by. */
const columnName = (host: FeatureHost, col: number, title: string): string =>
  title ||
  host.say({
    vi: `Cột ${colIndexToLetters(col)}`,
    en: `Column ${colIndexToLetters(col)}`,
    zh: `列 ${colIndexToLetters(col)}`,
  });

export function isHeaderRow(host: FeatureHost, range: CellRange, guess: boolean): boolean {
  const filter = host.backend.getAutoFilterRange(host.sheet);
  return guess || (filter !== null && sameRange(filter, range));
}

/** Asks which cells to work on and whether they start with titles. `changed` runs on every answer. */
export function tableFields(form: DialogForm, host: FeatureHost, table: DataTable, changed: () => void): () => TableFields {
  const { wider } = table;
  const scope =
    wider &&
    form.choice(
      host.say({
        vi: 'Có dữ liệu bên cạnh vùng đang chọn',
        en: 'There is data next to the selection',
        zh: '所选区域旁边存在相邻数据',
      }),
      [
        ['wider', `${host.say({ vi: 'Mở rộng vùng chọn', en: 'Expand the selection', zh: '扩展选定区域' })} (${formatRangeAddress(wider)})`],
        ['range', `${host.say({ vi: 'Giữ vùng đang chọn', en: 'Continue with the selection', zh: '以当前选定区域继续' })} (${formatRangeAddress(table.range)})`],
      ],
      'wider',
    );
  const header = form.check(host.say({ vi: 'Dữ liệu có dòng tiêu đề', en: 'My data has headers', zh: '数据包含标题行' }));

  let current!: TableFields;
  const read = (guess: boolean): void => {
    const range = scope?.value === 'wider' ? wider! : table.range;
    const { hasHeader, columns } = host.backend.describeData!(host.sheet, range);
    if (guess) header.checked = isHeaderRow(host, range, hasHeader);
    current = {
      rows: header.checked ? { ...range, startRow: range.startRow + 1 } : range,
      columns: columns.map((column, i) => ({
        ...column,
        col: range.startCol + i,
        title: columnName(host, range.startCol + i, header.checked ? column.title : ''),
      })),
    };
  };
  read(true);
  scope?.onChange(() => {
    read(true);
    changed();
  });
  header.addEventListener('change', () => {
    read(false);
    changed();
  });
  return () => current;
}
