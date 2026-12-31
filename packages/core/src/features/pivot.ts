/**
 * Pivot table on a new sheet, written as a `GROUPBY` or `PIVOTBY` formula: it follows the data without
 * being refreshed, and the formula holds all its settings. Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { ColumnKind, FormulaResult, SheetBackend } from '../backend.js';
import { cellInRange, formatRangeAddress } from '../clipboard.js';
import { requireTable } from './data-range.js';
import { DialogForm } from './dialog.js';
import { editOrThrow, type FeatureHost, type Localized } from './feature.js';
import {
  BLANK_KEY,
  LAST_ROW,
  MAX_TEXT,
  PIVOT_FUNCTIONS,
  PIVOT_GROUPS,
  PIVOT_SHARES,
  SHAREABLE,
  isTooLong,
  listKeys,
  localize,
  readPivot,
  valueCaption,
  writePivot,
  type PivotField,
  type PivotFilter,
  type PivotGroup,
  type PivotKey,
  type PivotShare,
  type PivotSource,
  type PivotSpec,
  type PivotValue,
} from './pivot-formula.js';

const NONE = '';
/** Rows of data the preview is made from, so that it follows every click. */
const SAMPLE_ROWS = 2000;
const PREVIEW_ROWS = 14;
const PREVIEW_COLS = 8;
const PREVIEW_DELAY_MS = 150;
/** Values of a filter: read from the data, and shown at a time. */
const MAX_KEYS = 10_000;
const KEYS_SHOWN = 200;
/** Formatted beyond the result, for the groups that new data brings. */
const SPARE_ROWS = 20;
const SPARE_COLS = 2;
const MAX_TOP = 10_000;

interface Column {
  readonly title: string;
  readonly kind: ColumnKind;
  readonly format: string;
}

/** The data of a pivot table and what the dialog offers for it. */
interface PivotData {
  readonly source: PivotSource;
  readonly sheet: number;
  readonly columns: readonly Column[];
  /** Whether nothing else stands below the data. */
  readonly canGrow: boolean;
}

interface Existing {
  readonly area: CellRange;
  readonly spec: PivotSpec;
}

export function openPivot(host: FeatureHost): void {
  const existing = findPivot(host, host.activeCell.row, host.activeCell.col);
  if (existing) {
    openDialog(host, describe(host, existing.spec.source, existing), existing);
    return;
  }
  const source = chosenSource(host);
  if (!source) return;
  const data = describe(host, source);
  if (data.columns.some((c) => !c.title)) {
    host.notify(
      host.say({
        vi: 'Nhập tiêu đề cho mọi cột của bảng, sau đó chạy lại lệnh.',
        en: 'Give every column of the data a title, then run the command again.',
        zh: '请为数据表的每一列输入标题，然后重新执行该命令。',
      }),
    );
    return;
  }
  openDialog(host, data);
}

export function openPivotEdit(host: FeatureHost): void {
  const { row, col } = host.activeCell;
  const inFormula = host.backend.getFormulaArea!(host.sheet, row, col);
  const existing = findPivot(host, row, col) ?? (inFormula ? null : findPivot(host, 0, 0));
  if (existing) {
    openDialog(host, describe(host, existing.spec.source, existing), existing);
    return;
  }
  host.notify(
    host.say({
      vi: 'Ô này không thuộc bảng tổng hợp tạo bằng lệnh Bảng tổng hợp, hoặc công thức của bảng đã được sửa bằng tay.',
      en: 'This cell is not in a pivot table made with the Pivot Table command, or its formula was changed by hand.',
      zh: '此单元格不属于用“数据透视表”命令创建的透视表，或其公式已被手动修改。',
    }),
  );
}

function findPivot(host: FeatureHost, row: number, col: number): Existing | null {
  const { backend, sheet } = host;
  const area = backend.getFormulaArea!(sheet, row, col);
  if (!area) return null;
  const { formula } = backend.getCellSnapshot(sheet, area.startRow, area.startCol);
  if (!formula || !/(?:GROUP|PIVOT)BY\(/.test(formula)) return null;
  const spec = readPivot(formula, host.locale, {
    sheets: backend.listSheets().map((s) => s.name),
    tables: backend.listTables!(),
    dataAt(source, titles, startCol, endCol) {
      const block = backend.getCurrentRegion!(source, titles, startCol);
      return {
        startRow: titles,
        endRow: Math.max(block.endRow, titles + 1),
        startCol: Math.min(block.startCol, startCol),
        endCol: Math.max(block.endCol, endCol),
      };
    },
  });
  return spec && { area, spec };
}

/** The table around the active cell, or the data found the way Excel finds it. */
function chosenSource(host: FeatureHost): PivotSource | null {
  const { backend, sheet } = host;
  const name = backend.listSheets()[sheet]!.name;
  const { row, col } = host.activeCell;
  const table = backend.listTables!().find((t) => t.sheet === sheet && cellInRange(row, col, t.range));
  if (table && table.range.endRow > table.range.startRow) {
    return { sheet: name, range: table.range, grows: false, table };
  }
  const data = requireTable(host);
  return data && { sheet: name, range: data.wider ?? data.range, grows: true };
}

function describe(host: FeatureHost, source: PivotSource, existing?: Existing): PivotData {
  const { backend } = host;
  const sheet = backend.listSheets().findIndex((s) => s.name === source.sheet);
  const { range, table } = source;
  const columns = backend.describeData!(sheet, range).columns.map((column, i): Column => {
    let format = '';
    for (let row = range.startRow + 1; row <= Math.min(range.endRow, range.startRow + 20) && !format; row += 1) {
      const cell = backend.getCellSnapshot(sheet, row, range.startCol + i);
      if (cell.valueKind !== 'empty') format = cell.style.numberFormatCode ?? 'General';
    }
    return { title: table?.columns[i] ?? column.title, kind: column.kind, format };
  });
  const inTheWay =
    existing !== undefined &&
    sheet === host.sheet &&
    existing.area.startCol <= range.endCol &&
    existing.area.endCol >= range.startCol;
  const canGrow =
    !table &&
    !inTheWay &&
    range.endRow < LAST_ROW &&
    backend.countNonEmptyInRange!(sheet, { ...range, startRow: range.endRow + 1, endRow: LAST_ROW }).nonEmptyCount === 0;
  return { source: { ...source, grows: source.grows && canGrow }, sheet, columns, canGrow };
}

/** Number format of the groups of a field; blank when they are texts or plain numbers. */
function fieldFormat({ columns }: PivotData, { col, group }: PivotField, locale: string): string {
  const { format } = columns[col]!;
  if (group === 'month') return locale === 'zh-CN' ? 'yyyy/mm' : 'mm/yyyy';
  if (group === 'none') return format;
  if (group !== 'day') return NONE;
  if (/[dy]/i.test(format) && !/[hs]/i.test(format)) return format;
  return locale === 'zh-CN' ? 'yyyy/m/d' : locale === 'vi-VN' ? 'dd/mm/yyyy' : 'm/d/yyyy';
}

const valueFormat = ({ columns }: PivotData, { col, fn, share }: PivotValue): string =>
  share !== 'none' ? '0.00%' : ['COUNTA', 'COUNT', 'DISTINCT'].includes(fn) ? NONE : columns[col]!.format;

const titleRows = ({ cols, values }: PivotSpec): number =>
  cols.length === 0 ? 1 : 1 + cols.length + Number(values.length > 1);

/** What each row and column of the result shows, counted from its first cell. */
function resultFormat(data: PivotData, spec: PivotSpec, locale: string, row: number, col: number): string {
  const { rows, cols, values } = spec;
  if (row < titleRows(spec)) {
    const field = col >= rows.length ? cols[row - 1] : undefined;
    return field ? fieldFormat(data, field, locale) : NONE;
  }
  return col < rows.length
    ? fieldFormat(data, rows[col]!, locale)
    : valueFormat(data, values[(col - rows.length) % values.length]!);
}

/** Under the titles, as in Excel's own style for a pivot table. */
const TITLE_FILL = '#D9E1F2';

// --- Writing the result -------------------------------------------------------------------------------

/** Formats the result at `at`. A part that is formatted alike is one call. */
function formatResult(b: SheetBackend, sheet: number, area: CellRange, data: PivotData, spec: PivotSpec, locale: string): void {
  const titles = titleRows(spec);
  const labels = spec.rows.length;
  const grows = spec.source.grows || spec.source.table !== undefined;
  const width = area.endCol - area.startCol + 1 + (grows && spec.cols.length > 0 ? SPARE_COLS * spec.values.length : 0);
  const height = area.endRow - area.startRow + 1 + (grows ? SPARE_ROWS : 0);
  const style = (row: number, col: number, rows: number, cols: number, patch: Parameters<typeof b.setRangeStyle>[2]): void =>
    b.setRangeStyle(
      sheet,
      {
        startRow: area.startRow + row,
        startCol: area.startCol + col,
        endRow: area.startRow + row + rows - 1,
        endCol: area.startCol + col + cols - 1,
      },
      patch,
    );
  const format = (row: number, col: number, rows: number, cols: number): void => {
    const numberFormatCode = resultFormat(data, spec, locale, row, col);
    if (numberFormatCode && numberFormatCode !== 'General') style(row, col, rows, cols, { numberFormatCode });
  };
  for (let row = 1; row <= spec.cols.length; row += 1) format(row, labels, 1, width - labels);
  for (let col = 0; col < labels; col += 1) format(titles, col, height - titles, 1);
  const alike = new Set(spec.values.map((value) => valueFormat(data, value))).size === 1;
  if (alike) format(titles, labels, height - titles, width - labels);
  else for (let col = labels; col < width; col += 1) format(titles, col, height - titles, 1);
  style(0, 0, titles, area.endCol - area.startCol + 1, { bold: true, bgColor: TITLE_FILL });
  const top = Number(spec.cols.length > 0);
  style(top, labels, titles - top, area.endCol - area.startCol + 1 - labels, { hAlign: 'right' });
  for (let col = area.startCol; col <= Math.min(area.endCol, area.startCol + 100); col += 1) b.autoFitColumn(sheet, col);
}

function create(host: FeatureHost, formula: string, data: PivotData, spec: PivotSpec): void {
  const done = editOrThrow(host, (b) => {
    const target = b.addSheet(nextName(host));
    b.setCellInput(target, 0, 0, `=${formula}`);
    formatResult(b, target, b.getFormulaArea!(target, 0, 0)!, data, spec, host.locale);
    b.setActiveSheetIndex(target);
    return true;
  });
  if (done) host.select({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
}

/** Changes the formula where it stands. Returns what is in its way, if anything. */
function replace(host: FeatureHost, formula: string, data: PivotData, spec: PivotSpec, existing: Existing): string | void {
  const { backend, sheet } = host;
  const { area } = existing;
  const { startRow, startCol } = area;
  const filled = (range: CellRange): number => backend.countNonEmptyInRange!(sheet, range).nonEmptyCount;
  const last = backend.getLastUsedCell(sheet);
  const alone = filled({ startRow: 0, startCol: 0, endRow: last.row, endCol: last.col }) === filled(area);
  if (!alone) {
    const result = backend.evaluate!(sheet, formula, LAST_ROW);
    const next = {
      startRow,
      startCol,
      endRow: startRow + Math.max(result.length, 1) - 1,
      endCol: startCol + Math.max(result[0]?.length ?? 1, 1) - 1,
    };
    const common = { startRow, startCol, endRow: Math.min(next.endRow, area.endRow), endCol: Math.min(next.endCol, area.endCol) };
    if (filled(next) > filled(common)) {
      const place = formatRangeAddress(next);
      return host.say({
        vi: `Kết quả cần vùng ${place}, nơi đang có dữ liệu khác. Dời dữ liệu đó sang chỗ khác, sau đó thử lại.`,
        en: `The result needs the cells ${place}, where there is other data. Move that data, then try again.`,
        zh: `结果需要占用 ${place}，但该区域已有其他数据。请移动这些数据，然后重试。`,
      });
    }
  }
  editOrThrow(host, (b) => {
    const styled = alone
      ? { ...area, endRow: area.endRow + SPARE_ROWS, endCol: area.endCol + SPARE_COLS * existing.spec.values.length }
      : area;
    b.setRangeStyle(sheet, styled, { numberFormatCode: 'General', bold: false, bgColor: null, hAlign: 'general' });
    b.setCellInput(sheet, startRow, startCol, `=${formula}`);
    formatResult(b, sheet, b.getFormulaArea!(sheet, startRow, startCol)!, data, spec, host.locale);
  });
  host.select({ startRow, startCol, endRow: startRow, endCol: startCol });
}

function nextName(host: FeatureHost): string {
  const base = host.say({ vi: 'Tổng hợp', en: 'Pivot', zh: '透视表' });
  const taken = new Set(host.backend.listSheets().map((s) => s.name.toLowerCase()));
  for (let n = 1; ; n += 1) {
    const name = `${base} ${n}`;
    if (!taken.has(name.toLowerCase())) return name;
  }
}

// --- The dialog ---------------------------------------------------------------------------------------

const UNGROUPED: PivotGroup = 'none';
const wrapOf = (control: HTMLElement): HTMLElement => control.parentElement!;

function setOptions(select: HTMLSelectElement, options: readonly (readonly [string, string])[]): void {
  const { value } = select;
  select.replaceChildren(
    ...options.map(([id, text]) => {
      const option = document.createElement('option');
      option.value = id;
      option.textContent = text;
      return option;
    }),
  );
  select.value = options.some(([id]) => id === value) ? value : options[0]![0];
}

const allow = (select: HTMLSelectElement, ids: readonly string[], allowed: boolean): void => {
  for (const option of Array.from(select.options)) if (ids.includes(option.value)) option.disabled = !allowed;
};

interface FieldPicker {
  readonly line: HTMLElement;
  read(): PivotField | null;
}

function openDialog(host: FeatureHost, data: PivotData, existing?: Existing): void {
  const { say, backend } = host;
  const { columns, source } = data;
  const before = existing?.spec;
  const t = (vi: string, en: string, zh: string): string => say({ vi, en, zh });
  const fields = columns.flatMap((c, i): [string, string][] => (c.title ? [[String(i), c.title]] : []));
  const none: [string, string] = [NONE, t('(Không chọn)', '(None)', '（无）')];
  const removeLabel = t('Xóa', 'Remove', '删除');

  let read!: () => PivotSpec | string;
  let changed = (): void => {};
  let timer: ReturnType<typeof setTimeout> | undefined;

  /** Asks for a column, and for the length of time to group by when it holds dates. */
  const pickField = (form: DialogForm, label: string, chosen: PivotField | null, required: boolean, onChange: () => void): FieldPicker => {
    let column!: HTMLSelectElement;
    let group!: HTMLSelectElement;
    const line = form.row((row) => {
      column = row.select(label, required ? fields : [none, ...fields], chosen ? String(chosen.col) : NONE);
      group = row.select(
        t('Nhóm theo', 'Group by', '分组依据'),
        Object.entries(PIVOT_GROUPS).map(([id, name]) => [id, say(name)] as const),
        chosen?.group ?? UNGROUPED,
      );
    });
    const sync = (): void => {
      wrapOf(group).hidden = columns[Number(column.value)]?.kind !== 'date' && group.value === UNGROUPED;
    };
    if (chosen) sync();
    else wrapOf(group).hidden = true;
    column.addEventListener('change', () => {
      group.value = column.value !== NONE && columns[Number(column.value)]!.kind === 'date' ? 'month' : UNGROUPED;
      sync();
      onChange();
    });
    group.addEventListener('change', onChange);
    return {
      line,
      read: () => (column.value === NONE ? null : { col: Number(column.value), group: group.value as PivotGroup }),
    };
  };

  /** Fields inside one another: the next one shows once the one before it is chosen. */
  const pickLevels = (form: DialogForm, labels: readonly string[], chosen: readonly PivotField[], required: boolean): (() => PivotField[]) => {
    const pickers: FieldPicker[] = [];
    const sync = (): void => {
      for (const [i, { line }] of pickers.entries()) line.hidden = i > 0 && !pickers.slice(0, i).every((p) => p.read());
    };
    for (const [i, label] of labels.entries()) {
      pickers.push(
        pickField(form, label, chosen[i] ?? null, required && i === 0, () => {
          sync();
          changed();
        }),
      );
    }
    sync();
    return () => {
      const levels = pickers.map((p) => p.read());
      const end = levels.indexOf(null);
      return (end < 0 ? levels : levels.slice(0, end)) as PivotField[];
    };
  };

  const removeButton = (form: DialogForm, run: () => void): HTMLButtonElement => {
    const button = form.button('×', run);
    button.classList.add('rs-row-remove');
    button.title = removeLabel;
    button.setAttribute('aria-label', removeLabel);
    return button;
  };

  const defaultFunction = (col: number): string => (columns[col]!.kind === 'number' ? 'SUM' : 'COUNTA');

  const pickValues = (form: DialogForm, chosen: readonly PivotValue[]): { read(): PivotValue[]; allowShares(pivoted: boolean): void } => {
    const list = form.group().form;
    const lines: { read(): PivotValue; allow(pivoted: boolean): void; readonly remove: HTMLButtonElement }[] = [];
    let pivoted = false;
    const sync = (): void => {
      for (const line of lines) {
        line.remove.disabled = lines.length === 1;
        line.allow(pivoted);
      }
    };
    const add = (value: PivotValue): void => {
      const line = list.row((row) => {
        const column = row.select(t('Giá trị', 'Values', '值'), fields, String(value.col));
        const fn = row.select(
          t('Cách tính', 'Summarize by', '汇总方式'),
          Object.entries(PIVOT_FUNCTIONS).map(([id, name]) => [id, say(name)] as const),
          value.fn,
        );
        const share = row.select(
          t('Hiện dưới dạng', 'Show as', '显示方式'),
          Object.entries(PIVOT_SHARES).map(([id, name]) => [id, say(name)] as const),
          value.share,
        );
        const syncShare = (): void => {
          share.disabled = !SHAREABLE.includes(fn.value);
          if (share.disabled) share.value = 'none';
        };
        syncShare();
        column.addEventListener('change', () => {
          if (fn.value === 'SUM' || fn.value === 'COUNTA') fn.value = defaultFunction(Number(column.value));
          changed();
        });
        fn.addEventListener('change', () => {
          syncShare();
          changed();
        });
        share.addEventListener('change', changed);
        const entry = {
          read: () => ({ col: Number(column.value), fn: fn.value, share: share.value as PivotShare }),
          allow: (withColumns: boolean) => {
            if (!withColumns && (share.value === 'row' || share.value === 'col')) share.value = 'grand';
            allow(share, ['row', 'col'], withColumns);
          },
          remove: removeButton(row, () => {
            lines.splice(lines.indexOf(entry), 1);
            line.remove();
            sync();
            changed();
          }),
        };
        lines.push(entry);
      });
      sync();
    };
    chosen.forEach(add);
    form.button(t('Thêm giá trị', 'Add value', '添加值'), () => {
      const used = new Set(lines.map((line) => line.read().col));
      const next = columns.findIndex((c, i) => c.title && c.kind === 'number' && !used.has(i));
      const last = lines.at(-1)!.read();
      add(next < 0 ? { col: last.col, fn: 'COUNTA', share: 'none' } : { col: next, fn: 'SUM', share: 'none' });
      changed();
    });
    return {
      read: () => lines.map((line) => line.read()),
      allowShares(value) {
        if (value === pivoted) return;
        pivoted = value;
        sync();
      },
    };
  };

  const keyText = (field: PivotField, key: PivotKey): string =>
    typeof key === 'number'
      ? backend.formatValues!(fieldFormat(data, field, host.locale) || 'General', [key])[0]!
      : typeof key === 'string'
        ? key
        : String(key).toUpperCase();

  const pickFilters = (form: DialogForm, chosen: readonly PivotFilter[]): (() => (PivotFilter | null)[]) => {
    const list = form.group().form;
    const filters: { read(): PivotFilter | null }[] = [];
    const add = (initial?: PivotFilter): void => {
      const part = list.group();
      const entry = pickKeys(part.form, initial, () => {
        filters.splice(filters.indexOf(entry), 1);
        part.element.remove();
        changed();
      });
      filters.push(entry);
    };
    chosen.forEach(add);
    form.button(t('Thêm bộ lọc', 'Add filter', '添加筛选'), () => add());
    return () => filters.map((filter) => filter.read());
  };

  /** One filter: its field and the values to keep. */
  const pickKeys = (form: DialogForm, initial: PivotFilter | undefined, remove: () => void): { read(): PivotFilter | null } => {
    let keys: PivotKey[] = [];
    let kept = new Set<PivotKey>();
    // While nobody changes the ticks, the filter goes on treating new values as it did.
    let keep = initial?.keep ?? false;
    let more = false;

    const picker = pickField(form, t('Lọc theo', 'Filter by', '筛选字段'), initial?.field ?? null, false, () => {
      load();
      changed();
    });
    removeButton(new DialogForm(picker.line), remove);
    const choices = form.group();
    const search = choices.form.text(t('Tìm giá trị', 'Search values', '搜索值'));
    const all = choices.form.check(t('Chọn tất cả', 'Select all', '全选'));
    const list = document.createElement('div');
    list.className = 'rs-dialog-section rs-check-list';
    choices.element.append(list);
    const state = choices.form.note('');

    const matching = (): PivotKey[] => {
      const wanted = search.value.trim().toLocaleLowerCase(host.locale);
      const field = picker.read();
      return field && wanted ? keys.filter((key) => keyText(field, key).toLocaleLowerCase(host.locale).includes(wanted)) : keys;
    };
    const showState = (): void => {
      const found = matching();
      const ticked = found.filter((key) => kept.has(key)).length;
      all.checked = ticked > 0 && ticked === found.length;
      all.indeterminate = ticked > 0 && ticked < found.length;
      const hidden = found.length - KEYS_SHOWN;
      state.textContent = [
        t(`Giữ ${kept.size} trong ${keys.length} giá trị.`, `Keeping ${kept.size} of ${keys.length} values.`, `保留 ${keys.length} 个值中的 ${kept.size} 个。`),
        keep
          ? t('Giá trị mới trong dữ liệu không được tính.', 'New values in the data are left out.', '数据中的新值不计入。')
          : t('Giá trị mới trong dữ liệu được tính.', 'New values in the data are included.', '数据中的新值会计入。'),
        ...(hidden > 0
          ? [t(`Còn ${hidden} giá trị chưa hiện, nhập vào ô tìm để thấy.`, `${hidden} more values are not shown; search to see them.`, `还有 ${hidden} 个值未显示，请搜索查看。`)]
          : []),
        ...(more
          ? [t(`Cột có nhiều hơn ${MAX_KEYS} giá trị, phần còn lại không liệt kê được.`, `The column has more than ${MAX_KEYS} values; the rest cannot be listed.`, `该列的值超过 ${MAX_KEYS} 个，其余的无法列出。`)]
          : []),
      ].join(' ');
    };
    const tick = (values: readonly PivotKey[], on: boolean): void => {
      for (const key of values) {
        if (on) kept.add(key);
        else kept.delete(key);
      }
      // The shorter list goes into the formula.
      keep = kept.size <= keys.length - kept.size;
    };
    const show = (): void => {
      const field = picker.read();
      list.replaceChildren();
      const checks = new DialogForm(list);
      for (const key of field ? matching().slice(0, KEYS_SHOWN) : []) {
        const check = checks.check(keyText(field!, key), kept.has(key));
        check.addEventListener('change', () => {
          tick([key], check.checked);
          showState();
          changed();
        });
      }
      showState();
    };
    const load = (first?: PivotFilter): void => {
      const field = picker.read();
      choices.element.hidden = !field;
      if (!field) return;
      const result = backend.evaluate!(data.sheet, localize(listKeys(source, field, host.locale), host.locale), MAX_KEYS + 1);
      keys = result.flatMap(([key]) => (key === null || key === undefined || typeof key === 'object' ? [] : [key]));
      more = keys.length > MAX_KEYS;
      keys.length = Math.min(keys.length, MAX_KEYS);
      kept = new Set(keys);
      keep = false;
      search.value = '';
      if (first) {
        const same = (key: PivotKey): PivotKey => {
          // A formula written in another language of the grid has its own name for blanks.
          if (Object.values(BLANK_KEY).includes(key as string)) return say(BLANK_KEY);
          return typeof key === 'string' ? key.toLowerCase() : key;
        };
        const listed = new Set(first.values.map(same));
        const known = new Set(keys.map(same));
        keys.push(...first.values.filter((key) => !known.has(same(key))));
        kept = new Set(keys.filter((key) => listed.has(same(key)) === first.keep));
        keep = first.keep;
      }
      show();
    };
    search.addEventListener('input', show);
    search.addEventListener('keydown', (event) => {
      // Enter in the search box is not the answer to the dialog.
      if (event.key === 'Enter') {
        event.preventDefault();
        event.stopPropagation();
      }
    });
    all.addEventListener('change', () => {
      tick(matching(), all.checked);
      show();
      changed();
    });
    load(initial);
    return {
      read() {
        const field = picker.read();
        // A filter that keeps everything there is does nothing.
        if (!field || (kept.size === keys.length && !keep)) return null;
        return { field, keep, values: keys.filter((key) => kept.has(key) === keep) };
      },
    };
  };

  const showPreview = (into: HTMLElement, note: HTMLElement): void => {
    const spec = read();
    into.replaceChildren();
    if (typeof spec === 'string') {
      note.textContent = spec;
      return;
    }
    const { table: _, ...cells } = spec.source;
    const { startRow, endRow } = cells.range;
    const sampled = endRow - startRow > SAMPLE_ROWS;
    const sample = { ...cells, grows: false, range: { ...cells.range, endRow: Math.min(endRow, startRow + SAMPLE_ROWS) } };
    const formula = localize(writePivot({ ...spec, source: sample }, host.locale), host.locale);
    const result = backend.evaluate!(data.sheet, formula, PREVIEW_ROWS + 1);
    // A formula that fails gives its error alone or below the titles.
    const failed = result.length <= 2 ? result.at(-1)?.[0] : null;
    if (failed && typeof failed === 'object') {
      note.textContent =
        failed.error === '#CALC!'
          ? t('Không có dòng nào thỏa bộ lọc.', 'No rows pass the filters.', '没有符合筛选条件的行。')
          : failed.error;
      return;
    }
    const width = result[0]?.length ?? 0;
    const text = (value: FormulaResult, row: number, col: number): string => {
      if (value === null) return '';
      if (typeof value === 'object') return value.error;
      if (typeof value !== 'number') return String(value);
      return backend.formatValues!(resultFormat(data, spec, host.locale, row, col) || 'General', [value])[0]!;
    };
    const table = document.createElement('table');
    for (const [r, cellsOfRow] of result.slice(0, PREVIEW_ROWS).entries()) {
      const line = document.createElement('tr');
      for (const [c, value] of cellsOfRow.slice(0, PREVIEW_COLS).entries()) {
        const cell = document.createElement('td');
        cell.textContent = text(value, r, c);
        cell.style.minWidth = '64px';
        const isTitle = r < titleRows(spec);
        if (c >= spec.rows.length && (isTitle ? r >= Number(spec.cols.length > 0) : typeof value === 'number')) {
          cell.style.textAlign = 'right';
        }
        if (isTitle) cell.style.fontWeight = '600';
        line.append(cell);
      }
      table.append(line);
    }
    into.append(table);
    const rows = (endRow - startRow).toLocaleString(host.locale);
    note.textContent = [
      sampled
        ? t(
            `Tính trên ${SAMPLE_ROWS.toLocaleString(host.locale)} dòng đầu trong ${rows} dòng.`,
            `Made from the first ${SAMPLE_ROWS.toLocaleString(host.locale)} of ${rows} rows.`,
            `根据前 ${SAMPLE_ROWS.toLocaleString(host.locale)} 行计算，共 ${rows} 行。`,
          )
        : t(`Tính trên ${rows} dòng dữ liệu.`, `Made from ${rows} rows of data.`, `根据 ${rows} 行数据计算。`),
      ...(result.length > PREVIEW_ROWS || width > PREVIEW_COLS
        ? [t('Chỉ hiện phần đầu của kết quả.', 'Only the beginning of the result is shown.', '仅显示结果的开头部分。')]
        : []),
    ].join(' ');
  };

  host.openDialog({
    title: existing
      ? t('Sửa bảng tổng hợp', 'Edit pivot table', '编辑数据透视表')
      : t('Bảng tổng hợp', 'Pivot table', '数据透视表'),
    okLabel: existing ? t('Áp dụng', 'Apply', '应用') : t('Tạo', 'Create', '创建'),
    widthPx: 920,
    onDispose: () => clearTimeout(timer),
    build(dialog) {
      const panes = document.createElement('div');
      panes.style.cssText = 'display:flex;flex-wrap:wrap;gap:16px;align-items:flex-start';
      const pane = (style: string): DialogForm => {
        const element = document.createElement('div');
        element.className = 'rs-dialog-section';
        element.style.cssText = style;
        panes.append(element);
        return new DialogForm(element);
      };
      const form = pane('flex:1 1 400px;min-width:0');
      const side = pane('flex:1 1 320px;min-width:0;position:sticky;top:0');
      dialog.body.append(panes);

      const address = `${source.sheet}!${formatRangeAddress(source.range)}`;
      let grows: HTMLInputElement | undefined;
      if (source.table) {
        const { name } = source.table;
        form.note(
          t(
            `Dữ liệu: bảng ${name} (${address}). Chỉ tính các dòng thuộc bảng này; dòng nhập bên dưới cần được đưa vào bảng trước.`,
            `Data: table ${name} (${address}). Only rows of this table count; rows typed below it must join the table first.`,
            `数据：表 ${name}（${address}）。仅计入该表中的行；在下方输入的行须先加入该表。`,
          ),
        );
      } else {
        form.note(`${t('Dữ liệu', 'Data', '数据')}: ${address}`);
        if (data.canGrow) {
          grows = form.check(
            t('Tính cả dòng thêm vào bên dưới', 'Include rows added below', '包含下方新增的行'),
            source.grows,
          );
        } else {
          form.note(
            t(
              'Có dữ liệu khác bên dưới, nên chỉ dòng chèn vào giữa vùng này được tính thêm.',
              'There is other data below, so only rows inserted inside this range are added.',
              '下方有其他数据，因此仅会计入在该区域内插入的行。',
            ),
          );
        }
      }

      const isText = columns.findIndex((c) => c.title && c.kind === 'text');
      const firstRow = Number(isText < 0 ? fields[0]![0] : isText);
      const rows = pickLevels(
        form,
        [t('Dòng', 'Rows', '行'), t('Dòng, cấp thứ hai', 'Rows, second level', '二级行字段'), t('Dòng, cấp thứ ba', 'Rows, third level', '三级行字段')],
        before?.rows ?? [{ col: firstRow, group: columns[firstRow]!.kind === 'date' ? 'month' : UNGROUPED }],
        true,
      );
      const cols = pickLevels(
        form,
        [t('Cột', 'Columns', '列'), t('Cột, cấp thứ hai', 'Columns, second level', '二级列字段')],
        before?.cols ?? [],
        false,
      );
      const lastNumber = columns.map((c) => c.kind).lastIndexOf('number');
      const lastCol = lastNumber < 0 ? columns.length - 1 : lastNumber;
      const values = pickValues(form, before?.values ?? [{ col: lastCol, fn: defaultFunction(lastCol), share: 'none' }]);

      let filters!: () => (PivotFilter | null)[];
      form.fold(t('Bộ lọc', 'Filters', '筛选'), Boolean(before?.filters.length), (part) => {
        filters = pickFilters(part, before?.filters ?? []);
      });

      let sortBy!: HTMLSelectElement;
      let sortOrder!: HTMLSelectElement;
      let colOrder!: HTMLSelectElement;
      let rowTotals!: HTMLSelectElement;
      let colTotals!: HTMLSelectElement;
      let topKind!: HTMLSelectElement;
      let topCount!: HTMLInputElement;
      let topBy!: HTMLSelectElement;
      const captions = (): [string, string][] =>
        values.read().map((value, i) => [String(i), valueCaption(value, say) + columns[value.col]!.title]);
      const orders: [string, string][] = [
        ['asc', t('Tăng dần', 'Ascending', '升序')],
        ['desc', t('Giảm dần', 'Descending', '降序')],
      ];
      const totals: [string, string][] = [
        ['0', t('Không có', 'None', '无')],
        ['1', t('Tổng cuối', 'Grand total', '总计')],
        ['2', t('Tổng cuối và tổng phụ', 'Grand total and subtotals', '总计和分类汇总')],
      ];
      const labels: [string, string] = ['-1', t('Nhãn dòng', 'Row labels', '行标签')];
      const sorted = before && (before.sortBy >= 0 || before.sortDescending || before.colsDescending || before.top);
      form.fold(t('Sắp xếp, tổng và giới hạn', 'Sort, totals and limit', '排序、总计和限制'), Boolean(sorted), (part) => {
        part.row((row) => {
          sortBy = row.select(t('Sắp xếp dòng theo', 'Sort rows by', '行排序依据'), [labels, ...captions()], String(before?.sortBy ?? -1));
          sortOrder = row.select(t('Thứ tự dòng', 'Row order', '行顺序'), orders, before?.sortDescending ? 'desc' : 'asc');
          colOrder = row.select(t('Thứ tự cột', 'Column order', '列顺序'), orders, before?.colsDescending ? 'desc' : 'asc');
        });
        part.row((row) => {
          rowTotals = row.select(t('Dòng tổng', 'Total rows', '汇总行'), totals, String(before?.rowTotals ?? 1));
          colTotals = row.select(t('Cột tổng', 'Total columns', '汇总列'), totals, String(before?.colTotals ?? 1));
        });
        part.row((row) => {
          const { top } = before ?? {};
          topKind = row.select(
            t('Nhóm của cấp dòng đầu tiên', 'Groups of the first row level', '第一级行的分组'),
            [
              [NONE, t('Hiện tất cả', 'Show all', '显示全部')],
              ['high', t('Chỉ nhóm cao nhất', 'Highest only', '仅最高')],
              ['low', t('Chỉ nhóm thấp nhất', 'Lowest only', '仅最低')],
            ],
            top ? (top.lowest ? 'low' : 'high') : NONE,
          );
          topCount = row.text(t('Số nhóm', 'Number of groups', '分组数量'), String(top?.count ?? 10), 5);
          topCount.inputMode = 'numeric';
          topBy = row.select(t('Xét theo', 'Ranked by', '排名依据'), captions(), String(top?.by ?? 0));
        });
      });
      sortBy.addEventListener('change', () => {
        sortOrder.value = sortBy.value === labels[0] ? 'asc' : 'desc';
      });

      let levels = [before?.rows.length ?? 1, before?.cols.length ?? 0];
      const sync = (): void => {
        const now = [rows().length, cols().length];
        for (const [i, select] of [rowTotals, colTotals].entries()) {
          // Subtotals come and go with the second level.
          if (now[i]! > 1 && levels[i]! < 2 && select.value === '1') select.value = '2';
          if (now[i]! < 2 && select.value === '2') select.value = '1';
          allow(select, ['2'], now[i]! > 1);
        }
        levels = now;
        const pivoted = now[1]! > 0;
        wrapOf(colTotals).hidden = wrapOf(colOrder).hidden = !pivoted;
        values.allowShares(pivoted);
        setOptions(sortBy, [labels, ...captions()]);
        setOptions(topBy, captions());
        wrapOf(topCount).hidden = wrapOf(topBy).hidden = topKind.value === NONE;
      };

      read = () => {
        const spec = {
          source: { ...source, grows: grows?.checked ?? false },
          rows: rows(),
          cols: cols(),
          values: values.read(),
          filters: filters().filter((f) => f !== null),
          sortBy: Number(sortBy.value),
          sortDescending: sortOrder.value === 'desc',
          colsDescending: cols().length > 0 && colOrder.value === 'desc',
          rowTotals: Number(rowTotals.value),
          colTotals: cols().length > 0 ? Number(colTotals.value) : 1,
          ...(topKind.value === NONE
            ? {}
            : { top: { count: Number(topCount.value.trim()), by: Number(topBy.value), lowest: topKind.value === 'low' } }),
        };
        const problem = whatIsWrong(spec);
        return problem ? say(problem) : spec;
      };

      side.note(t('Xem trước', 'Preview', '预览'));
      const preview = document.createElement('div');
      preview.className = 'rs-dialog-table';
      preview.style.maxHeight = '380px';
      side.body.append(preview);
      const note = side.note('');
      note.setAttribute('aria-live', 'polite');
      changed = () => {
        sync();
        clearTimeout(timer);
        timer = setTimeout(() => showPreview(preview, note), PREVIEW_DELAY_MS);
      };
      for (const control of [sortBy, sortOrder, colOrder, rowTotals, colTotals, topKind, topBy, ...(grows ? [grows] : [])]) {
        control.addEventListener('change', () => changed());
      }
      topCount.addEventListener('input', () => changed());
      sync();
      showPreview(preview, note);
    },
    submit() {
      const spec = read();
      if (typeof spec === 'string') return spec;
      const written = writePivot(spec, host.locale);
      if (isTooLong(written)) {
        return t(
          'Công thức dài hơn mức Excel cho phép. Bỏ bớt giá trị trong bộ lọc.',
          'The formula is longer than Excel allows. Choose fewer values in the filters.',
          '公式超出 Excel 允许的长度。请减少筛选中的值。',
        );
      }
      const formula = localize(written, host.locale);
      if (existing) return replace(host, formula, data, spec, existing);
      create(host, formula, data, spec);
    },
  });
}

function whatIsWrong({ rows, cols, values, filters, top }: PivotSpec): Localized | null {
  const repeats = (list: readonly object[]): boolean => new Set(list.map((item) => JSON.stringify(item))).size < list.length;
  if (repeats([...rows, ...cols])) {
    return {
      vi: 'Chọn mỗi cột dữ liệu một lần cho Dòng và Cột.',
      en: 'Use each data column once in Rows and Columns.',
      zh: '每个数据列在“行”和“列”中仅可选择一次。',
    };
  }
  if (repeats(values)) {
    return {
      vi: 'Có hai giá trị giống hệt nhau. Đổi cách tính hoặc xóa một giá trị.',
      en: 'Two values are the same. Change how one is summarized, or remove it.',
      zh: '有两个值完全相同。请更改其中一个的汇总方式或将其删除。',
    };
  }
  if (new Set(values.flatMap(({ share }) => (share === 'none' ? [] : [share]))).size > 1) {
    return {
      vi: 'Các giá trị hiện dưới dạng phần trăm phải dùng cùng một loại tổng.',
      en: 'Values shown as a percentage must all use the same total.',
      zh: '以百分比显示的值必须使用同一种汇总。',
    };
  }
  if (filters.some((f) => f.keep && f.values.length === 0)) {
    return { vi: 'Chọn ít nhất một giá trị trong bộ lọc.', en: 'Select at least one value in the filter.', zh: '请在筛选中至少选择一个值。' };
  }
  if (filters.some((f) => f.values.some((value) => typeof value === 'string' && value.length > MAX_TEXT))) {
    return {
      vi: `Không lọc được giá trị dài hơn ${MAX_TEXT} ký tự.`,
      en: `Values longer than ${MAX_TEXT} characters cannot be filtered.`,
      zh: `无法筛选超过 ${MAX_TEXT} 个字符的值。`,
    };
  }
  if (top && !(Number.isInteger(top.count) && top.count >= 1 && top.count <= MAX_TOP)) {
    return {
      vi: `Số nhóm phải là số nguyên từ 1 đến ${MAX_TOP}.`,
      en: `The number of groups must be a whole number from 1 to ${MAX_TOP}.`,
      zh: `分组数量必须是 1 到 ${MAX_TOP} 之间的整数。`,
    };
  }
  return null;
}
