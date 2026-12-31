/**
 * The formula of a pivot table. It is the only place its settings are kept: `writePivot` makes it from
 * the settings and `readPivot` gets them back. Formulas here are written as in English; `localize` and
 * `canonical` turn them into the language of the grid and back. Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { TableInfo } from '../backend.js';
import { colIndexToLetters, lettersToColIndex, type SupportedLocaleId } from '../clipboard.js';
import type { Localized } from './feature.js';
import { quoteSheet } from './links.js';

export type PivotGroup = 'none' | 'day' | 'month' | 'quarter' | 'year';
export type PivotShare = 'none' | 'grand' | 'row' | 'col';
export type PivotKey = string | number | boolean;
type Language = 'vi' | 'en' | 'zh';

/** `col` counts from the first column of the source. */
export interface PivotField {
  readonly col: number;
  readonly group: PivotGroup;
}

export interface PivotValue {
  readonly col: number;
  readonly fn: string;
  /** Shown as a part of a total. */
  readonly share: PivotShare;
}

export interface PivotFilter {
  readonly field: PivotField;
  /** Whether `values` are the ones to keep or the ones to leave out. */
  readonly keep: boolean;
  readonly values: readonly PivotKey[];
}

export interface PivotSource {
  readonly sheet: string;
  /** With the row of titles. */
  readonly range: CellRange;
  /** Also takes the rows added below `range`. */
  readonly grows: boolean;
  readonly table?: Pick<TableInfo, 'name' | 'columns'>;
}

export interface PivotSpec {
  readonly source: PivotSource;
  /** One to three. */
  readonly rows: readonly PivotField[];
  /** Up to two. */
  readonly cols: readonly PivotField[];
  readonly values: readonly PivotValue[];
  readonly filters: readonly PivotFilter[];
  /** Position in `values`, or -1 for the labels. */
  readonly sortBy: number;
  readonly sortDescending: boolean;
  readonly colsDescending: boolean;
  /** 0 none, 1 grand total, 2 with subtotals. */
  readonly rowTotals: number;
  readonly colTotals: number;
  /** Only the groups of the first row field with the highest or lowest value. */
  readonly top?: { readonly count: number; readonly by: number; readonly lowest: boolean };
}

export const LAST_ROW = 1_048_575;
/** The longest formula Excel takes. */
const MAX_FORMULA = 8192;
/** The longest text Excel takes between quotes in a formula. */
export const MAX_TEXT = 255;

export const PIVOT_FUNCTIONS: Readonly<Record<string, Localized>> = {
  SUM: { vi: 'Tổng', en: 'Sum', zh: '求和' },
  COUNTA: { vi: 'Đếm', en: 'Count', zh: '计数' },
  COUNT: { vi: 'Đếm số', en: 'Count numbers', zh: '数值计数' },
  AVERAGE: { vi: 'Trung bình', en: 'Average', zh: '平均值' },
  MAX: { vi: 'Lớn nhất', en: 'Max', zh: '最大值' },
  MIN: { vi: 'Nhỏ nhất', en: 'Min', zh: '最小值' },
  PRODUCT: { vi: 'Tích', en: 'Product', zh: '乘积' },
  MEDIAN: { vi: 'Trung vị', en: 'Median', zh: '中位数' },
  DISTINCT: { vi: 'Đếm giá trị khác nhau', en: 'Distinct count', zh: '非重复计数' },
};
/** Functions whose result can be shown as a part of a total. */
export const SHAREABLE: readonly string[] = ['SUM', 'COUNTA', 'COUNT'];

export const PIVOT_SHARES: Readonly<Record<PivotShare, Localized>> = {
  none: { vi: 'Giá trị', en: 'Value', zh: '数值' },
  grand: { vi: '% tổng cuối', en: '% of grand total', zh: '总计的百分比' },
  row: { vi: '% tổng dòng', en: '% of row total', zh: '行汇总的百分比' },
  col: { vi: '% tổng cột', en: '% of column total', zh: '列汇总的百分比' },
};

export const PIVOT_GROUPS: Readonly<Record<PivotGroup, Localized>> = {
  none: { vi: 'Từng giá trị', en: 'Each value', zh: '每个值' },
  day: { vi: 'Ngày', en: 'Day', zh: '日' },
  month: { vi: 'Tháng', en: 'Month', zh: '月' },
  quarter: { vi: 'Quý', en: 'Quarter', zh: '季度' },
  year: { vi: 'Năm', en: 'Year', zh: '年' },
};

export const BLANK_KEY: Localized = { vi: '(trống)', en: '(blank)', zh: '（空白）' };

const DISTINCT = 'LAMBDA(x,SUM(--(UNIQUE(x)<>"")))';
const RELATIVE: readonly PivotShare[] = ['col', 'row', 'grand'];

const languageOf = (locale: SupportedLocaleId): Language =>
  locale === 'vi-VN' ? 'vi' : locale === 'zh-CN' ? 'zh' : 'en';
const inLanguage = (text: Localized, language: Language): string => text[language] ?? text.en;

const quote = (text: string): string => `"${text.replaceAll('"', '""')}"`;
const call = (name: string, ...args: readonly (string | number)[]): string => {
  let count = args.length;
  while (args[count - 1] === '') count -= 1;
  return `${name}(${args.slice(0, count).join(',')})`;
};
const stack = (parts: readonly string[]): string => (parts.length === 1 ? parts[0]! : call('HSTACK', ...parts));

// --- The language of the grid ---------------------------------------------------------------------

const tokensWith = (decimal: string): RegExp =>
  new RegExp(
    [
      '"(?:[^"]|"")*"',
      "'(?:[^']|'')*'",
      "\\[(?:[^[\\]']|'.|\\[(?:[^[\\]']|'.)*\\])*\\]",
      '[\\p{L}_][\\p{L}\\p{N}_.]*',
      `\\d+(?:[${decimal}]\\d+)?(?:E[+-]?\\d+)?`,
      '\\s+',
      '.',
    ].join('|'),
    'gsu',
  );
const TOKEN = tokensWith('.');
const VIETNAMESE_TOKEN = tokensWith(',');

const isNumber = (token: string): boolean => /^\d/.test(token);

/** `formula` as the user of the grid types it. */
export function localize(formula: string, locale: SupportedLocaleId): string {
  if (locale !== 'vi-VN') return formula;
  let braces = 0;
  return formula.replace(TOKEN, (token) => {
    if (token === '{') braces += 1;
    if (token === '}') braces -= 1;
    if (token === ',') return braces > 0 ? '\\' : ';';
    if (isNumber(token)) return token.replace('.', ',');
    return token.startsWith('[') ? token.replaceAll('],[', '];[') : token;
  });
}

/** A formula shown by the grid, in the form in which `writePivot` writes it. */
export function canonical(formula: string, locale: SupportedLocaleId): string {
  const vietnamese = locale === 'vi-VN';
  const tokens = formula.replace(/^=/, '').match(vietnamese ? VIETNAMESE_TOKEN : TOKEN) ?? [];
  return tokens
    .map((token, i) => {
      if (tokens[i + 1] === '!') {
        return quoteSheet(token.startsWith("'") ? token.slice(1, -1).replaceAll("''", "'") : token);
      }
      if (/^\s/.test(token)) return '';
      if (vietnamese && (token === ';' || token === '\\')) return ',';
      if (vietnamese && isNumber(token)) return token.replace(',', '.');
      if (token.startsWith('[')) return token.replace(/\]\s*[;,]\s*\[/g, '],[');
      return token;
    })
    .join('');
}

// --- Writing ----------------------------------------------------------------------------------------

const tableColumn = (name: string): string => `[${name.replace(/['[\]#@]/g, "'$&")}]`;

interface References {
  title(col: number): string;
  data(col: number): string;
  /** Names for `LET` that the references need, each followed by its value. */
  readonly names: readonly string[];
}

function references({ sheet: name, range, grows, table }: PivotSource): References {
  if (table) {
    return {
      title: (col) => `${table.name}[[#Headers],${tableColumn(table.columns[col]!)}]`,
      data: (col) => `${table.name}${tableColumn(table.columns[col]!)}`,
      names: [],
    };
  }
  const sheet = quoteSheet(name);
  const letters = (col: number): string => `$${colIndexToLetters(range.startCol + col)}`;
  const title = (col: number): string => `${sheet}!${letters(col)}$${range.startRow + 1}`;
  if (!grows) {
    const [first, last] = [range.startRow + 2, range.endRow + 1];
    return { title, data: (col) => `${sheet}!${letters(col)}$${first}:${letters(col)}$${last}`, names: [] };
  }
  // Whole columns go on to the last row of the sheet however many rows are inserted. They can end on
  // different rows, so all of them count for the length.
  const all = `${sheet}!${letters(0)}:${letters(range.endCol - range.startCol)}`;
  return {
    title,
    data: (col) => `DROP(TAKE(${sheet}!${letters(col)}:${letters(col)},n),t)`,
    // `ROW` alone gives an array, which `DROP` in Excel would apply item by item.
    names: ['n', `ROWS(TRIMRANGE(${all},2,0))`, 't', `MIN(ROW(${title(0)}))`],
  };
}

/** What the rows of a field are grouped by. A value that is no date stays as it is. */
function keyOf(data: string, group: PivotGroup, language: Language): string {
  const parts: Record<PivotGroup, string> = {
    none: '',
    day: `INT(${data})`,
    month: `DATE(YEAR(${data}),MONTH(${data}),1)`,
    // Sorts by time as text, too.
    quarter: `YEAR(${data})&"-Q"&ROUNDUP(MONTH(${data})/3,0)`,
    year: `YEAR(${data})`,
  };
  const key = group === 'none' ? data : call('IFERROR', parts[group], data);
  return call('IF', `${data}=""`, quote(inLanguage(BLANK_KEY, language)), key);
}

const aggregation = ({ fn, share }: PivotValue): string => {
  if (fn === 'DISTINCT') return DISTINCT;
  if (share === 'none') return fn;
  return fn === 'SUM' ? 'PERCENTOF' : `LAMBDA(x,y,${fn}(x)/${fn}(y))`;
};

/** Name of a value before the title of its column, such as `Sum: `. */
export function valueCaption({ fn, share }: PivotValue, say: (text: Localized) => string): string {
  const name = say(PIVOT_FUNCTIONS[fn]!);
  return share === 'none' ? `${name}: ` : `${name} (${say(PIVOT_SHARES[share])}): `;
}

/** Name of a grouping after the title of its column, such as ` (month)`. */
export const groupCaption = (group: PivotGroup, say: (text: Localized) => string): string =>
  group === 'none' ? '' : ` (${say(PIVOT_GROUPS[group]).toLowerCase()})`;

const literal = (value: PivotKey): string =>
  typeof value === 'string' ? quote(value) : String(value).toUpperCase();

function mask(refs: References, filter: PivotFilter, language: Language): string {
  const key = keyOf(refs.data(filter.field.col), filter.field.group, language);
  return call(filter.keep ? 'ISNUMBER' : 'ISERROR', call('XMATCH', key, `{${filter.values.map(literal).join(',')}}`));
}

export function writePivot(spec: PivotSpec, locale: SupportedLocaleId): string {
  return write(spec, languageOf(locale));
}

function write(spec: PivotSpec, language: Language): string {
  const { rows, cols, values, top } = spec;
  const say = (text: Localized): string => inLanguage(text, language);
  const refs = references(spec.source);
  const names = [...refs.names];

  const key = ({ col, group }: PivotField): string => keyOf(refs.data(col), group, language);
  const title = ({ col, group }: PivotField): string => {
    const suffix = groupCaption(group, say);
    return refs.title(col) + (suffix && `&${quote(suffix)}`);
  };
  const caption = (value: PivotValue): string => `${quote(valueCaption(value, say))}&${refs.title(value.col)}`;

  const rowKeys = rows.map(key);
  let filter = spec.filters.map((f) => mask(refs, f, language)).join('*');
  if (top) {
    names.push('k', rowKeys[0]!);
    rowKeys[0] = 'k';
    if (filter) {
      names.push('f', filter);
      filter = 'f';
    }
    const by = values[top.by]!;
    const ranking = call('GROUPBY', 'k', refs.data(by.col), aggregation(by), 0, 0, top.lowest ? 2 : -2, filter);
    const best = `ISNUMBER(XMATCH(k,TAKE(${ranking},${top.count},1)))`;
    filter = filter ? `${filter}*${best}` : best;
  }

  const sortKey = spec.sortBy < 0 ? 0 : rows.length + spec.sortBy + 1;
  const descending = (count: number): string =>
    count === 1 ? '-1' : `{${Array.from({ length: count }, (_, i) => -i - 1).join(',')}}`;
  const rowSort = sortKey ? String(spec.sortDescending ? -sortKey : sortKey) : spec.sortDescending ? descending(rows.length) : '';
  const data = stack(values.map((value) => refs.data(value.col)));
  const functions = values.map(aggregation);
  const titles = rows.map(title);

  let body: string;
  if (cols.length === 0) {
    const same = functions.every((fn) => fn === functions[0]);
    const grouped = call('GROUPBY', stack(rowKeys), data, same ? functions[0]! : stack(functions), 0, spec.rowTotals, rowSort, filter);
    // Several functions bring a row with their names, which the titles replace.
    body = call('VSTACK', stack([...titles, ...values.map(caption)]), same ? grouped : call('DROP', grouped, 1));
  } else {
    const several = values.length > 1;
    const relative = values.find((value) => value.share !== 'none');
    names.push(
      'p',
      call(
        'PIVOTBY',
        stack(rowKeys),
        stack(cols.map(key)),
        data,
        several ? call('VSTACK', stack(functions), stack(values.map(caption))) : functions[0]!,
        0,
        spec.rowTotals,
        rowSort,
        spec.colTotals,
        spec.colsDescending ? descending(cols.length) : '',
        filter,
        relative ? RELATIVE.indexOf(relative.share) : '',
      ),
    );
    // Above the result: what is shown and by which columns. Beside the last row of its own titles: the
    // names of the row fields.
    const height = cols.length + Number(several);
    const above = [
      several ? '""' : caption(values[0]!),
      ...rows.slice(1).map(() => '""'),
      cols.map(title).join('&" / "&'),
    ];
    body = call(
      'VSTACK',
      `EXPAND(${stack(above)},1,COLUMNS(p),"")`,
      ...(height > 1 ? [`TAKE(p,${height - 1})`] : []),
      `HSTACK(${titles.join(',')},DROP(CHOOSEROWS(p,${height}),,${rows.length}))`,
      `DROP(p,${height})`,
    );
  }
  return names.length > 0 ? call('LET', ...names, body) : body;
}

/** Whether Excel would refuse the formula for its length, counting the prefixes it gets in a file. */
export function isTooLong(formula: string): boolean {
  const code = formula.replace(/"(?:[^"]|"")*"/g, '""');
  const prefixed = code.match(/\b(?:[A-Z]{3,}(?=\()|SUM|COUNTA?|AVERAGE|MAX|MIN|PRODUCT|MEDIAN|PERCENTOF|[ntkfpxy]\b)/g) ?? [];
  return formula.length + prefixed.length * 7 > MAX_FORMULA;
}

/** Formula that lists the groups of a field once each, in order. */
export const listKeys = (source: PivotSource, { col, group }: PivotField, locale: SupportedLocaleId): string =>
  call('SORT', call('UNIQUE', keyOf(references({ ...source, grows: false }).data(col), group, languageOf(locale))));

// --- Reading ----------------------------------------------------------------------------------------

/** What `readPivot` has to know about the workbook. */
export interface PivotWorkbook {
  readonly sheets: readonly string[];
  readonly tables: readonly TableInfo[];
  /** The block of data that has a row of titles at `row`, at least as wide as asked for. */
  dataAt(sheet: number, row: number, startCol: number, endCol: number): CellRange;
}

/** Name and arguments when all of `text` is one call. */
function readCall(text: string): { readonly name: string; readonly args: readonly string[] } | null {
  const start = /^([A-Z]+)\(/.exec(text);
  if (!start) return null;
  const args = [''];
  let depth = 0;
  let end = start[0].length;
  for (const token of text.slice(end).match(TOKEN) ?? []) {
    end += token.length;
    if (depth === 0 && token === ')') return end === text.length ? { name: start[1]!, args } : null;
    if (token === '(' || token === '{') depth += 1;
    if (token === ')' || token === '}') depth -= 1;
    if (depth === 0 && token === ',') args.push('');
    else args[args.length - 1] += token;
  }
  return null;
}

const argumentsOf = (text: string | undefined, name: string): readonly string[] | null => {
  const read = readCall(text ?? '');
  return read?.name === name ? read.args : null;
};
const unstack = (text: string): readonly string[] => argumentsOf(text, 'HSTACK') ?? [text];

const CELLS = /^('(?:[^']|'')*')!\$([A-Z]+)(?:\$(\d+))?(?::\$([A-Z]+)(?:\$(\d+))?)?$/;

interface Reference {
  readonly sheet: string;
  readonly table?: string;
  readonly column: number | string;
  readonly startRow: number;
  readonly endRow: number;
}

function readReference(text: string): Reference | null {
  const cells = CELLS.exec(argumentsOf(argumentsOf(text, 'DROP')?.[0], 'TAKE')?.[0] ?? text);
  if (cells) {
    return {
      sheet: cells[1]!.slice(1, -1).replaceAll("''", "'"),
      column: lettersToColIndex(cells[2]!)!,
      startRow: Number(cells[3] ?? 0) - 1,
      endRow: Number(cells[5] ?? 0) - 1,
    };
  }
  const table = /^([^[\]!]+)\[(.*)\]$/s.exec(text);
  return table && { sheet: '', table: table[1]!, column: table[2]!.replace(/'(.)/gs, '$1'), startRow: 0, endRow: 0 };
}

function readLiteral(token: string): PivotKey {
  if (token.startsWith('"')) return token.slice(1, -1).replaceAll('""', '"');
  return token === 'TRUE' || (token !== 'FALSE' && Number(token));
}

/**
 * The settings of a formula written by `writePivot`, or by the command before it could change one.
 * `null` for any other formula. Reading is lenient, because the formula written again from the result
 * has to be the same.
 */
export function readPivot(shown: string, locale: SupportedLocaleId, workbook: PivotWorkbook): PivotSpec | null {
  const formula = canonical(shown, locale);
  const spec = readParts(formula, workbook);
  if (!spec) return null;
  const same = (['vi', 'en', 'zh'] as const).some(
    (language) => write(spec, language) === formula || writeFirstVersion(spec, language) === formula,
  );
  return same ? spec : null;
}

function readParts(formula: string, workbook: PivotWorkbook): PivotSpec | null {
  const named = new Map<string, string>();
  const parts = argumentsOf(formula, 'LET') ?? [formula];
  for (let i = 0; i + 1 < parts.length; i += 2) named.set(parts[i]!, parts[i + 1]!);
  const value = (text: string): string => named.get(text) ?? text;

  const body = parts.at(-1)!;
  const below = argumentsOf(body, 'VSTACK')?.at(-1) ?? body;
  const table = readCall(named.get('p') ?? argumentsOf(below, 'DROP')?.[0] ?? below);
  if (table?.name !== 'GROUPBY' && table?.name !== 'PIVOTBY') return null;
  const pivoted = table.name === 'PIVOTBY';
  const arg = (inGroup: number, inPivot: number): string => table.args[pivoted ? inPivot : inGroup] ?? '';
  // The first version of the command took the titles along with the data.
  const withTitles = arg(3, 4) === '3';

  const used: Reference[] = [];
  const reference = (text: string): Reference => {
    const found = readReference(text);
    if (!found) throw new SyntaxError(text);
    used.push(found);
    return found;
  };
  const field = (text: string): { readonly at: Reference; readonly group: PivotGroup } => {
    const [test = '', , key = ''] = argumentsOf(value(text), 'IF') ?? [];
    const at = reference(test.replace(/=""$/, ''));
    const [made = ''] = argumentsOf(key, 'IFERROR') ?? [];
    const group: PivotGroup = made.startsWith('INT(')
      ? 'day'
      : made.startsWith('DATE(')
        ? 'month'
        : made.includes('&"-Q"&')
          ? 'quarter'
          : made
            ? 'year'
            : 'none';
    return { at, group };
  };

  try {
    const rows = unstack(arg(0, 0)).map(field);
    const cols = pivoted ? unstack(table.args[1]!).map(field) : [];
    const data = unstack(arg(1, 2)).map(reference);
    const relative = pivoted ? RELATIVE[Number(table.args[10] || 0)]! : 'grand';
    const functions = unstack(argumentsOf(arg(2, 3), 'VSTACK')?.[0] ?? arg(2, 3)).map((text) => {
      if (text === DISTINCT) return { fn: 'DISTINCT', share: 'none' as const };
      if (text === 'PERCENTOF') return { fn: 'SUM', share: relative };
      const share = /^LAMBDA\(x,y,([A-Z]+)\(/.exec(text);
      return share ? { fn: share[1]!, share: relative } : { fn: text, share: 'none' as const };
    });

    let top: PivotSpec['top'];
    const filters: { at: Reference; group: PivotGroup; keep: boolean; values: PivotKey[] }[] = [];
    const masks = (text: string): void => {
      for (const { name, args } of splitProduct(text)) {
        const [key = '', list = ''] = argumentsOf(args[0], 'XMATCH') ?? [];
        const best = argumentsOf(list, 'TAKE');
        if (best) {
          const [, by = '', fn = '', , , order] = argumentsOf(best[0], 'GROUPBY') ?? [];
          const at = readReference(by);
          top = {
            count: Number(best[1]),
            by: data.findIndex((d, i) => d.column === at?.column && aggregation({ col: 0, ...functions[i % functions.length]! }) === fn),
            lowest: order === '2',
          };
        } else {
          const values = list.slice(1, -1).match(/"(?:[^"]|"")*"|[^",]+/g) ?? [];
          filters.push({ ...field(key), keep: name === 'ISNUMBER', values: values.map(readLiteral) });
        }
      }
    };
    masks(arg(6, 9).replace(/^f(?=\*|$)/, value('f')));

    const place = locate(used, named, withTitles, workbook);
    if (!place) return null;
    const at = (r: Reference): number => place.column(r.column);
    const asField = ({ at: r, group }: { at: Reference; group: PivotGroup }): PivotField => ({ col: at(r), group });
    const sort = arg(5, 6);
    const sortKey = Number(sort) || 0;
    const byValue = Math.abs(sortKey) > rows.length;
    const spec: PivotSpec = {
      source: place.source,
      rows: rows.map(asField),
      cols: cols.map(asField),
      values: data.map((r, i) => ({ col: at(r), ...functions[functions.length === 1 ? 0 : i]! })),
      filters: filters.map((f) => ({ field: asField(f), keep: f.keep, values: f.values })),
      sortBy: byValue ? Math.abs(sortKey) - rows.length - 1 : -1,
      sortDescending: /^\{?-/.test(sort),
      colsDescending: pivoted && /^\{?-/.test(table.args[8] ?? ''),
      rowTotals: Number(arg(4, 5)),
      colTotals: pivoted ? Number(table.args[7] || 1) : 1,
      ...(top ? { top } : {}),
    };
    const known = [...spec.rows, ...spec.cols, ...spec.values, ...spec.filters.map((f) => f.field)].every((f) => f.col >= 0);
    return known && spec.values.every((v) => v.fn in PIVOT_FUNCTIONS) && spec.top?.by !== -1 ? spec : null;
  } catch (error) {
    if (error instanceof SyntaxError) return null;
    throw error;
  }
}

/** The calls multiplied in `text`. */
function splitProduct(text: string): NonNullable<ReturnType<typeof readCall>>[] {
  const parts = [''];
  let depth = 0;
  for (const token of text.match(TOKEN) ?? []) {
    if (token === '(' || token === '{') depth += 1;
    if (token === ')' || token === '}') depth -= 1;
    if (depth === 0 && token === '*') parts.push('');
    else parts[parts.length - 1] += token;
  }
  return parts.map(readCall).filter((part) => part !== null);
}

function locate(
  used: readonly Reference[],
  named: ReadonlyMap<string, string>,
  withTitles: boolean,
  { sheets, tables, dataAt }: PivotWorkbook,
): { readonly source: PivotSource; column(name: number | string): number } | null {
  const [first] = used;
  if (!first) return null;
  if (first.table) {
    const table = tables.find((t) => t.name === first.table);
    if (!table) return null;
    const { name, columns, range } = table;
    return {
      source: { sheet: sheets[table.sheet]!, range, grows: false, table: { name, columns } },
      column: (title) => columns.indexOf(String(title)),
    };
  }
  const sheet = sheets.indexOf(first.sheet);
  if (sheet < 0 || used.some((r) => r.sheet !== first.sheet || typeof r.column !== 'number')) return null;
  const all = CELLS.exec(argumentsOf(argumentsOf(named.get('n'), 'ROWS')?.[0], 'TRIMRANGE')?.[0] ?? '');
  const columns = used.map((r) => Number(r.column));
  const titles = all
    ? Number(CELLS.exec(argumentsOf(argumentsOf(named.get('t'), 'MIN')?.[0], 'ROW')?.[0] ?? '')?.[3] ?? 0) - 1
    : first.startRow - Number(!withTitles);
  if (titles < 0) return null;
  const found = dataAt(sheet, titles, Math.min(...columns), Math.max(...columns));
  const range = all
    ? { ...found, startCol: lettersToColIndex(all[2]!)!, endCol: lettersToColIndex(all[4]!)! }
    : { ...found, endRow: first.endRow };
  return {
    source: { sheet: first.sheet, range, grows: Boolean(all) },
    column: (col) => Number(col) - range.startCol,
  };
}

/** The formula of the first version of the command. */
function writeFirstVersion({ source, rows, cols, values, rowTotals }: PivotSpec, language: Language): string {
  const { range } = source;
  const reference = (col: number): string => {
    const letters = `$${colIndexToLetters(range.startCol + col)}$`;
    return `${quoteSheet(source.sheet)}!${letters}${range.startRow + 1}:${letters}${range.endRow + 1}`;
  };
  const key = ({ col }: PivotField): string => keyOf(reference(col), 'none', language);
  const rest = [reference(values[0]!.col), values[0]!.fn, 3, rowTotals];
  return cols.length === 0
    ? call('GROUPBY', stack(rows.map(key)), ...rest)
    : call('PIVOTBY', stack(rows.map(key)), key(cols[0]!), ...rest);
}
