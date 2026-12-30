/** From a range of cells to the series of a chart and back. Licensed under MIT OR Apache-2.0. */

import type { SeriesForm } from './edit.js';
import type { ChartCell, ChartRef } from './spec.js';

/** From a first to a last row or column. */
type Span = readonly [from: number, to: number];

/** The rows and columns a chart is made of; they need not lie next to each other. */
export interface Block {
  /** As written in formulas, with its quotes and without the `!`. */
  readonly sheet: string;
  readonly rows: readonly Span[];
  readonly cols: readonly Span[];
}

export interface Split {
  /** The values of one series stand below each other. */
  readonly byColumn: boolean;
  /** The first row or column names the series. */
  readonly names: boolean;
  /** The first column or row holds the categories. */
  readonly cats: boolean;
}

/** Excel shows no more series than this in one chart. */
export const MOST_SERIES = 255;

const letters = (col: number): string => (col < 26 ? '' : letters(Math.floor(col / 26) - 1)) + String.fromCharCode(65 + (col % 26));
const column = (text: string): number => [...text.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;

const count = (spans: readonly Span[]): number => spans.reduce((sum, [from, to]) => sum + to - from + 1, 0);

/** Sorted, and joined where they touch. */
function merge(spans: readonly Span[]): Span[] {
  const out: [number, number][] = [];
  for (const [from, to] of [...spans].sort((a, b) => a[0] - b[0])) {
    const last = out[out.length - 1];
    if (last && from <= last[1] + 1) last[1] = Math.max(last[1], to);
    else out.push([from, to]);
  }
  return out;
}

const withoutFirst = ([[from, to] = [0, 0], ...rest]: readonly Span[]): Span[] => (from < to ? [[from + 1, to], ...rest] : rest);

function areaText([top, bottom]: Span, [left, right]: Span, mark: string): string {
  const cell = (row: number, col: number): string => `${mark}${letters(col)}${mark}${row + 1}`;
  return top === bottom && left === right ? cell(top, left) : `${cell(top, left)}:${cell(bottom, right)}`;
}

const areas = (rows: readonly Span[], cols: readonly Span[], mark: string): string[] =>
  rows.flatMap((row) => cols.map((col) => areaText(row, col, mark)));

function formula(sheet: string, rows: readonly Span[], cols: readonly Span[]): string {
  const parts = areas(rows, cols, '$').map((area) => `${sheet}!${area}`);
  return parts.length > 1 ? `(${parts.join(',')})` : parts[0]!;
}

/** `A1:C9,E1:E9`: how the block reads in the dialog. */
export const blockText = ({ rows, cols }: Block): string => areas(rows, cols, '').join(',');

export const blockFormula = ({ sheet, rows, cols }: Block): string => formula(sheet, rows, cols);

/** The values of a block as one table. `valuesOf` tells what formulas point at. */
export function blockTable({ sheet, rows, cols }: Block, valuesOf: (formulas: readonly string[]) => readonly ChartRef[]): ChartTable {
  const width = count(cols);
  const v = new Array<ChartCell>(count(rows) * width).fill(null);
  const parts = rows.flatMap((row) => cols.map((col) => [row, col] as const));
  const refs = valuesOf(parts.map(([row, col]) => formula(sheet, [row], [col])));
  let top = 0;
  let left = 0;
  parts.forEach(([row, col], i) => {
    const wide = count([col]);
    refs[i]?.v?.forEach((cell, at) => (v[(top + Math.floor(at / wide)) * width + left + (at % wide)] = cell));
    left += wide;
    if (left === width) [top, left] = [top + count([row]), 0];
  });
  return { v, rows: count(rows), cols: width };
}

interface ChartTable {
  readonly v: readonly ChartCell[];
  readonly rows: number;
  readonly cols: number;
}

const AREA = /^(?:((?:'(?:[^']|'')+'|[^'!,()]+))!)?\$?([a-z]{1,3})\$?(\d{1,7})(?::\$?([a-z]{1,3})\$?(\d{1,7}))?$/i;
const PARTS = /(?:'(?:[^']|'')*'|[^',;])+/g;

/** Reads `A1:C9,E1:E9`. The parts must have their rows or their columns in common. */
export function parseBlock(text: string, sheet: string): Block | null {
  const rows: Span[] = [];
  const cols: Span[] = [];
  let cells = 0;
  let own: string | undefined;
  for (const part of text.trim().replace(/^=?\(?|\)$/g, '').match(PARTS) ?? []) {
    const found = AREA.exec(part.trim());
    if (!found) return null;
    const [, on = sheet, left, top, right = left, bottom = top] = found;
    if (own !== undefined && own !== on) return null;
    own = on;
    const [r1, r2, c1, c2] = [Number(top) - 1, Number(bottom) - 1, column(left!), column(right!)];
    if (Math.min(r1, r2) < 0 || Math.max(r1, r2) >= 1 << 20 || Math.max(c1, c2) >= 1 << 14) return null;
    rows.push([Math.min(r1, r2), Math.max(r1, r2)]);
    cols.push([Math.min(c1, c2), Math.max(c1, c2)]);
    cells += (Math.abs(r2 - r1) + 1) * (Math.abs(c2 - c1) + 1);
  }
  const block = { sheet: own ?? sheet, rows: merge(rows), cols: merge(cols) };
  return cells > 0 && count(block.rows) * count(block.cols) === cells ? block : null;
}

export function splitBlock({ sheet, rows, cols }: Block, { byColumn, names, cats }: Split): SeriesForm[] {
  const [along, across] = byColumn ? [rows, cols] : [cols, rows];
  const named = names && count(along) > 1;
  const sorted = cats && count(across) > 1;
  const points = named ? withoutFirst(along) : along;
  const lines = sorted ? withoutFirst(across) : across;
  const at = (a: readonly Span[], b: readonly Span[]): string => (byColumn ? formula(sheet, a, b) : formula(sheet, b, a));
  const one = (n: number): Span[] => [[n, n]];
  const all = lines.flatMap(([from, to]) => Array.from({ length: Math.min(to - from + 1, MOST_SERIES) }, (_, i) => from + i)).slice(0, MOST_SERIES);
  return all.map((line, i) => ({
    name: named ? at(one(along[0]![0]), one(line)) : '',
    cats: sorted ? at(points, one(across[0]![0])) : '',
    vals: at(points, one(line)),
    line: i >= Math.ceil(all.length / 2),
    second: false,
  }));
}

const same = (a: readonly SeriesForm[], b: readonly SeriesForm[]): boolean => {
  const text = (s: SeriesForm): string => [s.name, s.cats, s.vals].join('|').replace(/[$' ]/g, '').toUpperCase();
  return a.length === b.length && a.every((s, i) => text(s) === text(b[i]!));
};

/** The one range the series were taken from; `null` when they come from here and there. */
export function joinSeries(series: readonly SeriesForm[]): { readonly block: Block; readonly split: Split } | null {
  const [first] = series;
  if (!first) return null;
  const parts = series.flatMap((s) => [s.name, s.cats, s.vals]).filter(Boolean).map((f) => parseBlock(f, ''));
  if (parts.length === 0 || parts.some((part) => !part || part.sheet !== parts[0]!.sheet)) return null;
  const block = {
    sheet: parts[0]!.sheet,
    rows: merge(parts.flatMap((part) => part!.rows)),
    cols: merge(parts.flatMap((part) => part!.cols)),
  };
  for (const byColumn of [true, false]) {
    const split = { byColumn, names: Boolean(first.name), cats: Boolean(first.cats) };
    if (same(splitBlock(block, split), series)) return { block, split };
  }
  return null;
}

/** Guesses, as Excel does, how the cells are meant. */
export function guessSplit({ v, rows, cols }: ChartTable, dates: { readonly column: boolean; readonly row: boolean }): Split {
  const at = (row: number, col: number): ChartCell => v[row * cols + col] ?? null;
  const line = (length: number, cell: (i: number) => ChartCell): ChartCell[] => Array.from({ length: Math.min(length, 200) }, (_, i) => cell(i));
  const blank = (cell: ChartCell): boolean => cell === null || cell === '';
  const year = (cell: ChartCell): boolean => typeof cell === 'number' && cell >= 1900 && cell <= 2100 && Number.isInteger(cell);
  // A line of words or of years, or of anything beside an empty corner, tells what the others are.
  const heads = (cells: readonly ChartCell[], others: number): boolean => {
    if (others < 2) return false;
    const rest = cells.slice(cells.length > 1 ? 1 : 0).filter((cell) => !blank(cell));
    if (rest.length === 0) return false;
    return (
      rest.every((cell) => typeof cell === 'string') ||
      (cells.length > 1 && blank(cells[0]!)) ||
      (rest.length > 1 && rest.every((cell, i) => year(cell) && (i === 0 || Number(cell) === Number(rest[i - 1]) + 1)))
    );
  };
  const top = heads(line(cols, (i) => at(0, i)), rows) || (rows > 1 && dates.row);
  const left = heads(line(rows, (i) => at(i, 0)), cols) || (cols > 1 && dates.column);
  const byColumn = rows - Number(top) >= cols - Number(left);
  return byColumn ? { byColumn, names: top, cats: left } : { byColumn, names: left, cats: top };
}
