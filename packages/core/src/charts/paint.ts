/** Draws a chart. Licensed under MIT OR Apache-2.0. */

import { wrapText } from '../text-wrap.js';
import type { Pen } from './pen.js';
import { along, axisScale, type Scale } from './scale.js';
import type { Axis, ChartCell, ChartSpec, Data, Look, Marker, Place, Plot, Series, TextLook, Title } from './spec.js';

/** Writes numbers in an Excel number format. */
export type NumberFormatter = (code: string, values: readonly number[]) => readonly string[];

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

const FONT_STACK = "'Inter', 'Be Vietnam Pro', 'Segoe UI', system-ui, 'Microsoft YaHei UI', 'PingFang SC', sans-serif";
const PAD = 8;
const LINE_WIDTH = 3;
const MARKERS = ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus', 'dash'];
const DASHES: Readonly<Record<string, readonly number[]>> = {
  dash: [4, 3], sysDash: [3, 1], sysDot: [1, 1], dot: [1, 3], dashDot: [4, 3, 1, 3], sysDashDot: [3, 1, 1, 1],
  lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

/** Not a point, but the line goes on past it. */
const SKIP = Infinity;

/** The value of a cell in a chart: text counts as 0, a missing value is `NaN` or `SKIP`. */
function plotted(cell: ChartCell | undefined, blank: number): number {
  if (cell === null || cell === undefined) return blank;
  if (typeof cell === 'object') return cell[0] === '#N/A' ? SKIP : 0;
  return typeof cell === 'string' ? 0 : Number(cell);
}

const brightness = (color: string): number => {
  const n = parseInt(color.slice(1), 16);
  return [n >> 16, (n >> 8) & 255, n & 255].reduce((sum, c, i) => sum + [0.2126, 0.7152, 0.0722][i]! * (c / 255) ** 2.2, 0.05);
};

/** `ink`, or white or near black where it cannot be read on `back`. */
export function inkOn(back: string | null | undefined, ink: string): string {
  if (![back, ink].every((c) => /^#[\da-f]{6}$/i.test(c ?? ''))) return ink;
  const under = brightness(back!);
  const contrast = (color: string): number => Math.max(brightness(color), under) / Math.min(brightness(color), under);
  if (contrast(ink) >= 3) return ink;
  return contrast('#ffffff') > contrast('#222222') ? '#ffffff' : '#222222';
}

const lineHeight = (look: TextLook): number => look.size * 1.35;

/** The first, lowest, highest and last point of every pixel: the line looks the same without the rest. */
export function thin(points: readonly (readonly [number, number])[]): readonly (readonly [number, number])[] {
  const out: (readonly [number, number])[] = [];
  for (let i = 0; i < points.length; ) {
    const column = Math.round(points[i]![0]);
    let [low, high, last] = [i, i, i];
    let next = i + 1;
    for (; next < points.length && Math.round(points[next]![0]) === column; next += 1) {
      if (points[next]![1] < points[low]![1]) low = next;
      if (points[next]![1] > points[high]![1]) high = next;
      last = next;
    }
    for (const at of new Set([i, Math.min(low, high), Math.max(low, high), last])) out.push(points[at]!);
    i = next;
  }
  return out;
}

/** What one plot has to draw of each series: from where to where along the value axis. */
interface Stack {
  readonly from: Float64Array[];
  readonly to: Float64Array[];
}

function stack(plot: Plot, count: number, blanks: string): Stack {
  const spanned = blanks === 'span' ? SKIP : NaN;
  const blank = blanks === 'zero' || plot.kind === 'area' || (plot.stacked && plot.kind !== 'bar') ? 0 : spanned;
  const to = plot.series.map((s) => Float64Array.from({ length: count }, (_, i) => plotted(s.vals.cells[i], blank)));
  const from = to.map(() => new Float64Array(count));
  if (!plot.stacked) return { from, to };
  for (let i = 0; i < count; i += 1) {
    const sum = plot.percent ? to.reduce((all, v) => all + (Number.isFinite(v[i]!) ? Math.abs(v[i]!) : 0), 0) || 1 : 1;
    let [up, down] = [0, 0];
    to.forEach((values, s) => {
      const part = values[i]! / sum;
      if (!Number.isFinite(part)) return;
      const below = plot.kind === 'bar' && part < 0;
      from[s]![i] = below ? down : up;
      values[i] = (below ? down : up) + part;
      if (below) down += part;
      else up += part;
    });
  }
  return { from, to };
}

/** Where the points of a category axis lie. */
interface Slots {
  readonly count: number;
  readonly between: boolean;
  /** The slot of point `i`. */
  slot(i: number): number;
  label(slot: number): string;
  readonly outer: readonly (readonly ChartCell[])[];
}

const DAY = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);
const dateOf = (serial: number): Date => new Date(EPOCH + Math.round(serial) * DAY);
const serialOf = (year: number, month: number, day = 1): number => Math.round((Date.UTC(year, month, day) - EPOCH) / DAY);

interface Side {
  readonly axis: Axis;
  readonly plots: readonly Plot[];
}

interface Frame {
  readonly value: Side & { scale: Scale; readonly low: number; readonly high: number; readonly fill: boolean };
  readonly category: Axis;
  /** For a scatter chart the second scale. */
  across: Scale | null;
  readonly acrossSpan: readonly [number, number];
  readonly slots: Slots;
  readonly stacks: readonly Stack[];
  readonly plots: readonly Plot[];
}

class Painter {
  constructor(
    private readonly pen: Pen,
    private readonly spec: ChartSpec,
    private readonly w: number,
    private readonly h: number,
    private readonly formatAll: NumberFormatter,
  ) {}

  private format(code: string, value: number): string {
    return this.formatAll(code, [value])[0] ?? String(value);
  }

  private font(look: TextLook): void {
    this.pen.font = `${look.italic ? 'italic ' : ''}${look.bold ? 700 : 400} ${Math.round(look.size * 100) / 100}px ${FONT_STACK}`;
    this.pen.fillStyle = look.color;
  }

  private width(text: string): number {
    return this.pen.measureText(text).width;
  }

  private shorten(text: string, room: number): string {
    if (this.width(text) <= room) return text;
    let end = text.length;
    while (end > 1 && this.width(`${text.slice(0, end)}…`) > room) end = Math.min(end - 1, Math.ceil(end * 0.9));
    return `${text.slice(0, end)}…`;
  }

  private write(text: string, x: number, y: number, align = 'center', base = 'middle'): void {
    this.pen.textAlign = align;
    this.pen.textBaseline = base;
    this.pen.fillText(text, x, y);
  }

  /** `turn` in degrees clockwise around the given point. */
  private writeTurned(text: string, x: number, y: number, turn: number, align = 'center'): void {
    this.pen.save();
    this.pen.translate(x, y);
    this.pen.rotate((turn * Math.PI) / 180);
    this.write(text, 0, 0, align);
    this.pen.restore();
  }

  private strokeLook(look: Look, color: string, width = 1): boolean {
    if (look.line === null) return false;
    this.pen.strokeStyle = look.line ?? color;
    this.pen.lineWidth = look.width ?? width;
    this.pen.setLineDash((DASHES[look.dash ?? ''] ?? []).map((d) => d * this.pen.lineWidth));
    return true;
  }

  private line(x1: number, y1: number, x2: number, y2: number): void {
    // On the middle of a pixel a thin line stays sharp.
    const crisp = (v: number): number => (this.pen.lineWidth < 2 ? Math.round(v - 0.5) + 0.5 : v);
    this.pen.beginPath();
    this.pen.moveTo(x1 === x2 ? crisp(x1) : x1, y1 === y2 ? crisp(y1) : y1);
    this.pen.lineTo(x1 === x2 ? crisp(x2) : x2, y1 === y2 ? crisp(y2) : y2);
    this.pen.stroke();
  }

  private panel({ x, y, w, h }: Box, look: Look, inset = 0): void {
    if (look.fill) {
      this.pen.fillStyle = look.fill;
      this.pen.beginPath();
      this.pen.rect(x, y, w, h);
      this.pen.fill();
    }
    if (look.line) {
      this.strokeLook(look, look.line);
      this.pen.beginPath();
      this.pen.rect(x + inset, y + inset, w - 2 * inset, h - 2 * inset);
      this.pen.stroke();
    }
  }

  draw(): void {
    const { spec, w, h } = this;
    this.pen.lineJoin = 'round';
    this.panel({ x: 0, y: 0, w, h }, spec.look, 0.5);
    let room: Box = { x: PAD, y: PAD, w: w - 2 * PAD, h: h - 2 * PAD };
    if (room.w < 20 || room.h < 20) return;
    if (spec.title) {
      const height = this.title(spec.title, room);
      if (!spec.title.over && !spec.title.place?.y) room = { ...room, y: room.y + height, h: room.h - height };
    }
    const legend = spec.legend ? this.legend(room) : null;
    room = legend?.rest ?? room;
    const round = spec.plots.filter((p) => p.kind === 'pie' || p.kind === 'doughnut');
    if (round.length > 0) for (const plot of round) this.pie(plot, this.placed(spec.place, room));
    else this.axes(room);
    legend?.draw();
  }

  private placed(place: Place | null, room: Box): Box {
    const { w, h } = this;
    if (place?.x === undefined || place.y === undefined || !place.w || !place.h) return room;
    return { x: place.x * w, y: place.y * h, w: Math.min(place.w, 1) * w, h: Math.min(place.h, 1) * h };
  }

  /** Draws the title at the top and returns the height it takes. */
  private title(title: Title, room: Box): number {
    this.font(title.look);
    const lines = wrapText(title.text, room.w * 0.94, (piece) => this.width(piece)).slice(0, 4);
    const step = lineHeight(title.look);
    const x = title.place?.x === undefined ? room.x + room.w / 2 : title.place.x * this.w;
    const y = title.place?.y === undefined ? room.y : title.place.y * this.h;
    lines.forEach((line, i) => this.write(line, x, y + step * (i + 0.5), title.place?.x === undefined ? 'center' : 'left'));
    return lines.length * step + PAD / 2;
  }

  /* ---- Legend ---- */

  private entries(): { readonly text: string; readonly key: (x: number, y: number, size: number) => void }[] {
    const { spec } = this;
    const [first] = spec.plots;
    const list: { text: string; key: (x: number, y: number, size: number) => void }[] = [];
    if (first && (first.kind === 'pie' || first.kind === 'doughnut' || (first.colorPoints && first.kind === 'bar' && first.series.length === 1 && spec.plots.length === 1))) {
      const [series] = first.series;
      if (!series) return [];
      const count = Math.max(series.vals.cells.length, series.cats?.cells.length ?? 0);
      const shown = Math.min(count, 200);
      const names = this.names(series.cats, Array.from({ length: shown }, (_, i) => i));
      names.forEach((text, i) => list.push({ text, key: (x, y, size) => this.square(x, y, size, this.pointLook(first, series, i, count)) }));
      return list;
    }
    for (const plot of spec.plots) {
      const own = plot.series.map((series) => ({
        text: series.name,
        key: (x: number, y: number, size: number): void => {
          const color = this.colorOf(series);
          if (plot.kind === 'line' || plot.kind === 'scatter') {
            this.pen.save();
            if (this.joins(plot, series) && this.strokeLook(series.look, color, LINE_WIDTH)) {
              this.pen.lineWidth = Math.min(this.pen.lineWidth, 3);
              this.line(x, y, x + size, y);
            }
            this.pen.restore();
            const marker = this.markerOf(plot, series);
            if (marker) this.marker(x + size / 2, y, { ...marker, size: Math.min(marker.size, 9) }, color);
          } else {
            this.square(x, y, size, { fill: color, ...series.look });
          }
        },
      }));
      // Beside stacked columns the names stand in the order of the stack.
      const upright = spec.legend && /^(r|l|tr)$/.test(spec.legend.side);
      list.push(...(plot.stacked && upright && !plot.sideways ? own.reverse() : own));
    }
    return list;
  }

  private square(x: number, y: number, size: number, look: Look): void {
    const side = Math.min(size, 9);
    this.panel({ x: x + (size - side) / 2, y: y - side / 2, w: side, h: side }, look);
  }

  /** Places the legend; it is drawn last, as it may lie on the plot. */
  private legend(room: Box): { readonly rest: Box; readonly draw: () => void } | null {
    const { side, over, place, text, left } = this.spec.legend!;
    const entries = this.entries().filter((_, i) => !left.has(i));
    if (entries.length === 0) return null;
    this.font(text);
    const step = lineHeight(text);
    const line = this.spec.plots.some((p) => p.kind === 'line' || p.kind === 'scatter');
    const key = line ? 24 : 10;
    const upright = side === 'r' || side === 'l' || side === 'tr';
    const most = upright ? room.w * 0.35 : room.w;
    const widths = entries.map((e) => key + 5 + Math.min(this.width(e.text), most - key - 5));

    // From left to right in rows as wide as there is room for, or one below the other.
    const rows: number[][] = [[]];
    const wide = place?.w ? place.w * this.w : upright ? 1 : room.w;
    let used = 0;
    widths.forEach((width, i) => {
      if (used > 0 && used + width > wide) {
        rows.push([]);
        used = 0;
      }
      rows[rows.length - 1]!.push(i);
      used += width + 14;
    });
    const height = Math.min(rows.length * step, (upright ? room.h : room.h * 0.4) - 1);
    const width = Math.max(...rows.map((row) => row.reduce((sum, i) => sum + widths[i]! + 14, -14)));
    const x = side === 'l' ? room.x : upright ? room.x + room.w - width : room.x + (room.w - width) / 2;
    const y = side === 't' || side === 'tr' ? room.y : side === 'b' ? room.y + room.h - height : room.y + (room.h - height) / 2;
    const at = { x: place?.x === undefined ? x : place.x * this.w, y: place?.y === undefined ? y : place.y * this.h };
    const draw = (): void => rows.slice(0, Math.max(1, Math.floor(height / step + 0.01))).forEach((row, r) => {
      const middle = at.y + step * (r + 0.5);
      let left = at.x + (upright ? 0 : (width - row.reduce((sum, i) => sum + widths[i]! + 14, -14)) / 2);
      for (const i of row) {
        entries[i]!.key(left, middle, key);
        this.font(text);
        this.write(this.shorten(entries[i]!.text, widths[i]! - key - 4), left + key + 5, middle, 'left');
        left += widths[i]! + 14;
      }
    });
    const rest = over
      ? room
      : upright
        ? { ...room, x: side === 'l' ? room.x + width + PAD : room.x, w: room.w - width - PAD }
        : { ...room, y: side === 't' ? room.y + height + PAD : room.y, h: room.h - height - PAD };
    return { rest, draw };
  }

  /* ---- Looks ---- */

  private colorOf(series: Series): string {
    const count = Math.max(...this.spec.plots.flatMap((p) => p.series.map((s) => s.index + 1)));
    return series.look.fill ?? series.look.line ?? this.spec.colorOf(series.index, count);
  }

  private pointLook(plot: Plot, series: Series, i: number, count: number): Look {
    const many = plot.colorPoints && (plot.kind !== 'bar' || plot.series.length === 1);
    const color = many ? this.spec.colorOf(i, count) : this.colorOf(series);
    return { fill: color, ...series.look, ...series.points.get(i)?.look };
  }

  private joins(plot: Plot, series: Series): boolean {
    return plot.kind === 'line' || plot.joined || series.look.line !== undefined;
  }

  private markerOf(plot: Plot, series: Series): Marker | null {
    if (series.marker === null || !plot.markers) return null;
    const shape = series.marker?.shape ?? 'auto';
    return { size: 7, look: {}, ...series.marker, shape: shape === 'auto' ? MARKERS[series.index % MARKERS.length]! : shape };
  }

  private marker(x: number, y: number, { shape, size, look }: Marker, color: string): void {
    const { pen } = this;
    const r = size / 2;
    pen.save();
    pen.beginPath();
    let open = false;
    if (shape === 'circle' || shape === 'dot') pen.arc(x, y, shape === 'dot' ? r / 2 : r, 0, 2 * Math.PI);
    else if (shape === 'square') pen.rect(x - r, y - r, size, size);
    else if (shape === 'dash') pen.rect(x - r, y - r / 3, size, size / 3);
    else if (shape === 'diamond' || shape === 'triangle') {
      pen.moveTo(x, y - r);
      pen.lineTo(x + r, shape === 'diamond' ? y : y + r);
      if (shape === 'diamond') pen.lineTo(x, y + r);
      pen.lineTo(x - r, shape === 'diamond' ? y : y + r);
      pen.closePath();
    } else {
      open = true;
      const spokes = shape === 'plus' ? [[0, 1], [1, 0]] : [[1, 1], [1, -1], ...(shape === 'star' ? [[0, 1]] : [])];
      for (const [dx, dy] of spokes) {
        pen.moveTo(x - r * dx!, y - r * dy!);
        pen.lineTo(x + r * dx!, y + r * dy!);
      }
    }
    if (!open && look.fill !== null) {
      pen.fillStyle = look.fill ?? color;
      pen.fill();
    }
    if (open || look.line) {
      if (this.strokeLook(look, color)) pen.stroke();
    }
    pen.restore();
  }

  /* ---- Texts of categories ---- */

  private names(cats: Data | null, at: readonly number[]): string[] {
    if (!cats) return at.map((i) => String(i + 1));
    const cells = at.map((i) => cats.cells[i] ?? null);
    const numbers = cells.filter((c): c is number => typeof c === 'number');
    const texts = [...this.formatAll(cats.fmt, numbers)];
    return cells.map((c) => (typeof c === 'number' ? texts.shift()! : c === null ? '' : String(c)));
  }

  private slots(axis: Axis, plots: readonly Plot[], between: boolean): Slots {
    const series = plots.flatMap((p) => p.series);
    const cats = series.find((s) => s.cats)?.cats ?? null;
    const length = Math.max(0, ...series.map((s) => s.vals.cells.length), cats?.cells.length ?? 0);
    const texts = new Map<number, string>();
    const outer = cats?.outer ?? [];
    const dates = axis.kind === 'date' && cats && cats.cells.every((c) => typeof c === 'number' && c >= 0) ? (cats.cells as number[]) : [];
    if (dates.length > 1) {
      const sorted = Float64Array.from(dates).sort();
      let least = Infinity;
      for (let i = 1; i < sorted.length; i += 1) if (sorted[i]! > sorted[i - 1]!) least = Math.min(least, sorted[i]! - sorted[i - 1]!);
      const months = least >= 28 && least < Infinity;
      const unit = (serial: number): number => {
        const date = dateOf(serial);
        return months ? date.getUTCFullYear() * 12 + date.getUTCMonth() : Math.floor(serial);
      };
      const first = unit(sorted[0]!);
      const by = least >= 365 && least < Infinity ? 12 : 1;
      const count = Math.floor((unit(sorted[sorted.length - 1]!) - first) / by) + 1;
      const label = (slot: number): string => {
        const at = first + slot * by;
        const known = dates.find((d) => unit(d) === at);
        return this.format(axis.fmt ?? cats!.fmt, known ?? (months ? serialOf(Math.floor(at / 12), at % 12) : at));
      };
      if (count < 1 << 20) return { count, between, slot: (i) => (dates[i] === undefined ? NaN : (unit(dates[i]!) - first) / by), label, outer: [] };
    }
    const named = cats && axis.fmt ? { ...cats, fmt: axis.fmt } : cats;
    return {
      count: Math.max(1, length),
      between,
      slot: (i) => i,
      label: (i) => {
        let text = texts.get(i);
        if (text === undefined) texts.set(i, (text = this.names(named, [i])[0]!));
        return text;
      },
      outer,
    };
  }

  /* ---- Charts with axes ---- */

  private frames(): Frame[] {
    const { axes, plots, blanks } = this.spec;
    const byPair = new Map<string, Plot[]>();
    for (const plot of plots) {
      const pair = plot.axes.slice(0, 2).join('|');
      byPair.set(pair, [...(byPair.get(pair) ?? []), plot]);
    }
    const bare = (id: string, kind: Axis['kind'], side: string, crossed: string): Axis => ({
      id, kind, side, crossed, shown: false, crosses: 'autoZero', between: true, backwards: false, unit: 1, grid: null, look: {},
      tick: 'none', labels: 'none', title: null, text: { size: 13, bold: false, italic: false, color: this.spec.faint },
    });
    return [...byPair.values()].map((own): Frame => {
      const scatter = own.some((p) => p.kind === 'scatter');
      const [a = 'a', b = 'b'] = own[0]!.axes;
      let category = axes.get(a) ?? bare(a, scatter ? 'val' : 'cat', 'b', b);
      let value = axes.get(b) ?? bare(b, 'val', 'l', a);
      // The axis of the values may come first.
      if ((!scatter && category.kind === 'val' && value.kind !== 'val') || (scatter && /[lr]/.test(category.side) && /[tb]/.test(value.side))) [category, value] = [value, category];
      const slots = this.slots(category, own, value.between || own.some((p) => p.kind === 'bar'));
      const length = Math.max(0, ...own.flatMap((p) => p.series.map((s) => s.vals.cells.length)));
      const stacks = own.map((plot) => stack(plot, length, blanks));
      let [low, high] = [Infinity, -Infinity];
      let [left, right] = [Infinity, -Infinity];
      own.forEach((plot, p) => {
        const { from, to } = stacks[p]!;
        for (const v of [...to, ...(plot.stacked ? from : [])]) {
          for (let i = 0; i < v.length; i += 1) if (Number.isFinite(v[i]!)) [low, high] = [Math.min(low, v[i]!), Math.max(high, v[i]!)];
        }
        if (!scatter) return;
        for (const series of plot.series) for (let i = 0; i < length; i += 1) {
          const x = this.acrossOf(series, i);
          if (Number.isFinite(x)) [left, right] = [Math.min(left, x), Math.max(right, x)];
        }
      });
      const limits = value;
      const fill = own.every((p) => p.percent);
      return {
        value: { axis: value, plots: own, low, high, fill, scale: axisScale(low, high, limits, 5, fill) },
        category,
        across: scatter ? axisScale(left, right, category, 5) : null,
        acrossSpan: [left, right],
        slots,
        stacks,
        plots: own,
      };
    });
  }

  private acrossOf(series: Series, i: number): number {
    const cells = series.cats?.cells;
    if (!cells || !cells.some((c) => typeof c === 'number')) return i + 1;
    return plotted(cells[i], NaN);
  }

  private axes(room: Box): void {
    const { pen, spec } = this;
    const frames = this.frames();
    if (frames.length === 0) return;
    const sideways = spec.plots.some((p) => p.kind === 'bar' && p.sideways);
    const manual = spec.place && spec.place.x !== undefined && spec.place.w ? spec.place : null;
    let box = this.placed(manual, room);

    const valueTicks = ({ value }: Frame): string[] => {
      const code = value.axis.fmt ?? (value.fill ? '0%' : value.plots[0]?.series[0]?.vals.fmt ?? 'General');
      return [...this.formatAll(value.fill && code === 'General' ? '0%' : code, value.scale.ticks.map((t) => t / value.axis.unit))];
    };
    const acrossTicks = ({ category, across, plots }: Frame): string[] =>
      [...this.formatAll(category.fmt ?? plots[0]?.series[0]?.cats?.fmt ?? 'General', across!.ticks.map((t) => t / category.unit))];
    const fit = (inner: Box): void => {
      for (const frame of frames) {
        const { value, category } = frame;
        const steps = (axis: Axis, flat: boolean, texts: readonly string[]): number => {
          if (!flat) return inner.h / (axis.text.size * 1.9);
          this.font(axis.text);
          return inner.w / (Math.max(56, ...texts.map((t) => this.width(t))) * 1.4 + 6);
        };
        const again = (scale: Scale, set: (s: Scale) => void, low: number, high: number, axis: Axis, flat: boolean, fill: boolean, texts: () => string[]): void => {
          set(axisScale(low, high, axis, Math.min(12, Math.max(1, steps(axis, flat, flat ? texts() : []))), fill));
          if (flat && scale.ticks.length > 0) set(axisScale(low, high, axis, Math.min(12, Math.max(1, steps(axis, flat, texts()))), fill));
        };
        again(value.scale, (s) => (value.scale = s), value.low, value.high, value.axis, sideways, value.fill, () => valueTicks(frame));
        if (frame.across) again(frame.across, (s) => (frame.across = s), frame.acrossSpan[0], frame.acrossSpan[1], category, !sideways, false, () => acrossTicks(frame));
      }
    };

    // What the axes need around the plot depends on their labels, and those on the size of the plot.
    let inner = box;
    let texts: { frame: Frame; value: AxisText; category: AxisText }[] = [];
    for (let pass = 0; pass < 3; pass += 1) {
      fit(inner);
      texts = frames.map((frame) => ({
        frame,
        value: this.axisText(frame.value.axis, valueTicks(frame), sideways, inner),
        category: frame.across ? this.axisText(frame.category, acrossTicks(frame), !sideways, inner) : this.slotText(frame, !sideways, inner),
      }));
      if (manual?.inner) {
        inner = box;
        continue;
      }
      const need = { l: 0, r: 0, t: 0, b: 0 };
      for (const { frame, value, category } of texts) {
        for (const [axis, text, across] of [[frame.value.axis, value, false], [frame.category, category, true]] as const) {
          const { side, offset } = this.sideOf(frame, axis, across, sideways, inner);
          need[side] = Math.max(need[side], text.room - (axis.labels === 'nextTo' ? offset : 0) + text.title);
        }
      }
      // Half a label hangs over the ends of an axis.
      const hang = Math.max(...frames.map((f) => (sideways ? f.category : f.value.axis).text.size)) / 2 + 1;
      const ends = [0, 4];
      for (const { frame, value, category } of texts) {
        const [axis, text] = sideways ? [frame.value.axis, value] : [frame.category, category];
        if (!axis.shown || text.turn !== 0 || (!sideways && !frame.across && frame.slots.between)) continue;
        this.font(axis.text);
        [text.texts[0], text.texts[text.texts.length - 1]].forEach((label, i) => (ends[i] = Math.max(ends[i]!, this.width(label ?? '') / 2 + 2)));
      }
      const l = Math.min(Math.max(need.l, ends[0]!), box.w * 0.45);
      const r = Math.min(Math.max(need.r, ends[1]!), box.w * 0.4);
      const t = Math.max(need.t, hang);
      const b = Math.min(Math.max(need.b, hang), box.h * 0.6);
      inner = { x: box.x + l, y: box.y + t, w: Math.max(10, box.w - l - r), h: Math.max(10, box.h - t - b) };
    }
    fit(inner);

    this.panel(inner, spec.area);
    pen.save();
    for (const { frame } of texts) this.grid(frame, sideways, inner);
    pen.restore();
    pen.save();
    pen.beginPath();
    const free = 5;
    pen.rect(inner.x - free, inner.y - free, inner.w + 2 * free, inner.h + 2 * free);
    pen.clip();
    const labels: (() => void)[] = [];
    for (const kind of ['area', 'bar', 'line', 'scatter'] as const) {
      for (const frame of frames) {
        frame.plots.forEach((plot, p) => plot.kind === kind && this.plot(frame, plot, frame.stacks[p]!, sideways, inner, labels));
      }
    }
    pen.restore();
    for (const { frame, value, category } of texts) {
      this.axis(frame, frame.value.axis, frame.value.scale.ticks.map((t) => this.valueAt(frame, t, sideways, inner)), value.texts.length === frame.value.scale.ticks.length ? value : this.axisText(frame.value.axis, valueTicks(frame), sideways, inner), false, sideways, inner, box);
      const at = frame.across
        ? frame.across.ticks.map((t) => this.acrossAt(frame, t, sideways, inner))
        : category.at.map((slot) => this.slotAt(frame, slot, sideways, inner));
      const shown = frame.across && category.texts.length !== at.length ? this.axisText(frame.category, acrossTicks(frame), !sideways, inner) : category;
      this.axis(frame, frame.category, at, shown, true, sideways, inner, box);
    }
    for (const label of labels) label();
  }

  private valueAt({ value }: Frame, v: number, sideways: boolean, { x, y, w, h }: Box): number {
    const share = along(value.scale, v);
    const at = value.axis.backwards ? 1 - share : share;
    return sideways ? x + w * at : y + h * (1 - at);
  }

  /** Where a value of a scatter chart's horizontal axis is. */
  private acrossAt(frame: Frame, v: number, sideways: boolean, { x, y, w, h }: Box): number {
    const share = along(frame.across!, v);
    const at = frame.category.backwards ? 1 - share : share;
    return sideways ? y + h * (1 - at) : x + w * at;
  }

  private slotAt({ slots, category }: Frame, slot: number, sideways: boolean, { x, y, w, h }: Box): number {
    const share = slots.between ? (slot + 0.5) / slots.count : slots.count > 1 ? slot / (slots.count - 1) : 0.5;
    const at = category.backwards ? 1 - share : share;
    return sideways ? y + h * (1 - at) : x + w * at;
  }

  /** Where `axis` lies, on which side of the plot and how far from its edge. */
  private sideOf(frame: Frame, axis: Axis, isCategory: boolean, sideways: boolean, inner: Box): { side: 'l' | 'r' | 't' | 'b'; at: number; offset: number } {
    const flat = isCategory !== sideways;
    const { x, y, w, h } = inner;
    let share: number;
    if (isCategory || frame.across) {
      // It crosses an axis of values.
      const [scale, other] = isCategory ? [frame.value.scale, frame.value.axis] : [frame.across!, frame.category];
      const to = axis.crossesAt ?? (axis.crosses === 'max' ? scale.max : axis.crosses === 'min' ? scale.min : scale.log ? scale.min : 0);
      share = along(scale, Math.min(scale.max, Math.max(scale.min, to)));
      if (other.backwards) share = 1 - share;
    } else {
      const { count, between } = frame.slots;
      const slot = axis.crossesAt === undefined ? 0 : between ? (axis.crossesAt - 1) / count : (axis.crossesAt - 1) / Math.max(1, count - 1);
      share = axis.crosses === 'max' ? 1 : Math.min(1, Math.max(0, slot));
      if (frame.category.backwards) share = 1 - share;
    }
    const far = axis.labels === 'high' ? true : axis.labels === 'low' ? false : share > 0.999;
    if (flat) return { side: far ? 't' : 'b', at: y + h * (1 - share), offset: far ? 0 : h * share };
    return { side: far ? 'r' : 'l', at: x + w * share, offset: far ? 0 : w * share };
  }

  /** The labels of an axis of values. */
  private axisText(axis: Axis, texts: readonly string[], flat: boolean, inner: Box): AxisText {
    const shown = axis.shown && axis.labels !== 'none' ? texts : texts.map(() => '');
    this.font(axis.text);
    const wide = Math.max(0, ...shown.map((t) => this.width(t)));
    const room = !axis.shown ? 0 : wide === 0 ? 4 : flat ? lineHeight(axis.text) + 6 : wide + 9;
    return { texts: shown, at: [], turn: 0, room, title: this.titleRoom(axis, flat, inner) };
  }

  private titleRoom({ title, shown }: Axis, flat: boolean, inner: Box): number {
    if (!title || !shown || title.over) return 0;
    this.font(title.look);
    const lines = wrapText(title.text, (flat ? inner.w : inner.h) * 0.95, (piece) => this.width(piece)).slice(0, 3);
    return lines.length * lineHeight(title.look) + 4;
  }

  /** The labels of an axis of categories: side by side, else turned, else only some of them. */
  private slotText(frame: Frame, flat: boolean, inner: Box): AxisText {
    const { category: axis, slots } = frame;
    const title = this.titleRoom(axis, flat, inner);
    if (!axis.shown) return { texts: [], at: [], turn: 0, room: 0, title };
    const step = lineHeight(axis.text);
    const length = flat ? inner.w : inner.h;
    const each = length / (slots.between ? slots.count : Math.max(1, slots.count - 1));
    if (axis.labels === 'none') return { texts: [], at: [], turn: 0, room: 4, title };
    this.font(axis.text);
    const sample = Array.from({ length: Math.min(slots.count, 100) }, (_, i) => Math.floor((i * slots.count) / Math.min(slots.count, 100)));
    const wide = Math.max(1, ...sample.map((i) => this.width(slots.label(i))));
    let turn = flat ? axis.text.turn ?? 0 : 0;
    let skip = axis.skip ?? 0;
    const longest = this.h * 0.35;
    if (!skip) {
      skip = 1;
      if (!flat || turn !== 0) skip = Math.ceil((step * 0.85) / each);
      else if (wide + 4 > each) {
        const lines = each > 40 && Math.max(...sample.flatMap((i) => slots.label(i).split(' ').map((word) => this.width(word)))) + 4 <= each;
        if (lines) return this.wrapped(frame, each, step, title);
        // Many labels are easier to read when a few of them stand upright than when all are turned.
        if (slots.count > 40 || wide < 34) skip = Math.ceil((wide + 10) / each);
        else [turn, skip] = each >= step ? [-45, 1] : [-90, Math.ceil((step * 0.85) / each)];
      }
    }
    const at: number[] = [];
    for (let i = 0; i < slots.count; i += Math.max(1, skip)) at.push(i);
    const limit = flat ? longest : inner.w * 0.6;
    const texts = at.map((i) => this.shorten(slots.label(i).replace(/\s+/g, ' '), turn !== 0 || !flat ? limit : Infinity));
    const shownWide = Math.max(1, ...texts.map((t) => this.width(t)));
    const angle = (Math.abs(turn) * Math.PI) / 180;
    const across = flat ? shownWide * Math.sin(angle) + step * Math.cos(angle) : shownWide;
    return { texts, at, turn, room: across + 8 + this.outerRoom(slots, axis, flat), title };
  }

  private outerRoom(slots: Slots, axis: Axis, flat: boolean): number {
    return slots.outer.length * (flat ? lineHeight(axis.text) + 2 : 60);
  }

  private wrapped({ slots, category }: Frame, each: number, step: number, title: number): AxisText {
    const at = Array.from({ length: slots.count }, (_, i) => i);
    const texts = at.map((i) => wrapText(slots.label(i), each - 4, (piece) => this.width(piece)).slice(0, 3).join('\n'));
    const lines = Math.max(...texts.map((t) => t.split('\n').length));
    return { texts, at, turn: 0, room: lines * step + 8 + this.outerRoom(slots, category, true), title };
  }

  private grid(frame: Frame, sideways: boolean, inner: Box): void {
    const { x, y, w, h } = inner;
    const lines = (axis: Axis, flat: boolean, at: readonly number[]): void => {
      if (!axis.grid || !this.strokeLook(axis.grid, this.spec.faint)) return;
      for (const v of at) {
        if (flat) this.line(v, y, v, y + h);
        else this.line(x, v, x + w, v);
      }
    };
    const { value, across, category, slots } = frame;
    lines(value.axis, sideways, value.scale.ticks.map((t) => this.valueAt(frame, t, sideways, inner)));
    const edges = slots.between ? Array.from({ length: Math.min(slots.count, 500) + 1 }, (_, i) => i - 0.5) : Array.from({ length: Math.min(slots.count, 500) }, (_, i) => i);
    if (across) lines(category, !sideways, across.ticks.map((t) => this.acrossAt(frame, t, sideways, inner)));
    else lines(category, !sideways, edges.map((s) => this.slotAt(frame, s, sideways, inner)));
  }

  private axis(frame: Frame, axis: Axis, at: readonly number[], text: AxisText, isCategory: boolean, sideways: boolean, inner: Box, box: Box): void {
    if (!axis.shown) return;
    const { pen } = this;
    const flat = isCategory !== sideways;
    const { x, y, w, h } = inner;
    const { side, at: line } = this.sideOf(frame, axis, isCategory, sideways, inner);
    pen.save();
    if (this.strokeLook(axis.look, this.spec.faint)) {
      if (flat) this.line(x, line, x + w, line);
      else this.line(line, y, line, y + h);
      const out = side === 'b' || side === 'l' ? 1 : -1;
      const marks = isCategory && !frame.across && frame.slots.between && frame.slots.count <= w / 4
        ? Array.from({ length: frame.slots.count + 1 }, (_, i) => this.slotAt(frame, i - 0.5, sideways, inner))
        : at;
      const [a, b] = [axis.tick === 'in' || axis.tick === 'cross' ? -4 : 0, axis.tick === 'out' || axis.tick === 'cross' ? 4 : 0];
      if (a !== b) for (const v of marks) {
        if (flat) this.line(v, line + a * out, v, line + b * out);
        else this.line(line - a * out, v, line - b * out, v);
      }
    }
    // Labels stand beside the axis, or beside the plot.
    const edge = { l: x, r: x + w, t: y, b: y + h }[side];
    const start = axis.labels === 'nextTo' ? line : edge;
    this.font(axis.text);
    const step = lineHeight(axis.text);
    text.texts.forEach((label, i) => {
      const v = at[i];
      if (v === undefined || !label) return;
      if (!flat) return this.write(label, side === 'l' ? start - 7 : start + 7, v, side === 'l' ? 'right' : 'left');
      const down = side === 'b' ? 1 : -1;
      if (text.turn !== 0) {
        const turned = text.turn < 0 === (down > 0) ? 'right' : 'left';
        const drop = 6 + (Math.abs(text.turn) === 90 ? 0 : 3);
        return this.writeTurned(label, v, start + drop * down, text.turn, turned);
      }
      const lines = label.split('\n');
      lines.forEach((part, n) => this.write(part, v, start + (down > 0 ? 5 + step * (n + 0.5) : -5 - step * (lines.length - n - 0.5))));
    });
    if (isCategory && !frame.across && text.texts.length > 0) this.outer(frame, flat, inner, text, step);

    if (axis.title && !axis.title.over) {
      const { title } = axis;
      this.font(title.look);
      const height = lineHeight(title.look);
      const lines = wrapText(title.text, (flat ? w : h) * 0.95, (piece) => this.width(piece)).slice(0, 3);
      const beside = text.room + 2;
      lines.forEach((part, n) => {
        const off = height * (n + 0.5);
        if (flat) {
          const top = side === 'b' ? Math.min(edge + beside, box.y + box.h - lines.length * height) : edge - beside - lines.length * height;
          this.write(part, x + w / 2, top + off);
        } else if (title.look.turn === 0) {
          this.write(part, side === 'l' ? box.x : edge + beside, y + h / 2 + off, 'left');
        } else {
          const turn = title.look.turn ?? -90;
          const left = side === 'l' ? Math.max(box.x, edge - beside - lines.length * height) : edge + beside;
          this.writeTurned(part, turn < 0 ? left + off : left + lines.length * height - off, y + h / 2, turn);
        }
      });
    }
    pen.restore();
  }

  /** Outer levels of categories: each name in the middle of what it covers. */
  private outer(frame: Frame, flat: boolean, inner: Box, text: AxisText, step: number): void {
    const { outer, count } = frame.slots;
    outer.forEach((level, n) => {
      const starts = level.flatMap((cell, i) => (cell === null || cell === '' ? [] : [i]));
      starts.forEach((from, s) => {
        const to = (starts[s + 1] ?? count) - 1;
        const [a, b] = [from - 0.5, to + 0.5].map((slot) => this.slotAt(frame, slot, !flat, inner)) as [number, number];
        const off = text.room - this.outerRoom(frame.slots, frame.category, flat);
        const name = String(level[from]);
        this.strokeLook({}, this.spec.faint);
        if (flat) {
          const top = inner.y + inner.h + off + n * (step + 2);
          this.write(this.shorten(name, Math.abs(b - a) - 4), (a + b) / 2, top + step / 2);
          this.line(b, inner.y + inner.h, b, top + step);
        } else {
          this.write(this.shorten(name, 56), inner.x - off - n * 60 - 28, (a + b) / 2);
          this.line(inner.x - off - n * 60 - 56, b, inner.x, b);
        }
      });
    });
  }

  private plot(frame: Frame, plot: Plot, { from, to }: Stack, sideways: boolean, inner: Box, labels: (() => void)[]): void {
    if (plot.kind === 'bar') return this.bars(frame, plot, { from, to }, sideways, inner, labels);
    const { pen } = this;
    const { slots } = frame;
    // The last series of an area chart lies behind the first where they are not stacked.
    const order = plot.series.map((_, s) => s);
    for (const s of order) {
      const series = plot.series[s]!;
      const color = this.colorOf(series);
      const xs = (i: number): number => (frame.across ? this.acrossAt(frame, this.acrossOf(series, i), sideways, inner) : this.slotAt(frame, slots.slot(i), sideways, inner));
      const runs: [number, number][][] = [[]];
      const shown: [i: number, x: number, y: number][] = [];
      const values = to[s]!;
      const count = Math.min(values.length, plot.kind === 'area' ? values.length : series.vals.cells.length);
      const order = Array.from({ length: count }, (_, i) => i);
      if (!frame.across && frame.category.kind === 'date') order.sort((a, b) => slots.slot(a) - slots.slot(b));
      for (const i of order) {
        const v = values[i]!;
        const x = v === SKIP ? NaN : xs(i);
        if (Number.isNaN(v)) runs.push([]);
        else if (Number.isFinite(x)) {
          const y = this.valueAt(frame, v, sideways, inner);
          runs[runs.length - 1]!.push([x, y]);
          shown.push([i, x, y]);
        }
      }
      if (plot.kind === 'area') {
        const under = order.filter((i) => Number.isFinite(xs(i))).map((i): [number, number] => [xs(i), this.valueAt(frame, plot.stacked ? from[s]![i]! : Math.max(frame.value.scale.min, Math.min(frame.value.scale.max, 0)), sideways, inner)]);
        const outline = [...thin(shown.map(([, x, y]) => [x, y])), ...thin(under).slice().reverse()];
        if (outline.length > 2 && series.look.fill !== null) {
          pen.fillStyle = color;
          this.trace([outline], false);
          pen.fill();
        }
        if (series.look.line) {
          pen.save();
          this.strokeLook(series.look, color);
          this.trace([thin(runs[0] ?? [])], false);
          pen.stroke();
          pen.restore();
        }
      } else {
        pen.save();
        if (this.joins(plot, series) && this.strokeLook(series.look, color, LINE_WIDTH)) {
          const falls = runs.some((run) => run.some(([x], i) => i > 0 && x < run[i - 1]![0]));
          this.trace(runs.map((run) => (falls || run.length < inner.w * 2 ? run : thin(run))), series.smooth);
          pen.stroke();
        }
        pen.restore();
        const marker = this.markerOf(plot, series);
        const taken = new Set<number>();
        if (marker && inner.w / Math.max(1, slots.count) >= (frame.across ? 0 : 2)) {
          for (const [i, x, y] of shown) {
            // One marker per pixel is enough of them.
            const pixel = Math.round(x) * 65536 + Math.round(y);
            if (taken.has(pixel)) continue;
            taken.add(pixel);
            const own = series.points.get(i)?.look;
            this.marker(x, y, own ? { ...marker, look: { ...marker.look, ...own } } : marker, color);
          }
        }
      }
      if (series.labels && shown.length <= 2000) {
        labels.push(() => {
          for (const [i, x, y] of shown) {
            const place = series.labels!.place ?? (plot.kind === 'area' ? 'ctr' : 'r');
            const middle = plot.kind === 'area' ? (y + this.valueAt(frame, plot.stacked ? from[s]![i]! : 0, sideways, inner)) / 2 : y;
            const [dx, dy, align] = { t: [0, -10, 'center'], b: [0, 10, 'center'], l: [-7, 0, 'right'], r: [7, 0, 'left'] }[place] ?? [0, 0, 'center'];
            this.label(series, i, x + Number(dx), middle + Number(dy), String(align));
          }
        });
      }
    }
  }

  private trace(runs: readonly (readonly (readonly [number, number])[])[], smooth: boolean): void {
    const { pen } = this;
    pen.beginPath();
    for (const run of runs) {
      if (run.length === 0) continue;
      pen.moveTo(run[0]![0], run[0]![1]);
      for (let i = 1; i < run.length; i += 1) {
        const [a, b] = [run[i - 1]!, run[i]!];
        if (!smooth) {
          pen.lineTo(b[0], b[1]);
          continue;
        }
        // As Excel bends a line: along the chord of the neighbours, by a sixth of it but never by
        // more than half of the way to the next point.
        const reach = Math.hypot(b[0] - a[0], b[1] - a[1]) / 2;
        const bend = (from: readonly [number, number], to: readonly [number, number]): [number, number] => {
          const chord = [to[0] - from[0], to[1] - from[1]] as const;
          const size = Math.hypot(...chord) || 1;
          const by = Math.min(size / 6, reach) / size;
          return [chord[0] * by, chord[1] * by];
        };
        const out = bend(run[i - 2] ?? a, b);
        const into = bend(a, run[i + 1] ?? b);
        pen.bezierCurveTo(a[0] + out[0], a[1] + out[1], b[0] - into[0], b[1] - into[1], b[0], b[1]);
      }
      if (run.length === 1) pen.lineTo(run[0]![0] + 0.01, run[0]![1]);
    }
  }

  private bars(frame: Frame, plot: Plot, { from, to }: Stack, sideways: boolean, inner: Box, labels: (() => void)[]): void {
    const { pen } = this;
    const { slots, category } = frame;
    const beside = plot.stacked ? 1 : plot.series.length;
    const overlap = plot.stacked ? 1 : plot.overlap;
    const slot = (sideways ? inner.h : inner.w) / slots.count;
    const thick = slot / (beside - (beside - 1) * overlap + plot.gap);
    const forward = sideways === category.backwards ? 1 : -1;
    const zero = Math.min(frame.value.scale.max, Math.max(frame.value.scale.min, frame.value.scale.log ? frame.value.scale.min : 0));
    plot.series.forEach((series, s) => {
      const nth = plot.stacked ? 0 : s;
      const whole = beside * thick - (beside - 1) * overlap * thick;
      const shift = -whole / 2 + nth * thick * (1 - overlap);
      const count = series.vals.cells.length;
      const shown: [i: number, box: Box, up: boolean, fill: string | null | undefined][] = [];
      const groups = new Map<string, { look: Look; boxes: Box[] }>();
      for (let i = 0; i < count; i += 1) {
        const v = to[s]![i]!;
        if (!Number.isFinite(v)) continue;
        const middle = this.slotAt(frame, slots.slot(i), sideways, inner);
        const first = middle + (forward > 0 ? shift : -shift - thick);
        const start = this.valueAt(frame, plot.stacked ? from[s]![i]! : zero, sideways, inner);
        const end = this.valueAt(frame, v, sideways, inner);
        let [a, b] = [first, first + thick];
        if (thick >= 4) [a, b] = [Math.round(a), Math.round(b)];
        else if (b - a < 0.6) b = a + 0.6;
        const [c, d] = [Math.min(start, end), Math.max(start, end)];
        const box = sideways ? { x: c, y: a, w: d - c, h: b - a } : { x: a, y: c, w: b - a, h: d - c };
        const below = v < (plot.stacked ? from[s]![i]! : 0);
        let look = this.pointLook(plot, series, i, count);
        if (below && series.hollowBelowZero) look = { line: look.fill ?? null, ...look, fill: this.spec.paper };
        const key = JSON.stringify(look);
        const group = groups.get(key) ?? { look, boxes: [] };
        groups.set(key, group);
        const last = group.boxes[group.boxes.length - 1];
        // Bars slimmer than a pixel: those of one pixel are drawn as one.
        if (last && b - a < 1 && Math.floor(sideways ? last.y : last.x) === Math.floor(a)) {
          const [x, y] = [Math.min(last.x, box.x), Math.min(last.y, box.y)];
          group.boxes[group.boxes.length - 1] = { x, y, w: Math.max(last.x + last.w, box.x + box.w) - x, h: Math.max(last.y + last.h, box.y + box.h) - y };
        } else group.boxes.push(box);
        shown.push([i, box, !below, look.fill]);
      }
      for (const { look, boxes } of groups.values()) {
        pen.beginPath();
        for (const { x, y, w, h } of boxes) pen.rect(x, y, w, h);
        if (look.fill) {
          pen.fillStyle = look.fill;
          pen.fill();
        }
        if (look.line) {
          pen.save();
          this.strokeLook(look, look.line);
          pen.stroke();
          pen.restore();
        }
      }
      if (!series.labels || shown.length > 2000) return;
      labels.push(() => {
        const place = series.labels!.place ?? (plot.stacked ? 'ctr' : 'outEnd');
        for (const [i, { x, y, w, h }, up, fill] of shown) {
          // Along the bar: outside its end, inside the end or the start, or in the middle.
          const grows = up !== frame.value.axis.backwards;
          const [near, far] = sideways ? (grows ? [x, x + w] : [x + w, x]) : grows ? [y + h, y] : [y, y + h];
          const away = (sideways ? 1 : -1) * (grows ? 1 : -1);
          const off = sideways ? 5 : series.labels!.text.size * 0.7;
          const at = place === 'outEnd' ? far + off * away : place === 'inEnd' ? far - off * away : place === 'inBase' ? near + off * away : (near + far) / 2;
          const align = !sideways || place === 'ctr' ? 'center' : (place === 'inEnd') === (away > 0) ? 'right' : 'left';
          this.label(series, i, sideways ? at : x + w / 2, sideways ? y + h / 2 : at, align, place === 'outEnd' ? null : fill);
        }
      });
    });
  }

  private labelText(series: Series, i: number, share: number): string {
    const { value, category, series: name, percent, fmt, between, own } = series.labels!;
    const mine = own.get(i);
    if (mine !== undefined) return mine ?? '';
    const cell = series.vals.cells[i];
    const parts: string[] = [];
    if (name) parts.push(series.name);
    if (category) parts.push(...this.names(series.cats, [i]).filter(Boolean));
    if (value && typeof cell === 'number') parts.push(this.format(fmt ?? series.vals.fmt, cell));
    if (percent) parts.push(this.format(fmt && fmt.includes('%') ? fmt : '0%', share));
    return parts.join(between);
  }

  private label(series: Series, i: number, x: number, y: number, align = 'center', on: string | null | undefined = null): void {
    this.font(series.labels!.text);
    this.pen.fillStyle = inkOn(on, series.labels!.text.color);
    const lines = this.labelText(series, i, 0).split('\n');
    const step = lineHeight(series.labels!.text);
    lines.forEach((line, n) => line && this.write(line, x, y + step * (n - (lines.length - 1) / 2), align));
  }

  /* ---- Pie and doughnut ---- */

  private pie(plot: Plot, box: Box): void {
    const { pen } = this;
    const rings = plot.kind === 'pie' ? plot.series.slice(0, 1) : plot.series;
    const pushed = Math.max(0, ...rings.flatMap((s) => [s.out, ...[...s.points.values()].map((p) => p.out)])) / 100;
    const slices = rings.map((series) => {
      const values = series.vals.cells.map((c) => {
        const v = Math.abs(plotted(c, 0));
        return Number.isFinite(v) ? v : 0;
      });
      return { values, sum: values.reduce((a, b) => a + b, 0) };
    });
    // Around the pie its labels need room, unless the chart says how large it is.
    const [first] = rings;
    const beside = plot.kind === 'pie' && first?.labels && !/^(ctr|inEnd)$/.test(first.labels.place ?? '') ? first.labels : null;
    const widest = Math.max(70, this.w * 0.24);
    const wrap = (series: Series, i: number, share: number): string[] => {
      this.font(series.labels!.text);
      return this.labelText(series, i, share).split('\n').flatMap((line) => wrapText(line, widest, (piece) => this.width(piece)));
    };
    let [side, over] = [0, 0];
    if (beside && !this.spec.place?.w) {
      const { values, sum } = slices[0]!;
      for (let i = 0; i < values.length && i < 60; i += 1) {
        if (!values[i]) continue;
        const lines = wrap(first!, i, values[i]! / sum);
        side = Math.max(side, ...lines.map((line) => this.width(line)));
        over = Math.max(over, lines.length * lineHeight(beside.text));
      }
      if (beside.place !== 'outEnd') [side, over] = [side / 2, over / 2];
    }
    const radius = Math.max(Math.min(box.w, box.h) * 0.2, Math.min(box.w / 2 - side - 6, box.h / 2 - over - 4)) / (1 + pushed);
    const [cx, cy] = [box.x + box.w / 2, box.y + box.h / 2];
    if (radius < 2) return;
    const hole = plot.kind === 'pie' ? 0 : radius * Math.min(0.9, plot.hole);
    const ring = (radius - hole) / Math.max(1, rings.length);
    rings.forEach((series, r) => {
      const { values, sum } = slices[r]!;
      if (sum <= 0) return;
      const [low, high] = [hole + ring * r, hole + ring * (r + 1)];
      let from = ((plot.firstAngle - 90) * Math.PI) / 180;
      const labels: (() => void)[] = [];
      const taken: Box[] = [];
      values.forEach((value, i) => {
        if (value === 0) return;
        const to = from + (value / sum) * 2 * Math.PI;
        const middle = (from + to) / 2;
        const out = ((series.points.get(i)?.out ?? series.out) / 100) * radius;
        const [x, y] = [cx + out * Math.cos(middle), cy + out * Math.sin(middle)];
        const look = this.pointLook(plot, series, i, values.length);
        pen.save();
        pen.beginPath();
        if (low === 0 && value < sum) pen.moveTo(x, y);
        pen.arc(x, y, high, from, to);
        if (low > 0) {
          if (value === sum) pen.moveTo(x + low * Math.cos(to), y + low * Math.sin(to));
          pen.arc(x, y, low, to, from, true);
        }
        pen.closePath();
        if (look.fill) {
          pen.fillStyle = look.fill;
          pen.fill();
        }
        if (look.line) {
          this.strokeLook(look, look.line);
          pen.stroke();
        }
        pen.restore();
        if (series.labels) {
          const share = value / sum;
          labels.push(() => {
            const lines = wrap(series, i, share);
            const step = lineHeight(series.labels!.text);
            const [wide, tall] = [Math.max(0, ...lines.map((line) => this.width(line))), lines.length * step];
            if (wide === 0) return;
            const arc = ((low + high) / 2) * 2 * Math.PI * share;
            const { place } = series.labels!;
            const inside = plot.kind === 'doughnut' || place === 'ctr' || place === 'inEnd' || (place !== 'outEnd' && Math.max(wide, tall) + 6 < arc && wide < high * 0.7);
            const [cos, sin] = [Math.cos(middle), Math.sin(middle)];
            const at = inside ? (plot.kind === 'doughnut' || place === 'ctr' ? (low + high) / 2 : high * 0.72) : high + 5;
            if (inside) pen.fillStyle = inkOn(look.fill, series.labels!.text.color);
            // The middle of the label: beside the pie it touches the rim with its near side.
            let left = x + at * cos + (inside ? 0 : (wide / 2) * cos) - wide / 2;
            let top = y + at * sin + (inside ? 0 : (tall / 2) * sin) - tall / 2;
            left = Math.max(2, Math.min(this.w - wide - 2, left));
            top = Math.max(2, Math.min(this.h - tall - 2, top));
            if (!inside) {
              // Slim slices beside each other: the next label goes on after the last one.
              for (const box of taken) {
                if (left < box.x + box.w && left + wide > box.x && top < box.y + box.h && top + tall > box.y) top = cos >= 0 ? box.y + box.h : box.y - tall;
              }
              if (top < 0 || top + tall > this.h) return;
              taken.push({ x: left, y: top, w: wide, h: tall });
            }
            lines.forEach((line, n) => this.write(line, left + wide / 2, top + step * (n + 0.5)));
          });
        }
        from = to;
      });
      for (const label of labels) label();
    });
  }
}

interface AxisText {
  readonly texts: readonly string[];
  /** The slot of each text, for categories. */
  readonly at: readonly number[];
  readonly turn: number;
  /** What the labels take between the axis and its title. */
  readonly room: number;
  readonly title: number;
}

export function paintChart(pen: Pen, spec: ChartSpec, w: number, h: number, format: NumberFormatter): void {
  pen.save();
  new Painter(pen, spec, w, h, format).draw();
  pen.restore();
}
