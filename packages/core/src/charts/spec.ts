/** What a chart part says, with the values its formulas point at now. Licensed under MIT OR Apache-2.0. */

import {
  attrOf,
  elements,
  flagOf,
  formulaNodes,
  kidOf,
  kidsOf,
  localName,
  numberOf,
  parseXml,
  textOf,
  valOf,
  type XmlNode,
} from './xml.js';

/** A cell of a chart's data; an error is its text in a list. */
export type ChartCell = number | string | boolean | null | readonly [string];

/** What the engine tells of one formula of a chart. */
export interface ChartRef {
  readonly f: string;
  /** Missing where the formula leads out of the workbook or nowhere. */
  readonly v?: readonly ChartCell[];
  readonly rows?: number;
  readonly cols?: number;
  /** Sheet, first row and column, last row and column. */
  readonly at?: readonly [number, number, number, number, number];
  readonly fmt?: string;
  readonly hidden?: readonly number[];
}

export interface ChartSource {
  readonly xml: string;
  /** The colours of the workbook in the order of a cell colour's `theme` index. */
  readonly theme: readonly string[];
  readonly refs: readonly ChartRef[];
}

/** `null` is explicitly nothing, `undefined` is up to the chart. */
export interface Look {
  readonly fill?: string | null;
  readonly line?: string | null;
  readonly width?: number;
  readonly dash?: string;
}

export interface TextLook {
  readonly size: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly color: string;
  /** Degrees clockwise, when the chart gives them. */
  readonly turn?: number;
}

export interface Data {
  readonly cells: readonly ChartCell[];
  readonly fmt: string;
  /** Outer levels of categories, the next one first. */
  readonly outer?: readonly (readonly ChartCell[])[];
}

export interface Labels {
  readonly value: boolean;
  readonly category: boolean;
  readonly series: boolean;
  readonly percent: boolean;
  readonly place?: string | undefined;
  readonly fmt?: string | undefined;
  readonly between: string;
  readonly text: TextLook;
  /** By point: its own text, or `null` for none. */
  readonly own: ReadonlyMap<number, string | null>;
}

export interface Marker {
  readonly shape: string;
  readonly size: number;
  readonly look: Look;
}

export interface Series {
  readonly index: number;
  readonly name: string;
  readonly named: boolean;
  readonly cats: Data | null;
  readonly vals: Data;
  readonly look: Look;
  readonly marker: Marker | null | undefined;
  readonly smooth: boolean;
  readonly hollowBelowZero: boolean;
  readonly points: ReadonlyMap<number, { readonly look: Look; readonly out: number }>;
  readonly out: number;
  readonly labels: Labels | null;
}

export type PlotKind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';

export interface Plot {
  readonly kind: PlotKind;
  readonly sideways: boolean;
  readonly stacked: boolean;
  readonly percent: boolean;
  readonly gap: number;
  readonly overlap: number;
  readonly colorPoints: boolean;
  readonly hole: number;
  readonly firstAngle: number;
  readonly markers: boolean;
  readonly joined: boolean;
  readonly series: readonly Series[];
  readonly axes: readonly string[];
}

export interface Title {
  readonly text: string;
  readonly look: TextLook;
  readonly over: boolean;
  readonly place: Place | null;
}

/** Fractions of the chart; a missing one is worked out. */
export interface Place {
  readonly x?: number | undefined;
  readonly y?: number | undefined;
  readonly w?: number | undefined;
  readonly h?: number | undefined;
  readonly inner: boolean;
}

export interface Axis {
  readonly id: string;
  readonly kind: 'cat' | 'date' | 'val';
  readonly shown: boolean;
  readonly side: string;
  readonly crossed: string;
  readonly crosses: string;
  readonly crossesAt?: number | undefined;
  readonly between: boolean;
  readonly backwards: boolean;
  readonly min?: number | undefined;
  readonly max?: number | undefined;
  readonly log?: number | undefined;
  readonly major?: number | undefined;
  readonly skip?: number | undefined;
  readonly unit: number;
  readonly grid: Look | null;
  readonly look: Look;
  readonly tick: string;
  readonly labels: string;
  readonly fmt?: string | undefined;
  readonly text: TextLook;
  readonly title: Title | null;
}

export interface ChartSpec {
  readonly title: Title | null;
  readonly legend: { readonly side: string; readonly over: boolean; readonly place: Place | null; readonly text: TextLook; readonly left: ReadonlySet<number> } | null;
  readonly plots: readonly Plot[];
  readonly axes: ReadonlyMap<string, Axis>;
  readonly blanks: string;
  readonly look: Look;
  readonly area: Look;
  readonly place: Place | null;
  /** Colour of the series or point `index` out of `count` where the chart names none. */
  colorOf(index: number, count: number): string;
  readonly paper: string;
  /** Axes and grid lines that have no colour of their own. */
  readonly faint: string;
}

export interface SpecOptions {
  /** Draw on a dark page: what is black, grey or white turns round. */
  readonly dark?: boolean;
}

type Rgb = readonly [number, number, number];

const EMU_PER_PX = 9525;
const PX_PER_POINT = 96 / 72;
const THEME_NAMES = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const ALIASES: Readonly<Record<string, string>> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
const NAMED: Readonly<Record<string, string>> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00',
  orange: 'FFA500', gray: '808080', silver: 'C0C0C0', purple: '800080', navy: '000080', teal: '008080',
  cyan: '00FFFF', magenta: 'FF00FF', maroon: '800000', olive: '808000', lime: '00FF00', brown: 'A52A2A',
};
const DARK_PAPER: Rgb = [26, 31, 35];
const DARK_INK: Rgb = [238, 240, 243];

const rgbOf = (hex: string): Rgb => {
  const n = parseInt(hex.replace('#', '').slice(-6), 16) || 0;
  return [n >> 16, (n >> 8) & 255, n & 255];
};

const mix = (a: Rgb, b: Rgb, t: number): Rgb => {
  const at = (i: 0 | 1 | 2): number => a[i] + (b[i] - a[i]) * t;
  return [at(0), at(1), at(2)];
};

/** Lightness from 0 to 1 times `by` plus `add`, hue and saturation kept. */
function relight(rgb: Rgb, by: number, add: number): Rgb {
  const [high, low] = [Math.max(...rgb) / 255, Math.min(...rgb) / 255];
  const was = (high + low) / 2;
  const now = Math.min(1, Math.max(0, was * by + add));
  const spread = (l: number): number => 1 - Math.abs(2 * l - 1);
  const chroma = spread(was) > 0 ? spread(now) / spread(was) : 0;
  const lit = (c: number): number => Math.min(255, Math.max(0, (now + (c / 255 - was) * chroma) * 255));
  return [lit(rgb[0]), lit(rgb[1]), lit(rgb[2])];
}

const css = (rgb: Rgb, alpha = 1): string => {
  const parts = rgb.map(Math.round);
  return alpha < 1 ? `rgba(${parts.join(',')},${Number(alpha.toFixed(3))})` : `#${parts.map((c) => c.toString(16).padStart(2, '0')).join('')}`;
};

/** The number format of an axis or of labels, unless it is the one of the cells. */
function ownFormat(holder: XmlNode): string | undefined {
  const format = kidOf(holder, 'numFmt');
  return /^(1|true)$/.test(attrOf(format, 'sourceLinked') ?? '') ? undefined : attrOf(format, 'formatCode');
}

class Reader {
  private readonly refs = new Map<XmlNode, ChartRef>();
  private readonly theme: readonly Rgb[];

  constructor(
    root: XmlNode,
    source: ChartSource,
    private readonly dark: boolean,
    private readonly onlyVisible: boolean,
  ) {
    this.theme = source.theme.map(rgbOf);
    formulaNodes(root).forEach((node, i) => source.refs[i] && this.refs.set(node, source.refs[i]!));
  }

  themed(name: string): Rgb {
    return this.theme[THEME_NAMES.indexOf(ALIASES[name] ?? name)] ?? [0, 0, 0];
  }

  paint(rgb: Rgb, alpha = 1): string {
    const spread = Math.max(...rgb) - Math.min(...rgb);
    if (this.dark && spread < 24) rgb = mix(DARK_INK, DARK_PAPER, (rgb[0] + rgb[1] + rgb[2]) / 765);
    return css(rgb, alpha);
  }

  /** The colour an element like `solidFill` holds. */
  color(holder: XmlNode | undefined): string | undefined {
    const node = elements(holder).find((kid) => localName(kid).endsWith('Clr'));
    if (!node) return undefined;
    const value = attrOf(node, 'val') ?? '';
    let rgb: Rgb;
    switch (localName(node)) {
      case 'schemeClr':
        rgb = this.themed(value);
        break;
      case 'sysClr':
        rgb = rgbOf(attrOf(node, 'lastClr') ?? (value === 'window' ? 'FFFFFF' : '000000'));
        break;
      case 'prstClr':
        rgb = rgbOf(NAMED[value] ?? '808080');
        break;
      case 'srgbClr':
        rgb = rgbOf(value);
        break;
      default:
        return undefined;
    }
    let alpha = 1;
    let [by, add] = [1, 0];
    for (const change of elements(node)) {
      const share = Number(attrOf(change, 'val')) / 100000;
      const name = localName(change);
      if (name === 'lumMod') by *= share;
      else if (name === 'lumOff') add += share;
      else if (name === 'alpha') alpha = share;
      else if (name === 'tint') rgb = mix([255, 255, 255], rgb, share);
      else if (name === 'shade') rgb = mix([0, 0, 0], rgb, share);
    }
    if (by !== 1 || add !== 0) rgb = relight(rgb, by, add);
    return this.paint(rgb, alpha);
  }

  private fill(node: XmlNode | undefined): string | null | undefined {
    if (kidOf(node, 'noFill')) return null;
    const stops = kidsOf(kidOf(node, 'gradFill', 'gsLst'), 'gs');
    return (
      this.color(kidOf(node, 'solidFill')) ??
      this.color(stops[stops.length >> 1]) ??
      this.color(kidOf(node, 'pattFill', 'fgClr'))
    );
  }

  look(holder: XmlNode | undefined): Look {
    const shape = kidOf(holder, 'spPr');
    const ln = kidOf(shape, 'ln');
    const width = Number(attrOf(ln, 'w'));
    const fill = this.fill(shape);
    const line = this.fill(ln);
    const dash = valOf(ln, 'prstDash');
    return {
      ...(fill !== undefined ? { fill } : {}),
      ...(line !== undefined ? { line } : {}),
      ...(width ? { width: width / EMU_PER_PX } : {}),
      ...(dash && dash !== 'solid' ? { dash } : {}),
    };
  }

  /** `holder` has a `txPr`, or is the text itself. */
  text(holder: XmlNode | undefined, base: TextLook): TextLook {
    const body = kidOf(holder, 'txPr') ?? (kidOf(holder, 'p') ? holder : undefined);
    const turn = Number(attrOf(kidOf(body, 'bodyPr'), 'rot') ?? NaN) / 60000;
    const paragraph = kidOf(body, 'p');
    let look: TextLook = Math.abs(turn) <= 90 ? { ...base, turn } : base;
    for (const run of [kidOf(paragraph, 'pPr', 'defRPr'), kidOf(paragraph, 'r', 'rPr')]) {
      const size = Number(attrOf(run, 'sz')) / 100;
      const [bold, italic] = [attrOf(run, 'b'), attrOf(run, 'i')];
      look = {
        ...look,
        size: size > 0 ? size * PX_PER_POINT : look.size,
        bold: bold === undefined ? look.bold : bold === '1' || bold === 'true',
        italic: italic === undefined ? look.italic : italic === '1' || italic === 'true',
        color: this.color(kidOf(run, 'solidFill')) ?? look.color,
      };
    }
    return look;
  }

  place(holder: XmlNode | undefined): Place | null {
    const manual = kidOf(holder, 'layout', 'manualLayout');
    if (!manual) return null;
    const edge = (name: string): number | undefined =>
      valOf(manual, `${name}Mode`) === 'edge' ? numberOf(manual, name) : undefined;
    return {
      x: edge('x'),
      y: edge('y'),
      w: numberOf(manual, 'w'),
      h: numberOf(manual, 'h'),
      inner: valOf(manual, 'layoutTarget') === 'inner',
    };
  }

  /** What stands under `cat`, `val`, `tx` and the like. */
  data(holder: XmlNode | undefined): Data | null {
    const kind = elements(holder).find((kid) => /^(num|str|multiLvlStr)(Ref|Lit)$/.test(localName(kid)));
    if (!kind) return null;
    const ref = this.refs.get(kidOf(kind, 'f')!);
    if (ref?.v) return this.live(ref);
    const cache = localName(kind).endsWith('Lit') ? kind : elements(kind).find((kid) => localName(kid).endsWith('Cache'));
    const numbers = localName(kind).startsWith('num');
    const read = (from: XmlNode | undefined): ChartCell[] => {
      const count = Math.min(numberOf(cache, 'ptCount') ?? 0, 1 << 20);
      const cells = new Array<ChartCell>(count).fill(null);
      for (const pt of kidsOf(from, 'pt')) {
        const text = textOf(kidOf(pt, 'v'));
        const number = Number(text);
        cells[Number(attrOf(pt, 'idx'))] = numbers && text.trim() && !Number.isNaN(number) ? number : numbers ? [text] : text;
      }
      return cells;
    };
    const levels = kidsOf(cache, 'lvl');
    const [cells, ...outer] = (levels.length > 0 ? levels : [cache]).map(read);
    return { cells: cells!, fmt: textOf(kidOf(cache, 'formatCode')) || 'General', ...(outer.length > 0 ? { outer } : {}) };
  }

  private live({ v, rows = 1, cols = 1, fmt = 'General', hidden = [] }: ChartRef): Data {
    const gone = new Set<number>();
    if (this.onlyVisible) {
      for (let i = 0; i < hidden.length; i += 2) for (let at = hidden[i]!; at <= hidden[i + 1]!; at += 1) gone.add(at);
    }
    // Several levels of categories stand beside each other, the outermost first.
    const byRow = rows >= cols;
    const levels = byRow ? cols : rows;
    const count = v!.length / Math.max(1, levels);
    const level = (n: number): ChartCell[] => {
      const cells: ChartCell[] = [];
      for (let i = 0; i < count; i += 1) {
        const at = byRow ? i * cols + n : n * cols + i;
        if (!gone.has(at)) cells.push(v![at]!);
      }
      return cells;
    };
    const outer = Array.from({ length: Math.min(levels, 4) - 1 }, (_, i) => level(levels - 2 - i));
    return { cells: levels > 0 ? level(levels - 1) : [], fmt, ...(outer.length > 0 ? { outer } : {}) };
  }

  words(tx: XmlNode | undefined): string | undefined {
    const rich = kidOf(tx, 'rich');
    if (rich) return kidsOf(rich, 'p').map((p) => elements(p).map((run) => (localName(run) === 'br' ? '\n' : textOf(kidOf(run, 't')))).join('')).join('\n');
    if (kidOf(tx, 'v')) return textOf(kidOf(tx, 'v'));
    const data = this.data(tx);
    return data ? data.cells.filter((c) => c !== null).map(String).join(' ') : undefined;
  }

  title(holder: XmlNode | undefined, base: TextLook, automatic: string): Title | null {
    const node = kidOf(holder, 'title');
    if (!node) return null;
    const text = this.words(kidOf(node, 'tx')) ?? automatic;
    if (!text.trim()) return null;
    return {
      text,
      look: this.text(kidOf(node, 'tx', 'rich'), this.text(node, base)),
      over: flagOf(node, 'overlay'),
      place: this.place(node),
    };
  }

  labels(series: XmlNode | undefined, plot: XmlNode, base: TextLook): Labels | null {
    const node = kidOf(series, 'dLbls') ?? kidOf(plot, 'dLbls');
    if (!node || flagOf(node, 'delete')) return null;
    const own = new Map<number, string | null>();
    for (const label of kidsOf(node, 'dLbl')) {
      const at = numberOf(label, 'idx') ?? -1;
      const text = this.words(kidOf(label, 'tx'));
      if (flagOf(label, 'delete')) own.set(at, null);
      else if (text) own.set(at, text);
    }
    const labels: Labels = {
      value: flagOf(node, 'showVal'),
      category: flagOf(node, 'showCatName'),
      series: flagOf(node, 'showSerName'),
      percent: flagOf(node, 'showPercent'),
      place: valOf(node, 'dLblPos'),
      fmt: ownFormat(node),
      between: textOf(kidOf(node, 'separator')) || '; ',
      text: this.text(node, base),
      own,
    };
    return labels.value || labels.category || labels.series || labels.percent || own.size > 0 ? labels : null;
  }
}

const KINDS: Readonly<Record<string, PlotKind>> = {
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter',
};

const UNITS: Readonly<Record<string, number>> = {
  hundreds: 1e2, thousands: 1e3, tenThousands: 1e4, hundredThousands: 1e5, millions: 1e6,
  tenMillions: 1e7, hundredMillions: 1e8, billions: 1e9, trillions: 1e12,
};

function readSeries(read: Reader, node: XmlNode, plot: XmlNode, text: TextLook, nth: number): Series {
  const marker = kidOf(node, 'marker');
  const shape = valOf(marker, 'symbol');
  const points = new Map<number, { look: Look; out: number }>();
  for (const point of kidsOf(node, 'dPt')) {
    points.set(numberOf(point, 'idx') ?? -1, { look: read.look(point), out: numberOf(point, 'explosion') ?? 0 });
  }
  const index = numberOf(node, 'idx') ?? nth;
  const name = read.words(kidOf(node, 'tx')) ?? '';
  return {
    index,
    name: name || `Series${index + 1}`,
    named: name !== '',
    cats: read.data(kidOf(node, 'cat') ?? kidOf(node, 'xVal')),
    vals: read.data(kidOf(node, 'val') ?? kidOf(node, 'yVal')) ?? { cells: [], fmt: 'General' },
    look: read.look(node),
    marker: shape === 'none' ? null : marker && { shape: shape ?? 'auto', size: (numberOf(marker, 'size') ?? 5) * PX_PER_POINT, look: read.look(marker) },
    smooth: flagOf(node, 'smooth'),
    hollowBelowZero: flagOf(node, 'invertIfNegative'),
    points,
    out: numberOf(node, 'explosion') ?? 0,
    labels: read.labels(node, plot, text),
  };
}

function readAxis(read: Reader, node: XmlNode, text: TextLook): Axis {
  const name = localName(node);
  const own = read.text(node, text);
  const lines = kidOf(node, 'majorGridlines');
  const unit = kidOf(node, 'dispUnits');
  return {
    id: valOf(node, 'axId') ?? '',
    kind: name === 'valAx' ? 'val' : name === 'dateAx' ? 'date' : 'cat',
    shown: !flagOf(node, 'delete'),
    side: valOf(node, 'axPos') ?? 'b',
    crossed: valOf(node, 'crossAx') ?? '',
    crosses: valOf(node, 'crosses') ?? 'autoZero',
    crossesAt: numberOf(node, 'crossesAt'),
    between: valOf(node, 'crossBetween') !== 'midCat',
    backwards: valOf(node, 'scaling', 'orientation') === 'maxMin',
    min: numberOf(node, 'scaling', 'min'),
    max: numberOf(node, 'scaling', 'max'),
    log: numberOf(node, 'scaling', 'logBase'),
    major: numberOf(node, 'majorUnit'),
    skip: numberOf(node, 'tickLblSkip'),
    unit: numberOf(unit, 'custUnit') ?? UNITS[valOf(unit, 'builtInUnit') ?? ''] ?? 1,
    grid: lines ? read.look(lines) : null,
    look: read.look(node),
    tick: valOf(node, 'majorTickMark') ?? 'out',
    labels: valOf(node, 'tickLblPos') ?? 'nextTo',
    fmt: ownFormat(node),
    text: own,
    title: read.title(node, { ...own, bold: true }, 'Axis Title'),
  };
}

/** Colours of the 48 classic styles: all accents, or shades of grey or of one accent. */
function palette(read: Reader, style: number): ChartSpec['colorOf'] {
  const column = (style - 1) % 8;
  if (column !== 1) {
    const base = column === 0 ? ([89, 89, 89] as const) : read.themed(`accent${column - 1}`);
    return (index, count) => read.paint(relight(base, 1, count > 1 ? 0.4 * ((index % count) / (count - 1)) - 0.12 : 0));
  }
  const rounds = [[1, 0], [0.6, 0], [0.8, 0.2], [0.8, 0], [0.6, 0.4], [0.5, 0], [0.7, 0.3], [0.7, 0], [0.5, 0.5]] as const;
  return (index) => {
    const [by, add] = rounds[Math.floor(index / 6) % rounds.length]!;
    return read.paint(relight(read.themed(`accent${(index % 6) + 1}`), by, add));
  };
}

/** Reads a chart; `null` for a kind that is not drawn. */
export function readChart(source: ChartSource, options: SpecOptions = {}): ChartSpec | null {
  const root = parseXml(source.xml)?.root;
  const chart = kidOf(root, 'chart');
  const area = kidOf(chart, 'plotArea');
  if (!root || !area) return null;
  const drawn = elements(area).filter((node) => localName(node).endsWith('Chart'));
  if (drawn.length === 0 || drawn.some((node) => !KINDS[localName(node)])) return null;

  const read = new Reader(root, source, Boolean(options.dark), flagOf(chart, 'plotVisOnly', true));
  const ink = read.paint(read.themed('dk1'));
  const text = read.text(root, { size: 10 * PX_PER_POINT, bold: false, italic: false, color: ink });

  const plots = drawn.map((node): Plot => {
    const kind = KINDS[localName(node)]!;
    const grouping = valOf(node, 'grouping') ?? '';
    const percent = grouping === 'percentStacked';
    const stacked = percent || grouping === 'stacked';
    const style = valOf(node, 'scatterStyle');
    return {
      kind,
      sideways: valOf(node, 'barDir') === 'bar',
      stacked,
      percent,
      gap: (numberOf(node, 'gapWidth') ?? 150) / 100,
      overlap: (numberOf(node, 'overlap') ?? 0) / 100,
      colorPoints: flagOf(node, 'varyColors'),
      hole: (numberOf(node, 'holeSize') ?? 50) / 100,
      firstAngle: numberOf(node, 'firstSliceAng') ?? 0,
      markers: kind === 'scatter' ? true : flagOf(node, 'marker'),
      joined: style !== 'marker' && style !== 'none',
      series: kidsOf(node, 'ser')
        .sort((a, b) => (numberOf(a, 'order') ?? 0) - (numberOf(b, 'order') ?? 0))
        .map((ser, i) => readSeries(read, ser, node, text, i)),
      axes: kidsOf(node, 'axId').map((id) => attrOf(id, 'val') ?? ''),
    };
  });

  const all = plots.flatMap((plot) => plot.series);
  const alone = all.length === 1 && all[0]!.named ? all[0]!.name : '';
  const titleLook = { ...text, size: 18 * PX_PER_POINT, bold: true };
  const named = read.title(chart, titleLook, alone || 'Chart Title');
  const title =
    named ?? (alone && !kidOf(chart, 'title') && !flagOf(chart, 'autoTitleDeleted') ? { text: alone, look: titleLook, over: false, place: null } : null);

  const legend = kidOf(chart, 'legend');
  const axes = elements(area).filter((node) => localName(node).endsWith('Ax'));
  const look = read.look(root);
  const paper = read.paint(read.themed('lt1'));
  const style = numberOf(root, 'style') ?? numberOf(kidOf(root, 'AlternateContent', 'Fallback'), 'style') ?? 2;
  return {
    title,
    legend: legend
      ? {
          side: valOf(legend, 'legendPos') ?? 'r',
          over: flagOf(legend, 'overlay'),
          place: read.place(legend),
          text: read.text(legend, text),
          left: new Set(kidsOf(legend, 'legendEntry').filter((e) => flagOf(e, 'delete')).map((e) => numberOf(e, 'idx') ?? -1)),
        }
      : null,
    plots,
    axes: new Map(axes.map((node) => readAxis(read, node, text)).map((axis) => [axis.id, axis])),
    blanks: valOf(chart, 'dispBlanksAs') ?? 'gap',
    look: { fill: paper, line: read.paint([217, 217, 217]), ...look },
    area: read.look(area),
    place: read.place(area),
    colorOf: palette(read, style >= 1 && style <= 48 ? style : 2),
    paper,
    faint: read.paint([134, 134, 134]),
  };
}
