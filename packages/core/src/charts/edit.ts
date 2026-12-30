/**
 * Makes the XML of a new chart and changes that of an existing one, leaving alone what the dialog
 * does not ask about. Licensed under MIT OR Apache-2.0.
 */

import { readChart, type ChartCell, type ChartRef, type ChartSource } from './spec.js';
import {
  attrOf, elements, escapeXml, flagOf, formulaNodes, kidOf, kidsOf, localName, numberOf, parseXml, textOf, valOf, walk, writeXml,
  type XmlNode,
} from './xml.js';

/** `other` stands for what only a file can hold; it stays as it is. */
export type ChartKind =
  | 'column' | 'column-stacked' | 'column-percent'
  | 'bar' | 'bar-stacked' | 'bar-percent'
  | 'line' | 'line-markers' | 'line-stacked'
  | 'area' | 'area-stacked' | 'area-percent'
  | 'pie' | 'doughnut'
  | 'scatter' | 'scatter-lines'
  | 'combo' | 'other';

export interface SeriesForm {
  /** Formulas; empty where the series has none. */
  readonly name: string;
  readonly cats: string;
  readonly vals: string;
  /** In a combo: a line instead of columns. */
  readonly line: boolean;
  /** On the axis at the other side. */
  readonly second: boolean;
}

/** What the dialog asks. */
export interface ChartForm {
  readonly kind: ChartKind;
  readonly smooth: boolean;
  /** Empty for none. */
  readonly title: string;
  readonly xTitle: string;
  readonly yTitle: string;
  /** `t`, `b`, `l`, `r`, `tr` or empty for none. */
  readonly legend: string;
  readonly labels: '' | 'value' | 'percent' | 'name-percent' | 'other';
  readonly series: readonly SeriesForm[];
}

export type ValuesOf = (formulas: readonly string[]) => readonly ChartRef[];

/** Longer series are saved without a copy of their values; Excel reads them from the cells. */
const MOST_CACHED = 500;

const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

// The order the schema wants, over all kinds of charts.
const SERIES_ORDER = 'idx order tx spPr invertIfNegative pictureOptions marker explosion dPt dLbls trendline errBars cat xVal val yVal smooth shape extLst'.split(' ');
const CHART_ORDER = 'title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst'.split(' ');
const AXIS_ORDER = 'axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt crossBetween auto lblAlgn lblOffset'.split(' ');
const COMMON = 'idx order tx spPr dPt dLbls trendline errBars';
const SERIES_PARTS: Readonly<Record<string, string>> = {
  barChart: `${COMMON} invertIfNegative cat val`,
  lineChart: `${COMMON} marker cat val smooth`,
  areaChart: `${COMMON} cat val`,
  pieChart: 'idx order tx spPr explosion dPt dLbls cat val',
  doughnutChart: 'idx order tx spPr explosion dPt dLbls cat val',
  scatterChart: `${COMMON} marker xVal yVal smooth`,
};

const isAxis = (node: XmlNode): boolean => localName(node).endsWith('Ax');
const isPlot = (node: XmlNode): boolean => localName(node).endsWith('Chart');
const isRound = (kind: string): boolean => kind === 'pie' || kind === 'doughnut';
export const isScatter = (kind: string): boolean => kind.startsWith('scatter');

const INK = '<a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr>';
const HAIR = '<c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></c:spPr>';
const BLANK = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${DRAWING_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/></c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill>${HAIR.slice(8, -9)}</c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill>${INK}</a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>`;

/** What a chart is made of before anything is chosen. */
export const blankChart = (theme: readonly string[]): ChartSource => ({ xml: BLANK, theme, refs: [] });

const formulaOf = (holder: XmlNode | undefined): string => {
  const kind = elements(holder).find((node) => localName(node).endsWith('Ref'));
  return textOf(kidOf(kind, 'f'));
};

const seriesOf = (area: XmlNode): { readonly plot: XmlNode; readonly node: XmlNode }[] =>
  elements(area)
    .filter(isPlot)
    .flatMap((plot) => kidsOf(plot, 'ser').map((node) => ({ plot, node })))
    .sort((a, b) => (numberOf(a.node, 'order') ?? 0) - (numberOf(b.node, 'order') ?? 0));

const axisIds = (plot: XmlNode): string => kidsOf(plot, 'axId').map((id) => attrOf(id, 'val')).join(' ');

function kindOf(area: XmlNode): ChartKind {
  const plots = elements(area).filter(isPlot);
  const names = plots.map(localName);
  const grouping = valOf(plots[0], 'grouping') ?? '';
  const markers = (plot: XmlNode): boolean => flagOf(plot, 'marker') && kidsOf(plot, 'ser').some((s) => valOf(s, 'marker', 'symbol') !== 'none');
  if (plots.length > 1) {
    const simple = plots.every((plot) => /^(barChart|lineChart)$/.test(localName(plot)) && !/tacked/.test(valOf(plot, 'grouping') ?? '') && valOf(plot, 'barDir') !== 'bar');
    return simple ? 'combo' : 'other';
  }
  const variant = grouping === 'percentStacked' ? '-percent' : grouping === 'stacked' ? '-stacked' : '';
  switch ((names[0] ?? '').replace('3DChart', 'Chart')) {
    case 'barChart':
      return `${valOf(plots[0], 'barDir') === 'bar' ? 'bar' : 'column'}${variant}`;
    case 'areaChart':
      return `area${variant}`;
    case 'lineChart':
      return variant === '-percent' ? 'other' : variant ? 'line-stacked' : markers(plots[0]!) ? 'line-markers' : 'line';
    case 'pieChart':
      return 'pie';
    case 'doughnutChart':
      return 'doughnut';
    case 'scatterChart': {
      const joined = !/^(marker|none)$/.test(valOf(plots[0], 'scatterStyle') ?? '') && kidsOf(plots[0], 'ser').some((s) => !kidOf(s, 'spPr', 'ln', 'noFill'));
      return joined ? 'scatter-lines' : 'scatter';
    }
    default:
      return 'other';
  }
}

/** The labels all series have in common. */
function labelsOf(nodes: readonly { readonly plot: XmlNode; readonly node: XmlNode }[]): ChartForm['labels'] {
  const each = new Set(
    nodes.map(({ plot, node }) => {
      const labels = kidOf(node, 'dLbls') ?? kidOf(plot, 'dLbls');
      if (!labels || flagOf(labels, 'delete')) return '';
      const [value, name, series, percent] = ['showVal', 'showCatName', 'showSerName', 'showPercent'].map((flag) => flagOf(labels, flag));
      if (kidOf(labels, 'dLbl') || series || (value && (name || percent))) return 'other';
      return value ? 'value' : percent ? (name ? 'name-percent' : 'percent') : name ? 'other' : '';
    }),
  );
  return each.size > 1 ? 'other' : ([...each][0] ?? '');
}

/** What the dialog shows of a chart. */
export function readForm(source: ChartSource): ChartForm | null {
  const root = parseXml(source.xml)?.root;
  const chart = kidOf(root, 'chart');
  const area = kidOf(chart, 'plotArea');
  if (!root || !area) return null;
  currentFormulas(root, source);
  const all = seriesOf(area);
  const [first] = elements(area).filter(isPlot);
  const spec = readChart(source);
  const axes = spec?.plots[0]?.axes.map((id) => spec.axes.get(id)) ?? [];
  const flat = /[tb]/.test(axes[0]?.side ?? 'b') ? axes : [axes[1], axes[0]];
  const legend = kidOf(chart, 'legend');
  return {
    kind: kindOf(area),
    smooth: all.length > 0 && all.every(({ node }) => flagOf(node, 'smooth')),
    title: spec?.title?.text ?? '',
    xTitle: flat[0]?.title?.text ?? '',
    yTitle: flat[1]?.title?.text ?? '',
    legend: legend ? (valOf(legend, 'legendPos') ?? 'r') : '',
    labels: labelsOf(all),
    series: all.map(({ plot, node }) => ({
      name: formulaOf(kidOf(node, 'tx')),
      cats: formulaOf(kidOf(node, 'cat') ?? kidOf(node, 'xVal')),
      vals: formulaOf(kidOf(node, 'val') ?? kidOf(node, 'yVal')),
      line: localName(plot) === 'lineChart',
      second: axisIds(plot) !== axisIds(first!),
    })),
  };
}

/** The formulas in the XML may be older than those of the workbook. */
function currentFormulas(root: XmlNode, source: ChartSource): void {
  formulaNodes(root).forEach((node, i) => {
    const now = source.refs[i]?.f;
    if (now !== undefined && now !== textOf(node)) node.kids = [escapeXml(now)];
  });
}

/** The text a chart of one series has as its title when it is given none. */
export const automaticTitle = (names: readonly string[]): string => (names.length === 1 ? names[0]! : '');

class Editor {
  private readonly chartPrefix: string;
  private readonly drawingPrefix: string;

  constructor(
    private readonly root: XmlNode,
    private readonly chart: XmlNode,
    private readonly area: XmlNode,
    private readonly was: ChartForm,
    private readonly now: ChartForm,
  ) {
    this.chartPrefix = root.tag.includes(':') ? `${root.tag.split(':')[0]}:` : '';
    const declared = new RegExp(`xmlns:?([\\w.-]*)=["']${DRAWING_NS}["']`).exec(root.attrs);
    if (!declared) root.attrs += ` xmlns:a="${DRAWING_NS}"`;
    this.drawingPrefix = declared ? (declared[1] ? `${declared[1]}:` : '') : 'a:';
  }

  /** Elements written with the prefixes `c` and `a`, in those of this file. */
  private make(xml: string): XmlNode {
    const { root } = parseXml(xml)!;
    for (const node of walk(root)) node.tag = node.tag.replace(/^(c|a):/, (_, p) => (p === 'c' ? this.chartPrefix : this.drawingPrefix));
    return root;
  }

  /** Puts `child` in the place of the one with its name, or where `order` has it; `null` takes it away. */
  private put(parent: XmlNode, name: string, xml: string | XmlNode | null, order: readonly string[]): void {
    const at = parent.kids.findIndex((kid) => typeof kid !== 'string' && localName(kid) === name);
    if (xml === null) {
      parent.kids = parent.kids.filter((kid) => typeof kid === 'string' || localName(kid) !== name);
      return;
    }
    const child = typeof xml === 'string' ? this.make(xml) : xml;
    if (at >= 0) {
      parent.kids[at] = child;
      return;
    }
    const rank = order.indexOf(name);
    const next = parent.kids.findIndex((kid) => typeof kid !== 'string' && order.indexOf(localName(kid)) > rank);
    if (next < 0) parent.kids.push(child);
    else parent.kids.splice(next, 0, child);
  }

  run(): void {
    const { was, now, chart } = this;
    const reshaped = now.kind !== was.kind || (now.kind === 'combo' && now.series.some((s, i) => s.line !== was.series[i]?.line || s.second !== was.series[i]?.second));
    this.series(reshaped);
    if (now.smooth !== was.smooth) {
      for (const { plot, node } of seriesOf(this.area)) {
        if (/^(line|scatter)Chart$/.test(localName(plot))) this.put(node, 'smooth', `<c:smooth val="${Number(now.smooth)}"/>`, SERIES_ORDER);
      }
    }
    // Only a pie has shares to show.
    const labels = now.labels.endsWith('percent') && !isRound(now.kind) && now.kind !== 'other' ? 'value' : now.labels;
    if (labels !== was.labels && labels !== 'other') this.labels(labels);
    if (now.title !== was.title) {
      this.title(chart, now.title, CHART_ORDER, '<a:defRPr sz="1400" b="0"/>');
      this.put(chart, 'autoTitleDeleted', `<c:autoTitleDeleted val="${Number(!now.title)}"/>`, CHART_ORDER);
    }
    if (now.legend !== was.legend) {
      const legend = kidOf(chart, 'legend');
      if (!now.legend) this.put(chart, 'legend', null, CHART_ORDER);
      else if (legend) {
        this.put(legend, 'legendPos', `<c:legendPos val="${now.legend}"/>`, ['legendPos', 'legendEntry', 'layout', 'overlay']);
        this.put(legend, 'layout', null, []);
      } else this.put(chart, 'legend', `<c:legend><c:legendPos val="${now.legend}"/><c:overlay val="0"/></c:legend>`, CHART_ORDER);
    }
    this.axisTitles(reshaped);
  }

  /* ---- Series and plots ---- */

  private series(reshaped: boolean): void {
    const { area, was, now } = this;
    const old = seriesOf(area);
    const nodes = now.series.map((form, i): XmlNode => {
      const node = old[i]?.node ?? this.make(`<c:ser><c:idx val="${this.freeIndex(old, i)}"/><c:order val="${i}"/></c:ser>`);
      this.refs(node, form, was.series[i], i);
      return node;
    });
    if (reshaped) {
      this.plots(nodes, old);
      return;
    }
    // The same plots: what was added goes to the last one.
    for (const { plot, node } of old.slice(nodes.length)) plot.kids = plot.kids.filter((kid) => kid !== node);
    const last = old[old.length - 1]?.plot;
    if (last) {
      for (const node of nodes.slice(old.length)) {
        this.fit(node, localName(last).replace('3DChart', 'Chart'), '');
        const sers = kidsOf(last, 'ser');
        last.kids.splice(last.kids.indexOf(sers[sers.length - 1]!) + 1, 0, node);
      }
    }
    const plots = elements(area).filter(isPlot);
    if (plots.some((plot) => kidsOf(plot, 'ser').length > 0)) {
      area.kids = area.kids.filter((kid) => typeof kid === 'string' || !isPlot(kid) || kidsOf(kid, 'ser').length > 0);
      this.dropAxes();
    }
  }

  private freeIndex(old: readonly { readonly node: XmlNode }[], i: number): number {
    return i < old.length ? i : Math.max(-1, ...old.map(({ node }) => numberOf(node, 'idx') ?? 0)) + 1 + i - old.length;
  }

  private refs(node: XmlNode, form: SeriesForm, was: SeriesForm | undefined, i: number): void {
    const across = isScatter(this.now.kind) || (this.now.kind === 'other' && kidOf(node, 'yVal') !== undefined);
    const [cats, vals] = across ? ['xVal', 'yVal'] : ['cat', 'val'];
    if (form.name !== was?.name) {
      this.put(node, 'tx', form.name ? `<c:tx><c:strRef><c:f>${escapeXml(form.name)}</c:f></c:strRef></c:tx>` : null, SERIES_ORDER);
    }
    for (const [name, other, formula, before] of [[cats, across ? 'cat' : 'xVal', form.cats, was?.cats], [vals, across ? 'val' : 'yVal', form.vals, was?.vals]] as const) {
      const moved = kidOf(node, other!);
      if (moved) {
        moved.tag = this.chartPrefix + name;
        this.put(node, name!, moved, SERIES_ORDER);
      }
      if (formula !== before) this.put(node, name!, formula ? `<c:${name}><c:numRef><c:f>${escapeXml(formula)}</c:f></c:numRef></c:${name}>` : null, SERIES_ORDER);
    }
    this.put(node, 'order', `<c:order val="${i}"/>`, SERIES_ORDER);
  }

  /** Makes a series of the plot `from` stand in one of the kind `tag` and keep its colours. */
  private fit(node: XmlNode, tag: string, from: string): void {
    const { kind } = this.now;
    const parts = new Set(SERIES_PARTS[tag]?.split(' ') ?? SERIES_ORDER);
    const lines = /^(line|scatter)/;
    const line = lines.test(tag);
    const shape = kidOf(node, 'spPr');
    const wasLine = lines.test(from);
    const fill = kidOf(shape, 'solidFill') ?? (wasLine ? kidOf(shape, 'ln', 'solidFill') : undefined);
    const round = /^(pie|doughnut)/;
    if (round.test(from) !== round.test(tag)) this.put(node, 'dPt', null, []);
    if (from && line !== wasLine) {
      const color = fill && writeXml(fill);
      // Written in the file's own prefixes, so it is not made anew.
      const holder = this.make('<c:spPr/>');
      if (color) holder.kids = line ? [{ tag: `${this.drawingPrefix}ln`, attrs: ' w="28575" cap="rnd"', kids: [color] }] : [color];
      this.put(node, 'spPr', color ? holder : null, SERIES_ORDER);
      this.put(node, 'dPt', null, []);
      node.kids = node.kids.filter((kid) => typeof kid === 'string' || localName(kid) !== 'marker');
    }
    if (/stacked|percent/.test(kind)) this.put(node, 'trendline', null, []);
    for (const labels of kidsOf(node, 'dLbls')) for (const holder of walk(labels)) this.put(holder, 'dLblPos', null, []);
    if (line) {
      const marked = kind === 'line-markers' || kind === 'scatter';
      const shown = kidOf(node, 'marker') && valOf(node, 'marker', 'symbol') !== 'none';
      if (!marked || !shown) this.put(node, 'marker', `<c:marker>${marked ? '<c:symbol val="circle"/><c:size val="5"/>' : '<c:symbol val="none"/>'}</c:marker>`, SERIES_ORDER);
      this.put(node, 'smooth', `<c:smooth val="${Number(this.now.smooth)}"/>`, SERIES_ORDER);
    }
    if (tag === 'scatterChart') {
      const ln = kidOf(node, 'spPr', 'ln');
      if (kind === 'scatter') {
        // Points without a line keep the colour of the line.
        const automatic = `<a:solidFill><a:schemeClr val="accent${((numberOf(node, 'idx') ?? 0) % 6) + 1}"/></a:solidFill>`;
        const color = writeXml(fill ?? this.make(automatic));
        this.put(node, 'marker', this.withFill('<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr/></c:marker>', color), SERIES_ORDER);
        this.put(node, 'spPr', '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>', SERIES_ORDER);
      } else if (kidOf(ln, 'noFill')) this.put(node, 'spPr', null, []);
    }
    if (tag === 'barChart') this.put(node, 'invertIfNegative', '<c:invertIfNegative val="0"/>', SERIES_ORDER);
    node.kids = elements(node)
      .filter((kid) => parts.has(localName(kid)))
      .sort((a, b) => SERIES_ORDER.indexOf(localName(a)) - SERIES_ORDER.indexOf(localName(b)));
  }

  private withFill(xml: string, fill: string): XmlNode {
    const node = this.make(xml);
    kidOf(node, 'spPr')!.kids = [fill];
    return node;
  }

  /** Builds the plots anew around the series. */
  private plots(nodes: readonly XmlNode[], old: readonly { readonly plot: XmlNode; readonly node: XmlNode }[]): void {
    const { area, now, chart } = this;
    const { kind } = now;
    for (const flat of ['view3D', 'floor', 'sideWall', 'backWall']) this.put(chart, flat, null, []);
    const gap = valOf(old[0]?.plot, 'gapWidth');
    const gapWidth = `<c:gapWidth val="${gap ?? (/stacked|percent/.test(kind) ? 100 : 80)}"/>`;
    const colors = (on: number): string => `<c:varyColors val="${on}"/>`;
    const grouping = /percent/.test(kind) ? 'percentStacked' : /stacked/.test(kind) ? 'stacked' : '';
    const [family] = kind.split('-');

    interface Group { readonly tag: string; readonly head: string; readonly tail: string; readonly second: boolean; readonly sers: readonly XmlNode[] }
    const group = (line: boolean, second: boolean, sers: readonly XmlNode[]): Group =>
      line
        ? { tag: 'lineChart', head: `<c:grouping val="${grouping || 'standard'}"/>${colors(0)}`, tail: '<c:marker val="1"/>', second, sers }
        : {
            tag: 'barChart',
            head: `<c:barDir val="${family === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping || 'clustered'}"/>${colors(0)}`,
            tail: gapWidth + (grouping ? '<c:overlap val="100"/>' : ''),
            second,
            sers,
          };
    let groups: Group[];
    if (kind === 'combo') {
      const any = (line: boolean, second: boolean): Group => group(line, second, nodes.filter((_, i) => now.series[i]!.line === line && now.series[i]!.second === second));
      groups = [any(false, false), any(true, false), any(false, true), any(true, true)].filter((g) => g.sers.length > 0);
      // Without any on the first axis the second one is the only one.
      if (groups.every((g) => g.second)) groups = groups.map((g) => ({ ...g, second: false }));
    } else if (family === 'line') groups = [group(true, false, nodes)];
    else if (family === 'column' || family === 'bar') groups = [group(false, false, nodes)];
    else {
      const [tag, head, tail] = {
        area: ['areaChart', `<c:grouping val="${grouping || 'standard'}"/>${colors(0)}`, ''],
        pie: ['pieChart', colors(1), '<c:firstSliceAng val="0"/>'],
        doughnut: ['doughnutChart', colors(1), '<c:firstSliceAng val="0"/><c:holeSize val="60"/>'],
        scatter: ['scatterChart', `<c:scatterStyle val="lineMarker"/>${colors(0)}`, ''],
      }[family as 'area' | 'pie' | 'doughnut' | 'scatter'] as [string, string, string];
      groups = [{ tag, head, tail, second: false, sers: nodes }];
    }

    // Axes that fit the new kind stay, with their titles, limits and looks.
    const axes = elements(area).filter(isAxis);
    const mine = axisIds(old[0]?.plot ?? area).split(' ').map((id) => axes.find((axis) => valOf(axis, 'axId') === id));
    const scatter = family === 'scatter';
    const keeps = mine.length === 2 && mine.every(Boolean) && (localName(mine[0]!) === 'valAx') === scatter && localName(mine[1]!) === 'valAx';
    const sideways = family === 'bar';
    let first: readonly XmlNode[] = [];
    if (!isRound(kind)) {
      first = keeps ? (mine as XmlNode[]) : this.pair([111111111, 111111112], scatter, sideways, false);
      this.put(first[0]!, 'axPos', `<c:axPos val="${sideways ? 'l' : 'b'}"/>`, AXIS_ORDER);
      this.put(first[1]!, 'axPos', `<c:axPos val="${sideways ? 'b' : 'l'}"/>`, AXIS_ORDER);
      this.put(first[1]!, 'crossBetween', `<c:crossBetween val="${family === 'area' || scatter ? 'midCat' : 'between'}"/>`, AXIS_ORDER);
      if (kind.endsWith('percent') || /Stacked/.test(valOf(old[0]?.plot, 'grouping') ?? '')) this.put(first[1]!, 'scaling', '<c:scaling><c:orientation val="minMax"/></c:scaling>', AXIS_ORDER);
    }
    if (grouping === 'percentStacked') this.put(first[1]!, 'numFmt', '<c:numFmt formatCode="0%" sourceLinked="1"/>', AXIS_ORDER);
    const second = groups.some((g) => g.second) ? this.pair([111111113, 111111114], false, false, true) : [];
    const ids = (pair: readonly XmlNode[]): string => pair.map((axis) => `<c:axId val="${valOf(axis, 'axId')}"/>`).join('');

    const plots = groups.map((g): XmlNode => {
      const plot = this.make(`<c:${g.tag}>${g.head}${g.tail}${ids(g.second ? second : first)}</c:${g.tag}>`);
      for (const node of g.sers) {
        const from = old.find((o) => o.node === node)?.plot;
        this.fit(node, g.tag, from ? localName(from) : '');
      }
      plot.kids.splice(elements(this.make(`<c:x>${g.head}</c:x>`)).length, 0, ...g.sers);
      return plot;
    });
    const rest = elements(area).filter((node) => !isPlot(node) && !isAxis(node));
    const layout = rest.filter((node) => localName(node) === 'layout');
    area.kids = [...layout, ...plots, ...first, ...second, ...rest.filter((node) => !layout.includes(node))];
  }

  private pair([a, b]: readonly [number, number], scatter: boolean, sideways: boolean, second: boolean): XmlNode[] {
    const start = (id: number, hidden: boolean, pos: string): string =>
      `<c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${Number(hidden)}"/><c:axPos val="${pos}"/>`;
    const grid = `<c:majorGridlines>${HAIR}</c:majorGridlines>`;
    const none = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
    const marks = '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/>';
    // Below the plot, where bars below 0 do not run over them.
    const low = '<c:tickLblPos val="low"/>';
    const near = '<c:tickLblPos val="nextTo"/>';
    return [
      scatter
        ? `<c:valAx>${start(a, false, 'b')}${grid}${marks}${low}${HAIR}<c:crossAx val="${b}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
        : `<c:catAx>${start(a, second, sideways ? 'l' : 'b')}${marks}${second ? near : low}${HAIR}<c:crossAx val="${b}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`,
      `<c:valAx>${start(b, false, second ? 'r' : sideways ? 'b' : 'l')}${second ? '' : grid}${marks}${near}${none}<c:crossAx val="${a}"/><c:crosses val="${second ? 'max' : 'autoZero'}"/><c:crossBetween val="between"/></c:valAx>`,
    ].map((xml) => this.make(xml));
  }

  /** Takes away axes no plot uses any more. */
  private dropAxes(): void {
    const used = elements(this.area).filter(isPlot).map(axisIds).join(' ').split(' ');
    this.area.kids = this.area.kids.filter((kid) => typeof kid === 'string' || !isAxis(kid) || used.includes(valOf(kid, 'axId') ?? ''));
  }

  /* ---- Texts ---- */

  private labels(labels: ChartForm['labels']): void {
    const flags = { showLegendKey: false, showVal: labels === 'value', showCatName: labels === 'name-percent', showSerName: false, showPercent: labels.endsWith('percent'), showBubbleSize: false };
    const xml = Object.entries(flags).map(([name, on]) => `<c:${name} val="${Number(on)}"/>`).join('');
    for (const { plot, node } of seriesOf(this.area)) {
      this.put(plot, 'dLbls', null, []);
      const has = kidOf(node, 'dLbls');
      if (!labels) this.put(node, 'dLbls', null, []);
      else if (has && !flagOf(has, 'delete')) {
        // Number format, colours and place stay.
        has.kids = has.kids.filter((kid) => typeof kid === 'string' || !(localName(kid) in flags || localName(kid) === 'dLbl'));
        const at = has.kids.findIndex((kid) => typeof kid !== 'string' && /^(separator|showLeaderLines|leaderLines|extLst)$/.test(localName(kid)));
        has.kids.splice(at < 0 ? has.kids.length : at, 0, ...elements(this.make(`<c:x>${xml}</c:x>`)));
      } else this.put(node, 'dLbls', `<c:dLbls>${xml}</c:dLbls>`, SERIES_ORDER);
    }
  }

  private axisTitles(reshaped: boolean): void {
    const { was, now, area } = this;
    if (isRound(now.kind)) return;
    const [plot] = elements(area).filter(isPlot);
    const pair = axisIds(plot ?? area).split(' ').map((id) => elements(area).find((axis) => isAxis(axis) && valOf(axis, 'axId') === id));
    const flat = pair.find((axis) => /[tb]/.test(valOf(axis, 'axPos') ?? ''));
    const upright = pair.find((axis) => /[lr]/.test(valOf(axis, 'axPos') ?? ''));
    for (const [axis, text, before] of [[flat, now.xTitle, was.xTitle], [upright, now.yTitle, was.yTitle]] as const) {
      if (axis && (text !== before || reshaped)) this.title(axis, text, AXIS_ORDER, '<a:defRPr sz="1000" b="0"/>');
    }
  }

  /** Puts `text` in the title of a chart or an axis and keeps how it looks and where it is. */
  private title(holder: XmlNode, text: string, order: readonly string[], look: string): void {
    if (!text) {
      this.put(holder, 'title', null, order);
      return;
    }
    const old = kidOf(holder, 'title');
    const run = kidOf(old, 'tx', 'rich', 'p', 'r');
    const style = kidOf(run, 'rPr') ?? kidOf(old, 'tx', 'rich', 'p', 'pPr', 'defRPr') ?? kidOf(old, 'txPr', 'p', 'pPr', 'defRPr');
    const paragraphs = text.split('\n').map((line) => {
      const p = this.make(`<a:p><a:pPr>${look}</a:pPr><a:r><a:rPr lang="en-US"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`);
      const properties = kidOf(old, 'tx', 'rich', 'p', 'pPr') ?? kidOf(old, 'txPr', 'p', 'pPr');
      if (properties) p.kids[0] = properties;
      if (style) elements(p)[1]!.kids[0] = { ...style, tag: `${this.drawingPrefix}rPr` };
      return p;
    });
    const rich = this.make('<c:tx><c:rich><a:bodyPr/><a:lstStyle/></c:rich></c:tx>');
    const body = kidOf(old, 'tx', 'rich', 'bodyPr') ?? kidOf(old, 'txPr', 'bodyPr');
    const inside = kidOf(rich, 'rich')!;
    if (body) inside.kids[0] = body;
    inside.kids.push(...paragraphs);
    if (!old) this.put(holder, 'title', '<c:title><c:overlay val="0"/></c:title>', order);
    const title = kidOf(holder, 'title')!;
    this.put(title, 'tx', rich, ['tx', 'layout', 'overlay', 'spPr', 'txPr', 'extLst']);
    this.put(title, 'txPr', null, []);
  }

  /** Copies the values into the file, which are what a viewer without a calculator shows. */
  cache(refs: readonly ChartRef[]): void {
    const byNode = new Map(formulaNodes(this.root).map((node, i) => [node, refs[i]]));
    for (const parent of walk(this.root)) {
      for (const holder of elements(parent)) {
        if (!/^(numRef|strRef|multiLvlStrRef)$/.test(localName(holder))) continue;
        const f = kidOf(holder, 'f')!;
        const ref = byNode.get(f);
        if (!ref?.v || ref.v.length === 0) continue;
        const name = localName(parent);
        const levels = name === 'cat' ? Math.min(ref.rows ?? 1, ref.cols ?? 1) : 1;
        const numbers = /^(val|yVal|bubbleSize)$/.test(name) || (name !== 'tx' && levels === 1 && ref.v.every((v) => v === null || typeof v === 'number'));
        const kind = levels > 1 ? 'multiLvlStr' : numbers ? 'num' : 'str';
        holder.tag = `${this.chartPrefix}${kind}Ref`;
        const { rows = 1, cols = 1 } = ref;
        const count = ref.v.length / levels;
        const points = (at: (i: number) => ChartCell): string => {
          let out = '';
          for (let i = 0; i < count; i += 1) {
            const v = at(i);
            if (v === null || (numbers && typeof v !== 'number')) continue;
            out += `<c:pt idx="${i}"><c:v>${escapeXml(typeof v === 'object' ? v[0] : String(v))}</c:v></c:pt>`;
          }
          return out;
        };
        const size = `<c:ptCount val="${count}"/>`;
        const long = ref.v.length > MOST_CACHED;
        const level = (n: number): string => `<c:lvl>${points((i) => ref.v![rows >= cols ? i * cols + n : n * cols + i]!)}</c:lvl>`;
        const body =
          levels > 1
            ? size + (long ? '' : Array.from({ length: levels }, (_, n) => level(levels - 1 - n)).join(''))
            : (numbers ? `<c:formatCode>${escapeXml(ref.fmt ?? 'General')}</c:formatCode>` : '') + size + (long ? '' : points((i) => ref.v![i]!));
        holder.kids = [f, this.make(`<c:${kind}Cache>${body}</c:${kind}Cache>`)];
      }
    }
  }
}

/** The XML of the chart after the dialog, or `null` where it cannot be read. */
export function editChart(source: ChartSource, now: ChartForm, valuesOf: ValuesOf): string | null {
  const file = parseXml(source.xml);
  const was = readForm(source);
  const chart = kidOf(file?.root, 'chart');
  const area = kidOf(chart, 'plotArea');
  if (!file || !was || !chart || !area) return null;
  currentFormulas(file.root, source);
  const editor = new Editor(file.root, chart, area, was, now);
  editor.run();
  editor.cache(valuesOf(formulaNodes(file.root).map(textOf)));
  return file.head + writeXml(file.root);
}
