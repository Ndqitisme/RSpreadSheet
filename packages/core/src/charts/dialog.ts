/** The dialog that inserts a chart and changes one. Licensed under MIT OR Apache-2.0. */

import type { DrawingRect } from '../drawing-geometry.js';
import { formatRangeAddress } from '../clipboard.js';
import { editFromDialog, selectedTable } from '../features/data-range.js';
import type { DialogForm } from '../features/dialog.js';
import type { FeatureHost, Localized } from '../features/feature.js';
import { quoteSheet } from '../features/links.js';
import { blankChart, editChart, formulasIn, isRound, readForm, type ChartForm, type ChartKind, type SeriesForm, type ValuesOf } from './edit.js';
import { drawChart, type Pen } from './index.js';
import { blockFormula, blockTable, blockText, guessSplit, joinSeries, parseBlock, splitBlock, type Block, type Split } from './ranges.js';
import type { ChartRef, ChartSource } from './spec.js';

/** Size of a new chart, that of Excel. */
const SIZE = { w: 480, h: 288 };

type Family = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'combo';

/** Name and picture, drawn in a square of 24, of each family. */
const FAMILIES: readonly (readonly [Family, Localized, string])[] = [
  ['column', { vi: 'Cột', en: 'Column', zh: '柱形图' }, 'M4 12h4v8H4zM10 5h4v15h-4zM16 9h4v11h-4z'],
  ['bar', { vi: 'Thanh', en: 'Bar', zh: '条形图' }, 'M4 4h9v4H4zM4 10h16v4H4zM4 16h12v4H4z'],
  ['line', { vi: 'Đường', en: 'Line', zh: '折线图' }, 'M3 17l6-7 4 4 7-9 1.6 1.2-8.4 11-4.2-4.2-4.5 5.3z'],
  ['area', { vi: 'Vùng', en: 'Area', zh: '面积图' }, 'M3 20v-7l6-6 5 5 7-7v15z'],
  ['pie', { vi: 'Tròn', en: 'Pie', zh: '饼图' }, 'M11 4a9 9 0 1 0 9 9h-9zM13 2v9h9a9 9 0 0 0-9-9z'],
  ['doughnut', { vi: 'Vành khuyên', en: 'Doughnut', zh: '圆环图' }, 'M11 3a9 9 0 1 0 10 10h-5a4 4 0 1 1-5-5zM13 3v5a4 4 0 0 1 3 3h5a9 9 0 0 0-8-8z'],
  ['scatter', { vi: 'Phân tán', en: 'Scatter', zh: '散点图' }, 'M5 15a2 2 0 1 0 .1 0zM10 8a2 2 0 1 0 .1 0zM15 13a2 2 0 1 0 .1 0zM18 4a2 2 0 1 0 .1 0z'],
  ['combo', { vi: 'Kết hợp', en: 'Combo', zh: '组合图' }, 'M4 14h4v6H4zM10 11h4v9h-4zM16 13h4v7h-4zM3 9l7-5 5 3 6-4 1 1.6-7 4.6-5-3-6 4.3z'],
];

const SIDE_BY_SIDE: Localized = { vi: 'Cạnh nhau', en: 'Clustered', zh: '簇状' };
const STACKED: Localized = { vi: 'Xếp chồng', en: 'Stacked', zh: '堆积' };
const FULL: Localized = { vi: 'Xếp chồng 100%', en: '100% stacked', zh: '百分比堆积' };
const VARIANTS: Readonly<Partial<Record<Family, readonly (readonly [ChartKind, Localized])[]>>> = {
  column: [['column', SIDE_BY_SIDE], ['column-stacked', STACKED], ['column-percent', FULL]],
  bar: [['bar', SIDE_BY_SIDE], ['bar-stacked', STACKED], ['bar-percent', FULL]],
  line: [
    ['line', { vi: 'Không có điểm đánh dấu', en: 'Without markers', zh: '不带标记' }],
    ['line-markers', { vi: 'Có điểm đánh dấu', en: 'With markers', zh: '带标记' }],
    ['line-stacked', STACKED],
  ],
  area: [['area', { vi: 'Chồng lên nhau', en: 'Overlapping', zh: '重叠' }], ['area-stacked', STACKED], ['area-percent', FULL]],
  scatter: [
    ['scatter', { vi: 'Chỉ có điểm', en: 'Markers only', zh: '仅标记' }],
    ['scatter-lines', { vi: 'Đường nối', en: 'Lines', zh: '连线' }],
  ],
};

const familyOf = (kind: ChartKind): string => kind.split('-')[0]!;

/** What the dialog starts from. */
interface Start {
  readonly sheet: number;
  /** `null` for a new chart. */
  readonly id: number | null;
  readonly source: ChartSource;
  readonly was: ChartForm;
  readonly block: Block | null;
  readonly split: Split;
}

const parse = <T>(json: string, otherwise: T): T => (json ? (JSON.parse(json) as T) : otherwise);

const valuesOf = (host: FeatureHost, sheet: number): ValuesOf => (formulas) =>
  parse<readonly ChartRef[]>(host.backend.chartValues!(sheet, formulas), []);

const isDate = (ref: ChartRef | undefined): boolean =>
  typeof ref?.v?.find((v) => v !== null) === 'number' && /[dmy]/i.test((ref.fmt ?? '').replace(/"[^"]*"|\[[^\]]*\]|\\.|General/g, ''));

/** What the first row and column of `block` are. */
function guess(values: ValuesOf, block: Block): Split {
  const { rows, cols } = block;
  const one = (n: number): Block['rows'] => [[n, n]];
  const first = (spans: Block['rows']): Block['rows'] => one(spans[0]![0]);
  const second = (spans: Block['rows']): Block['rows'] => {
    const [from, to] = spans[0]!;
    return one(from < to ? from + 1 : (spans[1]?.[0] ?? from));
  };
  const [below, beside] = values([
    blockFormula({ ...block, rows: second(rows), cols: first(cols) }),
    blockFormula({ ...block, rows: first(rows), cols: second(cols) }),
  ]);
  return guessSplit(blockTable(block, values), { column: isDate(below), row: isDate(beside) });
}

/** The selected cells, or the data around a single one. */
function selectedBlock(host: FeatureHost): Block | null {
  const sheet = quoteSheet(host.backend.listSheets()[host.sheet]!.name);
  if (host.selections.length > 1) {
    const last = host.backend.getLastUsedCell(host.sheet);
    const parts = host.selections.map((range) =>
      formatRangeAddress({ ...range, endRow: Math.max(range.startRow, Math.min(range.endRow, last.row)), endCol: Math.max(range.startCol, Math.min(range.endCol, last.col)) }),
    );
    const block = parseBlock(parts.join(','), sheet);
    if (block) return block;
  }
  const block = parseBlock(formatRangeAddress(selectedTable(host).range), sheet);
  const values = block && valuesOf(host, host.sheet)([blockFormula(block)])[0]?.v;
  return values?.some((v) => v !== null) ? block : null;
}

const NEW: ChartForm = { kind: 'other', smooth: false, title: '', xTitle: '', yTitle: '', legend: '', labels: '', series: [] };

function startNew(host: FeatureHost): Start {
  const block = selectedBlock(host);
  const split = block ? guess(valuesOf(host, host.sheet), block) : { byColumn: true, names: true, cats: true };
  return { sheet: host.sheet, id: null, source: blankChart(parse<ChartSource | null>(host.backend.getChart!(host.sheet, 0), null)?.theme ?? []), was: NEW, block, split };
}

/** The settings of a new chart that nobody has chosen yet. */
function suggested(kind: ChartKind, series: readonly SeriesForm[], values: ValuesOf): Pick<ChartForm, 'title' | 'legend' | 'labels'> {
  const alone = series.length === 1 || kind === 'pie';
  const name = alone && series[0]?.name ? values([series[0].name])[0]?.v?.find((v) => v !== null) : undefined;
  return { title: name === undefined || Array.isArray(name) ? '' : String(name), legend: alone && !isRound(kind) ? '' : 'b', labels: kind === 'pie' ? 'percent' : '' };
}

/** Beside the data where the user can see it, else in the middle of what is on show. */
function placeFor(host: FeatureHost, block: Block | null): DrawingRect {
  const { backend, sheet } = host;
  const view = host.visibleArea?.() ?? { x: 0, y: 0, w: 1e9, h: 1e9 };
  const w = Math.min(SIZE.w, Math.max(200, view.w - 24));
  const h = Math.min(SIZE.h, Math.max(130, view.h - 24));
  let [x, y] = [view.x + (view.w - w) / 2, view.y + (view.h - h) / 2];
  if (block && block.sheet === quoteSheet(backend.listSheets()[sheet]!.name)) {
    const before = (count: number, size: (i: number) => number): number => {
      let sum = 0;
      for (let i = 0; i < count && sum < view.x + view.y + view.w + view.h; i += 1) sum += size(i);
      return sum;
    };
    const right = before(block.cols[block.cols.length - 1]![1] + 1, (c) => (backend.isColHidden(sheet, c) ? 0 : backend.getColWidthPx(sheet, c))) + 24;
    const top = before(block.rows[0]![0], (r) => (backend.isRowHidden(sheet, r) ? 0 : backend.getRowHeightPx(sheet, r)));
    if (right >= view.x && right + w <= view.x + view.w) [x, y] = [right, Math.max(view.y, Math.min(top, view.y + view.h - h))];
  }
  const taken = backend.getSheetDrawings?.(sheet) ?? [];
  while (taken.some((d) => Math.abs(d.xPx - x) < 8 && Math.abs(d.yPx - y) < 8)) [x, y] = [x + 24, y + 24];
  return { x: Math.max(0, Math.round(x)), y: Math.max(0, Math.round(y)), w, h };
}

/** Puts a column chart of the selection on the sheet without asking. */
export function insertChart(host: FeatureHost): void {
  const { sheet, source, was, block, split } = startNew(host);
  if (!block) {
    openChart(host);
    return;
  }
  const values = valuesOf(host, sheet);
  const series = splitBlock(block, split);
  const xml = editChart(source, { ...was, kind: 'column', series, ...suggested('column', series, values) }, values)!;
  const id = host.edit((backend) => backend.setChart!(sheet, null, xml, placeFor(host, block)));
  if (id !== undefined) host.selectDrawing?.(id);
}

/** Asks for a new chart, or about the chart `id` of the open sheet. */
export function openChart(host: FeatureHost, id: number | null = null): void {
  if (id === null) {
    show(host, startNew(host));
    return;
  }
  const { sheet } = host;
  const source = parse<ChartSource | null>(host.backend.getChart!(sheet, id), null);
  const was = source && readForm(source);
  if (!source || !was) return;
  const joined = joinSeries(was.series);
  show(host, { sheet, id, source, was, block: joined?.block ?? null, split: joined?.split ?? { byColumn: true, names: true, cats: true } });
}

/** The control together with its caption. */
const fieldOf = (control: HTMLElement): HTMLElement => control.parentElement!;

function show(host: FeatureHost, { sheet, id, source, was, block: firstBlock, split: firstSplit }: Start): void {
  const { backend } = host;
  const values = valuesOf(host, sheet);
  const ownSheet = quoteSheet(backend.listSheets()[sheet]!.name);
  const textOfBlock = (block: Block | null): string =>
    block ? (block.sheet.replace(/'/g, '') === ownSheet.replace(/'/g, '') ? '' : `${block.sheet}!`) + blockText(block) : '';
  const fresh = id === null;
  let kind: ChartKind = fresh ? 'column' : was.kind;
  let block = firstBlock;
  let split = firstSplit;
  let series: readonly SeriesForm[] = fresh ? (block ? splitBlock(block, split) : []) : was.series;
  /** What a combo draws as lines and on the second axis, by series. */
  const looks = new Map<number, Pick<SeriesForm, 'line' | 'second'>>();
  if (was.kind === 'combo') was.series.forEach(({ line, second }, i) => looks.set(i, { line, second }));
  const touched = new Set<HTMLElement>();
  let read!: () => ChartForm;
  let range!: HTMLInputElement;
  let preview = (): void => undefined;

  host.openDialog({
    title: fresh ? host.say({ vi: 'Chèn biểu đồ', en: 'Insert Chart', zh: '插入图表' }) : host.say({ vi: 'Sửa biểu đồ', en: 'Edit Chart', zh: '编辑图表' }),
    okLabel: fresh ? host.say({ vi: 'Chèn', en: 'Insert', zh: '插入' }) : undefined,
    widthPx: 820,
    onDispose: () => {
      preview = () => undefined;
    },
    build(form) {
      const tiles = kindTiles(host, form.body);
      const columns = document.createElement('div');
      columns.style.cssText = 'display:flex;flex-wrap:wrap;gap:20px;align-items:flex-start';
      form.body.append(columns);
      const part = (css: string): HTMLElement => {
        const element = document.createElement('div');
        element.className = 'rs-dialog-section';
        element.style.cssText = css;
        columns.append(element);
        return element;
      };
      const left = new (form.constructor as typeof DialogForm)(part('flex:1 1 300px;min-width:0'));
      const right = part('flex:1 1 400px;min-width:0;position:sticky;top:0');

      const variant = left.select(host.say({ vi: 'Kiểu', en: 'Type', zh: '子类型' }), []);
      range = left.range(host.say({ vi: 'Vùng dữ liệu', en: 'Data range', zh: '数据区域' }), textOfBlock(block));
      if (!fresh && !block && was.series.length > 0) {
        range.placeholder = host.say({ vi: 'Nhiều vùng, giữ như hiện tại', en: 'Several ranges, kept as they are', zh: '多个区域，保持不变' });
      }
      const direction = left.choice(
        host.say({ vi: 'Mỗi chuỗi dữ liệu là', en: 'Each series is', zh: '每个数据系列为' }),
        [
          ['col', host.say({ vi: 'Một cột', en: 'A column', zh: '一列' })],
          ['row', host.say({ vi: 'Một dòng', en: 'A row', zh: '一行' })],
        ],
        split.byColumn ? 'col' : 'row',
      );
      const byColumn = Array.from(left.body.querySelectorAll<HTMLInputElement>('fieldset input'));
      const topRow = left.check(host.say({ vi: 'Dòng đầu là tiêu đề', en: 'First row holds titles', zh: '首行为标题' }));
      const leftCol = left.check(host.say({ vi: 'Cột đầu là tiêu đề', en: 'First column holds titles', zh: '首列为标题' }));
      const smooth = left.check(host.say({ vi: 'Đường cong trơn', en: 'Smoothed line', zh: '平滑线' }), was.smooth);
      const combo = left.group();

      const title = left.text(host.say({ vi: 'Tiêu đề biểu đồ', en: 'Chart title', zh: '图表标题' }), was.title, 255);
      let xTitle!: HTMLInputElement;
      let yTitle!: HTMLInputElement;
      left.row((row) => {
        xTitle = row.text(host.say({ vi: 'Tiêu đề trục ngang', en: 'Horizontal axis title', zh: '横轴标题' }), was.xTitle, 255);
        yTitle = row.text(host.say({ vi: 'Tiêu đề trục dọc', en: 'Vertical axis title', zh: '纵轴标题' }), was.yTitle, 255);
      });
      let legend!: HTMLSelectElement;
      let labels!: HTMLSelectElement;
      const none = host.say({ vi: 'Không có', en: 'None', zh: '无' });
      left.row((row) => {
        legend = row.select(
          host.say({ vi: 'Chú giải', en: 'Legend', zh: '图例' }),
          [
            ['', none],
            ['r', host.say({ vi: 'Bên phải', en: 'Right', zh: '右侧' })],
            ['b', host.say({ vi: 'Phía dưới', en: 'Bottom', zh: '底部' })],
            ['t', host.say({ vi: 'Phía trên', en: 'Top', zh: '顶部' })],
            ['l', host.say({ vi: 'Bên trái', en: 'Left', zh: '左侧' })],
            ...(was.legend === 'tr' ? [['tr', host.say({ vi: 'Góc trên bên phải', en: 'Top right', zh: '右上角' })] as const] : []),
          ],
          was.legend,
        );
        labels = row.select(host.say({ vi: 'Nhãn dữ liệu', en: 'Data labels', zh: '数据标签' }), []);
      });

      const canvas = document.createElement('canvas');
      canvas.style.cssText = `display:block;width:100%;aspect-ratio:${SIZE.w}/${SIZE.h};border-radius:var(--rs-radius-sm)`;
      canvas.setAttribute('role', 'img');
      canvas.setAttribute('aria-label', host.say({ vi: 'Xem trước biểu đồ', en: 'Chart preview', zh: '图表预览' }));
      right.append(canvas);
      const note = new (form.constructor as typeof DialogForm)(right).note('');

      const options = (select: HTMLSelectElement, list: readonly (readonly [string, string])[], value: string): void => {
        select.replaceChildren(...list.map(([key, text]) => new Option(text, key)));
        select.value = value;
        if (select.selectedIndex < 0) select.selectedIndex = 0;
      };
      const labelOptions = (value: string): void => {
        const of = host.say({ vi: 'Giá trị', en: 'Value', zh: '值' });
        const share = host.say({ vi: 'Phần trăm', en: 'Percentage', zh: '百分比' });
        options(
          labels,
          [
            ['', none],
            ['value', of],
            ...(isRound(kind)
              ? ([
                  ['percent', share],
                  ['name-percent', host.say({ vi: 'Tên và phần trăm', en: 'Name and percentage', zh: '名称和百分比' })],
                ] as const)
              : []),
            ...(was.labels === 'other' ? [['other', host.say({ vi: 'Giữ như hiện tại', en: 'Keep as is', zh: '保持不变' })] as const] : []),
          ],
          // Only a pie has shares to show.
          !isRound(kind) && value.endsWith('percent') ? 'value' : value,
        );
      };

      read = () => ({
        kind,
        smooth: smooth.checked,
        title: title.value.trim() === was.title.replace(/\n/g, '') ? was.title : title.value.trim(),
        xTitle: xTitle.value.trim(),
        yTitle: yTitle.value.trim(),
        legend: legend.value,
        labels: labels.value as ChartForm['labels'],
        series: kind === 'combo' ? series.map((s, i) => ({ ...s, ...looks.get(i) })) : series,
      });

      const syncChecks = (): void => {
        topRow.checked = split.byColumn ? split.names : split.cats;
        leftCol.checked = split.byColumn ? split.cats : split.names;
        for (const input of byColumn) input.checked = input.value === (split.byColumn ? 'col' : 'row');
      };
      const resplit = (): void => {
        if (block) series = splitBlock(block, split);
      };
      /** Shows the fields that the chosen kind has, and what is still up to the dialog. */
      const sync = (): void => {
        tiles.mark(familyOf(kind));
        const variants = VARIANTS[familyOf(kind) as Family] ?? [];
        fieldOf(variant).hidden = variants.length === 0;
        options(variant, variants.map(([key, text]) => [key, host.say(text)]), kind);
        const round = isRound(kind);
        fieldOf(xTitle).parentElement!.hidden = round;
        fieldOf(smooth).hidden = !/^(line|scatter-lines)/.test(kind);
        labelOptions(labels.value);
        for (const input of [topRow, leftCol, ...byColumn]) input.disabled = block === null;
        if (fresh) {
          const auto = suggested(kind, series, values);
          if (!touched.has(title)) title.value = auto.title;
          if (!touched.has(legend)) legend.value = auto.legend;
          if (!touched.has(labels)) labelOptions(auto.labels);
        }
        combo.clear();
        if (kind === 'combo') comboFields(host, combo.form, series, values, looks, preview);
        const over = series.length > 1 && kind === 'pie';
        note.textContent = over
          ? host.say({ vi: 'Biểu đồ tròn chỉ vẽ chuỗi dữ liệu đầu tiên.', en: 'A pie chart shows the first series only.', zh: '饼图仅显示第一个数据系列。' })
          : '';
        note.hidden = !over;
        preview();
      };

      let frame = 0;
      preview = () => {
        cancelAnimationFrame(frame);
        frame = requestAnimationFrame(() => paintPreview(host, canvas, source, read(), values));
      };

      tiles.onPick((family) => {
        kind = VARIANTS[family]?.[0]![0] ?? (family as ChartKind);
        // A chart that was all columns or all lines would look the same as a combo.
        if (kind === 'combo' && looks.size === 0 && series.every((one) => one.line === series[0]!.line)) {
          series.forEach((one, i) => looks.set(i, { line: i >= Math.ceil(series.length / 2), second: one.second }));
        }
        sync();
      });
      variant.addEventListener('change', () => {
        kind = variant.value as ChartKind;
        sync();
      });
      range.addEventListener('input', () => {
        // Cells picked on another sheet come without its name.
        const on = quoteSheet(backend.listSheets()[host.sheet]!.name);
        block = parseBlock(range.value, on);
        if (block && host.sheet !== sheet && !range.value.includes('!')) range.value = textOfBlock(block);
        if (!block) {
          if (!range.value.trim() && !fresh) series = was.series;
          return preview();
        }
        split = guess(values, block);
        resplit();
        syncChecks();
        sync();
      });
      direction.onChange(() => {
        // The titles stay where they are; what they name changes places.
        split = { byColumn: direction.value === 'col', names: split.cats, cats: split.names };
        resplit();
        syncChecks();
        sync();
      });
      for (const check of [topRow, leftCol]) {
        check.addEventListener('change', () => {
          split = split.byColumn ? { ...split, names: topRow.checked, cats: leftCol.checked } : { ...split, names: leftCol.checked, cats: topRow.checked };
          resplit();
          sync();
        });
      }
      for (const input of [smooth, title, xTitle, yTitle, legend, labels]) {
        input.addEventListener('input', () => {
          touched.add(input);
          preview();
        });
      }
      syncChecks();
      labelOptions(was.labels);
      sync();
    },
    submit() {
      const now = read();
      if (!block && (fresh || range.value.trim())) {
        return host.say({
          vi: 'Nhập vùng dữ liệu, ví dụ A1:C10 hoặc A1:A10,C1:C10.',
          en: 'Enter the data range, for example A1:C10 or A1:A10,C1:C10.',
          zh: '请输入数据区域，例如 A1:C10 或 A1:A10,C1:C10。',
        });
      }
      if (JSON.stringify(now) === JSON.stringify(was)) return undefined;
      const xml = editChart(source, now, values)!;
      const at = fresh ? placeFor(host, block) : null;
      const made = editFromDialog(host, (b) => b.setChart!(sheet, id, xml, at));
      if (made !== undefined && host.sheet === sheet) host.selectDrawing?.(made);
      return undefined;
    },
  });
}

function kindTiles(host: FeatureHost, body: HTMLElement): { mark(family: string): void; onPick(run: (family: Family) => void): void } {
  const row = document.createElement('div');
  row.setAttribute('role', 'group');
  row.setAttribute('aria-label', host.say({ vi: 'Loại biểu đồ', en: 'Chart type', zh: '图表类型' }));
  row.style.cssText = 'display:grid;grid-template-columns:repeat(auto-fit,minmax(84px,1fr));gap:8px';
  let pick = (_: Family): void => undefined;
  const tiles = FAMILIES.map(([family, name, path]) => {
    const tile = document.createElement('button');
    tile.type = 'button';
    tile.className = 'rs-btn rs-btn-secondary';
    tile.dataset['kind'] = family;
    tile.style.cssText = 'display:flex;flex-direction:column;gap:4px;height:auto;padding:8px 4px;white-space:normal';
    tile.innerHTML = `<svg width="28" height="28" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="${path}"/></svg>`;
    const caption = document.createElement('span');
    caption.textContent = host.say(name);
    tile.append(caption);
    tile.addEventListener('click', () => pick(family));
    row.append(tile);
    return tile;
  });
  body.append(row);
  return {
    mark: (family) => tiles.forEach((tile) => tile.setAttribute('aria-pressed', String(tile.dataset['kind'] === family))),
    onPick: (run) => {
      pick = run;
    },
  };
}

/** For each series of a combo: columns or a line, and on which axis. */
function comboFields(
  host: FeatureHost,
  form: DialogForm,
  series: readonly SeriesForm[],
  values: ValuesOf,
  looks: Map<number, Pick<SeriesForm, 'line' | 'second'>>,
  changed: () => void,
): void {
  const shown = series.slice(0, 12);
  const names = values(shown.map((s) => s.name || s.vals)).map((ref, i) => (shown[i]!.name && ref.v ? ref.v.filter((v) => v !== null).join(' ') : ''));
  shown.forEach((one, i) => {
    form.row((row) => {
      const look = { line: one.line, second: one.second, ...looks.get(i) };
      looks.set(i, look);
      const as = row.select(
        names[i] || `${host.say({ vi: 'Chuỗi', en: 'Series', zh: '系列' })} ${i + 1}`,
        [
          ['column', host.say({ vi: 'Cột', en: 'Column', zh: '柱形' })],
          ['line', host.say({ vi: 'Đường', en: 'Line', zh: '折线' })],
        ],
        look.line ? 'line' : 'column',
      );
      const second = row.check(host.say({ vi: 'Trục phụ', en: 'Secondary axis', zh: '次坐标轴' }), look.second);
      fieldOf(second).style.alignSelf = 'flex-end';
      for (const input of [as, second]) {
        input.addEventListener('change', () => {
          looks.set(i, { line: as.value === 'line', second: second.checked });
          changed();
        });
      }
    });
  });
}

function paintPreview(host: FeatureHost, canvas: HTMLCanvasElement, source: ChartSource, form: ChartForm, values: ValuesOf): void {
  const context = canvas.getContext('2d');
  if (!context) return;
  const ratio = (canvas.clientWidth || SIZE.w) / SIZE.w;
  const scale = ratio * (globalThis.devicePixelRatio || 1);
  canvas.width = Math.round(SIZE.w * scale);
  canvas.height = Math.round(SIZE.h * scale);
  if (form.series.length === 0) return;
  const xml = editChart(source, form, () => []);
  if (!xml) return;
  const refs = values(formulasIn(xml));
  context.scale(scale, scale);
  const dark = canvas.closest('[data-rs-theme]')?.getAttribute('data-rs-theme') === 'dark';
  drawChart(context as Pen, JSON.stringify({ ...source, xml, refs }), SIZE.w, SIZE.h, (code, list) => host.backend.formatValues?.(code, list) ?? list.map(String), { dark });
}
