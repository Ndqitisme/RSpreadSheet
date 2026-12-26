/** The dialog for one conditional format, and how a rule is described. Licensed under MIT OR Apache-2.0. */

import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';
import type {
  ConditionalFormat,
  ConditionalFormatRule,
  RuleIcons,
  RulePoint,
  RuleStyle,
} from '../rules.js';
import { ruleIconsPicture } from '../rule-icons.js';
import type { DialogForm } from './dialog.js';
import { editOrThrow, type FeatureHost, type Localized } from './feature.js';
import { OPERATORS, takesTwoValues } from './operators.js';
import { formatRanges, parseRanges } from './ranges.js';

type Kind = ConditionalFormatRule['kind'];
type Options<T extends string = string> = readonly (readonly [T, Localized])[];
type RuleOf<K extends Kind> = Extract<ConditionalFormatRule, { readonly kind: K }>;
/** A rule without what every kind has, as read from the fields of its kind. */
type Condition = { readonly kind: Kind } & Record<string, unknown>;

const KINDS: Options<Kind> = [
  ['cellValue', { vi: 'Giá trị ô', en: 'Cell value' }],
  ['text', { vi: 'Văn bản', en: 'Specific text' }],
  ['timePeriod', { vi: 'Ngày diễn ra', en: 'Dates occurring' }],
  ['blanks', { vi: 'Ô trống', en: 'Blanks' }],
  ['noBlanks', { vi: 'Ô không trống', en: 'No blanks' }],
  ['errors', { vi: 'Ô có lỗi', en: 'Errors' }],
  ['noErrors', { vi: 'Ô không có lỗi', en: 'No errors' }],
  ['duplicates', { vi: 'Giá trị trùng lặp', en: 'Duplicate values' }],
  ['unique', { vi: 'Giá trị duy nhất', en: 'Unique values' }],
  ['top', { vi: 'Giá trị cao nhất hoặc thấp nhất', en: 'Top or bottom ranked values' }],
  ['average', { vi: 'Trên hoặc dưới trung bình', en: 'Above or below average' }],
  ['dataBar', { vi: 'Thanh dữ liệu', en: 'Data bar' }],
  ['colorScale', { vi: 'Thang màu', en: 'Color scale' }],
  ['iconSet', { vi: 'Bộ biểu tượng', en: 'Icon set' }],
  ['formula', { vi: 'Công thức', en: 'Formula' }],
];

const TEXT_OPERATORS: Options<RuleOf<'text'>['operator']> = [
  ['contains', { vi: 'chứa', en: 'containing' }],
  ['notContains', { vi: 'không chứa', en: 'not containing' }],
  ['beginsWith', { vi: 'bắt đầu bằng', en: 'beginning with' }],
  ['endsWith', { vi: 'kết thúc bằng', en: 'ending with' }],
];

const PERIODS: Options = [
  ['yesterday', { vi: 'Hôm qua', en: 'Yesterday' }],
  ['today', { vi: 'Hôm nay', en: 'Today' }],
  ['tomorrow', { vi: 'Ngày mai', en: 'Tomorrow' }],
  ['last7Days', { vi: '7 ngày qua', en: 'In the last 7 days' }],
  ['lastWeek', { vi: 'Tuần trước', en: 'Last week' }],
  ['thisWeek', { vi: 'Tuần này', en: 'This week' }],
  ['nextWeek', { vi: 'Tuần sau', en: 'Next week' }],
  ['lastMonth', { vi: 'Tháng trước', en: 'Last month' }],
  ['thisMonth', { vi: 'Tháng này', en: 'This month' }],
  ['nextMonth', { vi: 'Tháng sau', en: 'Next month' }],
];

/** `below,orEqual,stdDev` */
const AVERAGES: Options = [
  ['false,false,0', { vi: 'Trên trung bình', en: 'Above average' }],
  ['true,false,0', { vi: 'Dưới trung bình', en: 'Below average' }],
  ['false,true,0', { vi: 'Bằng hoặc trên trung bình', en: 'Equal to or above average' }],
  ['true,true,0', { vi: 'Bằng hoặc dưới trung bình', en: 'Equal to or below average' }],
  ...[1, 2, 3].flatMap((n): Options => [
    [`false,false,${n}`, { vi: `Trên trung bình ${n} độ lệch chuẩn`, en: `${n} std dev above average` }],
    [`true,false,${n}`, { vi: `Dưới trung bình ${n} độ lệch chuẩn`, en: `${n} std dev below average` }],
  ]),
];

const POINT_TYPES: Options<RulePoint['type']> = [
  ['min', { vi: 'Giá trị thấp nhất', en: 'Lowest value' }],
  ['max', { vi: 'Giá trị cao nhất', en: 'Highest value' }],
  ['number', { vi: 'Số', en: 'Number' }],
  ['percent', { vi: 'Phần trăm', en: 'Percent' }],
  ['percentile', { vi: 'Phân vị', en: 'Percentile' }],
  ['formula', { vi: 'Công thức', en: 'Formula' }],
];

const ICONS: Options<RuleIcons> = [
  ['3Arrows', { vi: '3 mũi tên', en: '3 arrows' }],
  ['3TrafficLights1', { vi: '3 đèn giao thông', en: '3 traffic lights' }],
  ['3Flags', { vi: '3 cờ', en: '3 flags' }],
  ['3Symbols', { vi: '3 ký hiệu', en: '3 symbols' }],
  ['4Arrows', { vi: '4 mũi tên', en: '4 arrows' }],
  ['4Rating', { vi: '4 mức xếp hạng', en: '4 ratings' }],
  ['4TrafficLights', { vi: '4 đèn giao thông', en: '4 traffic lights' }],
  ['5Arrows', { vi: '5 mũi tên', en: '5 arrows' }],
  ['5Quarters', { vi: '5 phần tư', en: '5 quarters' }],
  ['5Rating', { vi: '5 mức xếp hạng', en: '5 ratings' }],
];

const [RED, YELLOW, GREEN, WHITE] = ['#F8696B', '#FFEB84', '#63BE7B', '#FFFFFF'];
/** Colors from the lowest value to the highest. */
const SCALES: readonly (readonly [Localized, readonly string[]])[] = [
  [{ vi: 'Đỏ – Vàng – Xanh lá', en: 'Red – Yellow – Green' }, [RED, YELLOW, GREEN]],
  [{ vi: 'Xanh lá – Vàng – Đỏ', en: 'Green – Yellow – Red' }, [GREEN, YELLOW, RED]],
  [{ vi: 'Đỏ – Trắng – Xanh lá', en: 'Red – White – Green' }, [RED, WHITE, GREEN]],
  [{ vi: 'Xanh lá – Trắng – Đỏ', en: 'Green – White – Red' }, [GREEN, WHITE, RED]],
  [{ vi: 'Trắng – Đỏ', en: 'White – Red' }, [WHITE, RED]],
  [{ vi: 'Trắng – Xanh lá', en: 'White – Green' }, [WHITE, GREEN]],
  [{ vi: 'Vàng – Xanh lá', en: 'Yellow – Green' }, [YELLOW, GREEN]],
];

/** The formats Excel offers first. */
const STYLES: readonly (readonly [Localized, RuleStyle])[] = [
  [{ vi: 'Nền đỏ nhạt, chữ đỏ đậm', en: 'Light red fill with dark red text' }, { bgColor: '#FFC7CE', fgColor: '#9C0006' }],
  [{ vi: 'Nền vàng, chữ vàng đậm', en: 'Yellow fill with dark yellow text' }, { bgColor: '#FFEB9C', fgColor: '#9C5700' }],
  [{ vi: 'Nền xanh lá, chữ xanh lá đậm', en: 'Green fill with dark green text' }, { bgColor: '#C6EFCE', fgColor: '#006100' }],
  [{ vi: 'Nền đỏ nhạt', en: 'Light red fill' }, { bgColor: '#FFC7CE' }],
  [{ vi: 'Chữ đỏ', en: 'Red text' }, { fgColor: '#9C0006' }],
];

function scalePoints(colors: readonly string[]): readonly RulePoint[] {
  return colors.map((color, i) =>
    i === 0
      ? { type: 'min', color }
      : i === colors.length - 1
        ? { type: 'max', color }
        : { type: 'percentile', value: '50', color },
  );
}

function iconPoints(icons: string): readonly RulePoint[] {
  const count = Number(icons[0]);
  return Array.from({ length: count }, (_, i) => ({
    type: 'percent',
    value: String(Math.round((100 * i) / count)),
    orEqual: true,
  }));
}

const labelOf = (options: Options, id: string): Localized => {
  const option = options.find(([value]) => value === id);
  return option ? option[1] : { vi: id, en: id };
};

/* ----------------------------------------------------------------------------
 * Fields of each kind: they show `rule` and return how to read them
 * -------------------------------------------------------------------------- */

type ReadFields = () => Condition;

function conditionFields(host: FeatureHost, form: DialogForm, kind: Kind, rule: ConditionalFormatRule): ReadFields {
  const say = (text: Localized): string => host.say(text);
  const pick = <T extends string>(on: DialogForm, label: Localized, options: Options<T>, value?: T) =>
    on.select(say(label), options.map(([id, text]) => [id, say(text)] as const), value);
  const valueLabel = { vi: 'Giá trị', en: 'Value' };

  /** What `value` means: a number, a share of the range or a formula. */
  const pointFields = (on: DialogForm, label: Localized, point: RulePoint, types = POINT_TYPES) => {
    const type = pick(on, label, types, point.type);
    const value = on.text(say(valueLabel), point.value);
    const sync = (): void => {
      value.disabled = type.value === 'min' || type.value === 'max';
    };
    type.addEventListener('change', sync);
    sync();
    return (): RulePoint => ({
      type: type.value as RulePoint['type'],
      ...(!value.disabled && { value: value.value }),
    });
  };

  switch (kind) {
    case 'cellValue': {
      const old = rule.kind === kind ? rule : undefined;
      const operator = pick(form, { vi: 'Điều kiện', en: 'Condition' }, OPERATORS, old?.operator);
      let value1: HTMLInputElement | undefined;
      let value2: HTMLInputElement | undefined;
      const redraw = form.section((part) =>
        void part.row((row) => {
          const two = takesTwoValues(operator.value);
          const label = two ? { vi: 'Tối thiểu', en: 'Minimum' } : valueLabel;
          value1 = row.text(say(label), value1?.value ?? old?.formula1);
          value2 = two ? row.text(say({ vi: 'Tối đa', en: 'Maximum' }), value2?.value ?? old?.formula2) : undefined;
        }),
      );
      operator.addEventListener('change', redraw);
      return () => ({ kind, operator: operator.value, formula1: value1?.value, formula2: value2?.value });
    }
    case 'text': {
      const old = rule.kind === kind ? rule : undefined;
      const operator = pick(form, { vi: 'Điều kiện', en: 'Condition' }, TEXT_OPERATORS, old?.operator);
      const text = form.text(say({ vi: 'Văn bản', en: 'Text' }), old?.text);
      return () => ({ kind, operator: operator.value, text: text.value });
    }
    case 'timePeriod': {
      const old = rule.kind === kind ? rule.period : 'today';
      const period = pick(form, { vi: 'Khoảng thời gian', en: 'Period' }, PERIODS, old);
      return () => ({ kind, period: period.value });
    }
    case 'top': {
      const old = rule.kind === kind ? rule : { rank: 10, percent: false, bottom: false };
      let bottom: HTMLSelectElement;
      let rank: HTMLInputElement;
      form.row((row) => {
        const ends: Options = [
          ['false', { vi: 'Cao nhất', en: 'Top' }],
          ['true', { vi: 'Thấp nhất', en: 'Bottom' }],
        ];
        bottom = pick(row, { vi: 'Xếp hạng', en: 'Rank' }, ends, String(old.bottom));
        rank = row.text(say({ vi: 'Số lượng', en: 'Count' }), String(old.rank), 4);
        rank.inputMode = 'numeric';
      });
      const percent = form.check(
        say({ vi: 'Tính theo % của vùng áp dụng', en: '% of the selected range' }), old.percent,
      );
      return () => ({ kind, rank: rank.value, percent: percent.checked, bottom: bottom.value });
    }
    case 'average': {
      const old = rule.kind === kind ? `${rule.below},${rule.orEqual},${rule.stdDev}` : undefined;
      const which = pick(form, { vi: 'Tô các giá trị', en: 'Format values that are' }, AVERAGES, old);
      return () => {
        const [below, orEqual, stdDev] = which.value.split(',');
        return { kind, below, orEqual, stdDev };
      };
    }
    case 'formula': {
      const formula = form.text(
        say({ vi: 'Công thức', en: 'Formula' }), rule.kind === kind ? rule.formula1 : '',
      );
      form.note(
        say({
          vi: 'Ô được định dạng khi công thức trả về TRUE. Viết công thức cho ô hiện hành, ví dụ =$A1>100.',
          en: 'A cell is formatted when the formula returns TRUE. Write it for the active cell, such as =$A1>100.',
        }),
      );
      return () => ({ kind, formula1: formula.value });
    }
    case 'dataBar': {
      const old = rule.kind === kind ? rule : undefined;
      const color = form.color(say({ vi: 'Màu thanh', en: 'Bar color' }), old?.color ?? '#638EC6');
      const ends = [
        [{ vi: 'Thanh ngắn nhất', en: 'Shortest bar' }, old?.points[0] ?? { type: 'min' }],
        [{ vi: 'Thanh dài nhất', en: 'Longest bar' }, old?.points[1] ?? { type: 'max' }],
      ] as const;
      const reads: (() => RulePoint)[] = [];
      for (const [label, point] of ends) form.row((row) => void reads.push(pointFields(row, label, point)));
      const barOnly = form.check(say({ vi: 'Chỉ hiện thanh', en: 'Show bar only' }), old?.showValue === false);
      return () => ({ kind, color: color.value, showValue: !barOnly.checked, points: reads.map((read) => read()) });
    }
    case 'colorScale': {
      let points = rule.kind === kind ? rule.points : scalePoints(SCALES[0]![1]);
      const colorsOf = (list: readonly RulePoint[]): string => list.map((p) => p.color?.toUpperCase()).join();
      const presets: Options = [
        ...SCALES.map(([text, colors]) => [colors.join(), text] as const),
        ['', { vi: 'Màu tùy chỉnh', en: 'Custom colors' }],
      ];
      const known = presets.some(([id]) => id === colorsOf(points)) ? colorsOf(points) : '';
      const preset = pick(form, { vi: 'Mẫu màu', en: 'Colors' }, presets, known);
      let reads: (() => RulePoint)[] = [];
      const redraw = form.section((part) => {
        reads = points.map((point, i) => {
          let read: () => RulePoint;
          part.row((row) => {
            const label =
              i === 0
                ? { vi: 'Thấp nhất', en: 'Minimum' }
                : i === points.length - 1
                  ? { vi: 'Cao nhất', en: 'Maximum' }
                  : { vi: 'Ở giữa', en: 'Midpoint' };
            const readPoint = pointFields(row, label, point);
            const color = row.color(say({ vi: 'Màu', en: 'Color' }), point.color ?? WHITE);
            color.addEventListener('input', () => (preset.value = ''));
            read = () => ({ ...readPoint(), color: color.value });
          });
          return read!;
        });
      });
      preset.addEventListener('change', () => {
        if (preset.value) points = scalePoints(preset.value.split(','));
        redraw();
      });
      return () => ({ kind, points: reads.map((read) => read()) });
    }
    case 'iconSet': {
      const old = rule.kind === kind ? rule : undefined;
      const icons = pick(form, { vi: 'Kiểu biểu tượng', en: 'Icon style' }, ICONS, old?.icons);
      let reads: (() => RulePoint)[] = [];
      const levels = document.createElement('div');
      const showIcons = (): void =>
        levels.replaceChildren(
          say({ vi: 'Từ mức 1 (thấp nhất): ', en: 'From level 1 (lowest): ' }),
          ruleIconsPicture(icons.value as RuleIcons, reverse.checked),
        );
      const redraw = form.section((part) => {
        const points = icons.value === old?.icons ? old.points : iconPoints(icons.value);
        reads = points.slice(1).map((point, i) => {
          let read: () => RulePoint;
          part.row((row) => {
            const comparisons: Options = [
              ['true', { vi: '≥', en: '≥' }],
              ['false', { vi: '>', en: '>' }],
            ];
            const orEqual = pick(
              row, { vi: `Mức ${i + 2} khi giá trị`, en: `Level ${i + 2} when value is` }, comparisons, String(point.orEqual),
            );
            const readPoint = pointFields(row, { vi: 'So với', en: 'Type' }, point, POINT_TYPES.slice(2));
            read = () => ({ ...readPoint(), orEqual: orEqual.value === 'true' });
          });
          return read!;
        });
        reads.unshift(() => points[0]!);
      });
      icons.addEventListener('change', redraw);
      const reverse = form.check(say({ vi: 'Đảo thứ tự biểu tượng', en: 'Reverse icon order' }), old?.reverse);
      levels.className = 'rs-rule-icons';
      form.body.insertBefore(levels, form.body.children[1]!);
      for (const field of [icons, reverse]) field.addEventListener('change', showIcons);
      showIcons();
      const iconOnly = form.check(say({ vi: 'Chỉ hiện biểu tượng', en: 'Show icon only' }), old?.showValue === false);
      return () => ({
        kind,
        icons: icons.value,
        reverse: reverse.checked,
        showValue: !iconOnly.checked,
        points: reads.map((read) => read()),
      });
    }
    default:
      return () => ({ kind });
  }
}

function styleFields(host: FeatureHost, form: DialogForm, style: RuleStyle): () => RuleStyle {
  const same = (preset: RuleStyle): boolean =>
    (['bold', 'italic', 'underline', 'strike', 'fgColor', 'bgColor'] as const).every(
      (key) => (preset[key] ?? false) === (style[key] ?? false),
    );
  const known = STYLES.findIndex(([, preset]) => same(preset));
  const preset = form.select(
    host.say({ vi: 'Định dạng', en: 'Format with' }),
    [
      ...STYLES.map(([text], i) => [String(i), host.say(text)] as const),
      ['-1', host.say({ vi: 'Định dạng tùy chỉnh', en: 'Custom format' })],
    ],
    String(known),
  );
  let read: () => RuleStyle;
  const sample = document.createElement('div');
  const refresh = (): void => paintSample(sample, read());
  const redraw = form.section((part) => {
    const chosen = STYLES[Number(preset.value)]?.[1];
    if (chosen) {
      read = () => chosen;
      return;
    }
    const colorField = (label: Localized, value: string | undefined, fallback: string) => {
      let on: HTMLInputElement;
      let color: HTMLInputElement;
      part.row((row) => {
        on = row.check(host.say(label), value !== undefined);
        color = row.color('', value ?? fallback);
        color.setAttribute('aria-label', host.say(label));
        color.addEventListener('input', () => (on.checked = true));
      });
      return () => (on.checked ? color.value.toUpperCase() : undefined);
    };
    const fill = colorField({ vi: 'Màu nền', en: 'Fill color' }, style.bgColor, '#FFEB9C');
    const text = colorField({ vi: 'Màu chữ', en: 'Text color' }, style.fgColor, '#9C0006');
    const marks: (readonly [keyof RuleStyle, HTMLInputElement])[] = [];
    part.row((row) => {
      const names = [
        ['bold', { vi: 'Đậm', en: 'Bold' }],
        ['italic', { vi: 'Nghiêng', en: 'Italic' }],
        ['underline', { vi: 'Gạch chân', en: 'Underline' }],
        ['strike', { vi: 'Gạch ngang', en: 'Strikethrough' }],
      ] as const;
      for (const [key, label] of names) marks.push([key, row.check(host.say(label), style[key] === true)]);
    });
    read = () => ({
      bgColor: fill(),
      fgColor: text(),
      // A file can state that text is not bold; leave that as it is.
      ...Object.fromEntries(
        marks.map(([key, box]) => [key, box.checked || (style[key] === false ? false : undefined)]),
      ),
    });
    part.body.addEventListener('input', refresh);
  });
  preset.addEventListener('change', () => {
    redraw();
    refresh();
  });
  form.body.append(sample);
  refresh();
  return () => read();
}

const SAMPLE_TEXT = 'AaBbYyZz 123';

function paintSample(el: HTMLElement, style: RuleStyle): void {
  el.className = 'rs-rule-sample';
  el.textContent = SAMPLE_TEXT;
  el.style.cssText = '';
  if (style.bgColor) el.style.background = style.bgColor;
  if (style.fgColor) el.style.color = style.fgColor;
  if (style.bold) el.style.fontWeight = '700';
  if (style.italic) el.style.fontStyle = 'italic';
  el.style.textDecoration = [style.underline && 'underline', style.strike && 'line-through'].filter(Boolean).join(' ');
}

/** Shows what a rule does to a cell. */
export function ruleSample(rule: ConditionalFormatRule): HTMLElement {
  const el = document.createElement('div');
  if ('style' in rule) {
    paintSample(el, rule.style);
    return el;
  }
  el.className = 'rs-rule-sample';
  if (rule.kind === 'colorScale') {
    el.style.background = `linear-gradient(to right, ${rule.points.map((p) => p.color).join()})`;
  } else if (rule.kind === 'dataBar') {
    el.style.background = `linear-gradient(to right, ${rule.color} 65%, transparent 65%)`;
  } else {
    el.append(ruleIconsPicture(rule.icons, rule.reverse));
  }
  return el;
}

/** One line saying which cells a rule picks. */
export function describeRule(host: FeatureHost, rule: ConditionalFormatRule): string {
  const kind = host.say(labelOf(KINDS, rule.kind));
  switch (rule.kind) {
    case 'cellValue': {
      const and = host.say({ vi: 'và', en: 'and' });
      const values = rule.formula2 === undefined ? rule.formula1 : `${rule.formula1} ${and} ${rule.formula2}`;
      return `${kind} ${host.say(labelOf(OPERATORS, rule.operator))} ${values}`;
    }
    case 'text':
      return `${kind} ${host.say(labelOf(TEXT_OPERATORS, rule.operator))} "${rule.text}"`;
    case 'timePeriod':
      return `${kind}: ${host.say(labelOf(PERIODS, rule.period)).toLowerCase()}`;
    case 'top': {
      const count = `${rule.rank}${rule.percent ? '%' : ''}`;
      return host.say(
        rule.bottom
          ? { vi: `${count} giá trị thấp nhất`, en: `Bottom ${count}` }
          : { vi: `${count} giá trị cao nhất`, en: `Top ${count}` },
      );
    }
    case 'average':
      return host.say(labelOf(AVERAGES, `${rule.below},${rule.orEqual},${rule.stdDev}`));
    case 'formula':
      return `${kind}: ${rule.formula1}`;
    case 'iconSet':
      return `${kind}: ${host.say(labelOf(ICONS, rule.icons))}`;
    default:
      return kind;
  }
}

/* ----------------------------------------------------------------------------
 * The dialog
 * -------------------------------------------------------------------------- */

const NEW_RULE: ConditionalFormatRule = {
  kind: 'cellValue',
  operator: 'greaterThan',
  formula1: '',
  stopIfTrue: false,
  style: STYLES[0]![1],
};

/** Edits `old`, or makes a rule for `ranges`. `done` runs when the dialog closes, saved or not. */
export function openRuleDialog(
  host: FeatureHost,
  target: ConditionalFormat | { readonly ranges: readonly CellRange[]; readonly at: CellCoord },
  done?: () => void,
): void {
  const { sheet } = host;
  const old = 'id' in target ? target : null;
  const rule = old ?? NEW_RULE;
  let kind: HTMLSelectElement;
  let readCondition: ReadFields;
  let readStyle: (() => RuleStyle) | undefined;
  let appliesTo: HTMLInputElement;

  host.openDialog({
    title: host.say(
      old ? { vi: 'Sửa quy tắc định dạng', en: 'Edit formatting rule' } : { vi: 'Quy tắc định dạng mới', en: 'New formatting rule' },
    ),
    widthPx: 460,
    build: (form) => {
      kind = form.select(
        host.say({ vi: 'Loại quy tắc', en: 'Rule type' }),
        KINDS.map(([id, text]) => [id, host.say(text)] as const),
        rule.kind,
      );
      const redraw = form.section((part) => {
        readCondition = conditionFields(host, part, kind.value as Kind, rule);
        const drawsItself = ['dataBar', 'colorScale', 'iconSet'].includes(kind.value);
        readStyle = drawsItself
          ? undefined
          : styleFields(host, part, 'style' in rule ? rule.style : STYLES[0]![1]);
      });
      kind.addEventListener('change', redraw);
      appliesTo = form.text(
        host.say({ vi: 'Áp dụng cho', en: 'Applies to' }), formatRanges(target.ranges, host.locale),
      );
    },
    submit: () => {
      const ranges = parseRanges(appliesTo.value);
      if (!ranges) {
        return host.say({
          vi: 'Vùng áp dụng không hợp lệ. Nhập địa chỉ vùng ô, ví dụ =$A$1:$B$10.',
          en: 'The range is not valid. Enter a cell range, such as =$A$1:$B$10.',
        });
      }
      const next = {
        ...readCondition(),
        ...(readStyle && { style: readStyle() }),
        stopIfTrue: rule.stopIfTrue,
      } as unknown as ConditionalFormatRule;
      if (Object.entries(next).some(([key, value]) => /^(formula\d|text|rank)$/.test(key) && value === '')) {
        return host.say({
          vi: 'Nhập đủ giá trị cho điều kiện, sau đó bấm OK.',
          en: 'Fill in every value of the condition, then click OK.',
        });
      }
      editOrThrow(host, (b) => b.setConditionalFormat!(sheet, old?.id ?? null, ranges, next, target.at));
      done?.();
      return undefined;
    },
    cancel: done,
  });
}
