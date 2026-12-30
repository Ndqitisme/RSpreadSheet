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
type StripMeta<T> = T extends unknown ? Omit<T, 'stopIfTrue' | 'style'> : never;
/** A rule without what every kind has, as read from the fields of its kind. */
type Condition = StripMeta<ConditionalFormatRule>;

const KINDS: Options<Kind> = [
  ['cellValue', { vi: 'Giá trị ô', en: 'Cell value', zh: '单元格值' }],
  ['text', { vi: 'Văn bản', en: 'Specific text', zh: '特定文本' }],
  ['timePeriod', { vi: 'Ngày diễn ra', en: 'Dates occurring', zh: '发生日期' }],
  ['blanks', { vi: 'Ô trống', en: 'Blanks', zh: '空值' }],
  ['noBlanks', { vi: 'Ô không trống', en: 'No blanks', zh: '无空值' }],
  ['errors', { vi: 'Ô có lỗi', en: 'Errors', zh: '错误' }],
  ['noErrors', { vi: 'Ô không có lỗi', en: 'No errors', zh: '无错误' }],
  ['duplicates', { vi: 'Giá trị trùng lặp', en: 'Duplicate values', zh: '重复值' }],
  ['unique', { vi: 'Giá trị duy nhất', en: 'Unique values', zh: '唯一值' }],
  ['top', { vi: 'Giá trị cao nhất hoặc thấp nhất', en: 'Top or bottom ranked values', zh: '排名靠前或靠后的数值' }],
  ['average', { vi: 'Trên hoặc dưới trung bình', en: 'Above or below average', zh: '高于或低于平均值' }],
  ['dataBar', { vi: 'Thanh dữ liệu', en: 'Data bar', zh: '数据条' }],
  ['colorScale', { vi: 'Thang màu', en: 'Color scale', zh: '色阶' }],
  ['iconSet', { vi: 'Bộ biểu tượng', en: 'Icon set', zh: '图标集' }],
  ['formula', { vi: 'Công thức', en: 'Formula', zh: '公式' }],
];

const TEXT_OPERATORS: Options<RuleOf<'text'>['operator']> = [
  ['contains', { vi: 'chứa', en: 'containing', zh: '包含' }],
  ['notContains', { vi: 'không chứa', en: 'not containing', zh: '不包含' }],
  ['beginsWith', { vi: 'bắt đầu bằng', en: 'beginning with', zh: '开头是' }],
  ['endsWith', { vi: 'kết thúc bằng', en: 'ending with', zh: '结尾是' }],
];

const PERIODS: Options = [
  ['yesterday', { vi: 'Hôm qua', en: 'Yesterday', zh: '昨天' }],
  ['today', { vi: 'Hôm nay', en: 'Today', zh: '今天' }],
  ['tomorrow', { vi: 'Ngày mai', en: 'Tomorrow', zh: '明天' }],
  ['last7Days', { vi: '7 ngày qua', en: 'In the last 7 days', zh: '最近 7 天' }],
  ['lastWeek', { vi: 'Tuần trước', en: 'Last week', zh: '上周' }],
  ['thisWeek', { vi: 'Tuần này', en: 'This week', zh: '本周' }],
  ['nextWeek', { vi: 'Tuần sau', en: 'Next week', zh: '下周' }],
  ['lastMonth', { vi: 'Tháng trước', en: 'Last month', zh: '上月' }],
  ['thisMonth', { vi: 'Tháng này', en: 'This month', zh: '本月' }],
  ['nextMonth', { vi: 'Tháng sau', en: 'Next month', zh: '下月' }],
];

/** `below,orEqual,stdDev` */
const AVERAGES: Options = [
  ['false,false,0', { vi: 'Trên trung bình', en: 'Above average', zh: '高于平均值' }],
  ['true,false,0', { vi: 'Dưới trung bình', en: 'Below average', zh: '低于平均值' }],
  ['false,true,0', { vi: 'Bằng hoặc trên trung bình', en: 'Equal to or above average', zh: '大于或等于平均值' }],
  ['true,true,0', { vi: 'Bằng hoặc dưới trung bình', en: 'Equal to or below average', zh: '小于或等于平均值' }],
  ...[1, 2, 3].flatMap((n): Options => [
    [`false,false,${n}`, { vi: `Trên trung bình ${n} độ lệch chuẩn`, en: `${n} std dev above average`, zh: `高于平均值 ${n} 个标准差` }],
    [`true,false,${n}`, { vi: `Dưới trung bình ${n} độ lệch chuẩn`, en: `${n} std dev below average`, zh: `低于平均值 ${n} 个标准差` }],
  ]),
];

const POINT_TYPES: Options<RulePoint['type']> = [
  ['min', { vi: 'Giá trị thấp nhất', en: 'Lowest value', zh: '最小值' }],
  ['max', { vi: 'Giá trị cao nhất', en: 'Highest value', zh: '最大值' }],
  ['number', { vi: 'Số', en: 'Number', zh: '数字' }],
  ['percent', { vi: 'Phần trăm', en: 'Percent', zh: '百分比' }],
  ['percentile', { vi: 'Phân vị', en: 'Percentile', zh: '百分点值' }],
  ['formula', { vi: 'Công thức', en: 'Formula', zh: '公式' }],
];

const ICONS: Options<RuleIcons> = [
  ['3Arrows', { vi: '3 mũi tên', en: '3 arrows', zh: '三向箭头' }],
  ['3TrafficLights1', { vi: '3 đèn giao thông', en: '3 traffic lights', zh: '三色交通灯' }],
  ['3Flags', { vi: '3 cờ', en: '3 flags', zh: '三色旗' }],
  ['3Symbols', { vi: '3 ký hiệu', en: '3 symbols', zh: '三个符号' }],
  ['4Arrows', { vi: '4 mũi tên', en: '4 arrows', zh: '四向箭头' }],
  ['4Rating', { vi: '4 mức xếp hạng', en: '4 ratings', zh: '四等级' }],
  ['4TrafficLights', { vi: '4 đèn giao thông', en: '4 traffic lights', zh: '四色交通灯' }],
  ['5Arrows', { vi: '5 mũi tên', en: '5 arrows', zh: '五向箭头' }],
  ['5Quarters', { vi: '5 phần tư', en: '5 quarters', zh: '五个象限图' }],
  ['5Rating', { vi: '5 mức xếp hạng', en: '5 ratings', zh: '五等级' }],
];

const [RED, YELLOW, GREEN, WHITE] = ['#F8696B', '#FFEB84', '#63BE7B', '#FFFFFF'];
/** Colors from the lowest value to the highest. */
const SCALES: readonly (readonly [Localized, readonly string[]])[] = [
  [{ vi: 'Đỏ – Vàng – Xanh lá', en: 'Red – Yellow – Green', zh: '红 – 黄 – 绿' }, [RED, YELLOW, GREEN]],
  [{ vi: 'Xanh lá – Vàng – Đỏ', en: 'Green – Yellow – Red', zh: '绿 – 黄 – 红' }, [GREEN, YELLOW, RED]],
  [{ vi: 'Đỏ – Trắng – Xanh lá', en: 'Red – White – Green', zh: '红 – 白 – 绿' }, [RED, WHITE, GREEN]],
  [{ vi: 'Xanh lá – Trắng – Đỏ', en: 'Green – White – Red', zh: '绿 – 白 – 红' }, [GREEN, WHITE, RED]],
  [{ vi: 'Trắng – Đỏ', en: 'White – Red', zh: '白 – 红' }, [WHITE, RED]],
  [{ vi: 'Trắng – Xanh lá', en: 'White – Green', zh: '白 – 绿' }, [WHITE, GREEN]],
  [{ vi: 'Vàng – Xanh lá', en: 'Yellow – Green', zh: '黄 – 绿' }, [YELLOW, GREEN]],
];

/** The formats Excel offers first. */
const STYLES: readonly (readonly [Localized, RuleStyle])[] = [
  [{ vi: 'Nền đỏ nhạt, chữ đỏ đậm', en: 'Light red fill with dark red text', zh: '浅红填充色深红色文本' }, { bgColor: '#FFC7CE', fgColor: '#9C0006' }],
  [{ vi: 'Nền vàng, chữ vàng đậm', en: 'Yellow fill with dark yellow text', zh: '黄填充色深黄色文本' }, { bgColor: '#FFEB9C', fgColor: '#9C5700' }],
  [{ vi: 'Nền xanh lá, chữ xanh lá đậm', en: 'Green fill with dark green text', zh: '绿填充色深绿色文本' }, { bgColor: '#C6EFCE', fgColor: '#006100' }],
  [{ vi: 'Nền đỏ nhạt', en: 'Light red fill', zh: '浅红色填充' }, { bgColor: '#FFC7CE' }],
  [{ vi: 'Chữ đỏ', en: 'Red text', zh: '红色文本' }, { fgColor: '#9C0006' }],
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
  return option ? option[1] : { vi: id, en: id, zh: id };
};

/* ----------------------------------------------------------------------------
 * Fields of each kind: they show `rule` and return how to read them
 * -------------------------------------------------------------------------- */

type ReadFields = () => Condition;

function conditionFields(host: FeatureHost, form: DialogForm, kind: Kind, rule: ConditionalFormatRule): ReadFields {
  const say = (text: Localized): string => host.say(text);
  const pick = <T extends string>(on: DialogForm, label: Localized, options: Options<T>, value?: T) =>
    on.select(say(label), options.map(([id, text]) => [id, say(text)] as const), value);
  const valueLabel = { vi: 'Giá trị', en: 'Value', zh: '值' };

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
      const operator = pick(form, { vi: 'Điều kiện', en: 'Condition', zh: '条件' }, OPERATORS, old?.operator);
      let value1: HTMLInputElement | undefined;
      let value2: HTMLInputElement | undefined;
      const redraw = form.section((part) =>
        void part.row((row) => {
          const two = takesTwoValues(operator.value);
          const label = two ? { vi: 'Tối thiểu', en: 'Minimum', zh: '最小值' } : valueLabel;
          value1 = row.text(say(label), value1?.value ?? old?.formula1);
          value2 = two ? row.text(say({ vi: 'Tối đa', en: 'Maximum', zh: '最大值' }), value2?.value ?? old?.formula2) : undefined;
        }),
      );
      operator.addEventListener('change', redraw);
      return () => ({
        kind,
        operator: operator.value as RuleOf<'cellValue'>['operator'],
        formula1: value1?.value ?? '',
        ...(value2 !== undefined && { formula2: value2.value }),
      });
    }
    case 'text': {
      const old = rule.kind === kind ? rule : undefined;
      const operator = pick(form, { vi: 'Điều kiện', en: 'Condition', zh: '条件' }, TEXT_OPERATORS, old?.operator);
      const text = form.text(say({ vi: 'Văn bản', en: 'Text', zh: '文本' }), old?.text);
      return () => ({
        kind,
        operator: operator.value as RuleOf<'text'>['operator'],
        text: text.value,
      });
    }
    case 'timePeriod': {
      const old = rule.kind === kind ? rule.period : 'today';
      const period = pick(form, { vi: 'Khoảng thời gian', en: 'Period', zh: '时间段' }, PERIODS, old);
      return () => ({ kind, period: period.value });
    }
    case 'top': {
      const old = rule.kind === kind ? rule : { rank: 10, percent: false, bottom: false };
      let bottom: HTMLSelectElement;
      let rank: HTMLInputElement;
      form.row((row) => {
        const ends: Options = [
          ['false', { vi: 'Cao nhất', en: 'Top', zh: '前' }],
          ['true', { vi: 'Thấp nhất', en: 'Bottom', zh: '后' }],
        ];
        bottom = pick(row, { vi: 'Xếp hạng', en: 'Rank', zh: '排名' }, ends, String(old.bottom));
        rank = row.text(say({ vi: 'Số lượng', en: 'Count', zh: '数量' }), String(old.rank), 4);
        rank.inputMode = 'numeric';
      });
      const percent = form.check(
        say({ vi: 'Tính theo % của vùng áp dụng', en: '% of the selected range', zh: '所选范围的百分比' }), old.percent,
      );
      return () => {
        const trimmed = rank.value.trim();
        return {
          kind,
          rank: trimmed.length === 0 ? Number.NaN : Number(trimmed),
          percent: percent.checked,
          bottom: bottom.value === 'true',
        };
      };
    }
    case 'average': {
      const old = rule.kind === kind ? `${rule.below},${rule.orEqual},${rule.stdDev}` : undefined;
      const which = pick(form, { vi: 'Tô các giá trị', en: 'Format values that are', zh: '为满足以下条件的值设置格式' }, AVERAGES, old);
      return () => {
        const [below, orEqual, stdDev] = which.value.split(',');
        return {
          kind,
          below: below === 'true',
          orEqual: orEqual === 'true',
          stdDev: Number(stdDev ?? '0'),
        };
      };
    }
    case 'formula': {
      const formula = form.text(
        say({ vi: 'Công thức', en: 'Formula', zh: '公式' }), rule.kind === kind ? rule.formula1 : '',
      );
      form.note(
        say({
          vi: 'Ô được định dạng khi công thức trả về TRUE. Viết công thức cho ô hiện hành, ví dụ =$A1>100.',
          en: 'A cell is formatted when the formula returns TRUE. Write it for the active cell, such as =$A1>100.',
          zh: '当公式返回 TRUE 时应用格式。请针对当前活动单元格编写，例如 =$A1>100。',
        }),
      );
      return () => ({ kind, formula1: formula.value });
    }
    case 'dataBar': {
      const old = rule.kind === kind ? rule : undefined;
      const color = form.color(say({ vi: 'Màu thanh', en: 'Bar color', zh: '数据条颜色' }), old?.color ?? '#638EC6');
      const ends = [
        [{ vi: 'Thanh ngắn nhất', en: 'Shortest bar', zh: '最短条' }, old?.points[0] ?? { type: 'min' }],
        [{ vi: 'Thanh dài nhất', en: 'Longest bar', zh: '最长条' }, old?.points[1] ?? { type: 'max' }],
      ] as const;
      const reads: (() => RulePoint)[] = [];
      for (const [label, point] of ends) form.row((row) => void reads.push(pointFields(row, label, point)));
      const barOnly = form.check(say({ vi: 'Chỉ hiện thanh', en: 'Show bar only', zh: '仅显示数据条' }), old?.showValue === false);
      return () => ({ kind, color: color.value, showValue: !barOnly.checked, points: reads.map((read) => read()) });
    }
    case 'colorScale': {
      let points = rule.kind === kind ? rule.points : scalePoints(SCALES[0]![1]);
      const colorsOf = (list: readonly RulePoint[]): string => list.map((p) => p.color?.toUpperCase()).join();
      const presets: Options = [
        ...SCALES.map(([text, colors]) => [colors.join(), text] as const),
        ['', { vi: 'Màu tùy chỉnh', en: 'Custom colors', zh: '自定义颜色' }],
      ];
      const known = presets.some(([id]) => id === colorsOf(points)) ? colorsOf(points) : '';
      const preset = pick(form, { vi: 'Mẫu màu', en: 'Colors', zh: '配色方案' }, presets, known);
      let reads: (() => RulePoint)[] = [];
      const redraw = form.section((part) => {
        reads = points.map((point, i) => {
          let read: () => RulePoint;
          part.row((row) => {
            const label =
              i === 0
                ? { vi: 'Thấp nhất', en: 'Minimum', zh: '最小值' }
                : i === points.length - 1
                  ? { vi: 'Cao nhất', en: 'Maximum', zh: '最大值' }
                  : { vi: 'Ở giữa', en: 'Midpoint', zh: '中间值' };
            const readPoint = pointFields(row, label, point);
            const color = row.color(say({ vi: 'Màu', en: 'Color', zh: '颜色' }), point.color ?? WHITE);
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
      const icons = pick(form, { vi: 'Kiểu biểu tượng', en: 'Icon style', zh: '图标样式' }, ICONS, old?.icons);
      let reads: (() => RulePoint)[] = [];
      const levels = document.createElement('div');
      const showIcons = (): void =>
        levels.replaceChildren(
          say({ vi: 'Từ mức 1 (thấp nhất): ', en: 'From level 1 (lowest): ', zh: '从级别 1（最低）开始：' }),
          ruleIconsPicture(icons.value as RuleIcons, reverse.checked),
        );
      const redraw = form.section((part) => {
        const points = icons.value === old?.icons ? old.points : iconPoints(icons.value);
        reads = points.slice(1).map((point, i) => {
          let read: () => RulePoint;
          part.row((row) => {
            const comparisons: Options = [
              ['true', { vi: '≥', en: '≥', zh: '≥' }],
              ['false', { vi: '>', en: '>', zh: '>' }],
            ];
            const orEqual = pick(
              row,
              { vi: `Mức ${i + 2} khi giá trị`, en: `Level ${i + 2} when value is`, zh: `级别 ${i + 2}（当值）` },
              comparisons,
              String(point.orEqual),
            );
            const readPoint = pointFields(row, { vi: 'So với', en: 'Type', zh: '类型' }, point, POINT_TYPES.slice(2));
            read = () => ({ ...readPoint(), orEqual: orEqual.value === 'true' });
          });
          return read!;
        });
        reads.unshift(() => points[0]!);
      });
      icons.addEventListener('change', redraw);
      const reverse = form.check(say({ vi: 'Đảo thứ tự biểu tượng', en: 'Reverse icon order', zh: '反转图标次序' }), old?.reverse);
      levels.className = 'rs-rule-icons';
      form.body.insertBefore(levels, form.body.children[1]!);
      for (const field of [icons, reverse]) field.addEventListener('change', showIcons);
      showIcons();
      const iconOnly = form.check(say({ vi: 'Chỉ hiện biểu tượng', en: 'Show icon only', zh: '仅显示图标' }), old?.showValue === false);
      return () => ({
        kind,
        icons: icons.value as RuleIcons,
        reverse: reverse.checked,
        showValue: !iconOnly.checked,
        points: reads.map((read) => read()),
      });
    }
    case 'blanks':
    case 'noBlanks':
    case 'errors':
    case 'noErrors':
    case 'duplicates':
    case 'unique':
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
    host.say({ vi: 'Định dạng', en: 'Format with', zh: '格式设置为' }),
    [
      ...STYLES.map(([text], i) => [String(i), host.say(text)] as const),
      ['-1', host.say({ vi: 'Định dạng tùy chỉnh…', en: 'Custom format…', zh: '自定义格式…' })],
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
    const fill = colorField({ vi: 'Màu nền', en: 'Fill color', zh: '填充颜色' }, style.bgColor, '#FFEB9C');
    const text = colorField({ vi: 'Màu chữ', en: 'Text color', zh: '字体颜色' }, style.fgColor, '#9C0006');
    const marks: (readonly [keyof RuleStyle, HTMLInputElement])[] = [];
    part.row((row) => {
      const names = [
        ['bold', { vi: 'Đậm', en: 'Bold', zh: '加粗' }],
        ['italic', { vi: 'Nghiêng', en: 'Italic', zh: '倾斜' }],
        ['underline', { vi: 'Gạch chân', en: 'Underline', zh: '下划线' }],
        ['strike', { vi: 'Gạch ngang', en: 'Strikethrough', zh: '删除线' }],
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
      const and = host.say({ vi: 'và', en: 'and', zh: '与' });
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
          ? { vi: `${count} giá trị thấp nhất`, en: `Bottom ${count}`, zh: `后 ${count} 项` }
          : { vi: `${count} giá trị cao nhất`, en: `Top ${count}`, zh: `前 ${count} 项` },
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
      old
        ? { vi: 'Sửa quy tắc định dạng', en: 'Edit formatting rule', zh: '编辑格式规则' }
        : { vi: 'Quy tắc định dạng mới', en: 'New formatting rule', zh: '新建格式规则' },
    ),
    widthPx: 460,
    ...(old ? {} : { initialFocusSelector: 'input.rs-input:not([data-rs-ref-edit])' }),
    build: (form) => {
      kind = form.select(
        host.say({ vi: 'Loại quy tắc', en: 'Rule type', zh: '规则类型' }),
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
      appliesTo = form.range(
        host.say({ vi: 'Áp dụng cho', en: 'Applies to', zh: '应用于' }),
        formatRanges(target.ranges, host.locale),
        { mode: 'range' },
      );
    },
    submit: () => {
      const ranges = parseRanges(appliesTo.value);
      if (!ranges) {
        return host.say({
          vi: 'Vùng áp dụng không hợp lệ. Nhập địa chỉ vùng ô, ví dụ =$A$1:$B$10.',
          en: 'The range is not valid. Enter a cell range, such as =$A$1:$B$10.',
          zh: '应用范围无效。请输入单元格区域，例如 =$A$1:$B$10。',
        });
      }
      const cond = readCondition();
      const next: ConditionalFormatRule =
        cond.kind === 'dataBar' || cond.kind === 'colorScale' || cond.kind === 'iconSet'
          ? { ...cond, stopIfTrue: rule.stopIfTrue }
          : {
              ...cond,
              style: readStyle ? readStyle() : STYLES[0]![1],
              stopIfTrue: rule.stopIfTrue,
            };
      if (
        Object.entries(next).some(
          ([key, value]) =>
            /^(formula\d|text|rank)$/.test(key) &&
            (value === '' || (typeof value === 'number' && !Number.isFinite(value))),
        )
      ) {
        return host.say({
          vi: 'Nhập đủ giá trị cho điều kiện, sau đó bấm OK.',
          en: 'Fill in every value of the condition, then click OK.',
          zh: '请填写条件的所有值，然后点击“确定”。',
        });
      }
      editOrThrow(host, (b) => b.setConditionalFormat!(sheet, old?.id ?? null, ranges, next, target.at));
      done?.();
      return undefined;
    },
    cancel: done,
  });
}
