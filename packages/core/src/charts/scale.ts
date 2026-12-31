/** Where an axis starts and ends and which values it names. Licensed under MIT OR Apache-2.0. */

export interface AxisLimits {
  readonly min?: number | undefined;
  readonly max?: number | undefined;
  readonly major?: number | undefined;
  readonly log?: number | undefined;
}

export interface Scale {
  readonly min: number;
  readonly max: number;
  readonly ticks: readonly number[];
  readonly log?: number | undefined;
}

/** The smallest of 1, 2, 5, 10 … not below `rough`. */
function niceStep(rough: number): number {
  const power = 10 ** Math.floor(Math.log10(rough));
  const steps = [1, 2, 5, 10];
  return (steps.find((s) => s * power >= rough * (1 - 1e-9)) ?? 10) * power;
}

/** Multiples of `step`, counted in whole numbers so that none reads 0.30000000000000004. */
function multiples(min: number, max: number, step: number): number[] {
  const inverse = Math.round(1 / step);
  const whole = step < 1 && Math.abs(inverse * step - 1) < 1e-9;
  const at = (i: number): number => (whole ? i / inverse : Number((i * step).toPrecision(15)));
  const [first, last] = [Math.ceil(min / step - 1e-9), Math.floor(max / step + 1e-9)];
  return Array.from({ length: Math.min(1000, Math.max(0, last - first + 1)) }, (_, i) => at(first + i) + 0);
}

function logScale(low: number, high: number, limits: AxisLimits, base: number): Scale {
  const power = (v: number, round: (v: number) => number): number => base ** round(Math.log(v) / Math.log(base) - 1e-9);
  const max = limits.max && limits.max > 0 ? limits.max : power(high > 0 ? high : base, Math.ceil);
  let min = limits.min && limits.min > 0 ? limits.min : Math.min(1, power(low > 0 ? low : 1, Math.floor));
  if (min >= max) min = max / base;
  const ticks: number[] = [];
  for (let v = min; v <= max * (1 + 1e-9) && ticks.length < 100; v *= base) ticks.push(v);
  return { min, max, ticks, log: base };
}

/**
 * The scale of values from `low` to `high`. As in Excel it starts at 0 unless the values lie within a
 * sixth of the largest of each other, and leaves a twentieth of their span free at the end.
 * `atMost` is how many steps there is room for.
 */
export function axisScale(low: number, high: number, limits: AxisLimits, atMost: number, fill = false): Scale {
  if (limits.log && limits.log > 1) return logScale(low, high, limits, limits.log);
  if (!(low <= high)) [low, high] = [0, 1];
  let from = limits.min ?? low;
  let to = limits.max ?? high;
  if (from > to) [from, to] = limits.max === undefined ? [from, from + 1] : [to - 1, to];
  const size = Math.max(Math.abs(from), Math.abs(to));
  const apart = to - from;
  if (limits.min === undefined && from > 0 && (fill || apart >= size / 6 || apart === 0)) from = 0;
  else if (limits.min === undefined && from > 0) from -= apart / 2;
  if (limits.max === undefined && to < 0 && (fill || apart >= size / 6 || apart === 0)) to = 0;
  else if (limits.max === undefined && to < 0) to += apart / 2;
  if (from === to) to = from + 1;
  const room = fill ? 0 : (to - from) / 20;
  const wantTo = limits.max === undefined && to > 0 ? to + room : to;
  const wantFrom = limits.min === undefined && from < 0 ? from - room : from;

  // 0 between both ends takes a step on either side.
  atMost = Math.max(wantFrom < 0 && wantTo > 0 ? 2 : 1, atMost);
  let step = limits.major && limits.major > 0 ? limits.major : 0;
  if (!step || (wantTo - wantFrom) / step > 500) {
    step = niceStep((wantTo - wantFrom) / atMost);
    // Rounding both ends out to whole steps can take one step more than there is room for.
    const steps = (s: number): number => Math.ceil(wantTo / s - 1e-9) - Math.floor(wantFrom / s + 1e-9);
    while (steps(step) > atMost) step = niceStep(step * 1.5);
  }
  const min = limits.min ?? Math.floor(wantFrom / step + 1e-9) * step;
  const max = limits.max ?? Math.ceil(wantTo / step - 1e-9) * step;
  // With a start of its own the axis counts from there.
  const ticks =
    limits.min !== undefined && limits.min % step !== 0
      ? multiples(0, max - min, step).map((v) => Number((min + v).toPrecision(15)))
      : multiples(min, max, step);
  return { min, max, ticks };
}

/** How far along the axis `value` is, from 0 to 1. */
export function along({ min, max, log }: Scale, value: number): number {
  if (!log) return (value - min) / (max - min);
  return value > 0 ? Math.log(value / min) / Math.log(max / min) : 0;
}
