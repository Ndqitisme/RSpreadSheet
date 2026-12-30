/** Charts, loaded once a workbook shows one or the user makes one. Licensed under MIT OR Apache-2.0. */

import { paintChart, type NumberFormatter } from './paint.js';
import { SvgPen, type Pen } from './pen.js';
import { readChart, type ChartSource, type SpecOptions } from './spec.js';

export type { NumberFormatter } from './paint.js';
export type { Pen } from './pen.js';
export type { ChartSource } from './spec.js';

/** Draws the chart `json` of the engine; `false` for a kind that is not drawn. */
export function drawChart(pen: Pen, json: string, w: number, h: number, format: NumberFormatter, options?: SpecOptions): boolean {
  const spec = json ? readChart(JSON.parse(json) as ChartSource, options) : null;
  if (spec) paintChart(pen, spec, w, h, format);
  return spec !== null;
}

/** The chart as an SVG picture; `null` for a kind that is not drawn. */
export function chartSvg(
  json: string,
  w: number,
  h: number,
  format: NumberFormatter,
  name: string,
  measure?: (text: string, font: string) => number,
): string | null {
  const pen = new SvgPen(name, measure);
  return drawChart(pen, json, w, h, format) ? pen.picture(w, h) : null;
}
