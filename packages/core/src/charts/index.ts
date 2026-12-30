/** Charts, loaded once a workbook shows one or the user makes one. Licensed under MIT OR Apache-2.0. */

import { paintChart, type NumberFormatter } from './paint.js';
import type { SheetBackend } from '../backend.js';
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

const FRAME = /(<div class="rs-print-drawing) rs-print-placeholder(" data-drawing-id="(\d+)" data-drawing-kind="chart-(\d+)" style="[^"]*?)background:[^"]*">[^]*?<\/div>/g;

/** Draws the charts that the printed pages in `html` have frames for. */
export function printCharts(html: string, backend: SheetBackend): string {
  const sheets = backend.listSheets();
  let count = 0;
  return html.replace(FRAME, (frame: string, open: string, style: string, id: string, sheetId: string) => {
    const sheet = sheets.findIndex((s) => String(s.id) === sheetId);
    const item = backend.getSheetDrawings?.(sheet).find((d) => d.id === Number(id));
    if (!item) return frame;
    count += 1;
    const format: NumberFormatter = (code, values) => backend.formatValues?.(code, values) ?? values.map(String);
    const svg = chartSvg(backend.getChart?.(sheet, item.id) ?? '', item.wPx, item.hPx, format, `rs-chart-${count}-`);
    return svg ? `${open}${style}">${svg.replace(/ width="[^"]*" height="[^"]*"/, ' width="100%" height="100%"')}</div>` : frame;
  });
}
