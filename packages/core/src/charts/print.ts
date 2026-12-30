/** Charts on paper. Licensed under MIT OR Apache-2.0. */

import type { SheetBackend } from '../backend.js';
import { loadedExtras, loadExtras } from '../lazy-extras.js';

/** Runs `use` once the charts of the workbook can be printed: at once, unless their code is still to come. */
export function whenChartsCanPrint(backend: SheetBackend, use: () => void): void {
  const waits = !loadedExtras() && backend.listSheets().some((_, i) => backend.getSheetDrawings?.(i).some((d) => d.chart));
  if (waits) void loadExtras().then(use, use);
  else use();
}

/** The printed pages with charts in place of their frames, as far as their code is here. */
export const withCharts = (html: string, backend: SheetBackend): string =>
  html.includes('data-drawing-kind="chart-') ? (loadedExtras()?.printCharts(html, backend) ?? html) : html;
