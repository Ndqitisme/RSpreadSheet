/**
 * Charts of the open workbook as pictures, drawn once by a chunk that loads with the first chart.
 * Licensed under MIT OR Apache-2.0.
 */

export type DrawChart = (
  pen: unknown,
  json: string,
  w: number,
  h: number,
  format: (code: string, values: readonly number[]) => readonly string[],
  options: { readonly dark: boolean },
) => boolean;

export interface ChartSource {
  chart(sheetIndex: number, id: number): string;
  format(code: string, values: readonly number[]): readonly string[];
  load(): Promise<DrawChart>;
  onReady(): void;
}

const MAX_PICTURES = 24;
const MAX_SIDE_PX = 4096;

export class ViewerCharts {
  /** By sheet, chart, size and theme; `null` for a chart that cannot be drawn. */
  private readonly pictures = new Map<string, HTMLCanvasElement | null>();
  private readonly pending = new Set<string>();
  private draw: Promise<DrawChart> | null = null;
  private generation = 0;

  constructor(private readonly source: ChartSource) {}

  clear(): void {
    this.generation += 1;
    this.pictures.clear();
    this.pending.clear();
  }

  /** `undefined` while the picture is being made. */
  show(sheetIndex: number, id: number, w: number, h: number, scale: number, dark: boolean): HTMLCanvasElement | null | undefined {
    const fit = Math.min(scale, MAX_SIDE_PX / Math.max(w, h));
    const key = [sheetIndex, id, w, h, fit, dark].join('|');
    const known = this.pictures.get(key);
    if (known !== undefined || this.pending.has(key)) return known;
    this.pending.add(key);
    const { generation } = this;
    this.draw ??= this.source.load();
    // Later than this frame, which still reads the memory of the engine.
    void this.draw
      .then((draw) => (generation === this.generation ? this.paint(draw, sheetIndex, id, w, h, fit, dark) : null))
      .catch((err) => {
        console.warn('[rspreadsheet] A chart could not be drawn:', err);
        return null;
      })
      .then((picture) => {
        if (generation !== this.generation) return;
        this.pending.delete(key);
        this.pictures.set(key, picture);
        for (const old of this.pictures.keys()) {
          if (this.pictures.size <= MAX_PICTURES) break;
          this.pictures.delete(old);
        }
        this.source.onReady();
      });
    return undefined;
  }

  private paint(draw: DrawChart, sheetIndex: number, id: number, w: number, h: number, scale: number, dark: boolean): HTMLCanvasElement | null {
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(w * scale));
    canvas.height = Math.max(1, Math.round(h * scale));
    const context = canvas.getContext('2d');
    if (!context) return null;
    context.scale(scale, scale);
    return draw(context, this.source.chart(sheetIndex, id), w, h, (code, values) => this.source.format(code, values), { dark }) ? canvas : null;
  }
}
