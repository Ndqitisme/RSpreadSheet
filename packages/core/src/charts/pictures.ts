/**
 * Keeps the charts of the sheet on show as pictures. A frame only copies them; they are drawn anew
 * after it, when their data, size or colours have changed. Licensed under MIT OR Apache-2.0.
 */

import { loadExtras, type Extras } from '../lazy-extras.js';

type Draw = Extras['drawChart'];
type Format = Parameters<Draw>[4];

interface CanvasLike {
  width: number;
  height: number;
  getContext(kind: '2d'): unknown;
}

export interface ChartPicturesOptions {
  /** The chart as the engine tells it, or nothing. */
  readonly read: (id: number) => string;
  readonly format: Format;
  readonly createCanvas: (width: number, height: number) => CanvasLike | null;
  /** Something can be shown that could not before. */
  readonly changed: () => void;
  readonly load?: () => Promise<{ readonly drawChart: Draw }>;
}

interface Picture {
  readonly json: string;
  readonly look: string;
  /** `null` for a kind that is not drawn. */
  readonly canvas: CanvasLike | null;
  /** When it was drawn and how long that took, in milliseconds. */
  readonly at: number;
  readonly took: number;
}

interface Wanted {
  readonly w: number;
  readonly h: number;
  readonly scale: number;
  readonly dark: boolean;
}

/** Pictures that are not on show, kept for scrolling back. */
const SPARE = 16;
/** Longest side of a picture in device pixels. */
const LARGEST = 4096;

const now = (): number => (typeof performance === 'undefined' ? Date.now() : performance.now());

export class ChartPictures {
  private readonly pictures = new Map<number, Picture>();
  private readonly wanted = new Map<number, Wanted>();
  private draw: Draw | null = null;
  private loading = false;
  private failed = false;
  private timer: ReturnType<typeof setTimeout> | undefined;

  constructor(private readonly options: ChartPicturesOptions) {}

  /** The picture of a chart, `undefined` while there is none yet and `null` when there will be none. */
  show(id: number, w: number, h: number, scale: number, dark: boolean): CanvasLike | null | undefined {
    this.wanted.set(id, { w, h, scale: Math.min(scale, LARGEST / Math.max(w, h)), dark });
    return this.failed ? null : this.pictures.get(id)?.canvas;
  }

  /** Draws what the last frame asked for. The engine must not be in the middle of a frame. */
  flush(): void {
    if (this.wanted.size === 0) return;
    if (!this.draw) {
      this.load();
      return;
    }
    let changed = false;
    for (const [id, { w, h, scale, dark }] of this.wanted) {
      const old = this.pictures.get(id);
      const json = this.options.read(id);
      const look = `${w}|${h}|${scale}|${dark}`;
      if (old && old.json === json && old.look === look) continue;
      const start = now();
      // While a large chart is dragged or filled in, some pictures of it are left out.
      if (old && start - old.at < old.took * 4) {
        this.timer ??= setTimeout(() => {
          this.timer = undefined;
          this.options.changed();
        }, old.took * 4);
        continue;
      }
      const canvas = this.paint(this.draw, json, w, h, scale, dark);
      this.pictures.delete(id);
      this.pictures.set(id, { json, look, canvas, at: now(), took: now() - start });
      changed = true;
    }
    for (const id of this.pictures.keys()) {
      if (this.pictures.size <= this.wanted.size + SPARE) break;
      if (!this.wanted.has(id)) this.pictures.delete(id);
    }
    this.wanted.clear();
    if (changed) this.options.changed();
  }

  clear(): void {
    this.pictures.clear();
    this.wanted.clear();
    this.failed = false;
    clearTimeout(this.timer);
    this.timer = undefined;
  }

  private paint(draw: Draw, json: string, w: number, h: number, scale: number, dark: boolean): CanvasLike | null {
    const canvas = this.options.createCanvas(Math.max(1, Math.round(w * scale)), Math.max(1, Math.round(h * scale)));
    const context = canvas?.getContext('2d') as (Parameters<Draw>[0] & { scale(x: number, y: number): void }) | null | undefined;
    if (!canvas || !context) return null;
    context.scale(scale, scale);
    try {
      return draw(context, json, w, h, this.options.format, { dark }) ? canvas : null;
    } catch {
      // A chart that cannot be read shows as the frame of one.
      return null;
    }
  }

  private load(): void {
    if (this.loading || this.failed) return;
    this.loading = true;
    const done = (failed: boolean) => (): void => {
      this.loading = false;
      this.failed = failed;
      this.options.changed();
    };
    void (this.options.load ?? loadExtras)()
      .then((extras) => {
        this.draw = extras.drawChart;
      })
      .then(done(false), done(true));
  }
}
