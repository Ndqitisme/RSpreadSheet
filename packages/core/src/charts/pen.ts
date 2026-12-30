/** What charts are drawn with: a canvas, or an SVG picture for printing. Licensed under MIT OR Apache-2.0. */

import { textUnits } from '../text-wrap.js';
import { escapeXml } from './xml.js';

/** The part of a canvas that charts use. Colours are CSS texts. */
export interface Pen {
  fillStyle: unknown;
  strokeStyle: unknown;
  lineWidth: number;
  font: string;
  textAlign: string;
  textBaseline: string;
  lineJoin: string;
  save(): void;
  restore(): void;
  translate(x: number, y: number): void;
  rotate(turn: number): void;
  beginPath(): void;
  moveTo(x: number, y: number): void;
  lineTo(x: number, y: number): void;
  bezierCurveTo(x1: number, y1: number, x2: number, y2: number, x: number, y: number): void;
  arc(x: number, y: number, r: number, from: number, to: number, back?: boolean): void;
  rect(x: number, y: number, w: number, h: number): void;
  closePath(): void;
  clip(): void;
  fill(): void;
  stroke(): void;
  setLineDash(dash: number[]): void;
  fillText(text: string, x: number, y: number): void;
  measureText(text: string): { readonly width: number };
}

const short = (n: number): string => String(Math.round(n * 100) / 100);
const ANCHOR: Readonly<Record<string, string>> = { center: 'middle', right: 'end' };

/** Writes what is drawn as SVG. */
export class SvgPen implements Pen {
  fillStyle: unknown = '#000';
  strokeStyle: unknown = '#000';
  lineWidth = 1;
  font = '';
  textAlign = 'left';
  textBaseline = 'alphabetic';
  lineJoin = 'miter';
  private out = '';
  private path = '';
  private dash = '';
  private readonly saved: [groups: number, state: Pick<SvgPen, 'fillStyle' | 'strokeStyle' | 'lineWidth' | 'font' | 'textAlign' | 'textBaseline' | 'lineJoin'>, dash: string][] = [];
  private groups = 0;
  private clips = 0;

  /** `name` keeps the ids of several pictures on a page apart. `measure` knows the real fonts. */
  constructor(
    private readonly name: string,
    private readonly measure?: (text: string, font: string) => number,
  ) {}

  picture(w: number, h: number): string {
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${short(w)}" height="${short(h)}" viewBox="0 0 ${short(w)} ${short(h)}">${this.out}${'</g>'.repeat(this.groups)}</svg>`;
  }

  save(): void {
    const { fillStyle, strokeStyle, lineWidth, font, textAlign, textBaseline, lineJoin } = this;
    this.saved.push([this.groups, { fillStyle, strokeStyle, lineWidth, font, textAlign, textBaseline, lineJoin }, this.dash]);
  }

  restore(): void {
    const last = this.saved.pop();
    if (!last) return;
    this.out += '</g>'.repeat(this.groups - last[0]);
    this.groups = last[0];
    Object.assign(this, last[1]);
    this.dash = last[2];
  }

  private group(attrs: string): void {
    this.out += `<g ${attrs}>`;
    this.groups += 1;
  }

  translate(x: number, y: number): void {
    this.group(`transform="translate(${short(x)} ${short(y)})"`);
  }

  rotate(turn: number): void {
    this.group(`transform="rotate(${short((turn * 180) / Math.PI)})"`);
  }

  beginPath(): void {
    this.path = '';
  }

  moveTo(x: number, y: number): void {
    this.path += `M${short(x)} ${short(y)}`;
  }

  lineTo(x: number, y: number): void {
    this.path += `${this.path ? 'L' : 'M'}${short(x)} ${short(y)}`;
  }

  bezierCurveTo(...at: [number, number, number, number, number, number]): void {
    this.path += `C${at.map(short).join(' ')}`;
  }

  arc(x: number, y: number, r: number, from: number, to: number, back = false): void {
    // One SVG arc cannot be a whole circle, so it is drawn in halves.
    const middle = (from + to) / 2;
    this.lineTo(x + r * Math.cos(from), y + r * Math.sin(from));
    for (const at of [middle, to]) {
      this.path += `A${short(r)} ${short(r)} 0 0 ${back ? 0 : 1} ${short(x + r * Math.cos(at))} ${short(y + r * Math.sin(at))}`;
    }
  }

  rect(x: number, y: number, w: number, h: number): void {
    this.path += `M${short(x)} ${short(y)}h${short(w)}v${short(h)}h${short(-w)}z`;
  }

  closePath(): void {
    this.path += 'z';
  }

  clip(): void {
    const id = `${this.name}-${(this.clips += 1)}`;
    this.out += `<clipPath id="${id}"><path d="${this.path}"/></clipPath>`;
    this.group(`clip-path="url(#${id})"`);
  }

  fill(): void {
    if (this.path) this.out += `<path d="${this.path}" fill="${String(this.fillStyle)}"/>`;
  }

  stroke(): void {
    if (!this.path) return;
    const dash = this.dash ? ` stroke-dasharray="${this.dash}"` : '';
    this.out += `<path d="${this.path}" fill="none" stroke="${String(this.strokeStyle)}" stroke-width="${short(this.lineWidth)}" stroke-linejoin="${this.lineJoin}"${dash}/>`;
  }

  setLineDash(dash: number[]): void {
    this.dash = dash.map(short).join(' ');
  }

  fillText(text: string, x: number, y: number): void {
    const [, italic, weight, size, family] = /^(italic )?(\w+) ([\d.]+)px (.*)$/.exec(this.font) ?? [];
    const px = Number(size ?? 13);
    const drop = this.textBaseline === 'middle' ? 0.35 : this.textBaseline === 'top' ? 0.8 : this.textBaseline === 'bottom' ? -0.2 : 0;
    const anchor = ANCHOR[this.textAlign];
    this.out +=
      `<text x="${short(x)}" y="${short(y + px * drop)}" font-family="${escapeXml(family ?? '')}" font-size="${short(px)}"` +
      `${weight === '400' ? '' : ` font-weight="${weight}"`}${italic ? ' font-style="italic"' : ''}${anchor ? ` text-anchor="${anchor}"` : ''}` +
      ` fill="${String(this.fillStyle)}">${escapeXml(text)}</text>`;
  }

  measureText(text: string): { readonly width: number } {
    const px = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 13);
    return { width: this.measure?.(text, this.font) ?? textUnits(text) * px * 0.54 };
  }
}
