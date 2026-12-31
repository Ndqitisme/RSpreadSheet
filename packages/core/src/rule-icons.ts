/** Draws the icons of conditional formats. Licensed under MIT OR Apache-2.0. */

import type { Canvas2DContextLike } from './canvas-renderer.js';
import type { RuleIcons } from './rules.js';

/** In the order of `IconSetKind` in the engine. */
export const RULE_ICON_SETS: readonly RuleIcons[] = [
  '3Arrows',
  '3TrafficLights1',
  '3Flags',
  '3Symbols',
  '4Arrows',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5Quarters',
  '5Rating',
];

const RED = '#D9382C';
const YELLOW = '#E5A800';
const GREEN = '#2E9E4F';
const BLACK = '#3C3C3C';
/** Stands for black where the cell behind may be dark. */
const GRAY = '#747A83';
const BLUE = '#3B78C3';
const PALE = '#B9C4D2';

/** Colors by number of levels, from the lowest. */
const LEVEL_COLORS: Readonly<Record<number, readonly string[]>> = {
  3: [RED, YELLOW, GREEN],
  4: [RED, YELLOW, YELLOW, GREEN],
  5: [RED, YELLOW, YELLOW, YELLOW, GREEN],
};

/** Pointing right, around its middle. */
const ARROW = [[7, 0], [0.5, -6], [0.5, -2.5], [-6.5, -2.5], [-6.5, 2.5], [0.5, 2.5], [0.5, 6]] as const;

/** Draws the icon of `level` (0 for the lowest values) in a square of `size`. */
export function paintRuleIcon(
  ctx: Canvas2DContextLike,
  icons: RuleIcons,
  level: number,
  x: number,
  y: number,
  size: number,
): void {
  const levels = Number(icons[0]);
  const color = LEVEL_COLORS[levels]![level]!;
  ctx.save();
  ctx.translate(x, y);
  // The shapes are drawn on a 16 x 16 grid.
  ctx.scale(size / 16, size / 16);
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';
  ctx.setLineDash([]);
  const disc = (fill: string): void => {
    ctx.beginPath();
    ctx.arc(8, 8, 6.5, 0, 2 * Math.PI);
    ctx.fillStyle = fill;
    ctx.fill();
  };
  const line = (points: readonly number[]): void => {
    ctx.beginPath();
    for (let i = 0; i < points.length; i += 2) ctx.lineTo(points[i]!, points[i + 1]!);
    ctx.stroke();
  };

  switch (icons) {
    case '3Arrows':
    case '4Arrows':
    case '5Arrows': {
      // From straight down for the lowest level to straight up for the highest.
      const turn = Math.PI * (0.5 - level / (levels - 1));
      const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
      ctx.beginPath();
      for (const [px, py] of ARROW) ctx.lineTo(8 + px * cos - py * sin, 8 + px * sin + py * cos);
      ctx.closePath();
      ctx.fillStyle = color;
      ctx.fill();
      break;
    }
    case '3TrafficLights1':
      disc(color);
      break;
    case '4TrafficLights':
      disc([GRAY, RED, YELLOW, GREEN][level]!);
      break;
    case '3Flags':
      ctx.strokeStyle = GRAY;
      ctx.lineWidth = 1.5;
      line([3.5, 2, 3.5, 14]);
      ctx.beginPath();
      ctx.moveTo(4.5, 2);
      ctx.lineTo(13.5, 5.5);
      ctx.lineTo(4.5, 9);
      ctx.closePath();
      ctx.fillStyle = color;
      ctx.fill();
      break;
    case '3Symbols':
      disc(color);
      ctx.strokeStyle = '#FFFFFF';
      ctx.lineWidth = 1.8;
      if (level === 0) {
        line([5.5, 5.5, 10.5, 10.5]);
        line([10.5, 5.5, 5.5, 10.5]);
      } else if (level === 1) {
        line([8, 4.5, 8, 8.5]);
        line([8, 11.3, 8, 11.4]);
      } else {
        line([5, 8.2, 7.2, 10.4, 11, 5.8]);
      }
      break;
    case '4Rating':
    case '5Rating': {
      const full = icons === '4Rating' ? level + 1 : level;
      for (let bar = 0; bar < 4; bar++) {
        const height = 4 + bar * 3;
        ctx.fillStyle = bar < full ? BLUE : PALE;
        ctx.fillRect(1.5 + bar * 3.5, 14.5 - height, 2.5, height);
      }
      break;
    }
    case '5Quarters':
      disc('#FFFFFF');
      ctx.strokeStyle = BLACK;
      ctx.lineWidth = 1;
      ctx.stroke();
      ctx.beginPath();
      ctx.moveTo(8, 8);
      ctx.arc(8, 8, 6.5, -Math.PI / 2, (level / 4) * 2 * Math.PI - Math.PI / 2);
      ctx.closePath();
      ctx.fillStyle = BLACK;
      ctx.fill();
      break;
  }
  ctx.restore();
}

/** All icons of a set in one picture, lowest first. */
export function ruleIconsPicture(icons: RuleIcons, reverse = false): HTMLCanvasElement {
  const levels = Array.from({ length: Number(icons[0]) }, (_, i) => i);
  return iconsPicture(icons, reverse ? levels.reverse() : levels);
}

export function iconsPicture(icons: RuleIcons, levels: readonly number[]): HTMLCanvasElement {
  const canvas = document.createElement('canvas');
  const scale = globalThis.devicePixelRatio || 1;
  const width = levels.length * 18;
  canvas.width = Math.round(width * scale);
  canvas.height = Math.round(16 * scale);
  canvas.style.cssText = `width:${width}px;height:16px`;
  const ctx = canvas.getContext('2d')!;
  ctx.scale(scale, scale);
  levels.forEach((level, i) => paintRuleIcon(ctx, icons, level, 1 + i * 18, 0, 16));
  return canvas;
}
