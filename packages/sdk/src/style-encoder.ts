import type { BorderArea, BorderLineStyle, Rect, StylePatch } from './types.js';

export function normalizeHexArgb(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return '';
  }
  const hex = trimmed.startsWith('#') ? trimmed.slice(1) : trimmed;
  if (/^[0-9a-fA-F]{3}$/.test(hex)) {
    const expanded = hex
      .split('')
      .map((ch) => ch + ch)
      .join('')
      .toUpperCase();
    return `FF${expanded}`;
  }
  if (/^[0-9a-fA-F]{6}$/.test(hex)) {
    return `FF${hex.toUpperCase()}`;
  }
  if (/^[0-9a-fA-F]{8}$/.test(hex)) {
    return hex.toUpperCase();
  }
  throw new Error(`Invalid hex color ${JSON.stringify(raw)}; expected #RGB, #RRGGBB, or #AARRGGBB`);
}

export function encodeStylePatchLine(rect: Rect, patch: StylePatch): string {
  const pairs: string[] = [];
  if (patch.fontFamily !== undefined) pairs.push(`font=${patch.fontFamily}`);
  if (patch.fontSizePt !== undefined) pairs.push(`size=${patch.fontSizePt}`);
  if (patch.bold !== undefined) pairs.push(`b=${patch.bold ? '1' : '0'}`);
  if (patch.italic !== undefined) pairs.push(`i=${patch.italic ? '1' : '0'}`);
  if (patch.underline !== undefined) pairs.push(`u=${patch.underline ? '1' : '0'}`);
  if (patch.strike !== undefined) pairs.push(`s=${patch.strike ? '1' : '0'}`);
  if (patch.wrapText !== undefined) pairs.push(`wrap=${patch.wrapText ? '1' : '0'}`);
  if (patch.checkbox !== undefined) pairs.push(`check=${patch.checkbox ? '1' : '0'}`);
  if (patch.fgColor !== undefined) pairs.push(`fg=${normalizeHexArgb(patch.fgColor)}`);
  if (patch.bgColor !== undefined) pairs.push(`bg=${normalizeHexArgb(patch.bgColor)}`);
  if (patch.hAlign !== undefined) pairs.push(`ha=${patch.hAlign}`);
  if (patch.vAlign !== undefined) pairs.push(`va=${patch.vAlign}`);
  if (patch.indent !== undefined) pairs.push(`indent=${Math.max(0, Math.min(15, Math.trunc(patch.indent)))}`);
  if (patch.numberFormat !== undefined) pairs.push(`fmt=${patch.numberFormat}`);

  if (pairs.length === 0) {
    return '';
  }
  return `${rect.topRow} ${rect.leftCol} ${rect.bottomRow} ${rect.rightCol}\t${pairs.join('\t')}`;
}

function encodeBorderEdge(style: BorderLineStyle, colorHex?: string): string {
  if (style === 'none') {
    return 'none';
  }
  const argb = colorHex !== undefined ? normalizeHexArgb(colorHex) : '';
  return argb.length > 0 ? `${style}:${argb}` : style;
}

function rectLine(r1: number, c1: number, r2: number, c2: number, edges: readonly string[]): string {
  return `${r1} ${c1} ${r2} ${c2}\t${edges.join('\t')}`;
}

export function encodeBorderPatchLines(
  rect: Rect,
  area: BorderArea,
  style: BorderLineStyle = 'thin',
  colorHex?: string,
): string {
  const val = area === 'none' ? 'none' : encodeBorderEdge(style, colorHex);
  const { topRow: t, leftCol: l, bottomRow: b, rightCol: r } = rect;
  const lines: string[] = [];

  if (area === 'all' || area === 'none') {
    lines.push(rectLine(t, l, b, r, [`bt=${val}`, `br=${val}`, `bb=${val}`, `bl=${val}`]));
  } else if (area === 'top') {
    lines.push(rectLine(t, l, t, r, [`bt=${val}`]));
  } else if (area === 'bottom') {
    lines.push(rectLine(b, l, b, r, [`bb=${val}`]));
  } else if (area === 'left') {
    lines.push(rectLine(t, l, b, l, [`bl=${val}`]));
  } else if (area === 'right') {
    lines.push(rectLine(t, r, b, r, [`br=${val}`]));
  } else if (area === 'outer') {
    lines.push(rectLine(t, l, t, r, [`bt=${val}`]));
    lines.push(rectLine(b, l, b, r, [`bb=${val}`]));
    lines.push(rectLine(t, l, b, l, [`bl=${val}`]));
    lines.push(rectLine(t, r, b, r, [`br=${val}`]));
  } else {
    if ((area === 'inner' || area === 'centerH') && t < b) {
      lines.push(rectLine(t, l, b - 1, r, [`bb=${val}`]));
      lines.push(rectLine(t + 1, l, b, r, [`bt=${val}`]));
    }
    if ((area === 'inner' || area === 'centerV') && l < r) {
      lines.push(rectLine(t, l, b, r - 1, [`br=${val}`]));
      lines.push(rectLine(t, l + 1, b, r, [`bl=${val}`]));
    }
  }
  return lines.join('\n');
}
