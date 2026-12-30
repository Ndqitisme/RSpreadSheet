/**
 * Where a drawing can be grabbed and what a drag makes of its frame. All in sheet pixels, before zoom.
 * Licensed under MIT OR Apache-2.0.
 */
import type { SheetDrawingItem } from './backend.js';

export interface DrawingRect {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

/** Sides that follow the pointer: -1 is left or top, 1 right or bottom, 0 neither. */
export interface DrawingHandle {
  readonly dx: -1 | 0 | 1;
  readonly dy: -1 | 0 | 1;
}

const HANDLES: readonly DrawingHandle[] = [
  { dx: -1, dy: -1 },
  { dx: 1, dy: 1 },
  { dx: 1, dy: -1 },
  { dx: -1, dy: 1 },
  { dx: 0, dy: -1 },
  { dx: 0, dy: 1 },
  { dx: -1, dy: 0 },
  { dx: 1, dy: 0 },
];

const HANDLE_REACH_PX = 6;
const EDGE_REACH_PX = 5;
const MIN_SIZE_PX = 8;
const ROOM_FOR_SIDE_HANDLE_PX = 30;

/** What moves with the drawing: itself, or the whole group it belongs to. */
export function drawingFrame(item: SheetDrawingItem): DrawingRect {
  return item.frame ?? { x: item.xPx, y: item.yPx, w: item.wPx, h: item.hPx };
}

/** A tilted drawing can only be moved: its sides do not run along rows and columns. */
export function drawingHandles(
  item: SheetDrawingItem,
  frame: DrawingRect,
  zoom: number,
): readonly (DrawingHandle & { readonly x: number; readonly y: number })[] {
  if (!item.frame && (item.rotDeg ?? 0) % 180 !== 0) return [];
  const room = ROOM_FOR_SIDE_HANDLE_PX / zoom;
  return HANDLES.filter((h) => (h.dx !== 0 || frame.w >= room) && (h.dy !== 0 || frame.h >= room)).map((h) => ({
    ...h,
    x: frame.x + (frame.w * (h.dx + 1)) / 2,
    y: frame.y + (frame.h * (h.dy + 1)) / 2,
  }));
}

export function drawingHandleAt(
  item: SheetDrawingItem,
  x: number,
  y: number,
  zoom: number,
): DrawingHandle | null {
  const reach = HANDLE_REACH_PX / zoom;
  return (
    drawingHandles(item, drawingFrame(item), zoom).find(
      (h) => Math.abs(x - h.x) <= reach && Math.abs(y - h.y) <= reach,
    ) ?? null
  );
}

function distanceToSegment(px: number, py: number, x1: number, y1: number, x2: number, y2: number): number {
  const len2 = (x2 - x1) ** 2 + (y2 - y1) ** 2;
  const t = len2 === 0 ? 0 : Math.max(0, Math.min(1, ((px - x1) * (x2 - x1) + (py - y1) * (y2 - y1)) / len2));
  return Math.hypot(px - x1 - t * (x2 - x1), py - y1 - t * (y2 - y1));
}

function covers(item: SheetDrawingItem, x: number, y: number, reach: number): boolean {
  const { xPx, yPx, wPx, hPx } = item;
  const [cx, cy] = [xPx + wPx / 2, yPx + hPx / 2];
  const turn = (-(item.rotDeg ?? 0) * Math.PI) / 180;
  const u = cx + (x - cx) * Math.cos(turn) - (y - cy) * Math.sin(turn);
  const v = cy + (x - cx) * Math.sin(turn) + (y - cy) * Math.cos(turn);
  if (u < xPx - reach || u > xPx + wPx + reach || v < yPx - reach || v > yPx + hPx + reach) return false;
  if (item.kind === 'connector') {
    const [x1, x2] = item.flipH ? [xPx + wPx, xPx] : [xPx, xPx + wPx];
    const [y1, y2] = item.flipV ? [yPx + hPx, yPx] : [yPx, yPx + hPx];
    const straight = !/^(bent|curved)/.test(item.shape?.prstGeom ?? '');
    const path = straight ? [[x1, y1], [x2, y2]] : [[x1, y1], [cx, y1], [cx, y2], [x2, y2]];
    return path.slice(1).some(([bx, by], i) => distanceToSegment(u, v, path[i]![0]!, path[i]![1]!, bx!, by!) <= reach);
  }
  // Cells show through a shape with neither fill nor text, and stay within reach: only its outline is it.
  if (item.kind === 'shape' && !item.shape?.fillCss && !item.shape?.text) {
    return u <= xPx + reach || u >= xPx + wPx - reach || v <= yPx + reach || v >= yPx + hPx - reach;
  }
  return u >= xPx && u <= xPx + wPx && v >= yPx && v <= yPx + hPx;
}

/** The topmost drawing at a point of the sheet. */
export function drawingAt(
  drawings: readonly SheetDrawingItem[],
  x: number,
  y: number,
  zoom: number,
): SheetDrawingItem | null {
  let top: SheetDrawingItem | null = null;
  for (const item of drawings) {
    if (!item.hidden && (!top || item.zOrder >= top.zOrder) && covers(item, x, y, EDGE_REACH_PX / zoom)) top = item;
  }
  return top;
}

/** `from` after its handle, or all of it without one, was dragged by (`dx`, `dy`). */
export function dragDrawingRect(
  from: DrawingRect,
  handle: DrawingHandle | null,
  dx: number,
  dy: number,
  keepRatio: boolean,
): DrawingRect {
  if (!handle) return { ...from, x: Math.max(0, from.x + dx), y: Math.max(0, from.y + dy) };
  const side = (start: number, size: number, dir: number, by: number): number => {
    if (dir === 0) return size;
    const grown = Math.max(Math.min(MIN_SIZE_PX, size), size + dir * by);
    return dir < 0 ? Math.min(grown, start + size) : grown;
  };
  let w = side(from.x, from.w, handle.dx, dx);
  let h = side(from.y, from.h, handle.dy, dy);
  if (keepRatio && handle.dx !== 0 && handle.dy !== 0 && from.w > 0 && from.h > 0) {
    let scale = Math.max(w / from.w, h / from.h);
    if (handle.dx < 0) scale = Math.min(scale, (from.x + from.w) / from.w);
    if (handle.dy < 0) scale = Math.min(scale, (from.y + from.h) / from.h);
    w = from.w * scale;
    h = from.h * scale;
  }
  return {
    x: handle.dx < 0 ? from.x + from.w - w : from.x,
    y: handle.dy < 0 ? from.y + from.h - h : from.y,
    w,
    h,
  };
}

/** `item` as it looks once its frame is at `to`. */
export function placedDrawing(item: SheetDrawingItem, to: DrawingRect): SheetDrawingItem {
  const from = drawingFrame(item);
  const [sx, sy] = [from.w > 0 ? to.w / from.w : 1, from.h > 0 ? to.h / from.h : 1];
  return {
    ...item,
    xPx: to.x + (item.xPx - from.x) * sx,
    yPx: to.y + (item.yPx - from.y) * sy,
    wPx: item.wPx * sx,
    hPx: item.hPx * sy,
    ...(item.frame ? { frame: { ...item.frame, ...to } } : {}),
  };
}

export function sameDrawingFrame(a: SheetDrawingItem, b: SheetDrawingItem): boolean {
  return a.id === b.id || (a.frame !== undefined && a.frame.group === b.frame?.group);
}
