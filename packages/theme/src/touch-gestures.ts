/**
 * What fingers do on the grid: one scrolls, two zoom and scroll, a tap selects, a second tap edits, a held
 * finger opens the menu. Licensed under MIT OR Apache-2.0.
 */

export interface TouchPoint {
  /** CSS pixels from the top left corner of the grid. */
  readonly x: number;
  readonly y: number;
}

export interface TouchGrid {
  /** Moves the sheet by CSS pixels; `false` when it was already at its edge. */
  scrollBy(dx: number, dy: number): boolean;
  zoomPercent(): number;
  /** Zooms to `percent` and keeps the cell under `at` where it is. */
  zoomTo(percent: number, at: TouchPoint): void;
  tap(at: TouchPoint, isDouble: boolean): void;
  hold(at: TouchPoint): void;
  /** What a finger that starts to move at `at` takes along, or `null` when it scrolls the sheet. */
  grab(at: TouchPoint): TouchDrag | null;
}

export interface TouchDrag {
  move(at: TouchPoint): void;
  end(at: TouchPoint): void;
  cancel(): void;
}

const TAP_SLOP_PX = 8;
const HOLD_MS = 500;
const DOUBLE_TAP_MS = 350;
const DOUBLE_TAP_SLOP_PX = 24;
const MIN_ZOOM_PERCENT = 50;
const MAX_ZOOM_PERCENT = 200;
/** Time constant of the slowdown after a flick. */
const GLIDE_MS = 325;
/** How long before the finger is lifted its speed counts. */
const TRAIL_MS = 100;
const MIN_GLIDE_SPEED = 0.05;

const middleOf = (a: TouchPoint, b: TouchPoint): TouchPoint => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
const distance = (a: TouchPoint, b: TouchPoint): number => Math.hypot(a.x - b.x, a.y - b.y);

/** Takes over the pointers of fingers on `canvas`. Returns the function that lets go of them. */
export function bindTouchGestures(canvas: HTMLCanvasElement, grid: TouchGrid): () => void {
  const fingers = new Map<number, TouchPoint>();
  let start: TouchPoint | null = null;
  let mode: 'press' | 'scroll' | 'drag' | 'pinch' | 'done' = 'done';
  let drag: TouchDrag | null = null;
  let pinch = { spread: 1, percent: 100 };
  let holdTimer: ReturnType<typeof setTimeout> | undefined;
  let held = false;
  let glideFrame = 0;
  let trail: { readonly at: TouchPoint; readonly time: number }[] = [];
  let lastTap: { readonly at: TouchPoint; readonly time: number } | null = null;

  const pointOf = (e: PointerEvent): TouchPoint => {
    const box = canvas.getBoundingClientRect();
    return { x: e.clientX - box.left, y: e.clientY - box.top };
  };
  const stopGlide = (): void => {
    if (glideFrame === 0) return;
    cancelAnimationFrame(glideFrame);
    glideFrame = 0;
  };
  const glide = (vx: number, vy: number): void => {
    let last: number | undefined;
    const step = (now: number): void => {
      glideFrame = requestAnimationFrame(step);
      const dt = now - (last ?? now);
      last = now;
      if (dt === 0) return;
      const slower = Math.exp(-dt / GLIDE_MS);
      vx *= slower;
      vy *= slower;
      if (Math.hypot(vx, vy) < MIN_GLIDE_SPEED || !grid.scrollBy(vx * dt, vy * dt)) stopGlide();
    };
    glideFrame = requestAnimationFrame(step);
  };

  const onDown = (e: PointerEvent): void => {
    if (e.pointerType !== 'touch') return;
    e.preventDefault();
    const at = pointOf(e);
    const wasGliding = glideFrame !== 0;
    stopGlide();
    clearTimeout(holdTimer);
    fingers.set(e.pointerId, at);
    canvas.setPointerCapture(e.pointerId);
    if (fingers.size === 2 && mode !== 'drag') {
      const [a, b] = [...fingers.values()] as [TouchPoint, TouchPoint];
      mode = 'pinch';
      pinch = { spread: Math.max(1, distance(a, b)), percent: grid.zoomPercent() };
      return;
    }
    if (fingers.size > 1) return;
    start = at;
    trail = [{ at, time: e.timeStamp }];
    // A finger that stops a gliding sheet only stops it.
    mode = wasGliding ? 'scroll' : 'press';
    if (!wasGliding) {
      holdTimer = setTimeout(() => {
        mode = 'done';
        held = true;
        grid.hold(at);
      }, HOLD_MS);
    }
  };

  const onMove = (e: PointerEvent): void => {
    const from = fingers.get(e.pointerId);
    if (!from || !start) return;
    const at = pointOf(e);
    if (mode === 'pinch') {
      const before = [...fingers.values()] as [TouchPoint, TouchPoint];
      fingers.set(e.pointerId, at);
      const after = [...fingers.values()] as [TouchPoint, TouchPoint];
      const [was, is] = [middleOf(before[0], before[1]), middleOf(after[0], after[1])];
      grid.scrollBy(was.x - is.x, was.y - is.y);
      const percent = Math.round((pinch.percent * distance(after[0], after[1])) / pinch.spread);
      grid.zoomTo(Math.min(MAX_ZOOM_PERCENT, Math.max(MIN_ZOOM_PERCENT, percent)), is);
      return;
    }
    if (mode === 'press') {
      if (distance(at, start) < TAP_SLOP_PX) return;
      clearTimeout(holdTimer);
      drag = grid.grab(start);
      mode = drag ? 'drag' : 'scroll';
    }
    fingers.set(e.pointerId, at);
    if (mode === 'drag') drag?.move(at);
    else if (mode === 'scroll') {
      grid.scrollBy(from.x - at.x, from.y - at.y);
      trail = [...trail.filter((p) => e.timeStamp - p.time < TRAIL_MS), { at, time: e.timeStamp }];
    }
  };

  const onEnd = (e: PointerEvent): void => {
    if (!fingers.delete(e.pointerId)) return;
    clearTimeout(holdTimer);
    const at = pointOf(e);
    if (e.type === 'pointercancel') {
      drag?.cancel();
      mode = 'done';
    } else if (mode === 'press') {
      const isDouble =
        lastTap !== null && e.timeStamp - lastTap.time < DOUBLE_TAP_MS && distance(at, lastTap.at) < DOUBLE_TAP_SLOP_PX;
      lastTap = isDouble ? null : { at, time: e.timeStamp };
      grid.tap(at, isDouble);
    } else if (mode === 'drag') {
      drag?.end(at);
    } else if (mode === 'scroll') {
      const [first, last] = [trail[0]!, trail.at(-1)!];
      const time = last.time - first.time;
      const flicked = time > 0 && e.timeStamp - last.time < TRAIL_MS;
      if (flicked && !matchMedia('(prefers-reduced-motion: reduce)').matches) {
        glide((first.at.x - last.at.x) / time, (first.at.y - last.at.y) / time);
      }
    }
    drag = null;
    // The finger that stays after a pinch does nothing until it is lifted too.
    mode = 'done';
  };

  // The menu a held finger opened lies under it: lifting the finger must not press an entry.
  const onTouchEnd = (e: TouchEvent): void => {
    if (held) e.preventDefault();
    held = false;
  };

  canvas.addEventListener('touchend', onTouchEnd, { passive: false });
  canvas.addEventListener('pointerdown', onDown);
  canvas.addEventListener('pointermove', onMove);
  canvas.addEventListener('pointerup', onEnd);
  canvas.addEventListener('pointercancel', onEnd);
  return () => {
    clearTimeout(holdTimer);
    stopGlide();
    canvas.removeEventListener('touchend', onTouchEnd);
    canvas.removeEventListener('pointerdown', onDown);
    canvas.removeEventListener('pointermove', onMove);
    canvas.removeEventListener('pointerup', onEnd);
    canvas.removeEventListener('pointercancel', onEnd);
  };
}
