/**
 * @rspreadsheet/core — Excel-Grade Adaptive Ribbon Density & Zero-Cut Overflow Navigation Controller.
 *
 * Responsibilities:
 * 1. Switches `.rs-toolbar` across 3 adaptive density tiers (`full` >= 1200px, `medium` >= 890px,
 *    `compact` < 890px) via `ResizeObserver` so 900..1920px windows display all tabs without overflow.
 * 2. Drives `‹` / `›` overflow paddles, vertical-wheel-to-horizontal scrolling, keyboard `focusin`
 *    reveal, and whole-group / whole-tab `clip-path` snapping on `.rs-ribbon-track` and
 *    `.rs-ribbon-tabs` so NO button, icon, or character is ever sliced halfway at a frame edge.
 *
 * Licensed under MIT OR Apache-2.0.
 */

export type RibbonDensityTier = 'full' | 'medium' | 'compact';

const FULL_DENSITY_MIN_WIDTH_PX = 1220;
const MEDIUM_DENSITY_MIN_WIDTH_PX = 890;

export function resolveRibbonDensityTier(toolbarWidthPx: number): RibbonDensityTier {
  if (toolbarWidthPx >= FULL_DENSITY_MIN_WIDTH_PX) return 'full';
  if (toolbarWidthPx >= MEDIUM_DENSITY_MIN_WIDTH_PX) return 'medium';
  return 'compact';
}

/**
 * Applies the roomiest density whose active tab fits: labels differ in width per locale and per tab,
 * so a short tab keeps its labels in a narrow window. Pairs of buttons fold into icons first, in the order
 * of their `data-fold`, before anything else shrinks. `data-ribbon-tight` is the last step before arrows.
 */
export function fitRibbonDensity(toolbar: HTMLElement, toolbarWidthPx: number): void {
  const steps: readonly (readonly [RibbonDensityTier, boolean, number])[] = [
    ['full', false, 0],
    ['full', false, 1],
    ['full', false, 2],
    ['full', false, 3],
    ['full', false, 4],
    ['medium', false, 4],
    [resolveRibbonDensityTier(toolbarWidthPx) === 'compact' ? 'compact' : 'medium', true, 4],
  ];
  // Measured without the arrows: they take room themselves, and would keep a ribbon that fits from going back.
  for (const arrow of Array.from(toolbar.querySelectorAll?.<HTMLElement>('.rs-ribbon-card > [data-ribbon-nav]') ?? [])) {
    arrow.hidden = true;
  }
  const pairs = Array.from(toolbar.querySelectorAll?.<HTMLElement>('[data-fold]') ?? []);
  for (const [tier, tight, fold] of steps) {
    toolbar.dataset['ribbonDensity'] = tier;
    toolbar.dataset['ribbonTight'] = String(tight);
    for (const pair of pairs) pair.classList.toggle('rs-folded', Number(pair.dataset['fold']) <= fold);
    const track = toolbar.querySelector?.<HTMLElement>('.rs-ribbon-track');
    if (!track || track.scrollWidth <= track.clientWidth) return;
  }
}

interface WholeItemClipInsets {
  readonly leftPx: number;
  readonly rightPx: number;
}

interface TrackItemBox {
  readonly left: number;
  readonly right: number;
  readonly isSep: boolean;
}

/**
 * Computes `clip-path: inset(0 rightPx 0 leftPx)` on a horizontally scrollable strip so any item
 * (and its adjacent separator) that partially straddles the left or right viewport edge is cleanly
 * masked at an exact whole-item boundary instead of slicing text or button borders in half.
 */
export function computeWholeItemClipInsets(
  viewportWidth: number,
  scrollLeft: number,
  itemBoxes: readonly TrackItemBox[],
): WholeItemClipInsets {
  if (viewportWidth <= 0 || itemBoxes.length === 0) {
    return { leftPx: 0, rightPx: 0 };
  }
  const viewLeft = scrollLeft;
  const viewRight = scrollLeft + viewportWidth;
  const eps = 1;

  const controls = itemBoxes.filter((b) => !b.isSep && b.right > b.left);
  if (controls.length === 0) return { leftPx: 0, rightPx: 0 };

  let firstFullIdx = -1;
  let lastFullIdx = -1;
  for (let i = 0; i < controls.length; i++) {
    const c = controls[i]!;
    if (c.left >= viewLeft - eps && c.right <= viewRight + eps) {
      if (firstFullIdx < 0) firstFullIdx = i;
      lastFullIdx = i;
    }
  }

  // Fallback if a single control is wider than the entire ultra-narrow viewport: show it unclipped.
  if (firstFullIdx < 0 || lastFullIdx < 0) {
    return { leftPx: 0, rightPx: 0 };
  }

  const firstFull = controls[firstFullIdx]!;
  const lastFull = controls[lastFullIdx]!;
  const hasPartialLeft = controls.slice(0, firstFullIdx).some((c) => c.right > viewLeft + eps);
  const hasPartialRight = controls.slice(lastFullIdx + 1).some((c) => c.left < viewRight - eps);

  const leftPx = hasPartialLeft ? Math.max(0, Math.floor(firstFull.left - viewLeft - 2)) : 0;
  const rightPx = hasPartialRight ? Math.max(0, Math.floor(viewRight - lastFull.right - 2)) : 0;

  if (leftPx + rightPx >= viewportWidth - 24) {
    return { leftPx: 0, rightPx: 0 };
  }
  return { leftPx, rightPx };
}

function measureTrackItems(track: HTMLElement): TrackItemBox[] {
  const trackRect = track.getBoundingClientRect?.();
  const useRect = Boolean(trackRect && trackRect.width > 0);
  const scrollLeft = track.scrollLeft || 0;
  const out: TrackItemBox[] = [];

  for (let i = 0; i < track.children.length; i++) {
    const child = track.children[i] as HTMLElement | undefined;
    if (!child || child.hidden) continue;
    const isSep =
      child.classList.contains('rs-rb-sep') || child.classList.contains('rs-tb-sep');
    if (useRect && trackRect && typeof child.getBoundingClientRect === 'function') {
      const r = child.getBoundingClientRect();
      const left = r.left - trackRect.left + scrollLeft;
      out.push({ left, right: left + r.width, isSep });
    } else {
      const left = child.offsetLeft ?? 0;
      const width = child.offsetWidth ?? 0;
      out.push({ left, right: left + width, isSep });
    }
  }
  return out;
}

function setOverflowButtonDisabled(btn: HTMLElement | null, disabled: boolean): void {
  if (!btn) return;
  const val = disabled ? 'true' : 'false';
  btn.setAttribute('aria-disabled', val);
  btn.dataset['disabled'] = val;
}

/** Whether a finger is the main pointer: strips are swiped then, and need no arrows. */
export function hasCoarsePointer(): boolean {
  return typeof matchMedia === 'function' && matchMedia('(pointer: coarse)').matches;
}

function syncRibbonStripGeometry(
  track: HTMLElement,
  prevBtn: HTMLElement | null,
  nextBtn: HTMLElement | null,
): void {
  const vw = track.clientWidth || 0;
  const sw = track.scrollWidth || 0;
  if (vw <= 0 || sw <= vw + 2 || hasCoarsePointer()) {
    if (prevBtn) prevBtn.hidden = true;
    if (nextBtn) nextBtn.hidden = true;
    track.style.clipPath = '';
    return;
  }

  const sl0 = track.scrollLeft || 0;
  const atStart0 = sl0 <= 1;
  if (prevBtn) prevBtn.hidden = atStart0;
  if (nextBtn) nextBtn.hidden = false;

  const currentVw = track.clientWidth || vw;
  const currentSw = track.scrollWidth || sw;
  const sl = track.scrollLeft || 0;
  const maxScroll = Math.max(0, currentSw - currentVw);
  const atStart = sl <= 1;
  const atEnd = sl >= maxScroll - 1;

  if (prevBtn) prevBtn.hidden = atStart;
  if (nextBtn) nextBtn.hidden = atEnd;
  setOverflowButtonDisabled(prevBtn, atStart);
  setOverflowButtonDisabled(nextBtn, atEnd);

  const boxes = measureTrackItems(track);
  const { leftPx, rightPx } = computeWholeItemClipInsets(currentVw, sl, boxes);
  track.style.clipPath =
    leftPx > 0 || rightPx > 0 ? `inset(0px ${rightPx}px 0px ${leftPx}px)` : '';
}

function stepRibbonStripByDirection(track: HTMLElement, dir: -1 | 1, onSync: () => void): void {
  const vw = track.clientWidth || 0;
  if (vw <= 0) return;
  const sl = track.scrollLeft || 0;
  const controls = measureTrackItems(track).filter((b) => !b.isSep && b.right > b.left);
  if (controls.length === 0) return;

  let targetScroll = sl + dir * Math.max(80, vw * 0.75);
  if (dir > 0) {
    const nextClipped = controls.find((c) => c.right > sl + vw + 1);
    if (nextClipped) targetScroll = Math.max(sl + 24, nextClipped.left - 4);
  } else {
    for (let i = controls.length - 1; i >= 0; i--) {
      const c = controls[i]!;
      if (c.left < sl - 1) {
        targetScroll = Math.max(0, c.right - vw + 4);
        break;
      }
    }
  }

  const maxScroll = Math.max(0, (track.scrollWidth || 0) - vw);
  const clamped = Math.max(0, Math.min(maxScroll, Math.round(targetScroll)));
  if (typeof track.scrollTo === 'function') {
    track.scrollTo({ left: clamped, behavior: 'auto' });
  } else {
    track.scrollLeft = clamped;
  }
  onSync();
}

function bindOverflowNavButton(
  btn: HTMLElement | null,
  dir: -1 | 1,
  onStep: (d: -1 | 1) => void,
): () => void {
  if (!btn) return () => {};
  const onClick = (e: Event): void => {
    e.preventDefault();
    if (btn.dataset['disabled'] === 'true') return;
    onStep(dir);
  };
  const onKey = (e: KeyboardEvent): void => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      if (btn.dataset['disabled'] === 'true') return;
      onStep(dir);
    }
  };
  btn.addEventListener('click', onClick);
  btn.addEventListener('keydown', onKey);
  return () => {
    btn.removeEventListener('click', onClick);
    btn.removeEventListener('keydown', onKey);
  };
}

function revealFocusedRibbonItem(track: HTMLElement, target: HTMLElement | null, onSync: () => void): void {
  if (!target || !track.contains(target)) return;
  let groupEl: HTMLElement | null = target;
  while (groupEl && groupEl.parentElement !== track) {
    groupEl = groupEl.parentElement;
  }
  const vw = track.clientWidth || 0;
  if (!groupEl || vw <= 0) return;

  const visibleChildren = Array.from(track.children).filter((c) => !(c as HTMLElement).hidden);
  const idx = visibleChildren.indexOf(groupEl);
  const box = idx >= 0 ? measureTrackItems(track)[idx] : null;
  if (!box) return;

  const sl = track.scrollLeft || 0;
  if (box.left < sl) {
    track.scrollLeft = Math.max(0, Math.floor(box.left - 4));
    onSync();
  } else if (box.right > sl + vw) {
    track.scrollLeft = Math.max(0, Math.ceil(box.right - vw + 4));
    onSync();
  }
}

export interface ScrollableStripBinding {
  sync(): void;
  dispose(): void;
}

/**
 * Wires `‹` (`prevBtn`) / `›` (`nextBtn`), wheel horizontal scrolling, keyboard focus reveal,
 * and whole-item `clip-path` snapping onto a scrollable Ribbon strip (`track`).
 */
export function bindRibbonScrollableStrip(
  track: HTMLElement,
  prevBtn: HTMLElement | null,
  nextBtn: HTMLElement | null,
  wheelHost: HTMLElement = track,
): ScrollableStripBinding {
  const sync = (): void => syncRibbonStripGeometry(track, prevBtn, nextBtn);
  const onScroll = (): void => sync();
  let pointerDown = false;
  const onPointerDown = (): void => {
    pointerDown = true;
  };
  const onPointerEnd = (): void => {
    pointerDown = false;
  };
  const onFocusIn = (e: FocusEvent): void => {
    if (pointerDown) return;
    revealFocusedRibbonItem(track, e.target as HTMLElement | null, sync);
  };
  const onWheel = (e: WheelEvent): void => {
    const vw = track.clientWidth || 0;
    const sw = track.scrollWidth || 0;
    if (sw <= vw + 2) return;
    const delta = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;
    if (delta === 0) return;
    const prev = track.scrollLeft || 0;
    const next = Math.max(0, Math.min(Math.max(0, sw - vw), prev + delta));
    if (next !== prev) {
      e.preventDefault();
      track.scrollLeft = next;
      sync();
    }
  };

  const cleanPrev = bindOverflowNavButton(prevBtn, -1, (d) => stepRibbonStripByDirection(track, d, sync));
  const cleanNext = bindOverflowNavButton(nextBtn, 1, (d) => stepRibbonStripByDirection(track, d, sync));
  track.addEventListener('scroll', onScroll);
  track.addEventListener('pointerdown', onPointerDown);
  track.addEventListener('mousedown', onPointerDown);
  track.addEventListener('pointerup', onPointerEnd);
  track.addEventListener('pointercancel', onPointerEnd);
  track.addEventListener('mouseup', onPointerEnd);
  track.addEventListener('mouseleave', onPointerEnd);
  track.addEventListener('focusin', onFocusIn);
  wheelHost.addEventListener('wheel', onWheel, { passive: false });

  return {
    sync,
    dispose() {
      cleanPrev();
      cleanNext();
      track.removeEventListener('scroll', onScroll);
      track.removeEventListener('pointerdown', onPointerDown);
      track.removeEventListener('mousedown', onPointerDown);
      track.removeEventListener('pointerup', onPointerEnd);
      track.removeEventListener('pointercancel', onPointerEnd);
      track.removeEventListener('mouseup', onPointerEnd);
      track.removeEventListener('mouseleave', onPointerEnd);
      track.removeEventListener('focusin', onFocusIn);
      wheelHost.removeEventListener('wheel', onWheel);
    },
  };
}
