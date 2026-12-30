/**
 * @rspreadsheet/core — Motion for the chrome around the grid (docs/DESIGN.md §5).
 *
 * Everything here is an extra on top of a state that CSS already shows: a highlight that is in its new
 * place slides there from the old one, and a popup that is already closed leaves a fading copy. So nothing
 * waits for an animation, and without the Web Animations API (or with reduced motion) the result is the same.
 * Only `transform` and `opacity` move, which the compositor can do while the engine is busy.
 *
 * Licensed under MIT OR Apache-2.0.
 */

const EASE_OUT = 'cubic-bezier(0.16, 1, 0.3, 1)';
const GLIDE_MS = 160;
const SWAP_MS = 180;
const POPUP_OUT_MS = 100;
const DIALOG_OUT_MS = 140;
/** A copy of a larger popup costs more than its fade is worth. */
const MAX_GHOST_NODES = 1500;

export type IndicatorPart = '::before' | '::after';

/** Where something was on screen, kept after the element itself is gone. */
export interface MotionBox {
  readonly left: number;
  readonly top: number;
  readonly width: number;
}

function motionAllowed(el: Element | null | undefined): el is HTMLElement {
  if (!el || typeof el.animate !== 'function') return false;
  const view = el.ownerDocument?.defaultView;
  return !!view && !view.matchMedia?.('(prefers-reduced-motion: reduce)').matches;
}

/** Position of `el`'s indicator as it is drawn now, also halfway through a slide. */
export function indicatorBox(el: HTMLElement | null | undefined, part: IndicatorPart): MotionBox | null {
  if (!motionAllowed(el)) return null;
  const { left, top, width } = el.getBoundingClientRect();
  if (width === 0) return null;
  const drawn = el.ownerDocument.defaultView!.getComputedStyle(el, part).transform;
  if (!drawn || drawn === 'none' || typeof DOMMatrixReadOnly === 'undefined') return { left, top, width };
  const m = new DOMMatrixReadOnly(drawn);
  return { left: left + m.e, top: top + m.f, width: width * m.a };
}

/** Slides the indicator (a `::before` or `::after`) of `to` from where the last one stood. */
export function glideIndicator(from: MotionBox | null, to: HTMLElement | null | undefined, part: IndicatorPart): void {
  if (!from || !motionAllowed(to)) return;
  const { left, top, width } = to.getBoundingClientRect();
  const dx = from.left - left;
  const dy = from.top - top;
  if (width === 0 || (Math.abs(dx) < 1 && Math.abs(dy) < 1)) return;
  to.animate(
    [
      { transform: `translate(${dx}px, ${dy}px) scaleX(${from.width / width})`, transformOrigin: 'left center' },
      { transform: 'none', transformOrigin: 'left center' },
    ],
    { duration: GLIDE_MS, easing: EASE_OUT, pseudoElement: part },
  );
}

/** Content that replaces its neighbour comes in from the side it lies on. */
export function slideInFrom(el: HTMLElement | null | undefined, side: -1 | 1): void {
  if (!motionAllowed(el)) return;
  el.animate([{ opacity: 0, transform: `translateX(${side * 12}px)` }, { opacity: 1, transform: 'none' }], {
    duration: SWAP_MS,
    easing: EASE_OUT,
  });
}

/** Turns the icon of a two-state button when its state changes. */
export function turnIcon(button: HTMLElement | null | undefined): void {
  const icon = button?.querySelector?.('svg');
  if (!motionAllowed(icon)) return;
  icon.animate([{ opacity: 0, transform: 'rotate(-70deg) scale(0.6)' }, { opacity: 1, transform: 'none' }], {
    duration: 240,
    easing: EASE_OUT,
  });
}

/** A figure that changed settles into place, so the eye finds it without reading the others. */
export function settleFigure(el: HTMLElement | null | undefined): void {
  if (!motionAllowed(el)) return;
  el.animate([{ opacity: 0.25 }, { opacity: 1 }], { duration: 200, easing: 'ease-out' });
}

/** Tints the block a fill has just written, once. */
export function flashBlock(
  stage: HTMLElement,
  block: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number },
): void {
  if (!motionAllowed(stage)) return;
  const left = Math.max(0, block.left);
  const top = Math.max(0, block.top);
  const width = Math.min(stage.clientWidth, block.right) - left;
  const height = Math.min(stage.clientHeight, block.bottom) - top;
  if (width <= 0 || height <= 0) return;
  const flash = stage.ownerDocument.createElement('div');
  flash.className = 'rs-range-flash';
  flash.setAttribute('aria-hidden', 'true');
  flash.style.cssText = `left:${left}px;top:${top}px;width:${width}px;height:${height}px`;
  stage.append(flash);
  const fade = flash.animate([{ opacity: 0.24 }, { opacity: 0 }], { duration: 420, easing: 'ease-out' });
  fade.onfinish = fade.oncancel = () => flash.remove();
}

/** Positions of tabs by id, taken before the strip is rebuilt. */
export function tabPositions(tabs: readonly HTMLElement[]): ReadonlyMap<string, number> {
  const at = new Map<string, number>();
  if (!motionAllowed(tabs[0])) return at;
  for (const tab of tabs) {
    const id = tab.dataset['sheetId'];
    if (id !== undefined && tab.isConnected) at.set(id, tab.getBoundingClientRect().left);
  }
  return at;
}

/** Moves reordered tabs to their new place and lets one new tab rise into the strip. */
export function settleTabs(before: ReadonlyMap<string, number>, tabs: readonly HTMLElement[]): void {
  if (before.size === 0 || !motionAllowed(tabs[0])) return;
  const added = tabs.filter((tab) => !before.has(tab.dataset['sheetId'] ?? ''));
  // Another workbook, not another tab.
  if (added.length > 1) return;
  const moved = tabs.map((tab) => {
    const was = before.get(tab.dataset['sheetId'] ?? '');
    return was === undefined ? 0 : was - tab.getBoundingClientRect().left;
  });
  tabs.forEach((tab, i) => {
    const dx = moved[i]!;
    if (Math.abs(dx) >= 1) {
      tab.animate([{ transform: `translateX(${dx}px)` }, { transform: 'none' }], { duration: SWAP_MS, easing: EASE_OUT });
    }
  });
  added[0]?.animate([{ opacity: 0, transform: 'translateY(8px)' }, { opacity: 1, transform: 'none' }], {
    duration: SWAP_MS,
    easing: EASE_OUT,
  });
}

const ROWS = '.rs-menu-item, .rs-list-option';

/** One highlight follows the pointer and the arrow keys through a menu. */
function followRows(popup: HTMLElement): void {
  let current: HTMLElement | null = null;
  const reach = (event: Event): void => {
    const row = (event.target as Element | null)?.closest?.<HTMLElement>(ROWS) ?? null;
    if (row === current) return;
    // The keyboard and a click move the focus too, but only the keyboard shows it.
    if (event.type === 'focusin' && row && !row.matches(':focus-visible')) return;
    const from = current?.isConnected ? indicatorBox(current, '::before') : null;
    current = row && !(row as HTMLButtonElement).disabled ? row : null;
    if (current?.parentElement && from) glideIndicator(from, current, '::before');
  };
  popup.addEventListener('pointerover', reach);
  popup.addEventListener('focusin', reach);
  popup.addEventListener('pointerleave', () => {
    current = null;
  });
}

function copyForExit(popup: HTMLElement): HTMLElement | null {
  if (popup.getElementsByTagName('*').length > MAX_GHOST_NODES) return null;
  const copy = popup.cloneNode(true) as HTMLElement;
  // A cloned frame would load its page again, and a cloned canvas is blank anyway.
  for (const frame of Array.from(copy.querySelectorAll('iframe, script'))) frame.remove();
  for (const el of [copy, ...Array.from(copy.querySelectorAll('[id]'))]) el.removeAttribute('id');
  copy.style.animation = 'none';
  return copy;
}

/**
 * Watches the layer that holds menus, popups and dialogs. The layer itself is emptied at once, as before;
 * the copy that fades lives in a closed shadow root, where neither queries, focus nor a screen reader find it.
 */
export function bindOverlayMotion(root: HTMLElement, layer: HTMLElement): () => void {
  if (typeof MutationObserver === 'undefined' || typeof root.attachShadow !== 'function') return () => {};
  let ghosts: { readonly host: HTMLElement; readonly stage: HTMLElement; live: number } | null = null;

  const stageForGhosts = (): NonNullable<typeof ghosts> => {
    if (ghosts?.host.isConnected) return ghosts;
    const doc = root.ownerDocument;
    const host = doc.createElement('div');
    host.setAttribute('aria-hidden', 'true');
    host.inert = true;
    host.style.cssText = 'position:absolute;inset:0;z-index:79;overflow:hidden;pointer-events:none';
    const shadow = host.attachShadow({ mode: 'closed' });
    const source = root.getRootNode() as ShadowRoot;
    if (source.adoptedStyleSheets?.length) shadow.adoptedStyleSheets = [...source.adoptedStyleSheets];
    else for (const style of Array.from(source.querySelectorAll('style'))) shadow.append(style.cloneNode(true));
    const stage = doc.createElement('div');
    stage.className = 'rs-root';
    stage.style.cssText = 'position:absolute;inset:0;border:0;border-radius:0;box-shadow:none;background:none';
    shadow.append(stage);
    root.append(host);
    ghosts = { host, stage, live: 0 };
    return ghosts;
  };

  const leave = (popup: HTMLElement): void => {
    const copy = copyForExit(popup);
    if (!copy) return;
    const isDialog = popup.classList.contains('rs-modal-scrim');
    const space = stageForGhosts();
    if (root.dataset['rsTheme']) space.stage.dataset['rsTheme'] = root.dataset['rsTheme'];
    space.stage.append(copy);
    // Inserting the copy starts the opening animations of everything in it again: without this, a dialog that
    // closes would vanish for a frame and come back before it fades.
    for (const replay of copy.getAnimations?.({ subtree: true }) ?? []) replay.cancel();
    space.live += 1;
    const duration = isDialog ? DIALOG_OUT_MS : POPUP_OUT_MS;
    const fade = copy.animate([{ opacity: 1 }, { opacity: 0 }], { duration, easing: 'ease-in', fill: 'forwards' });
    if (isDialog && !popup.dataset['dock']) {
      copy.firstElementChild?.animate([{ transform: 'none' }, { transform: 'translateY(6px) scale(0.985)' }], {
        duration,
        easing: 'ease-in',
        fill: 'forwards',
      });
    }
    fade.onfinish = fade.oncancel = () => {
      copy.remove();
      space.live -= 1;
      if (space.live === 0) {
        space.host.remove();
        if (ghosts === space) ghosts = null;
      }
    };
  };

  const watcher = new MutationObserver((records) => {
    if (!motionAllowed(root)) return;
    const added = new Set<HTMLElement>();
    const removed = new Set<HTMLElement>();
    for (const record of records) {
      record.addedNodes.forEach((n) => added.add(n as HTMLElement));
      record.removedNodes.forEach((n) => removed.add(n as HTMLElement));
    }
    for (const popup of added) {
      if (!popup.isConnected) continue;
      followRows(popup);
      if (popup.classList.contains('rs-modal-scrim')) {
        for (const gone of removed) if (gone.classList.contains('rs-modal-scrim')) popup.dataset['chained'] = 'true';
      }
    }
    // A menu that makes way for the next one just goes.
    if (layer.childElementCount > 0) return;
    // Opened and closed within one task: it was never on screen.
    for (const popup of removed) if (!added.has(popup)) leave(popup);
  });
  watcher.observe(layer, { childList: true });
  return () => {
    watcher.disconnect();
    ghosts?.host.remove();
    ghosts = null;
  };
}
