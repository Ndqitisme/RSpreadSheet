/**
 * Brackets and buttons of row and column groups, in a strip left of and above the grid. The strips take
 * their room from the canvas stage, so everything inside it keeps its own coordinates.
 * Licensed under MIT OR Apache-2.0.
 */

import type { Axis, AxisSpan, OutlineAction, SheetBackend } from './backend.js';
import type { ViewportScrollState } from './canvas-renderer.js';
import { colIndexToLetters } from './clipboard.js';
import type { FeatureHost, Localized } from './features/feature.js';
import { NO_LINE, type AxisOutline, type OutlineGroup } from './outline.js';
import { SCROLLBAR_GUTTER_PX } from './scrollbar.js';

function groupAt(groups: readonly OutlineGroup[], line: number): OutlineGroup | undefined {
  let lo = 0;
  let hi = groups.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (groups[mid]!.last < line) lo = mid + 1;
    else hi = mid;
  }
  const group = groups[lo];
  return group && group.first <= line ? group : undefined;
}

export interface OutlineGutterHost {
  readonly backend: SheetBackend;
  readonly readOnly: boolean;
  /** `null` while the grid is covered by another view. */
  readonly viewport: ViewportScrollState | null;
  say(text: Localized): string;
  /** Shows the lines of `axis` up to `level`, or opens or shuts the group of `level` that starts at `first`. */
  act(axis: Axis, action: 'levels' | 'open' | 'shut', level: number, first: number): void;
  addStyles(css: string): void;
  /** The stage has got another size. */
  resized(): void;
  focusGrid(): void;
}

interface Strip {
  readonly axis: Axis;
  readonly root: HTMLElement;
  readonly levels: HTMLElement;
  /** Frozen lines, then those that scroll. */
  readonly panes: readonly [HTMLElement, HTMLElement];
  readonly parts: Map<string, HTMLElement>;
  outline: AxisOutline | null;
  levelKey: string;
  levelButtons: HTMLButtonElement[];
  /** Every button there is now, in reading order. */
  buttons: HTMLButtonElement[];
}

const STYLES = `
.rs-outline {
  position: absolute;
  box-sizing: border-box;
  overflow: hidden;
  background: var(--rs-bg-header);
  color: var(--rs-text-label);
}
.rs-outline[data-axis="row"] { inset: 0 auto 0 0; border-right: 1px solid var(--rs-border); }
.rs-outline[data-axis="col"] { inset: 0 0 auto 0; border-bottom: 1px solid var(--rs-border); }
.rs-outline-pane { position: absolute; overflow: hidden; }
.rs-outline button, .rs-outline i { position: absolute; box-sizing: border-box; padding: 0; }
.rs-outline i { border: 0 solid var(--rs-border-control); pointer-events: none; }
.rs-outline[data-axis="row"] i { border-left-width: 1px; }
.rs-outline[data-axis="col"] i { border-top-width: 1px; }
.rs-outline[data-axis="row"] i.rs-first { border-top-width: 1px; }
.rs-outline[data-axis="row"] i.rs-last { border-bottom-width: 1px; }
.rs-outline[data-axis="col"] i.rs-first { border-left-width: 1px; }
.rs-outline[data-axis="col"] i.rs-last { border-right-width: 1px; }
.rs-outline button {
  border: 1px solid var(--rs-border-control);
  border-radius: 3px;
  background: var(--rs-bg-surface);
  color: inherit;
  font: 600 11px/1 var(--rs-font-ui);
  cursor: pointer;
}
.rs-outline button::after { content: ""; position: absolute; inset: -5px -3px; }
.rs-outline button:hover { background: var(--rs-bg-hover); color: var(--rs-accent-text); }
.rs-outline button:focus-visible { outline: 2px solid var(--rs-accent-indicator); outline-offset: 0; }
.rs-outline button:disabled { color: var(--rs-text-disabled); cursor: default; }
.rs-outline button[aria-expanded] {
  --bar: linear-gradient(currentColor, currentColor) center / 7px 1px no-repeat;
  background: var(--bar), var(--rs-bg-surface);
}
.rs-outline button[aria-expanded="false"] {
  background: var(--bar), linear-gradient(currentColor, currentColor) center / 1px 7px no-repeat, var(--rs-bg-surface);
}
`;

export class OutlineGutter {
  private strips: readonly [Strip, Strip] | null = null;
  private margin = '';
  private language = '';

  constructor(
    private readonly stage: HTMLElement,
    private readonly host: OutlineGutterHost,
  ) {
    host.addStyles(STYLES);
  }

  /** Brings the strips in line with the grid. Called after every painted frame. */
  update(): void {
    const { backend, viewport } = this.host;
    const sheet = backend.getActiveSheetIndex();
    const outlines = (viewport && backend.getOutline?.(sheet)) || null;
    const depths = outlines?.map((o) => o.depth) ?? [0, 0];
    if (!viewport || !outlines || !(depths[0] || depths[1])) {
      this.setMargin(0, 0);
      return;
    }
    const strips = (this.strips ??= [this.createStrip('row'), this.createStrip('col')]);
    const language = this.host.say({ vi: 'Nhóm dòng', en: 'Row groups', zh: '行分组' });
    if (language !== this.language) {
      this.language = language;
      for (const strip of strips) {
        this.clear(strip);
        strip.levelKey = '';
      }
    }

    const { zoom = 1, dpr = 1, scrollX, scrollY, viewportWidth, viewportHeight } = viewport;
    // Odd, so that the plus sign has a middle pixel.
    const size = Math.min(21, Math.max(11, Math.round(15 * zoom))) | 1;
    const pitch = size + 5;
    const thick = depths.map((depth) => (depth ? (depth + 1) * pitch + 5 : 0)) as [number, number];
    this.setMargin(thick[0], thick[1]);

    const m = backend.getSheetMetrics(sheet);
    const flat = backend.getVisibleAxisLayout?.(sheet, scrollX, scrollY, viewportWidth / zoom, viewportHeight / zoom);
    const [cols = 0, moreCols = 0, rows = 0] = Array.from({ length: 3 }, (_, i) => flat?.[i] ?? 0);
    const snap = (px: number): number => Math.round(px * dpr) / dpr;

    strips.forEach((strip, i) => {
      const isRow = strip.axis === 'row';
      const outline = outlines[i]!;
      strip.root.hidden = !outline.depth;
      if (!outline.depth) {
        this.clear(strip);
        return;
      }
      const focused = this.focused(strip);
      const focusedKey = focused && [...strip.parts.keys()].find((key) => strip.parts.get(key) === focused);
      if (strip.outline !== outline) {
        strip.outline = outline;
        this.clear(strip);
      }
      strip.root.style[isRow ? 'width' : 'height'] = `${thick[i]!}px`;
      const before = thick[1 - i]!;
      const header = (isRow ? m.colHeaderHeightPx : m.rowHeaderWidthPx) * zoom;
      const crossHeader = before + header;
      const frozen = isRow ? m.frozenHeightPx : m.frozenWidthPx;
      const scroll = isRow ? scrollY : scrollX;
      const full = (isRow ? viewportHeight : viewportWidth) - SCROLLBAR_GUTTER_PX - header;
      const levelsAt = Math.max(0, snap(crossHeader - (header + size) / 2));
      this.placeLevels(strip, size, pitch, levelsAt);

      const used = new Set<string>();
      strip.buttons = [...strip.levelButtons];
      let at = 4 + 3 * (isRow ? cols + moreCols : 0);
      strip.panes.forEach((pane, scrolls) => {
        const start = scrolls ? frozen + scroll : 0;
        const length = Math.max(0, scrolls ? full - frozen * zoom : Math.min(full, frozen * zoom));
        this.box(pane, isRow, crossHeader + (scrolls ? frozen * zoom : 0), length, 0, thick[i]!);
        const count = isRow ? (scrolls ? (flat?.[3] ?? 0) : rows) : scrolls ? moreCols : cols;
        const toPx = (offset: number): number => (offset - start) * zoom;
        const seen = new Set<OutlineGroup>();
        for (const end = at + 3 * count; at < end; at += 3) {
          const line = flat![at]!;
          const from = toPx(flat![at + 1]!);
          const middle = from + (flat![at + 2]! * zoom) / 2;
          if (from >= length) continue;
          for (const groups of outline.levels) {
            const group = groups && groupAt(groups, line);
            if (!group || seen.has(group)) continue;
            seen.add(group);
            this.placeBracket(strip, pane, group, sheet, used, toPx, snap, length, size, pitch);
          }
          for (const group of outline.bySummary.get(line) ?? []) {
            this.placeToggle(strip, pane, group, used, snap(middle - size / 2), size, pitch);
          }
        }
      });
      for (const [key, part] of strip.parts) {
        if (used.has(key)) continue;
        part.remove();
        strip.parts.delete(key);
      }
      const kept = focusedKey ? (strip.parts.get(focusedKey) as HTMLButtonElement | undefined) : undefined;
      const active = kept ?? strip.buttons.find((button) => button === focused) ?? strip.buttons[0];
      for (const button of strip.buttons) {
        button.tabIndex = button === active ? 0 : -1;
        button.disabled = this.host.readOnly;
      }
      if (kept && kept !== focused) kept.focus();
    });
  }

  dispose(): void {
    this.setMargin(0, 0);
    this.strips?.forEach((strip) => strip.root.remove());
    this.strips = null;
  }

  private focused(strip: Strip): Element | null {
    const root = strip.root.getRootNode?.() as Partial<ShadowRoot> | undefined;
    return root?.activeElement ?? null;
  }

  private setMargin(left: number, top: number): void {
    const margin = left || top ? `${top}px 0 0 ${left}px` : '';
    if (!margin) this.strips?.forEach((strip) => (strip.root.hidden = true));
    if (margin === this.margin) return;
    this.margin = margin;
    this.stage.style.margin = margin;
    // After this frame, which was painted for the old size, and before the browser shows it.
    queueMicrotask(() => this.host.resized());
  }

  private clear(strip: Strip): void {
    for (const part of strip.parts.values()) part.remove();
    strip.parts.clear();
  }

  private box(el: HTMLElement, isRow: boolean, at: number, length: number, cross: number, thick: number): void {
    const main = isRow ? ['top', 'height', 'left', 'width'] : ['left', 'width', 'top', 'height'];
    [at, length, cross, thick].forEach((px, i) => {
      const value = `${px}px`;
      const name = main[i] as 'top';
      if (el.style[name] !== value) el.style[name] = value;
    });
  }

  private createStrip(axis: Axis): Strip {
    const doc = this.stage.ownerDocument;
    const div = (className: string): HTMLElement => {
      const el = doc.createElement('div');
      el.className = className;
      return el;
    };
    const root = div('rs-outline');
    root.setAttribute('data-axis', axis);
    root.setAttribute('role', 'group');
    const levels = div('');
    const panes = [div('rs-outline-pane'), div('rs-outline-pane')] as const;
    root.append(levels, ...panes);
    this.stage.parentElement!.append(root);
    const strip: Strip = { axis, root, levels, panes, parts: new Map(), outline: null, levelKey: '', levelButtons: [], buttons: [] };
    // The grid keeps the keyboard when the strip is used with the mouse.
    root.addEventListener('pointerdown', (e) => e.preventDefault());
    root.addEventListener(
      'wheel',
      (e) => {
        e.preventDefault();
        this.stage.firstElementChild?.dispatchEvent(new WheelEvent('wheel', e));
      },
      { passive: false },
    );
    root.addEventListener('keydown', (e) => {
      const { buttons } = strip;
      const now = buttons.indexOf(e.target as HTMLButtonElement);
      const next = {
        ArrowDown: now + 1,
        ArrowRight: now + 1,
        ArrowUp: now - 1,
        ArrowLeft: now - 1,
        Home: 0,
        End: buttons.length - 1,
      }[e.key];
      if (e.key === 'Escape') this.host.focusGrid();
      else if (next === undefined || e.altKey || e.ctrlKey || e.metaKey) return;
      else buttons[next]?.focus();
      e.preventDefault();
      e.stopPropagation();
    });
    return strip;
  }

  private placeLevels(strip: Strip, size: number, pitch: number, at: number): void {
    const isRow = strip.axis === 'row';
    const depth = strip.outline!.depth;
    const key = `${depth}|${size}|${at}`;
    if (strip.levelKey === key) return;
    strip.levelKey = key;
    const { say } = this.host;
    strip.root.setAttribute(
      'aria-label',
      say(isRow ? { vi: 'Nhóm dòng', en: 'Row groups', zh: '行分组' } : { vi: 'Nhóm cột', en: 'Column groups', zh: '列分组' }),
    );
    strip.levelButtons = Array.from({ length: depth + 1 }, (_, i) => {
      const n = i + 1;
      const label = say(
        isRow
          ? { vi: 'Hiện dòng đến cấp {0}', en: 'Show rows to level {0}', zh: '显示行至级别 {0}', values: [n] }
          : { vi: 'Hiện cột đến cấp {0}', en: 'Show columns to level {0}', zh: '显示列至级别 {0}', values: [n] },
      );
      const button = this.button(label, () => this.host.act(strip.axis, 'levels', n, 0));
      button.textContent = String(n);
      this.box(button, isRow, at, size, 3 + i * pitch, size);
      return button;
    });
    strip.levels.textContent = '';
    strip.levels.append(...strip.levelButtons);
  }

  private button(label: string, run: () => void): HTMLButtonElement {
    const button = this.stage.ownerDocument.createElement('button');
    button.type = 'button';
    button.title = label;
    button.setAttribute('aria-label', label);
    button.addEventListener('click', run);
    return button;
  }

  private placeToggle(
    strip: Strip,
    pane: HTMLElement,
    group: OutlineGroup,
    used: Set<string>,
    at: number,
    size: number,
    pitch: number,
  ): void {
    const { axis } = strip;
    const { level, first, last, shut } = group;
    const isRow = axis === 'row';
    const key = `${level}:${first}`;
    let button = strip.parts.get(key) as HTMLButtonElement | undefined;
    if (!button) {
      const name = (line: number): string => (isRow ? String(line + 1) : colIndexToLetters(line));
      const lines = first === last ? name(first) : `${name(first)}–${name(last)}`;
      const label = this.host.say(
        shut
          ? isRow
            ? { vi: 'Hiện chi tiết dòng {0}, cấp {1}', en: 'Show detail of rows {0}, level {1}', zh: '显示第 {0} 行的明细，级别 {1}', values: [lines, level] }
            : { vi: 'Hiện chi tiết cột {0}, cấp {1}', en: 'Show detail of columns {0}, level {1}', zh: '显示第 {0} 列的明细，级别 {1}', values: [lines, level] }
          : isRow
            ? { vi: 'Ẩn chi tiết dòng {0}, cấp {1}', en: 'Hide detail of rows {0}, level {1}', zh: '隐藏第 {0} 行的明细，级别 {1}', values: [lines, level] }
            : { vi: 'Ẩn chi tiết cột {0}, cấp {1}', en: 'Hide detail of columns {0}, level {1}', zh: '隐藏第 {0} 列的明细，级别 {1}', values: [lines, level] },
      );
      button = this.button(label, () => this.host.act(axis, shut ? 'open' : 'shut', level, first));
      button.setAttribute('aria-expanded', String(!shut));
      strip.parts.set(key, button);
    }
    if (button.parentElement !== pane) pane.append(button);
    this.box(button, isRow, at, size, 3 + (level - 1) * pitch, size);
    used.add(key);
    strip.buttons.push(button);
  }

  private placeBracket(
    strip: Strip,
    pane: HTMLElement,
    group: OutlineGroup,
    sheet: number,
    used: Set<string>,
    toPx: (offset: number) => number,
    snap: (px: number) => number,
    length: number,
    size: number,
    pitch: number,
  ): void {
    const isRow = strip.axis === 'row';
    const { backend } = this.host;
    const edge = (line: number): number =>
      toPx(isRow ? backend.getRowOffsetPx(sheet, line) : backend.getColOffsetPx(sheet, line));
    const { summaryFirst } = strip.outline!;
    // The line runs into the button in the middle of the summary line.
    const { summary } = group;
    const middleOfSummary = summary === NO_LINE ? null : (edge(summary) + edge(summary + 1)) / 2;
    const from = (summaryFirst ? middleOfSummary : null) ?? edge(group.first) + (summaryFirst ? 0 : 4);
    const to = (summaryFirst ? null : middleOfSummary) ?? edge(group.last + 1) - (summaryFirst ? 4 : 0);
    const near = snap(Math.max(-9, from));
    const key = `${pane === strip.panes[0] ? 'f' : 's'}${group.level}:${group.first}`;
    let bracket = strip.parts.get(key);
    if (!bracket) {
      bracket = this.stage.ownerDocument.createElement('i');
      bracket.className = summaryFirst ? 'rs-last' : 'rs-first';
      strip.parts.set(key, bracket);
      // Under the buttons.
      pane.insertBefore(bracket, pane.firstChild);
    }
    const middle = 3 + (group.level - 1) * pitch + (size >> 1);
    this.box(bracket, isRow, near, Math.max(1, snap(Math.min(length + 9, to)) - near), middle, 6);
    used.add(key);
  }
}

/** Selected columns when they are selected whole, otherwise rows; both when `both` is set. */
function selectedSpans(host: FeatureHost, both: boolean): [rows: AxisSpan[], cols: AxisSpan[]] {
  const { rowCount, colCount } = host.backend.getSheetMetrics(host.sheet);
  const rows: AxisSpan[] = [];
  const cols: AxisSpan[] = [];
  for (const { startRow, endRow, startCol, endCol } of host.selections) {
    const wholeCols = startRow === 0 && endRow >= rowCount - 1;
    const wholeRows = startCol === 0 && endCol >= colCount - 1;
    if (!wholeCols || wholeRows) rows.push([startRow, endRow]);
    if (wholeCols || (both && !wholeRows)) cols.push([startCol, endCol]);
  }
  return [rows, cols];
}

export function changeOutline(host: FeatureHost, action: OutlineAction): void {
  let [rows, cols] = selectedSpans(host, action === 'clear');
  const { startRow, endRow, startCol, endCol } = host.selection;
  // As in Excel, clearing from a single cell clears the sheet.
  if (action === 'clear' && startRow === endRow && startCol === endCol) {
    rows = cols = [[0, Number.MAX_SAFE_INTEGER]];
  }
  const { rowCount, colCount } = host.backend.getSheetMetrics(host.sheet);
  const within = (spans: AxisSpan[], count: number): AxisSpan[] =>
    spans.map(([first, last]) => [first, Math.min(last, count - 1)]);
  const done = host.edit((b) => b.editOutline!(host.sheet, within(rows, rowCount), within(cols, colCount), action));
  if (done === false && action === 'group') {
    host.notify(
      host.say({
        vi: 'Không nhóm sâu hơn 7 cấp được.',
        en: 'Groups can be at most 7 levels deep.',
        zh: '分组最多 7 级。',
      }),
    );
  }
}
