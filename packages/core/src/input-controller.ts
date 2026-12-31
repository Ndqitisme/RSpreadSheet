/**
 * @rspreadsheet/core — Excel-Grade Input Controller, Vietnamese/CJK IME `<textarea>` Mirror & ARIA Live Region
 *
 * Implements:
 * - Inline `<textarea>` mirror anchored at exact active cell coordinates (NEVER `-9999px`) so
 *   Windows Unikey/EVKey (Telex/VNI) and macOS/Windows CJK IME candidate windows stay pinned to the cell.
 * - Complete `compositionstart` / `compositionupdate` / `compositionend` + `beforeinput` + `input`
 *   state machine guaranteeing 0 dropped Vietnamese diacritics (`ệ`, `ộ`, `ữ`, `ẳ`) and 0 character duplication.
 * - ReoGrid `ArrowOrigin`: plain Arrow after whole-row or whole-column selection
 *   steps 1 cell from the focused cell (`activeCell`) instead of jumping to `endCol = 16383` / `endRow = 1048575`,
 *   while `Shift+Arrow` continues extending from the moving selection end.
 * - `F4` reference lock cycling (`A1` -> `$A$1` -> `A$1` -> `$A1` -> `A1`) for cells & ranges.
 * - Multi-range selection (`Ctrl+Click`), `Ctrl+Arrow` data-edge jump, `Tab`/`Enter`/`Esc`, `F2`,
 *   `Ctrl+Z/Y`, `Ctrl+C/V/X`, `Ctrl+B/I/U`, `Ctrl+F`, `Ctrl+P`, `Delete`/`Backspace`, and ARIA live announcements.
 * - Remote collab edit protection: remote deltas never clobber selection or an active IME/text edit.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { withoutFilteredRows } from './filtered-rows.js';
import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  cellInRange,
  formatCellAddress,
  formatRangeAddress,
  lettersToColIndex,
  normalizeRange,
  parseClipboardData,
  serializeClipboardData,
  shiftFormula,
  stripCrossWorkbookExternalFormulas,
  type ClipboardSerializedPayload,
  type SupportedLocaleId,
} from './clipboard.js';
import { PASTE_ALL, type Axis, type AxisSpan, type FillMode, type PasteNotice, type PasteOptions, type SheetBackend, type SheetDrawingItem } from './backend.js';
import type { CanvasViewportRenderer, PageBreakGridOverlay } from './canvas-renderer.js';
import {
  drawingAt,
  drawingFrame,
  drawingHandleAt,
  dragDrawingRect,
  type DrawingHandle,
  type DrawingRect,
} from './drawing-geometry.js';
import {
  autoCloseFormulaParentheses,
  canInsertFormulaReferenceAt,
  insertOrReplaceFormulaReference,
} from './formula-refs.js';
import {
  computeDragEdgeAutoScrollStep,
  expandRangeToMergedClosure,
  resolveMergedMasterCoord,
  snapToNearestVisibleRow,
  stepInsideMultiCellSelection,
  stepVisibleGridAxis,
} from './grid-selection-utils.js';
import { areaSpan, type PageBreakDrop, type PageBreakGrip } from './page-breaks.js';
import type { ValidationAlert } from './rules.js';
import {
  SCROLLBAR_GUTTER_PX,
  SCROLLBAR_PAGE_STEP_RATIO,
  SCROLLBAR_REPEAT_DELAY_MS,
  SCROLLBAR_REPEAT_INTERVAL_MS,
  computeDockedScrollbarLayout,
  computeThumbDragScrollPx,
  hitTestDockedScrollbar,
  type DockedScrollbarLayout,
  type ScrollbarAxis,
} from './scrollbar.js';


const FORMAT_PAINTER_CURSOR =
  `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='24' height='24' viewBox='0 0 24 24' fill='none'%3E` +
  `%3Cpath d='M5 2v8M1 6h8' stroke='%23ffffff' stroke-width='3' stroke-linecap='round'/%3E` +
  `%3Cpath d='M5 2v8M1 6h8' stroke='%231e293b' stroke-width='1.5' stroke-linecap='round'/%3E` +
  `%3Crect x='11' y='9' width='9' height='4' rx='1' fill='%23f59e0b' stroke='%231e293b' stroke-width='1.4'/%3E` +
  `%3Cpath d='M20 11h1.5v3.5H15.5V16' stroke='%231e293b' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round'/%3E` +
  `%3Crect x='14' y='16' width='3' height='5.5' rx='1' fill='%23c2410c' stroke='%231e293b' stroke-width='1.3'/%3E` +
  `%3C/svg%3E") 5 6, copy`;

export interface FormulaLockToggleResult {
  readonly text: string;
  readonly selectionStart: number;
  readonly selectionEnd: number;
  readonly changed: boolean;
}

/** Formats current local date (`YYYY-MM-DD` for `Ctrl+;`) or current local time (`HH:MM` for `Ctrl+Shift+;`). */
export function formatExcelQuickDateOrTime(isTime: boolean, now: Date = new Date()): string {
  if (isTime) {
    return `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
  }
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
}

const FORMULA_REF_TOKEN_RE =
  /((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u00C0-\u1EF9]+)!)?(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?::(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6}))?/g;

const FORMULA_AXIS_RANGE_RE =
  /((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u00C0-\u1EF9]+)!)?(?:(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})|(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6}))/g;

function cycleAxisPairLock(abs1: boolean, t1: string, abs2: boolean, t2: string): string {
  if (!abs1 && !abs2) return `$${t1}:$${t2}`;
  if (abs1 && abs2) return `${t1}:$${t2}`;
  if (!abs1 && abs2) return `$${t1}:${t2}`;
  return `${t1}:${t2}`;
}

function cycleSingleLockState(
  absCol: boolean,
  colLetters: string,
  absRow: boolean,
  rowDigits: string,
): string {
  // Excel F4 cycle: relative (A1) -> absolute ($A$1) -> abs-row (A$1) -> abs-col ($A1) -> relative (A1)
  if (!absCol && !absRow) {
    return `$${colLetters}$${rowDigits}`;
  }
  if (absCol && absRow) {
    return `${colLetters}$${rowDigits}`;
  }
  if (!absCol && absRow) {
    return `$${colLetters}${rowDigits}`;
  }
  return `${colLetters}${rowDigits}`;
}

/**
 * Toggles `$` absolute locks on the cell or range reference touching `[caretStart, caretEnd]`
 * inside a formula string (`=SUM(A1:B5)` -> `=SUM($A$1:$B$5)` -> `=SUM(A$1:B$5)` -> `=SUM($A1:$B5)` -> `=SUM(A1:B5)`).
 */
export function toggleFormulaReferenceLock(
  formulaText: string,
  caretStart: number,
  caretEnd = caretStart,
): FormulaLockToggleResult {
  if (!formulaText.trimStart().startsWith('=')) {
    return {
      text: formulaText,
      selectionStart: caretStart,
      selectionEnd: caretEnd,
      changed: false,
    };
  }

  const selLo = Math.max(0, Math.min(caretStart, caretEnd));
  const selHi = Math.min(formulaText.length, Math.max(caretStart, caretEnd));

  // Build mask of double-quoted string literal positions so `"A1"` inside strings is never mutated!
  const inDoubleQuote = new Uint8Array(formulaText.length);
  let insideStr = false;
  for (let i = 0; i < formulaText.length; i++) {
    if (formulaText[i] === '"') {
      inDoubleQuote[i] = 1;
      insideStr = !insideStr;
    } else if (insideStr) {
      inDoubleQuote[i] = 1;
    }
  }

  FORMULA_REF_TOKEN_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  const edits: { readonly start: number; readonly end: number; readonly replacement: string }[] = [];

  while ((match = FORMULA_REF_TOKEN_RE.exec(formulaText)) !== null) {
    const tokenStart = match.index;
    const tokenEnd = tokenStart + match[0].length;

    if (inDoubleQuote[tokenStart] === 1) {
      continue;
    }
    // Reject function names like `LOG10(` or `ATAN2(` and trailing identifier suffixes
    const nextChar = formulaText[tokenEnd] ?? '';
    if (nextChar === '(' || /[A-Za-z0-9_.]/.test(nextChar)) {
      continue;
    }
    // Reject tokens glued onto an identifier prefix without a sheet `!`
    if (!match[1] && tokenStart > 0) {
      const prevChar = formulaText[tokenStart - 1] ?? '';
      if (/[A-Za-z0-9_.]/.test(prevChar)) {
        continue;
      }
    }

    // Validate Excel column (A..XFD) and row (1..1048576) bounds
    const c1Idx = lettersToColIndex(match[3]!);
    const r1Num = Number(match[5]!);
    if (c1Idx === null || r1Num < 1 || r1Num > EXCEL_MAX_ROWS) {
      continue;
    }
    if (match[7] !== undefined && match[9] !== undefined) {
      const c2Idx = lettersToColIndex(match[7]);
      const r2Num = Number(match[9]);
      if (c2Idx === null || r2Num < 1 || r2Num > EXCEL_MAX_ROWS) {
        continue;
      }
    }

    const touchesCaret =
      selLo === selHi
        ? selLo >= tokenStart && selLo <= tokenEnd
        : selLo < tokenEnd && selHi > tokenStart;

    if (!touchesCaret) {
      continue;
    }

    const sheetPrefix = match[1] ?? '';
    const c1Abs = match[2] === '$';
    const c1Col = match[3]!;
    const r1Abs = match[4] === '$';
    const r1Row = match[5]!;

    let replacement = `${sheetPrefix}${cycleSingleLockState(c1Abs, c1Col, r1Abs, r1Row)}`;
    if (match[7] !== undefined && match[9] !== undefined) {
      const c2Abs = match[6] === '$';
      const c2Col = match[7];
      const r2Abs = match[8] === '$';
      const r2Row = match[9];
      replacement += `:${cycleSingleLockState(c2Abs, c2Col, r2Abs, r2Row)}`;
    }

    edits.push({ start: tokenStart, end: tokenEnd, replacement });
    if (selLo === selHi) {
      break;
    }
  }

  if (edits.length === 0) {
    FORMULA_AXIS_RANGE_RE.lastIndex = 0;
    while ((match = FORMULA_AXIS_RANGE_RE.exec(formulaText)) !== null) {
      const tokenStart = match.index;
      const tokenEnd = tokenStart + match[0].length;
      if (inDoubleQuote[tokenStart] === 1) continue;
      const nextChar = formulaText[tokenEnd] ?? '';
      if (nextChar === '(' || /[A-Za-z0-9_.]/.test(nextChar)) continue;
      if (!match[1] && tokenStart > 0 && /[A-Za-z0-9_.]/.test(formulaText[tokenStart - 1] ?? '')) {
        continue;
      }
      const touchesCaret =
        selLo === selHi
          ? selLo >= tokenStart && selLo <= tokenEnd
          : selLo < tokenEnd && selHi > tokenStart;
      if (!touchesCaret) continue;

      const sheetPrefix = match[1] ?? '';
      let replacement = '';
      if (match[3] !== undefined && match[5] !== undefined) {
        if (lettersToColIndex(match[3]) === null || lettersToColIndex(match[5]) === null) continue;
        replacement = `${sheetPrefix}${cycleAxisPairLock(match[2] === '$', match[3], match[4] === '$', match[5])}`;
      } else if (match[7] !== undefined && match[9] !== undefined) {
        const r1 = Number(match[7]);
        const r2 = Number(match[9]);
        if (r1 < 1 || r1 > EXCEL_MAX_ROWS || r2 < 1 || r2 > EXCEL_MAX_ROWS) continue;
        replacement = `${sheetPrefix}${cycleAxisPairLock(match[6] === '$', match[7], match[8] === '$', match[9])}`;
      } else {
        continue;
      }
      edits.push({ start: tokenStart, end: tokenEnd, replacement });
      if (selLo === selHi) break;
    }
  }

  if (edits.length === 0) {
    return {
      text: formulaText,
      selectionStart: caretStart,
      selectionEnd: caretEnd,
      changed: false,
    };
  }

  if (selLo === selHi) {
    const only = edits[0]!;
    const updated =
      formulaText.slice(0, only.start) + only.replacement + formulaText.slice(only.end);
    const newEnd = only.start + only.replacement.length;
    return {
      text: updated,
      selectionStart: newEnd,
      selectionEnd: newEnd,
      changed: true,
    };
  }

  let updated = '';
  let cursor = 0;
  let totalDelta = 0;
  let firstEditStart = edits[0]!.start;
  let lastEditNewEnd = 0;

  for (const ed of edits) {
    updated += formulaText.slice(cursor, ed.start) + ed.replacement;
    totalDelta += ed.replacement.length - (ed.end - ed.start);
    lastEditNewEnd = updated.length;
    cursor = ed.end;
  }
  updated += formulaText.slice(cursor);

  const nextSelStart = Math.min(selLo, firstEditStart);
  const nextSelEnd = Math.max(selHi + totalDelta, lastEditNewEnd);

  return {
    text: updated,
    selectionStart: nextSelStart,
    selectionEnd: nextSelEnd,
    changed: true,
  };
}


/** The closest visible worksheet before (`-1`) or after (`1`) one, by default the active one. */
export function neighbourSheet(
  backend: SheetBackend,
  step: 1 | -1,
  from = backend.getActiveSheetIndex(),
): number | null {
  const sheets = backend.listSheets();
  let index = from + step;
  while (sheets[index]?.hidden) index += step;
  return sheets[index] ? index : null;
}

const lines = (text: string): string => text.replace(/\r\n?/g, '\n').replace(/\n$/, '');

export interface TextareaMirrorLike {
  value: string;
  selectionStart: number;
  selectionEnd: number;
  readOnly?: boolean;
  style: CSSStyleDeclaration | Record<string, string>;
  focus(options?: { preventScroll?: boolean }): void;
  select?(): void;
  setSelectionRange?(start: number, end: number): void;
  addEventListener?(type: string, listener: (ev: Event) => void): void;
  removeEventListener?(type: string, listener: (ev: Event) => void): void;
}

export interface AriaLiveElementLike {
  textContent: string | null;
  setAttribute?(name: string, value: string): void;
}

export interface GridKeyEventLike {
  readonly key: string;
  readonly code?: string;
  readonly keyCode?: number;
  readonly ctrlKey?: boolean;
  readonly metaKey?: boolean;
  readonly shiftKey?: boolean;
  readonly altKey?: boolean;
  readonly isComposing?: boolean;
  readonly defaultPrevented?: boolean;
  preventDefault?(): void;
  stopPropagation?(): void;
}

export interface GridCompositionEventLike {
  readonly data?: string | null;
}

export interface GridInputEventLike {
  readonly inputType?: string;
  readonly data?: string | null;
  readonly isComposing?: boolean;
  preventDefault?(): void;
}

/** How far from a handle a finger still holds it, in CSS pixels. */
const TOUCH_REACH_PX = 22;

export interface GridPointerEventLike {
  /** X coordinate relative to canvas top-left in CSS px. */
  readonly offsetX: number;
  /** Y coordinate relative to canvas top-left in CSS px. */
  readonly offsetY: number;
  readonly button?: number;
  readonly buttons?: number;
  readonly ctrlKey?: boolean;
  readonly metaKey?: boolean;
  readonly shiftKey?: boolean;
  readonly detail?: number;
  preventDefault?(): void;
}

/** A finished fill, as needed to do it again in another way. */
export interface FillAction {
  readonly sheet: number;
  readonly source: CellRange;
  readonly target: CellRange;
}

/** Portable per-tab snapshot of selection, multi-ranges, and any uncommitted in-progress cell edit. */
export interface InputSelectionAndEditSnapshot {
  readonly activeCell: CellCoord | null;
  readonly selectionAnchor: CellCoord | null;
  readonly selectionEnd: CellCoord | null;
  readonly selectionScope: SelectionAxisScope;
  readonly extraRanges: readonly CellRange[];
  readonly editing: {
    readonly coord: CellCoord;
    readonly sheetIdx: number;
    readonly source: 'mirror' | 'formula-bar';
    readonly openingText: string;
    readonly openedByTyping: boolean;
    readonly dirty: boolean;
    readonly needsWrap: boolean;
    readonly draftText: string;
    readonly selectionStart: number;
    readonly selectionEnd: number;
  } | null;
}

/** Keys that run a command from `features/`. */
const COMMAND_KEYS: Readonly<Record<string, string>> = {
  'Ctrl+D': 'fill-down',
  'Ctrl+E': 'flash-fill',
  'Ctrl+R': 'fill-right',
  'Ctrl+`': 'toggle-show-formulas',
  'Ctrl+9': 'hide-rows',
  'Ctrl+Shift+9': 'unhide-rows',
  'Ctrl+0': 'hide-cols',
  'Ctrl+Shift+0': 'unhide-cols',
  'Alt+Shift+ARROWRIGHT': 'group',
  'Alt+Shift+ARROWLEFT': 'ungroup',
  'Ctrl+Alt+V': 'paste-special',
  'Shift+F2': 'edit-note',
  'Ctrl+K': 'edit-link',
  'Ctrl+F3': 'names',
  'Alt+F1': 'quick-chart',
  'Alt+=': 'quick-sum',
  'Alt+Shift++': 'quick-sum',
  'Ctrl+Shift+L': 'toggle-filter',
  'Ctrl+1': 'format-cells',
  'Ctrl+-': 'delete-struct',
  'Ctrl++': 'insert-struct',
  'Ctrl+Shift++': 'insert-struct',
  'Ctrl+Shift+=': 'insert-struct',
  'Shift+F11': 'insert-sheet',
};

/** View-only command shortcuts that stay available in `readOnly` mode. */
const READONLY_SAFE_COMMANDS = new Set<string>(['toggle-show-formulas']);

/** Name of a key as `COMMAND_KEYS` writes it, whatever the keyboard layout. */
function commandKeyName(ev: GridKeyEventLike): string {
  const { key } = ev;
  const shift = Boolean(ev.shiftKey);
  const digit = /^Digit(\d)$/.exec(ev.code ?? '')?.[1];
  return (
    ev.code === 'Backquote' || key === '`' || (shift && key === '~')
      ? '`'
      : ev.code === 'Equal' && !shift
        ? '='
        : ev.code === 'Equal' && shift
          ? '+'
          : ev.code === 'NumpadAdd' || key === '+'
            ? '+'
            : ev.code === 'Minus' || ev.code === 'NumpadSubtract' || key === '-'
              ? '-'
              : (digit ?? key.toUpperCase())
  );
}

/** The command a key runs, if any. */
export function commandForKey(ev: GridKeyEventLike): string | undefined {
  const ctrl = ev.ctrlKey || ev.metaKey;
  return COMMAND_KEYS[
    `${ctrl ? 'Ctrl+' : ''}${ev.altKey ? 'Alt+' : ''}${ev.shiftKey ? 'Shift+' : ''}${commandKeyName(ev)}`
  ];
}

const drawingCursor = (handle: DrawingHandle | null): string => {
  if (!handle) return 'move';
  if (handle.dx === 0) return 'ns-resize';
  if (handle.dy === 0) return 'ew-resize';
  return handle.dx === handle.dy ? 'nwse-resize' : 'nesw-resize';
};

/** Part of the grid that is dragged by itself. */
type Handle =
  | { readonly kind: 'col-edge'; readonly col: number }
  | { readonly kind: 'row-edge'; readonly row: number }
  | { readonly kind: 'fill'; readonly range: CellRange }
  | { readonly kind: 'page'; readonly grip: PageBreakGrip }
  | { readonly kind: 'move'; readonly range: CellRange };

function pageBreakCursor(grip: PageBreakGrip): string {
  if (grip.kind === 'break') return grip.axis === 'row' ? 'row-resize' : 'col-resize';
  if (!grip.row) return 'ew-resize';
  if (!grip.col) return 'ns-resize';
  return (grip.row === 'endRow') === (grip.col === 'endCol') ? 'nwse-resize' : 'nesw-resize';
}

type EdgeScrollKind = Parameters<typeof computeDragEdgeAutoScrollStep>[0]['dragKind'];

/** Which way the grid scrolls by itself while the pointer is held at its edge. */
function edgeScrollKind(
  drag: { readonly kind: EdgeScrollKind | 'ref-edit' | 'drawing' } | { readonly kind: 'page'; readonly grip: PageBreakGrip },
): EdgeScrollKind {
  if (drag.kind === 'page') {
    const { grip } = drag;
    const [moves, across] = grip.kind === 'break' ? [grip.axis === 'row', grip.axis === 'col'] : [grip.row, grip.col];
    return moves && across ? 'cells' : moves ? 'rows' : 'cols';
  }
  return drag.kind === 'ref-edit' || drag.kind === 'drawing' ? 'cells' : drag.kind;
}

const MIN_COL_PX = 36;
const MIN_ROW_PX = 20;

export type SelectionAxisScope = 'cells' | 'whole-rows' | 'whole-cols' | 'all';

export interface SelectionInfo {
  readonly activeCell: CellCoord | null;
  readonly primaryRange: CellRange | null;
  readonly extraRanges: readonly CellRange[];
  readonly scope: SelectionAxisScope;
  readonly addressLabel: string;
}

export interface InputControllerCallbacks {
  onSelectionChange?(info: SelectionInfo): void;
  onEditDraftChange?(draftText: string, isEditing: boolean, caretPos?: number): void;
  /** Allows host inline autocomplete to intercept `ArrowUp`/`ArrowDown`/`Tab` while inline editing. */
  onEditKeyDown?(ev: GridKeyEventLike): boolean;
  /** Supplies active Formula Bar state when the user edits a formula from the Formula Bar in Point Mode. */
  getFormulaBarState?(): {
    readonly focused: boolean;
    readonly value: string;
    readonly selectionStart: number;
    readonly selectionEnd: number;
  } | null;
  /** Called when Point Mode inserts or extends a cell/range reference into the active formula draft. */
  onPointModeDraftUpdate?(
    nextText: string,
    caretPos: number,
    source: 'mirror' | 'formula-bar',
  ): void;
  onCommitCell?(coord: CellCoord, committedText: string): void;
  onClipboardWrite?(payload: ClipboardSerializedPayload): void;
  onPasteNotice?(notice: PasteNotice): void;
  onRequestFind?(replaceMode: boolean): void;
  /** Returns `false` when the host suppresses core print handling so the shortcut can bubble. */
  onRequestPrint?(): boolean | void;
  onRequestFilterPopup?(col: number, anchorRect: { x: number; y: number; w: number; h: number }): void;
  onRequestContextMenu?(info: {
    readonly target: 'cell' | 'row-header' | 'col-header';
    readonly clientX: number;
    readonly clientY: number;
    readonly row: number;
    readonly col: number;
  }): void;
  onRequestDrawingMenu?(at: { readonly clientX: number; readonly clientY: number }, item: SheetDrawingItem): void;
  onRequestChartEdit?(id: number): void;
  onRequestCommand?(featureId: string): void;
  /** Undoes or redoes one step; returns whether there was one. */
  onRequestHistoryStep?(redo: boolean): boolean;
  onFilled?(fill: FillAction): void;
  onFormatPainterChange?(active: boolean, locked?: boolean): void;
  /** Optional Excel confirmation before drag-dropping cells onto non-empty destination cells. */
  onConfirmMoveOverwrite?(
    info: {
      readonly sheetIdx: number;
      readonly src: CellRange;
      readonly dest: CellRange;
      readonly isCopy: boolean;
    },
    proceed: () => void,
  ): void;
  /** A page break or an edge of the printed area was dropped in the page break preview. */
  onPageBreakDrop?(drop: PageBreakDrop): void;
  /** Optional RefEdit interceptor: when returning `true`, grid drag/click populates an open dialog's range input. */
  onRefEditPointerRange?(range: CellRange, phase: 'start' | 'move' | 'end'): boolean;
  onSheetSwitched?(sheetIndex: number): void;
  onDataMutated?(): void;
  /** The workbook refused an edit. Without this callback the error is thrown. */
  onEditError?(err: unknown): void;
  /** Invoked when a cell/formula commit is rejected so the active editor keeps focus and caret. */
  onEditCommitRejected?(
    source: 'mirror' | 'formula-bar',
    draftText: string,
    selectionStart: number,
    selectionEnd: number,
  ): void;
  /** Invoked when the user cancels an active edit (`Escape`). */
  onEditCanceled?(): void;
  /**
   * An entry breaks the validation rule of its cell. The editor stays open until one of `answers`
   * is called. Without this callback the entry is accepted.
   */
  onInvalidInput?(
    alert: ValidationAlert,
    answers: { readonly accept: () => void; readonly cancel: () => void; readonly retry?: () => void },
  ): void;
  /** The active cell, its place or its contents changed. */
  onActiveCellPlaced?(): void;
  /** Alt+Down. Returns whether the active cell had a list to open. */
  onRequestCellList?(): boolean;
}

export interface InputControllerOptions {
  readonly backend: SheetBackend;
  readonly renderer?: CanvasViewportRenderer | null;
  readonly textarea: TextareaMirrorLike;
  readonly ariaLiveRegion?: AriaLiveElementLike | null;
  readonly ariaActiveCellNode?: AriaLiveElementLike | null;
  readonly readOnly?: boolean;
  readonly callbacks?: InputControllerCallbacks;
  readonly requestFrame?: (cb: (timestampMs: number) => void) => number;
  readonly cancelFrame?: (id: number) => void;
}


export class SpreadsheetInputController {
  private backend: SheetBackend;
  private renderer: CanvasViewportRenderer | null;
  readonly textarea: TextareaMirrorLike;
  private readonly ariaLive: AriaLiveElementLike | null;
  private readonly ariaCellNode: AriaLiveElementLike | null;
  private readOnly: boolean;
  private resizedTo: number | null = null;
  private readonly callbacks: InputControllerCallbacks;
  private readonly reqFrame: (cb: (timestampMs: number) => void) => number;
  private readonly canFrame: (id: number) => void;

  // Selection state (supports ClearSelection null state, ArrowOrigin, and Ctrl+Click multi-ranges)
  private activeCell: CellCoord | null = { row: 0, col: 0 };
  private selectionAnchor: CellCoord | null = { row: 0, col: 0 };
  private selectionEnd: CellCoord | null = { row: 0, col: 0 };
  private selectionScope: SelectionAxisScope = 'cells';
  private extraRanges: CellRange[] = [];
  /** Where Tab left off, and the column Enter returns to. */
  private tabRun: (CellCoord & { readonly startCol: number }) | null = null;

  private copyRange: CellRange | null = null;
  private isCutMode = false;
  private internalClipboard: ClipboardSerializedPayload | null = null;
  private copySheetId = 0;
  private copyWorkbookId: string | undefined = undefined;
  /** Ctrl+Shift+V was pressed: the paste event that follows takes values only. */
  private pastesValues = false;
  private formatPainter: { readonly sheetId: number; readonly range: CellRange; readonly keep: boolean } | null =
    null;

  // Editing & Vietnamese/CJK IME state machine
  private editing = false;
  private editCoord: CellCoord | null = null;
  private editSheetIdx = 0;
  private lastEditSource: 'mirror' | 'formula-bar' = 'mirror';
  private editOpeningText = '';
  private editOpenedByTyping = false;
  private editNavigationMode: 'enter' | 'edit' = 'edit';
  private editDirty = false;
  private editNeedsWrap = false;
  private composing = false;
  private compositionJustEnded = false;
  private pointModeSpan: {
    readonly start: number;
    readonly end: number;
    readonly sheetIdx: number;
    readonly source: 'mirror' | 'formula-bar';
  } | null = null;
  private pointModeAnchor: CellCoord | null = null;
  private pointModeCursor: CellCoord | null = null;
  private pendingCheckboxClick: {
    readonly sheetIdx: number;
    readonly row: number;
    readonly col: number;
    readonly startX: number;
    readonly startY: number;
    readonly nextVal: boolean;
    cancelled: boolean;
  } | null = null;

  private selectedDrawing: { readonly sheetIdx: number; readonly id: number } | null = null;

  // Pointer drag tracking
  private dragMode:
    | null
    | { readonly kind: 'cells' }
    | { readonly kind: 'rows'; readonly anchorRow: number }
    | { readonly kind: 'cols'; readonly anchorCol: number }
    | {
        readonly kind: 'resize-col';
        readonly col: number;
        readonly startX: number;
        readonly startW: number;
        readonly previewSpans: readonly AxisSpan[];
        readonly initialSizes: readonly { readonly index: number; readonly size: number }[];
      }
    | {
        readonly kind: 'resize-row';
        readonly row: number;
        readonly startY: number;
        readonly startH: number;
        readonly previewSpans: readonly AxisSpan[];
        readonly initialSizes: readonly { readonly index: number; readonly size: number }[];
      }
    | { readonly kind: 'fill-handle'; readonly sourceRange: CellRange }
    | {
        readonly kind: 'page';
        readonly grip: PageBreakGrip;
        /** The page breaks as they were drawn before the drag. */
        readonly before: PageBreakGridOverlay;
        drop: PageBreakDrop | null;
      }
    | {
        readonly kind: 'drawing';
        readonly item: SheetDrawingItem;
        readonly handle: DrawingHandle | null;
        /** Where on the sheet it was grabbed. */
        readonly grabbed: { readonly x: number; readonly y: number };
        placement: DrawingRect | null;
      }
    | {
        readonly kind: 'move-selection';
        readonly sourceRange: CellRange;
        readonly grabRowOffset: number;
        readonly grabColOffset: number;
        readonly initialActiveCell: CellCoord;
        readonly downHit: CellCoord;
        previewRange: CellRange | null;
      }
    | {
        readonly kind: 'ref-edit';
        readonly anchor: CellCoord;
        lastRange: CellRange;
      }
    | {
        readonly kind: 'point-mode';
        readonly anchor: CellCoord;
        replaceStart: number;
        replaceEnd: number;
        readonly sheetIdx: number;
        readonly source: 'mirror' | 'formula-bar';
      }
    | {
        readonly kind: 'scrollbar-thumb';
        readonly axis: ScrollbarAxis;
        grabOffsetCss: number;
        trackStartCss: number;
        trackLenCss: number;
        thumbLenCss: number;
        maxScrollPx: number;
        readonly initialScrollPx: number;
        lastPosCss: number;
      }
    | {
        readonly kind: 'scrollbar-track';
        readonly axis: ScrollbarAxis;
        readonly direction: -1 | 1;
        pointerPosCss: number;
      } = null;

  private trackRepeatDelayTimer: ReturnType<typeof setTimeout> | null = null;
  private rawSelectionLead: CellCoord | null = null;
  private trackRepeatIntervalTimer: ReturnType<typeof setInterval> | null = null;
  private autoScrollRafId: number | null = null;
  private thumbExpandRafId: number | null = null;
  private lastDragPointerCss: { readonly x: number; readonly y: number } | null = null;
  private downPointerCss: { readonly x: number; readonly y: number } | null = null;
  private hasDraggedMove = false;

  private readonly boundHandlers: { readonly type: string; readonly fn: (e: unknown) => void }[] =
    [];
  private lastPrimaryDownMs = 0;
  private lastPrimaryDownX = -1000;
  private lastPrimaryDownY = -1000;

  constructor(options: InputControllerOptions) {
    this.backend = options.backend;
    this.renderer = options.renderer ?? null;
    this.textarea = options.textarea;
    this.ariaLive = options.ariaLiveRegion ?? null;
    this.ariaCellNode = options.ariaActiveCellNode ?? null;
    this.readOnly = Boolean(options.readOnly);
    this.callbacks = options.callbacks ?? {};
    this.reqFrame =
      options.requestFrame ??
      (typeof requestAnimationFrame === 'function'
        ? (cb) => requestAnimationFrame(cb)
        : (cb) => Number(setTimeout(() => cb(Date.now()), 16)));
    this.canFrame =
      options.cancelFrame ??
      (typeof cancelAnimationFrame === 'function'
        ? (id) => cancelAnimationFrame(id)
        : (id) => clearTimeout(id));

    this.bindTextareaEvents();
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  get isEditing(): boolean {
    return this.editing;
  }

  get isPaintingFormat(): boolean {
    return this.formatPainter !== null;
  }

  get isFormatPainterLocked(): boolean {
    return Boolean(this.formatPainter?.keep);
  }

  /** Returns `true` while an active cell edit has uncommitted changes differing from the opening cell text. */
  hasUncommittedEditChanges(formulaBarValue?: string | null): boolean {
    if (!this.editing) return false;
    const fb = this.callbacks.getFormulaBarState?.() ?? null;
    const currentText =
      formulaBarValue !== undefined && formulaBarValue !== null && this.lastEditSource === 'formula-bar'
        ? formulaBarValue
        : fb && (fb.focused || this.lastEditSource === 'formula-bar')
          ? fb.value
          : this.textarea.value;
    return currentText !== this.editOpeningText;
  }

  get isComposing(): boolean {
    return this.composing;
  }

  get currentActiveCell(): CellCoord | null {
    return this.activeCell ? { ...this.activeCell } : null;
  }

  get currentPrimaryRange(): CellRange | null {
    if (!this.selectionAnchor || !this.selectionEnd) return null;
    return normalizeRange({
      startRow: this.selectionAnchor.row,
      startCol: this.selectionAnchor.col,
      endRow: this.selectionEnd.row,
      endCol: this.selectionEnd.col,
    });
  }

  get currentExtraRanges(): readonly CellRange[] {
    return this.extraRanges.slice();
  }

  get allSelectedRanges(): readonly CellRange[] {
    const primary = this.currentPrimaryRange;
    return primary ? [...this.extraRanges, primary] : this.extraRanges.slice();
  }

  /** The selection without the rows a filter hides: what an edit of the selection applies to. */
  get editableRanges(): readonly CellRange[] {
    return withoutFilteredRows(this.backend, this.backend.getActiveSheetIndex(), this.allSelectedRanges);
  }

  get currentScope(): SelectionAxisScope {
    return this.selectionScope;
  }

  get draftValue(): string {
    return this.textarea.value;
  }

  get lastInternalClipboard(): ClipboardSerializedPayload | null {
    return this.internalClipboard;
  }

  setReadOnly(ro: boolean): void {
    this.readOnly = ro;
    if (this.textarea.readOnly !== undefined) {
      this.textarea.readOnly = ro;
    }
    if (ro && this.editing) {
      this.cancelEdit();
    }
    if (ro) this.stopFormatPainter();
  }

  setBackend(backend: SheetBackend, syncSelection = true): void {
    this.backend = backend;
    if (syncSelection) {
      this.syncSelectionToBackend();
    }
    this.repositionTextareaMirror();
  }

  /** Captures selection + uncommitted cell edit draft without committing or discarding it. */
  captureStateSnapshot(): InputSelectionAndEditSnapshot {
    let editingSnap: InputSelectionAndEditSnapshot['editing'] = null;
    if (this.editing && this.editCoord) {
      const fb = this.callbacks.getFormulaBarState?.() ?? null;
      const useFb = Boolean(fb && (fb.focused || this.lastEditSource === 'formula-bar'));
      const draftText = useFb ? fb!.value : this.textarea.value;
      const selectionStart = useFb
        ? fb!.selectionStart
        : (this.textarea.selectionStart ?? draftText.length);
      const selectionEnd = useFb
        ? fb!.selectionEnd
        : (this.textarea.selectionEnd ?? draftText.length);
      editingSnap = {
        coord: { row: this.editCoord.row, col: this.editCoord.col },
        sheetIdx: this.editSheetIdx,
        source: useFb ? 'formula-bar' : this.lastEditSource,
        openingText: this.editOpeningText,
        openedByTyping: this.editOpenedByTyping,
        dirty: this.editDirty,
        needsWrap: this.editNeedsWrap,
        draftText,
        selectionStart,
        selectionEnd,
      };
    }
    return {
      activeCell: this.activeCell ? { row: this.activeCell.row, col: this.activeCell.col } : null,
      selectionAnchor: this.selectionAnchor
        ? { row: this.selectionAnchor.row, col: this.selectionAnchor.col }
        : null,
      selectionEnd: this.selectionEnd
        ? { row: this.selectionEnd.row, col: this.selectionEnd.col }
        : null,
      selectionScope: this.selectionScope,
      extraRanges: this.extraRanges.map((r) => ({
        startRow: r.startRow,
        startCol: r.startCol,
        endRow: r.endRow,
        endCol: r.endCol,
      })),
      editing: editingSnap,
    };
  }

  /** Restores a captured tab selection & in-progress cell edit onto the active backend without scrolling. */
  restoreStateSnapshot(snapshot: InputSelectionAndEditSnapshot | null | undefined): void {
    this.clearTrackRepeatTimers();
    this.renderer?.setActiveScrollbar(null);
    this.renderer?.setHoveredScrollbar(null);
    this.composing = false;
    this.compositionJustEnded = false;
    this.pointModeSpan = null;
    this.rawSelectionLead = null;
    this.dragMode = null;
    this.pendingCheckboxClick = null;
    this.tabRun = null;
    this.stopFormatPainter();

    const sheetCount = Math.max(1, this.backend.listSheets().length);
    const sheetIdx = clamp(this.backend.getActiveSheetIndex(), 0, sheetCount - 1);
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const maxR = Math.max(0, metrics.rowCount - 1);
    const maxC = Math.max(0, metrics.colCount - 1);
    this.takeSelection(snapshot);

    if (snapshot?.editing && !this.readOnly) {
      const ed = snapshot.editing;
      this.editing = true;
      this.editCoord = {
        row: clamp(ed.coord.row, 0, maxR),
        col: clamp(ed.coord.col, 0, maxC),
      };
      this.editSheetIdx = clamp(ed.sheetIdx, 0, sheetCount - 1);
      this.renderer?.setEditedCell({ sheetIndex: this.editSheetIdx, ...this.editCoord });
      this.lastEditSource = ed.source;
      this.editOpeningText = ed.openingText;
      this.editOpenedByTyping = ed.openedByTyping;
      this.editDirty = ed.dirty;
      this.editNeedsWrap = ed.needsWrap;
      this.textarea.value = ed.draftText;
      try {
        if (typeof this.textarea.setSelectionRange === 'function') {
          this.textarea.setSelectionRange(ed.selectionStart, ed.selectionEnd);
        } else {
          this.textarea.selectionStart = ed.selectionStart;
          this.textarea.selectionEnd = ed.selectionEnd;
        }
      } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- mock textarea trong môi trường kiểm thử headless không cài đặt vùng chọn DOM
        // Headless mock textarea does not implement selection ranges.
      }
      this.callbacks.onEditDraftChange?.(ed.draftText, true, ed.selectionEnd);
    } else {
      this.editing = false;
      this.renderer?.setEditedCell(null);
      this.editCoord = null;
      this.editDirty = false;
      this.editOpenedByTyping = false;
      this.editNeedsWrap = false;
      this.textarea.value = '';
      this.callbacks.onEditDraftChange?.('', false);
    }

    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  /** Selects on the active sheet what `snapshot` had selected, or its first cell. */
  placeSelection(snapshot: InputSelectionAndEditSnapshot | null, reveal = false): void {
    this.tabRun = null;
    this.rawSelectionLead = null;
    this.takeSelection(snapshot);
    if (reveal && this.activeCell) this.ensureCellVisible(this.activeCell.row, this.activeCell.col);
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  private takeSelection(snapshot: InputSelectionAndEditSnapshot | null | undefined): void {
    const sheetIdx = Math.max(0, this.backend.getActiveSheetIndex());
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const maxR = Math.max(0, metrics.rowCount - 1);
    const maxC = Math.max(0, metrics.colCount - 1);
    const inside = (c: CellCoord | null): CellCoord | null =>
      c && { row: clamp(c.row, 0, maxR), col: clamp(c.col, 0, maxC) };
    const merge = snapshot ? null : this.backend.getMergedRegionAt(sheetIdx, 0, 0);
    this.activeCell = snapshot ? inside(snapshot.activeCell) : { row: 0, col: 0 };
    this.selectionAnchor = snapshot ? inside(snapshot.selectionAnchor) : { row: 0, col: 0 };
    this.selectionEnd = snapshot
      ? inside(snapshot.selectionEnd)
      : { row: merge?.endRow ?? 0, col: merge?.endCol ?? 0 };
    this.selectionScope = snapshot?.selectionScope ?? 'cells';
    this.extraRanges = (snapshot?.extraRanges ?? []).map((r) => ({
      startRow: clamp(r.startRow, 0, maxR),
      startCol: clamp(r.startCol, 0, maxC),
      endRow: clamp(r.endRow, 0, maxR),
      endCol: clamp(r.endCol, 0, maxC),
    }));
  }

  /** Refreshes locale-sensitive ARIA announcements and empty selection labels after a dynamic locale change. */
  refreshLocale(): void {
    this.syncSelectionToBackend();
    this.updateAriaAnnouncement();
  }

  /* --------------------------------------------------------------------------
   * Selection Management (`ClearSelection`, Whole Row/Col, Multi-Range, NameBox)
   * -------------------------------------------------------------------------- */

  /** Clears selection completely (next arrow selects top-left visible cell). */
  clearSelection(): void {
    if (this.editing) {
      this.cancelEdit();
    }
    this.activeCell = null;
    this.selectionAnchor = null;
    this.selectionEnd = null;
    this.rawSelectionLead = null;
    this.selectionScope = 'cells';
    this.extraRanges = [];
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  selectCell(row: number, col: number, appendMultiRange = false): void {
    if (!this.leaveEdit(() => this.selectCell(row, col, appendMultiRange))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const r = clamp(row, 0, metrics.rowCount - 1);
    const c = clamp(col, 0, metrics.colCount - 1);
    const merge = this.backend.getMergedRegionAt(sheetIdx, r, c);

    if (appendMultiRange && this.currentPrimaryRange) {
      this.extraRanges.push(this.currentPrimaryRange);
    } else if (!appendMultiRange) {
      this.extraRanges = [];
    }

    if (merge) {
      this.activeCell = { row: merge.startRow, col: merge.startCol };
      this.selectionAnchor = { row: merge.startRow, col: merge.startCol };
      this.selectionEnd = { row: merge.endRow, col: merge.endCol };
    } else {
      this.activeCell = { row: r, col: c };
      this.selectionAnchor = { row: r, col: c };
      this.selectionEnd = { row: r, col: c };
    }
    this.selectionScope = 'cells';
    this.rawSelectionLead = null;
    this.ensureCellVisible(r, c);
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  selectRange(range: CellRange, focusCell?: CellCoord, appendMultiRange = false): void {
    if (!this.leaveEdit(() => this.selectRange(range, focusCell, appendMultiRange))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const norm = expandRangeToMergedClosure(sheetIdx >= 0 ? this.backend : this.backend, sheetIdx, range);
    const r1 = clamp(norm.startRow, 0, metrics.rowCount - 1);
    const c1 = clamp(norm.startCol, 0, metrics.colCount - 1);
    const r2 = clamp(norm.endRow, 0, metrics.rowCount - 1);
    const c2 = clamp(norm.endCol, 0, metrics.colCount - 1);

    if (appendMultiRange && this.currentPrimaryRange) {
      this.extraRanges.push(this.currentPrimaryRange);
    } else if (!appendMultiRange) {
      this.extraRanges = [];
    }

    this.selectionAnchor = { row: r1, col: c1 };
    this.selectionEnd = { row: r2, col: c2 };
    const resolvedFocus = focusCell
      ? resolveMergedMasterCoord(this.backend, sheetIdx, {
          row: clamp(focusCell.row, r1, r2),
          col: clamp(focusCell.col, c1, c2),
        })
      : resolveMergedMasterCoord(this.backend, sheetIdx, { row: r1, col: c1 });
    this.activeCell = resolvedFocus;
    this.selectionScope = 'cells';
    this.rawSelectionLead = null;
    this.ensureCellVisible(this.activeCell.row, this.activeCell.col);
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  /**
   * Selects entire row(s) (`startRow..endRow`, columns `0..colCount-1`), preserving
   * `activeCell` (`ArrowOrigin`) at `(startRow, focusedCol)` like ReoGrid.
   * From a click on the header (`fromHeader`) it is the first one in view, where typing goes in Excel.
   */
  selectWholeRows(startRow: number, endRow = startRow, appendMultiRange = false, fromHeader = false): void {
    if (!this.leaveEdit(() => this.selectWholeRows(startRow, endRow, appendMultiRange, fromHeader))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const r1 = clamp(startRow, 0, metrics.rowCount - 1);
    const r2 = clamp(endRow, 0, metrics.rowCount - 1);

    if (appendMultiRange && this.currentPrimaryRange) {
      this.extraRanges.push(this.currentPrimaryRange);
    } else if (!appendMultiRange) {
      this.extraRanges = [];
    }

    const originCol = (fromHeader ? null : this.activeCell)?.col ?? this.getTopLeftVisibleCell().col;
    const loRow = Math.min(r1, r2);
    const hiRow = Math.max(r1, r2);
    const acRow =
      this.activeCell && this.activeCell.row >= loRow && this.activeCell.row <= hiRow
        ? this.activeCell.row
        : r1;
    this.activeCell = { row: acRow, col: clamp(originCol, 0, metrics.colCount - 1) };
    this.selectionAnchor = { row: r1, col: 0 };
    this.selectionEnd = { row: r2, col: metrics.colCount - 1 };
    this.selectionScope = 'whole-rows';
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  /**
   * Selects entire column(s) (`startCol..endCol`, rows `0..rowCount-1`), preserving
   * `activeCell` (`ArrowOrigin`) at `(focusedRow, startCol)` like ReoGrid.
   * From a click on the header (`fromHeader`) it is the first one in view, where typing goes in Excel.
   */
  selectWholeCols(startCol: number, endCol = startCol, appendMultiRange = false, fromHeader = false): void {
    if (!this.leaveEdit(() => this.selectWholeCols(startCol, endCol, appendMultiRange, fromHeader))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const c1 = clamp(startCol, 0, metrics.colCount - 1);
    const c2 = clamp(endCol, 0, metrics.colCount - 1);

    if (appendMultiRange && this.currentPrimaryRange) {
      this.extraRanges.push(this.currentPrimaryRange);
    } else if (!appendMultiRange) {
      this.extraRanges = [];
    }

    const originRow = (fromHeader ? null : this.activeCell)?.row ?? this.getTopLeftVisibleCell().row;
    const loCol = Math.min(c1, c2);
    const hiCol = Math.max(c1, c2);
    const acCol =
      this.activeCell && this.activeCell.col >= loCol && this.activeCell.col <= hiCol
        ? this.activeCell.col
        : c1;
    this.activeCell = { row: clamp(originRow, 0, metrics.rowCount - 1), col: acCol };
    this.selectionAnchor = { row: 0, col: c1 };
    this.selectionEnd = { row: metrics.rowCount - 1, col: c2 };
    this.selectionScope = 'whole-cols';
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  selectAll(): void {
    if (!this.leaveEdit(() => this.selectAll())) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const origin = this.activeCell ?? this.getTopLeftVisibleCell();
    this.extraRanges = [];
    this.activeCell = origin;
    this.selectionAnchor = { row: 0, col: 0 };
    this.selectionEnd = { row: metrics.rowCount - 1, col: metrics.colCount - 1 };
    this.selectionScope = 'all';
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  /* --------------------------------------------------------------------------
   * Inline `<textarea>` Mirror & Vietnamese/CJK IME Lifecycle
   * -------------------------------------------------------------------------- */

  private bindTextareaEvents(): void {
    if (!this.textarea.addEventListener) return;

    const add = (type: string, fn: (e: unknown) => void): void => {
      this.textarea.addEventListener!(type, fn);
      this.boundHandlers.push({ type, fn });
    };

    add('compositionstart', (ev) => this.handleCompositionStart(ev as GridCompositionEventLike));
    add('compositionupdate', (ev) => this.handleCompositionUpdate(ev as GridCompositionEventLike));
    add('compositionend', (ev) => this.handleCompositionEnd(ev as GridCompositionEventLike));
    add('beforeinput', (ev) => this.handleBeforeInput(ev as GridInputEventLike));
    add('input', (ev) => this.handleInput(ev as GridInputEventLike));
    add('keydown', (ev) => this.handleKeyDown(ev as GridKeyEventLike));
  }

  /** Begins editing the active cell (`F2`, double-click, Formula Bar focus, or first typed/IME keystroke). */
  startEdit(
    options: {
      readonly initialText?: string;
      readonly byTyping?: boolean;
      readonly focusMirror?: boolean;
    } = {},
  ): boolean {
    if (this.readOnly) return false;
    if (!this.activeCell) {
      this.activeCell = this.getTopLeftVisibleCell();
      this.selectionAnchor = { ...this.activeCell };
      this.selectionEnd = { ...this.activeCell };
      this.syncSelectionToBackend();
    }
    if (this.editing) return true;
    this.selectDrawing(null);

    const sheetIdx = this.backend.getActiveSheetIndex();
    const coord = { ...this.activeCell };
    const snap = this.backend.getCellSnapshot(sheetIdx, coord.row, coord.col);
    const shouldFocusMirror = options.focusMirror !== false;

    this.editing = true;
    this.editCoord = coord;
    this.editSheetIdx = sheetIdx;
    this.renderer?.setEditedCell({ sheetIndex: sheetIdx, ...coord });
    this.lastEditSource = shouldFocusMirror ? 'mirror' : 'formula-bar';
    this.editOpenedByTyping = Boolean(options.byTyping);
    this.editNavigationMode = options.byTyping ? 'enter' : 'edit';
    this.editOpeningText = snap.editText;
    this.editDirty = Boolean(options.byTyping);
    this.editNeedsWrap = false;
    this.pointModeAnchor = null;
    this.pointModeCursor = null;

    if (options.initialText !== undefined) {
      this.textarea.value = options.initialText;
      const end = options.initialText.length;
      this.textarea.selectionStart = end;
      this.textarea.selectionEnd = end;
      if (shouldFocusMirror) {
        this.textarea.setSelectionRange?.(end, end);
      }
    } else if (!options.byTyping) {
      this.textarea.value = snap.editText;
      const end = snap.editText.length;
      this.textarea.selectionStart = end;
      this.textarea.selectionEnd = end;
      if (shouldFocusMirror) {
        this.textarea.setSelectionRange?.(end, end);
      }
    }

    this.repositionTextareaMirror();
    if (shouldFocusMirror) {
      this.textarea.focus({ preventScroll: true });
    }
    this.pointModeSpan = null;
    this.callbacks.onEditDraftChange?.(this.textarea.value, true, this.textarea.selectionStart);
    return true;
  }

  /** Sheet index owning the active cell edit (stays pinned while viewing another sheet in Point Mode). */
  get currentEditSheetIndex(): number {
    return this.editing ? this.editSheetIdx : this.backend.getActiveSheetIndex();
  }

  /** Which input surface currently owns the active edit (`'mirror'` vs `'formula-bar'`). */
  get activeEditSource(): 'mirror' | 'formula-bar' {
    return this.resolveActiveEditSource(this.callbacks.getFormulaBarState?.() ?? null);
  }

  /** Records which surface (`'mirror'` or `'formula-bar'`) was focused by the user during an active edit. */
  notifyEditSource(source: 'mirror' | 'formula-bar'): void {
    this.lastEditSource = source;
    this.lastPrimaryDownMs = 0;
  }

  private resolveActiveEditSource(
    fbState: ReturnType<NonNullable<InputControllerCallbacks['getFormulaBarState']>>,
  ): 'mirror' | 'formula-bar' {
    return fbState?.focused || (this.lastEditSource === 'formula-bar' && fbState !== null)
      ? 'formula-bar'
      : 'mirror';
  }

  /** Whether Point Mode can insert or replace a cell/range reference at the current edit caret. */
  canPointModeAcceptReference(): boolean {
    if (!this.editing) return false;
    const fbState = this.callbacks.getFormulaBarState?.() ?? null;
    const source = this.resolveActiveEditSource(fbState);
    const draft = source === 'formula-bar' && fbState ? fbState.value : this.textarea.value;
    const selStart =
      source === 'formula-bar' && fbState ? fbState.selectionStart : this.textarea.selectionStart;
    const selEnd =
      source === 'formula-bar' && fbState ? fbState.selectionEnd : this.textarea.selectionEnd;
    const continuingSpan =
      this.pointModeSpan !== null &&
      selStart === this.pointModeSpan.end &&
      selEnd === this.pointModeSpan.end &&
      this.pointModeSpan.end <= draft.length;
    return canInsertFormulaReferenceAt(draft, selStart) || continuingSpan;
  }

  /** Replaces inline mirror text & caret position (used by inline formula autocomplete & AutoSum). */
  applyInlineEditText(
    nextText: string,
    caretPos: number,
    navigationMode?: 'enter' | 'edit',
  ): void {
    if (this.readOnly) return;
    this.pointModeSpan = null;
    this.lastEditSource = 'mirror';
    if (!this.editing) {
      this.startEdit({
        initialText: nextText,
        byTyping: navigationMode === 'enter',
        focusMirror: true,
      });
    }
    if (navigationMode) {
      this.editNavigationMode = navigationMode;
    }
    this.textarea.value = nextText;
    const clamped = clamp(caretPos, 0, nextText.length);
    this.textarea.selectionStart = clamped;
    this.textarea.selectionEnd = clamped;
    this.textarea.setSelectionRange?.(clamped, clamped);
    this.editDirty = true;
    this.repositionTextareaMirror();
    this.textarea.focus({ preventScroll: true });
    this.callbacks.onEditDraftChange?.(nextText, true, clamped);
  }

  /** Syncs Formula Bar text directly into the active edit buffer. */
  setDraftFromFormulaBar(nextText: string, caretPos?: number, needsWrap = false): void {
    if (this.readOnly) return;
    this.lastPrimaryDownMs = 0;
    this.pointModeSpan = null;
    this.pointModeAnchor = null;
    this.pointModeCursor = null;
    this.lastEditSource = 'formula-bar';
    const clamped = clamp(caretPos ?? nextText.length, 0, nextText.length);
    if (!this.editing) {
      const sheetIdx = this.backend.getActiveSheetIndex();
      const ac = this.activeCell ?? this.getTopLeftVisibleCell();
      const wasBlank = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col).editText === '';
      this.startEdit({ initialText: nextText, byTyping: wasBlank, focusMirror: false });
      this.textarea.selectionStart = clamped;
      this.textarea.selectionEnd = clamped;
      this.editDirty = true;
      if (needsWrap) this.editNeedsWrap = true;
    } else {
      this.textarea.value = nextText;
      this.textarea.selectionStart = clamped;
      this.textarea.selectionEnd = clamped;
      this.editDirty = true;
      if (needsWrap) this.editNeedsWrap = true;
      this.repositionTextareaMirror();
      this.callbacks.onEditDraftChange?.(this.textarea.value, true, clamped);
    }
  }

  /**
   * Commits the current `<textarea>` value into the worksheet.
   * Like ReoGrid, opening an edit with `F2`/double-click
   * and committing with the opening text untouched writes nothing!
   *
   * An entry that breaks a validation rule keeps the editor open while the user is asked; `then`
   * runs once they accept it.
   */
  commitEdit(then?: () => void): boolean {
    if (!this.editing || !this.editCoord) return false;
    this.syncFocusedFormulaBarDraft();
    const { onInvalidInput } = this.callbacks;
    if (onInvalidInput && this.hasDraft && this.textarea.value.trim() !== '=') {
      const { row, col } = this.editCoord;
      const candidate = autoCloseFormulaParentheses(this.textarea.value).text;
      const alert = this.backend.validateInput?.(this.editSheetIdx, row, col, candidate);
      if (alert) {
        onInvalidInput(alert, {
          accept: () => {
            if (alert.style !== 'stop') {
              this.closeEdit();
              if (!this.editing) then?.();
            }
          },
          cancel: () => this.cancelEdit(),
        });
        return false;
      }
    }
    return this.closeEdit();
  }

  /** Commits an open edit. `false` while the user is asked about it or on syntax error; `then` runs if accepted. */
  leaveEdit(then: () => void): boolean {
    this.commitEdit(then);
    return !this.editing;
  }

  /**
   * Excel `Ctrl+Enter`: fills every selected master cell across `allSelectedRanges` with the current
   * edit draft (auto-closing missing `)` and shifting relative formula references from `editCoord`)
   * in a single Undo batch while keeping the multi-cell selection intact.
   */
  commitEditToSelection(then?: () => void): boolean {
    if (!this.editing || !this.editCoord) return false;
    this.syncFocusedFormulaBarDraft();
    const origin = this.editCoord;
    const sheetIdx = this.editSheetIdx;
    const rawDraft = this.textarea.value;
    const autoClosed = autoCloseFormulaParentheses(rawDraft);
    const effectiveDraft = autoClosed.text;
    const isFormulaDraft = effectiveDraft.startsWith('=');
    const ranges = this.editableRanges;
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const lastUsed = this.backend.getLastUsedCell(sheetIdx);
    const seen = new Set<string>();
    const targets: { readonly row: number; readonly col: number; readonly value: string }[] = [];

    for (const rawRange of ranges) {
      const r = normalizeRange(rawRange);
      const endRow =
        r.endRow >= metrics.rowCount - 1 ? Math.max(r.startRow, lastUsed.row) : r.endRow;
      const endCol =
        r.endCol >= metrics.colCount - 1 ? Math.max(r.startCol, lastUsed.col) : r.endCol;
      for (let row = r.startRow; row <= endRow; row++) {
        for (let col = r.startCol; col <= endCol; col++) {
          const merge = this.backend.getMergedRegionAt(sheetIdx, row, col);
          if (merge && (merge.startRow !== row || merge.startCol !== col)) continue;
          const key = `${row}:${col}`;
          if (seen.has(key)) continue;
          seen.add(key);
          const value = isFormulaDraft
            ? shiftFormula(effectiveDraft, row - origin.row, col - origin.col)
            : effectiveDraft;
          targets.push({ row, col, value });
        }
      }
    }

    const { onInvalidInput } = this.callbacks;
    if (this.backend.validateInput && rawDraft.trim() !== '=') {
      let firstAlert: ValidationAlert | null = null;
      for (const t of targets) {
        const alert = this.backend.validateInput(sheetIdx, t.row, t.col, t.value);
        if (alert) {
          firstAlert = alert;
          if (alert.style === 'stop') break;
        }
      }
      if (firstAlert) {
        if (onInvalidInput) {
          const captured = firstAlert;
          onInvalidInput(captured, {
            accept: () => {
              if (
                captured.style !== 'stop' &&
                this.finishFillEditTargets(sheetIdx, origin, rawDraft, autoClosed.addedCount > 0, targets)
              ) {
                then?.();
              }
            },
            cancel: () => this.cancelEdit(),
          });
        }
        return false;
      }
    }

    if (!this.finishFillEditTargets(sheetIdx, origin, rawDraft, autoClosed.addedCount > 0, targets)) {
      return false;
    }
    then?.();
    return true;
  }

  private syncFocusedFormulaBarDraft(): void {
    const fb = this.callbacks.getFormulaBarState?.() ?? null;
    if (!fb || (!fb.focused && this.lastEditSource !== 'formula-bar')) return;
    this.lastEditSource = 'formula-bar';
    if (this.textarea.value !== fb.value) {
      this.textarea.value = fb.value;
      this.editDirty = true;
    }
    this.textarea.selectionStart = fb.selectionStart;
    this.textarea.selectionEnd = fb.selectionEnd;
  }

  /**
   * Preserves `editing = true` and the exact original `rawDraft` when the backend rejects a cell/formula commit,
   * switching into `'edit'` navigation mode so Arrow keys move the text caret immediately.
   */
  private rejectActiveEditCommit(
    sheetIdx: number,
    coord: CellCoord,
    rawDraft: string,
    selStart: number,
    selEnd: number,
    activeSource: 'mirror' | 'formula-bar',
    hadAutoClose: boolean,
    err: unknown,
  ): false {
    let reportedErr = err;
    if (hadAutoClose) {
      try {
        this.backend.setCellInput(sheetIdx, coord.row, coord.col, rawDraft, Date.now());
      } catch (origErr) {
        reportedErr = origErr;
      }
    }
    this.textarea.value = rawDraft;
    this.textarea.selectionStart = selStart;
    this.textarea.selectionEnd = selEnd;
    try {
      this.textarea.setSelectionRange?.(selStart, selEnd);
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- mock textarea trong kiểm thử headless không cài đặt setSelectionRange
      // Headless mock textarea does not implement selection ranges.
    }
    this.editNavigationMode = 'edit';
    this.pointModeSpan = null;
    this.pointModeAnchor = null;
    this.pointModeCursor = null;
    const effectiveSource: 'mirror' | 'formula-bar' =
      this.backend.getActiveSheetIndex() !== sheetIdx ? 'formula-bar' : activeSource;
    this.lastEditSource = effectiveSource;
    this.repositionTextareaMirror();
    if (effectiveSource === 'mirror') {
      this.textarea.focus({ preventScroll: true });
    }
    this.callbacks.onEditCommitRejected?.(effectiveSource, rawDraft, selStart, selEnd);
    this.callbacks.onEditError?.(reportedErr);
    this.renderer?.invalidate();
    return false;
  }

  private finishFillEditTargets(
    sheetIdx: number,
    origin: CellCoord,
    rawDraft: string,
    hadAutoClose: boolean,
    targets: readonly { readonly row: number; readonly col: number; readonly value: string }[],
  ): boolean {
    if (this.readOnly) return false;
    const fbState = this.callbacks.getFormulaBarState?.() ?? null;
    const activeSource = this.resolveActiveEditSource(fbState);
    const selStart = clamp(this.textarea.selectionStart ?? rawDraft.length, 0, rawDraft.length);
    const selEnd = clamp(this.textarea.selectionEnd ?? selStart, selStart, rawDraft.length);
    const needsWrap = this.editNeedsWrap;
    const now = Date.now();

    try {
      this.backend.batch(() => {
        for (const t of targets) {
          this.backend.setCellInput(sheetIdx, t.row, t.col, t.value, now);
          if (needsWrap || t.value.includes('\n')) {
            this.backend.setRangeStyle(
              sheetIdx,
              { startRow: t.row, startCol: t.col, endRow: t.row, endCol: t.col },
              { wrap: true },
              now,
            );
          }
          this.callbacks.onCommitCell?.({ row: t.row, col: t.col }, t.value);
        }
      });
    } catch (err) {
      return this.rejectActiveEditCommit(
        sheetIdx,
        origin,
        rawDraft,
        selStart,
        selEnd,
        activeSource,
        hadAutoClose,
        err,
      );
    }

    this.callbacks.onDataMutated?.();
    this.renderer?.invalidate();

    this.copyRange = null;
    this.isCutMode = false;
    this.clearOpenEditState(sheetIdx, true);
    return true;
  }

  /** Whether the open edit has something to write. */
  private get hasDraft(): boolean {
    return this.editOpenedByTyping || this.editDirty || this.textarea.value !== this.editOpeningText;
  }

  private clearOpenEditState(returnSheetIdx: number, syncSelectionOnReturn: boolean): void {
    this.editing = false;
    this.renderer?.setEditedCell(null);
    this.composing = false;
    this.compositionJustEnded = false;
    this.editCoord = null;
    this.editDirty = false;
    this.editOpenedByTyping = false;
    this.editNeedsWrap = false;
    this.pointModeSpan = null;
    this.pointModeAnchor = null;
    this.pointModeCursor = null;
    this.textarea.value = '';
    if (this.backend.getActiveSheetIndex() !== returnSheetIdx) {
      this.backend.setActiveSheetIndex(returnSheetIdx);
      this.callbacks.onSheetSwitched?.(returnSheetIdx);
      this.syncSelectionToBackend();
      this.renderer?.renderNow();
    } else if (syncSelectionOnReturn) {
      this.syncSelectionToBackend();
    }
    this.repositionTextareaMirror();
    this.callbacks.onEditDraftChange?.('', false);
  }

  private closeEdit(): boolean {
    if (!this.editing || !this.editCoord) return false;
    if (this.composing) {
      this.composing = false;
    }

    const rawDraft = this.textarea.value;
    const coord = this.editCoord;
    const sheetIdx = this.editSheetIdx;
    const shouldWrite = this.hasDraft;
    const needsWrap = this.editNeedsWrap;

    if (shouldWrite && !this.readOnly) {
      const fbState = this.callbacks.getFormulaBarState?.() ?? null;
      const activeSource = this.resolveActiveEditSource(fbState);
      const selStart = clamp(this.textarea.selectionStart ?? rawDraft.length, 0, rawDraft.length);
      const selEnd = clamp(this.textarea.selectionEnd ?? selStart, selStart, rawDraft.length);
      const autoClosed = autoCloseFormulaParentheses(rawDraft);
      const finalValue = autoClosed.text;
      const enableWrap =
        needsWrap ||
        finalValue.includes('\n') ||
        Boolean(this.backend.getCellSnapshot(sheetIdx, coord.row, coord.col).style.wrap);
      const now = Date.now();
      try {
        this.backend.batch(() => {
          this.backend.setCellInput(sheetIdx, coord.row, coord.col, finalValue, now);
          if (enableWrap) {
            const cell = { startRow: coord.row, startCol: coord.col, endRow: coord.row, endCol: coord.col };
            this.backend.setRangeStyle(sheetIdx, cell, { wrap: true }, now);
          }
          this.callbacks.onCommitCell?.(coord, finalValue);
        });
      } catch (err) {
        return this.rejectActiveEditCommit(
          sheetIdx,
          coord,
          rawDraft,
          selStart,
          selEnd,
          activeSource,
          autoClosed.addedCount > 0,
          err,
        );
      }
      this.copyRange = null;
      this.isCutMode = false;
      this.callbacks.onDataMutated?.();
      this.renderer?.invalidate();
    }

    this.clearOpenEditState(sheetIdx, false);
    this.updateAriaAnnouncement();
    return shouldWrite;
  }

  cancelEdit(): void {
    if (!this.editing) return;
    this.clearOpenEditState(this.editSheetIdx, false);
    this.callbacks.onEditCanceled?.();
    this.textarea.focus({ preventScroll: true });
  }

  handleCompositionStart(_ev: GridCompositionEventLike): void {
    if (this.readOnly) return;
    this.composing = true;
    this.compositionJustEnded = false;
    if (!this.editing) {
      // Do NOT overwrite textarea.value during compositionstart — IME owns the buffer!
      this.startEdit({ byTyping: true });
    }
    this.editDirty = true;
  }

  handleCompositionUpdate(_ev: GridCompositionEventLike): void {
    if (this.readOnly) return;
    this.composing = true;
    this.editDirty = true;
    // Idempotent read directly from textarea.value — never manual string append!
    this.callbacks.onEditDraftChange?.(this.textarea.value, this.editing);
  }

  handleCompositionEnd(_ev: GridCompositionEventLike): void {
    this.composing = false;
    this.compositionJustEnded = true;
    this.editDirty = true;
    // Clear micro-guard on next tick so Enter confirming CJK/IME candidate never closes cell prematurely
    queueMicrotask(() => {
      this.compositionJustEnded = false;
    });
    this.callbacks.onEditDraftChange?.(this.textarea.value, this.editing);
  }

  handleBeforeInput(ev: GridInputEventLike): void {
    if (this.readOnly) {
      ev.preventDefault?.();
      return;
    }
    if (!this.editing) {
      const type = ev.inputType ?? '';
      if (
        type === 'insertText' ||
        type === 'insertCompositionText' ||
        type === 'insertFromComposition'
      ) {
        // Keep textarea.value untouched so native browser/Unikey backspace-replace & composition flow cleanly!
        this.startEdit({ byTyping: true });
      }
    }
  }

  handleInput(_ev: GridInputEventLike): void {
    if (this.readOnly) return;
    if (!this.editing && this.textarea.value.length > 0) {
      // Unikey / direct input arrived while idle: promote cleanly without touching textarea.value!
      this.startEdit({ byTyping: true });
    }
    if (this.editing) {
      this.lastEditSource = 'mirror';
      this.editDirty = true;
      this.pointModeSpan = null;
      this.repositionTextareaMirror();
      this.callbacks.onEditDraftChange?.(this.textarea.value, true, this.textarea.selectionStart);
    }
  }

  /**
   * Repositions the DOM `<textarea>` mirror directly over the active cell's exact CSS coordinates
   * (NEVER `-9999px`!), following theme colors live.
   */
  repositionTextareaMirror(): void {
    const st = this.textarea.style;
    if (!this.activeCell) {
      st['left'] = '44px';
      st['top'] = '28px';
      st['width'] = '120px';
      st['height'] = '30px';
      st['opacity'] = '0';
      st['pointerEvents'] = 'none';
      st['caretColor'] = 'transparent';
      this.callbacks.onActiveCellPlaced?.();
      return;
    }

    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const vp = this.renderer?.viewport ?? {
      scrollX: 0,
      scrollY: 0,
      viewportWidth: 800,
      viewportHeight: 500,
      dpr: 1,
      zoom: 1,
    };
    const zoom = vp.zoom ?? 1;

    const ac = this.activeCell;
    const merge = this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col);
    const targetRange = merge ?? {
      startRow: ac.row,
      startCol: ac.col,
      endRow: ac.row,
      endCol: ac.col,
    };

    const offX = targetRange.startCol < metrics.frozenCols ? 0 : vp.scrollX;
    const offY = targetRange.startRow < metrics.frozenRows ? 0 : vp.scrollY;

    const rawX =
      (metrics.rowHeaderWidthPx + this.backend.getColOffsetPx(sheetIdx, targetRange.startCol) - offX) *
      zoom;
    const rawY =
      (metrics.colHeaderHeightPx + this.backend.getRowOffsetPx(sheetIdx, targetRange.startRow) - offY) *
      zoom;

    let cellW = 0;
    for (let c = targetRange.startCol; c <= targetRange.endCol; c++) {
      cellW += this.backend.getColWidthPx(sheetIdx, c);
    }
    let cellH = 0;
    for (let r = targetRange.startRow; r <= targetRange.endRow; r++) {
      cellH += this.backend.getRowHeightPx(sheetIdx, r);
    }
    cellW *= zoom;
    cellH *= zoom;

    // Clamp mirror inside visible usable grid bounds (excluding 14px docked scrollbars) so OS IME candidate popup stays on-screen
    const minX = metrics.rowHeaderWidthPx * zoom;
    const minY = metrics.colHeaderHeightPx * zoom;
    const gridVwCss = Math.max(minX + 24, vp.viewportWidth - SCROLLBAR_GUTTER_PX);
    const gridVhCss = Math.max(minY + 20, vp.viewportHeight - SCROLLBAR_GUTTER_PX);
    const clampedX = clamp(rawX, minX, Math.max(minX, gridVwCss - 24));
    const clampedY = clamp(rawY, minY, Math.max(minY, gridVhCss - 20));
    const small = Math.min(1, zoom);
    const baseHeight = Math.max(Math.round(22 * small), Math.round(cellH));

    st['position'] = 'absolute';
    st['left'] = `${Math.round(clampedX)}px`;
    st['top'] = `${Math.round(clampedY)}px`;
    st['width'] = `${Math.max(48, Math.round(cellW))}px`;
    st['height'] = `${baseHeight}px`;
    st['boxSizing'] = 'border-box';

    if (this.editing && sheetIdx === this.editSheetIdx) {
      const tokens = this.renderer?.themeTokens;
      const editCell = this.editCoord ?? ac;
      const cellPt = this.backend.getCellSnapshot(sheetIdx, editCell.row, editCell.col).style.fontSizePt ?? 11;
      const baseFontPx = Math.max(13.5, Math.min(48, Math.round(((cellPt * 4) / 3) * 2) / 2));
      const fontPx = Math.round(baseFontPx * zoom * 10) / 10;
      const boxW = Math.round(cellW);
      const lineHeightPx = clamp(
        Math.round(cellH) - 2,
        Math.ceil(fontPx * 1.15),
        Math.max(Math.round(18 * small), Math.ceil(fontPx * 1.36)),
      );
      const boxH = Math.max(Math.round(cellH), lineHeightPx);
      const padV = Math.min(Math.round(5 * zoom), (boxH - lineHeightPx) / 2);
      const padH = Math.max(6, Math.round(8 * zoom));
      st['opacity'] = '1';
      st['pointerEvents'] = 'auto';
      st['zIndex'] = '20';
      st['background'] = tokens ? tokens.cellBg : 'var(--rs-bg-surface, #FFFFFF)';
      st['color'] = tokens ? tokens.cellText : 'var(--rs-text-primary, #1F1F1F)';
      st['caretColor'] = tokens ? tokens.cellText : 'auto';
      // Centred on the edge of the cell: takes no room from the text and leaves the marks of `Ễ` visible.
      st['border'] = '0';
      st['outline'] = `2px solid ${tokens ? tokens.accent : 'var(--rs-accent, #1A73E8)'}`;
      st['outlineOffset'] = '-1px';
      st['fontSize'] = `${fontPx}px`;
      st['lineHeight'] = `${lineHeightPx}px`;
      // The grid centres letters by their height, a text box by its line: one pixel up brings them together.
      st['padding'] = `${Math.max(0, padV - 1)}px ${padH}px ${padV + Math.min(1, padV)}px`;
      st['resize'] = 'none';

      // Grows to the right while the text is longer than the cell, then breaks it at the edge of the grid.
      const maxAvailableW = Math.max(48, Math.floor(gridVwCss - clampedX - 4));
      const area = this.textarea as { readonly scrollWidth?: number; readonly scrollHeight?: number };
      st['whiteSpace'] = 'pre';
      st['width'] = `${boxW}px`;
      st['height'] = `${boxH}px`;
      const textW = area.scrollWidth ?? 0;
      const desiredW = textW > boxW ? textW + padH + 2 : boxW;
      if (desiredW > maxAvailableW) st['whiteSpace'] = 'pre-wrap';
      st['width'] = `${Math.min(maxAvailableW, desiredW)}px`;

      const lineCount = this.textarea.value.split('\n').length;
      const desiredH = Math.max(
        boxH,
        lineCount > 1 ? lineCount * lineHeightPx + padV * 2 : 0,
        area.scrollHeight ?? 0,
      );
      const maxAvailableH = Math.max(boxH, Math.floor(gridVhCss - clampedY - 4));
      // Without room below, the box grows upwards.
      const top = Math.max(minY, clampedY - Math.max(0, desiredH - maxAvailableH));
      const roomH = clampedY + maxAvailableH - top;
      st['top'] = `${Math.round(top)}px`;
      st['height'] = `${Math.ceil(Math.min(desiredH, roomH))}px`;
      st['overflow'] = desiredH > roomH ? 'auto' : 'hidden';
    } else {
      // Idle invisible mirror at exact cell coordinates: ready for instant Vietnamese/CJK IME first keystroke!
      st['opacity'] = '0';
      st['pointerEvents'] = 'none';
      st['caretColor'] = 'transparent';
      st['zIndex'] = '1';
      st['overflow'] = 'hidden';
    }
    this.callbacks.onActiveCellPlaced?.();
  }

  /* --------------------------------------------------------------------------
   * Excel Keyboard Navigation & Shortcuts
   * -------------------------------------------------------------------------- */

  /**
   * Runs the command of a key. While a cell is being typed the key still belongs to the sheet, not to
   * the browser: a fill stores the text first and starts from it, any other command waits.
   */
  handleCommandKey(ev: GridKeyEventLike): boolean {
    const command = commandForKey(ev);
    if (!command || (this.readOnly && !READONLY_SAFE_COMMANDS.has(command))) return false;
    // AltGr arrives as Ctrl+Alt and types a character.
    if (this.editing && ev.altKey) return false;
    ev.preventDefault?.();
    const run = (): void => this.callbacks.onRequestCommand?.(command);
    if (!this.editing || (this.fillsFromDraft(command) && this.leaveEdit(run))) run();
    return true;
  }

  /** Whether a command fills other cells from the one being typed, rather than writing over it. */
  private fillsFromDraft(command: string): boolean {
    const range = this.currentPrimaryRange;
    const cell = this.editCoord;
    if (!range || !cell) return false;
    switch (command) {
      case 'flash-fill':
        return true;
      case 'fill-down':
        return range.endRow > range.startRow && cell.row === range.startRow;
      case 'fill-right':
        return range.endCol > range.startCol && cell.col === range.startCol;
      default:
        return false;
    }
  }

  handleKeyDown(ev: GridKeyEventLike): boolean {
    // Two clicks with typing between them are not a double click.
    this.lastPrimaryDownMs = 0;
    // 1. Strict IME Guard: NEVER steal keys while Vietnamese/CJK IME composition is active!
    if (
      this.composing ||
      this.compositionJustEnded ||
      ev.isComposing ||
      ev.keyCode === 229
    ) {
      return false;
    }

    const ctrl = Boolean(ev.ctrlKey || ev.metaKey);
    const shift = Boolean(ev.shiftKey);
    const alt = Boolean(ev.altKey);
    const key = ev.key;

    // 2. Keys while cell editor is open
    if (this.editing) {
      if (this.callbacks.onEditKeyDown?.(ev)) {
        return true;
      }
      if (key === 'Escape') {
        ev.preventDefault?.();
        ev.stopPropagation?.();
        this.cancelEdit();
        return true;
      }
      if (
        (ctrl !== alt) &&
        !shift &&
        (key === 'PageUp' || key === 'PageDown') &&
        this.canPointModeAcceptReference()
      ) {
        ev.preventDefault?.();
        ev.stopPropagation?.();
        const next = neighbourSheet(this.backend, key === 'PageDown' ? 1 : -1);
        if (next !== null) {
          this.backend.setActiveSheetIndex(next);
          this.repositionTextareaMirror();
          this.callbacks.onSheetSwitched?.(next);
          this.renderer?.renderNow();
        }
        return true;
      }
      if (key === 'F4' && !ctrl && !alt) {
        ev.preventDefault?.();
        const toggled = toggleFormulaReferenceLock(
          this.textarea.value,
          this.textarea.selectionStart,
          this.textarea.selectionEnd,
        );
        if (toggled.changed) {
          this.textarea.value = toggled.text;
          this.textarea.selectionStart = toggled.selectionStart;
          this.textarea.selectionEnd = toggled.selectionEnd;
          this.textarea.setSelectionRange?.(toggled.selectionStart, toggled.selectionEnd);
          this.editDirty = true;
          this.pointModeSpan = null;
          this.callbacks.onEditDraftChange?.(toggled.text, true, toggled.selectionEnd);
        }
        return true;
      }
      if (key === 'Enter' && alt) {
        // Alt+Enter inserts line break inside cell; wrap is applied on commit so Escape leaves the cell untouched
        ev.preventDefault?.();
        const pos = this.textarea.selectionStart;
        const end = this.textarea.selectionEnd;
        const cur = this.textarea.value;
        this.textarea.value = `${cur.slice(0, pos)}\n${cur.slice(end)}`;
        this.textarea.selectionStart = pos + 1;
        this.textarea.selectionEnd = pos + 1;
        this.textarea.setSelectionRange?.(pos + 1, pos + 1);
        this.editDirty = true;
        this.editNeedsWrap = true;
        this.repositionTextareaMirror();
        this.callbacks.onEditDraftChange?.(this.textarea.value, true);
        return true;
      }
      if (
        !this.readOnly &&
        ctrl &&
        !alt &&
        (ev.code === 'Semicolon' || key === ';' || (shift && key === ':'))
      ) {
        ev.preventDefault?.();
        const stamp = formatExcelQuickDateOrTime(shift || key === ':');
        const pos = this.textarea.selectionStart;
        const end = this.textarea.selectionEnd;
        const cur = this.textarea.value;
        const nextCaret = pos + stamp.length;
        this.textarea.value = `${cur.slice(0, pos)}${stamp}${cur.slice(end)}`;
        this.textarea.selectionStart = nextCaret;
        this.textarea.selectionEnd = nextCaret;
        this.textarea.setSelectionRange?.(nextCaret, nextCaret);
        this.editDirty = true;
        this.pointModeSpan = null;
        this.repositionTextareaMirror();
        this.callbacks.onEditDraftChange?.(this.textarea.value, true, nextCaret);
        return true;
      }
      if (key === 'F2' && !ctrl && !alt && !shift) {
        ev.preventDefault?.();
        this.editNavigationMode = this.editNavigationMode === 'enter' ? 'edit' : 'enter';
        this.pointModeSpan = null;
        this.pointModeAnchor = null;
        this.pointModeCursor = null;
        return true;
      }
      if (
        (key === 'ArrowUp' || key === 'ArrowDown' || key === 'ArrowLeft' || key === 'ArrowRight') &&
        !alt
      ) {
        const dr = key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
        const dc = key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0;
        if (this.tryHandleEditArrowPointOrCommit(ev, dr, dc, shift, ctrl)) {
          return true;
        }
      }
      if (key === 'Enter' && ctrl && !alt && !shift) {
        ev.preventDefault?.();
        this.commitEditToSelection();
        return true;
      }
      if (key === 'Enter' && !ctrl && !alt) {
        ev.preventDefault?.();
        const move = (): void => this.moveByTabOrEnter(shift ? -1 : 1, 0);
        if (this.leaveEdit(move)) move();
        return true;
      }
      if (key === 'Tab' && !ctrl && !alt) {
        ev.preventDefault?.();
        const move = (): void => this.moveByTabOrEnter(0, shift ? -1 : 1);
        if (this.leaveEdit(move)) move();
        return true;
      }
      return this.handleCommandKey(ev);
    }

    if (this.handleDrawingKey(ev)) return true;

    // 3. Recovery from `ClearSelection()`
    if (
      !this.activeCell &&
      (key.startsWith('Arrow') ||
        key === 'Home' ||
        key === 'End' ||
        key === 'PageUp' ||
        key === 'PageDown' ||
        key === 'Tab' ||
        key === 'Enter')
    ) {
      ev.preventDefault?.();
      const topLeft = this.getTopLeftVisibleCell();
      this.selectCell(topLeft.row, topLeft.col, false);
      return true;
    }

    const normalizedKey = commandKeyName(ev);
    if (!this.readOnly && ctrl && shift && !alt) {
      const quickFmt =
        normalizedKey === '5' || key === '%'
          ? 'percent'
          : normalizedKey === '4' || key === '$'
            ? 'currency'
            : normalizedKey === '1' || key === '!'
              ? 'number'
              : normalizedKey === '3' || key === '#'
                ? 'date'
                : normalizedKey === '`' || key === '~'
                  ? 'general'
                  : null;
      if (quickFmt) {
        ev.preventDefault?.();
        const sheetIdx = this.backend.getActiveSheetIndex();
        const ranges = this.editableRanges;
        this.edit((b) =>
          b.batch(() =>
            ranges.forEach((r) =>
              b.setRangeStyle(sheetIdx, r, { checkbox: false, numberFormat: quickFmt }, Date.now()),
            ),
          ),
        );
        return true;
      }
    }
    if (this.handleCommandKey(ev)) return true;

    // 4. Global Grid Shortcuts (Ctrl+Z/Y, Ctrl+C/X/V, Ctrl+B/I/U, Ctrl+F, Ctrl+P, Ctrl+A)
    if (ctrl && !alt) {
      const lower = key.toLowerCase();
      if (lower === 'z' && !shift) {
        ev.preventDefault?.();
        this.stepHistory(false);
        return true;
      }
      if (lower === 'y' || (lower === 'z' && shift)) {
        ev.preventDefault?.();
        this.stepHistory(true);
        return true;
      }
      // The browser answers Ctrl+C, Ctrl+X and Ctrl+V with clipboard events, which can reach the
      // system clipboard on pages without HTTPS too.
      if (lower === 'c' || lower === 'x' || lower === 'v') {
        this.pastesValues = shift;
        return false;
      }
      if (lower === 'b' && !this.readOnly) {
        ev.preventDefault?.();
        this.toggleSelectionStyleFlag('bold');
        return true;
      }
      if (lower === 'i' && !this.readOnly) {
        ev.preventDefault?.();
        this.toggleSelectionStyleFlag('italic');
        return true;
      }
      if (lower === 'u' && !this.readOnly) {
        ev.preventDefault?.();
        this.toggleSelectionStyleFlag('underline');
        return true;
      }
      if (!shift && normalizedKey === '5' && !this.readOnly) {
        ev.preventDefault?.();
        this.toggleSelectionStyleFlag('strike');
        return true;
      }
      if (lower === 'f' || lower === 'h') {
        ev.preventDefault?.();
        this.callbacks.onRequestFind?.(lower === 'h');
        return true;
      }
      if (lower === 'p') {
        if (ev.defaultPrevented) return false;
        const handled = this.callbacks.onRequestPrint?.() !== false;
        if (handled) {
          ev.preventDefault?.();
          ev.stopPropagation?.();
        }
        return handled;
      }
      // Shift+8 on most keyboards, `*` on others and on the number pad.
      if ((key === '*' || (shift && ev.code === 'Digit8')) && this.backend.getCurrentRegion && this.activeCell) {
        ev.preventDefault?.();
        const { row, col } = this.activeCell;
        this.selectRange(this.backend.getCurrentRegion(this.backend.getActiveSheetIndex(), row, col));
        return true;
      }
      if (lower === 'a' && !shift) {
        ev.preventDefault?.();
        const sheetIdx = this.backend.getActiveSheetIndex();
        const ac = this.activeCell;
        if (this.selectionScope !== 'all' && ac && this.backend.getCurrentRegion) {
          const region = expandRangeToMergedClosure(
            this.backend,
            sheetIdx,
            this.backend.getCurrentRegion(sheetIdx, ac.row, ac.col),
          );
          const hasRegionBlock =
            region.endRow > region.startRow || region.endCol > region.startCol;
          const cur = this.currentPrimaryRange;
          const alreadyCoversRegion =
            cur !== null &&
            this.extraRanges.length === 0 &&
            cur.startRow === region.startRow &&
            cur.endRow === region.endRow &&
            cur.startCol === region.startCol &&
            cur.endCol === region.endCol;
          if (hasRegionBlock && !alreadyCoversRegion) {
            this.selectRange(region, ac, false);
            return true;
          }
        }
        this.selectAll();
        return true;
      }
      if (lower === 'a') {
        ev.preventDefault?.();
        this.selectAll();
        return true;
      }
      if (
        !this.readOnly &&
        this.activeCell &&
        (ev.code === 'Semicolon' || key === ';' || (shift && key === ':'))
      ) {
        ev.preventDefault?.();
        const stamp = formatExcelQuickDateOrTime(shift || key === ':');
        const coord = this.activeCell;
        const sheetIdx = this.backend.getActiveSheetIndex();
        this.writeValidatedCell(sheetIdx, coord, stamp, {
          onRetry: () => {
            this.selectCell(coord.row, coord.col, false);
            this.startEdit({ initialText: stamp, byTyping: true, focusMirror: true });
            this.textarea.select?.();
          },
        });
        return true;
      }
    }

    // Ctrl+PageUp/PageDown (Excel/WebView2) & Alt+PageUp/PageDown (browser-safe when Chrome intercepts Ctrl+PageDown)
    if ((ctrl !== alt) && !shift && (key === 'PageUp' || key === 'PageDown')) {
      ev.preventDefault?.();
      ev.stopPropagation?.();
      const next = neighbourSheet(this.backend, key === 'PageDown' ? 1 : -1);
      if (next !== null) {
        this.backend.setActiveSheetIndex(next);
        this.callbacks.onSheetSwitched?.(next);
        this.syncSelectionToBackend();
        this.repositionTextareaMirror();
        this.updateAriaAnnouncement();
        this.renderer?.renderNow();
      }
      return true;
    }

    if (alt && !ctrl && key === 'ArrowDown' && this.callbacks.onRequestCellList?.()) {
      ev.preventDefault?.();
      return true;
    }

    // Alt+ArrowDown opens the column Filter Popup for the active cell's column
    if (alt && !ctrl && key === 'ArrowDown' && this.activeCell) {
      const sheetIdx = this.backend.getActiveSheetIndex();
      const filterRange = this.backend.getAutoFilterRange(sheetIdx);
      const targetCol = this.activeCell.col;
      if (
        filterRange &&
        targetCol >= filterRange.startCol &&
        targetCol <= filterRange.endCol
      ) {
        ev.preventDefault?.();
        const metrics = this.backend.getSheetMetrics(sheetIdx);
        const vp = this.renderer?.viewport ?? {
          scrollX: 0,
          scrollY: 0,
          viewportWidth: 800,
          viewportHeight: 500,
          dpr: 1,
          zoom: 1,
        };
        const zoom = vp.zoom ?? 1;
        const anchorRow = filterRange.startRow;
        const offX = targetCol < metrics.frozenCols ? 0 : vp.scrollX;
        const offY = anchorRow < metrics.frozenRows ? 0 : vp.scrollY;
        const cellX = (metrics.rowHeaderWidthPx + this.backend.getColOffsetPx(sheetIdx, targetCol) - offX) * zoom;
        const cellY = (metrics.colHeaderHeightPx + this.backend.getRowOffsetPx(sheetIdx, anchorRow) - offY) * zoom;
        const cellW = this.backend.getColWidthPx(sheetIdx, targetCol) * zoom;
        const cellH = this.backend.getRowHeightPx(sheetIdx, anchorRow) * zoom;
        this.callbacks.onRequestFilterPopup?.(targetCol, {
          x: cellX,
          y: cellY + cellH,
          w: cellW,
          h: cellH,
        });
        return true;
      }
    }

    // 5. Arrow Navigation (including ReoGrid `ArrowOrigin` + `Shift+Arrow` + `Ctrl+Arrow`)
    if (
      key === 'ArrowUp' ||
      key === 'ArrowDown' ||
      key === 'ArrowLeft' ||
      key === 'ArrowRight'
    ) {
      ev.preventDefault?.();
      const dr = key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
      const dc = key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0;
      this.navigateByArrow(dr, dc, shift, ctrl);
      return true;
    }

    if (key === 'Tab' && !ctrl && !alt) {
      ev.preventDefault?.();
      this.moveByTabOrEnter(0, shift ? -1 : 1);
      return true;
    }

    if ((key === 'PageDown' || key === 'PageUp') && !ctrl && !alt) {
      ev.preventDefault?.();
      this.movePage(key === 'PageDown' ? 1 : -1, shift);
      return true;
    }

    if (key === 'End' && ctrl && !alt) {
      ev.preventDefault?.();
      const last = this.backend.getLastUsedCell(this.backend.getActiveSheetIndex());
      if (shift) {
        this.extendSelectionTo(last.row, last.col);
      } else {
        this.selectCell(last.row, last.col, false);
      }
      return true;
    }

    if (key === 'Enter' && !ctrl && !alt) {
      ev.preventDefault?.();
      if (!shift && !this.readOnly && this.copyRange && this.internalClipboard) {
        this.pasteClipboardData(this.internalClipboard);
        this.copyRange = null;
        this.isCutMode = false;
        this.syncSelectionToBackend();
        return true;
      }
      this.moveByTabOrEnter(shift ? -1 : 1, 0);
      return true;
    }

    if (key === 'Escape') {
      if (this.dragMode) {
        ev.preventDefault?.();
        ev.stopPropagation?.();
        this.abortActiveDragWithRevert();
        return true;
      }
      if (this.formatPainter) {
        ev.preventDefault?.();
        ev.stopPropagation?.();
        this.stopFormatPainter();
        return true;
      }
      if (this.copyRange) {
        ev.preventDefault?.();
        ev.stopPropagation?.();
        this.copyRange = null;
        this.isCutMode = false;
        this.syncSelectionToBackend();
        return true;
      }
      return false;
    }

    if (key === 'F2' && !ctrl && !alt && !shift) {
      ev.preventDefault?.();
      this.startEdit({ byTyping: false });
      return true;
    }

    if ((key === 'ContextMenu' || (key === 'F10' && shift)) && this.activeCell) {
      ev.preventDefault?.();
      const sheetIdx = this.backend.getActiveSheetIndex();
      const metrics = this.backend.getSheetMetrics(sheetIdx);
      const vp = this.renderer?.viewport ?? {
        scrollX: 0,
        scrollY: 0,
        viewportWidth: 800,
        viewportHeight: 500,
        dpr: 1,
        zoom: 1,
      };
      const zoom = vp.zoom ?? 1;
      const offX = this.activeCell.col < metrics.frozenCols ? 0 : vp.scrollX;
      const offY = this.activeCell.row < metrics.frozenRows ? 0 : vp.scrollY;
      const x =
        (metrics.rowHeaderWidthPx + this.backend.getColOffsetPx(sheetIdx, this.activeCell.col) - offX) * zoom;
      const y =
        (metrics.colHeaderHeightPx + this.backend.getRowOffsetPx(sheetIdx, this.activeCell.row) - offY) * zoom;
      this.callbacks.onRequestContextMenu?.({
        target: 'cell',
        clientX: Math.max(8, x + 20 * zoom),
        clientY: Math.max(8, y + 15 * zoom),
        row: this.activeCell.row,
        col: this.activeCell.col,
      });
      return true;
    }

    if ((key === ' ' || ev.code === 'Space') && !alt) {
      if (ctrl && shift) {
        ev.preventDefault?.();
        this.selectAll();
        return true;
      }
      if (ctrl) {
        ev.preventDefault?.();
        const sheetIdx = this.backend.getActiveSheetIndex();
        const metrics = this.backend.getSheetMetrics(sheetIdx);
        const range = this.currentPrimaryRange;
        if (
          this.selectionScope === 'all' ||
          this.selectionScope === 'whole-rows' ||
          (range && range.startCol === 0 && range.endCol >= metrics.colCount - 1)
        ) {
          this.selectAll();
        } else {
          const fallback = this.activeCell ?? this.getTopLeftVisibleCell();
          this.selectWholeCols(
            range ? range.startCol : fallback.col,
            range ? range.endCol : fallback.col,
            false,
          );
        }
        return true;
      }
      if (shift) {
        ev.preventDefault?.();
        const sheetIdx = this.backend.getActiveSheetIndex();
        const metrics = this.backend.getSheetMetrics(sheetIdx);
        const range = this.currentPrimaryRange;
        if (
          this.selectionScope === 'all' ||
          this.selectionScope === 'whole-cols' ||
          (range && range.startRow === 0 && range.endRow >= metrics.rowCount - 1)
        ) {
          this.selectAll();
        } else {
          const fallback = this.activeCell ?? this.getTopLeftVisibleCell();
          this.selectWholeRows(
            range ? range.startRow : fallback.row,
            range ? range.endRow : fallback.row,
            false,
          );
        }
        return true;
      }
      if (!this.readOnly && this.activeCell) {
        const sheetIdx = this.backend.getActiveSheetIndex();
        const lastUsed = this.backend.getLastUsedCell(sheetIdx);
        const ranges = this.allSelectedRanges;
        const seen = new Set<string>();
        const checkboxes: { readonly row: number; readonly col: number; readonly checked: boolean }[] = [];

        const scanCell = (row: number, col: number): void => {
          const key = `${row}:${col}`;
          if (seen.has(key)) return;
          seen.add(key);
          const snap = this.backend.getCellSnapshot(sheetIdx, row, col);
          if (snap.style.checkbox) {
            const checked = snap.rawValue === true || snap.displayText.toUpperCase() === 'TRUE';
            checkboxes.push({ row, col, checked });
          }
        };

        scanCell(this.activeCell.row, this.activeCell.col);
        const MAX_SCAN_CELLS = 50_000;
        let scanned = 1;
        for (const rawRange of ranges) {
          const norm = normalizeRange(rawRange);
          // Clamp huge whole-row/col selections to used bounds so Space stays instant
          const rEnd = Math.min(norm.endRow, Math.max(norm.startRow, lastUsed.row));
          const cEnd = Math.min(norm.endCol, Math.max(norm.startCol, lastUsed.col));
          for (let r = norm.startRow; r <= rEnd && scanned < MAX_SCAN_CELLS; r++) {
            for (let c = norm.startCol; c <= cEnd && scanned < MAX_SCAN_CELLS; c++) {
              scanned++;
              scanCell(r, c);
            }
          }
        }

        if (checkboxes.length > 0) {
          ev.preventDefault?.();
          const nextChecked = checkboxes.some((cb) => !cb.checked);
          const val = nextChecked ? 'TRUE' : 'FALSE';
          const firstBlocked = checkboxes.find(
            (cb) => (this.backend.validateInput?.(sheetIdx, cb.row, cb.col, val) ?? null) !== null,
          );
          const performToggle = (): void => {
            const now = Date.now();
            this.edit((b) =>
              b.batch(() => {
                for (const cb of checkboxes) {
                  b.setCellInput(sheetIdx, cb.row, cb.col, val, now);
                }
              }),
            );
            this.updateAriaAnnouncement();
          };
          if (firstBlocked) {
            const alert = this.backend.validateInput!(sheetIdx, firstBlocked.row, firstBlocked.col, val)!;
            this.callbacks.onInvalidInput?.(alert, {
              accept: () => {
                if (alert.style !== 'stop') performToggle();
              },
              cancel: () => {},
            });
            return true;
          }
          performToggle();
          return true;
        }
      }
    }

    if (key === 'Backspace' && !ctrl && !alt && !this.readOnly) {
      ev.preventDefault?.();
      this.startEdit({ initialText: '', byTyping: true, focusMirror: true });
      return true;
    }

    if (key === 'Delete' && !ctrl && !alt && !this.readOnly) {
      ev.preventDefault?.();
      this.copyRange = null;
      this.isCutMode = false;
      const sheetIdx = this.backend.getActiveSheetIndex();
      const ranges = this.editableRanges;
      this.edit((b) =>
        b.batch(() => ranges.forEach((r) => b.clearRangeContents(sheetIdx, r, Date.now()))),
      );
      this.syncSelectionToBackend();
      this.updateAriaAnnouncement();
      return true;
    }

    if (key === 'Home' && this.activeCell) {
      ev.preventDefault?.();
      // Home goes to the first cell that scrolls, so frozen rows and columns do not count.
      const { frozenRows, frozenCols } = this.backend.getSheetMetrics(this.backend.getActiveSheetIndex());
      const from = (shift && this.selectionEnd) || this.activeCell;
      const targetRow = ctrl ? frozenRows : from.row;
      const targetCol = ctrl || from.col > frozenCols ? frozenCols : 0;
      if (shift) {
        this.extendSelectionTo(targetRow, targetCol);
      } else {
        this.selectCell(targetRow, targetCol, false);
      }
      return true;
    }

    return false;
  }

  /**
   * Validates `value` against Data Validation at `(sheetIdx, coord)` before writing:
   * - `stop` rules never write (even if `accept()` is invoked).
   * - `warning` / `information` rules wait for `onInvalidInput` confirmation when attached.
   */
  writeValidatedCell(
    sheetIdx: number,
    coord: CellCoord,
    value: string,
    opts?: { readonly onCommitted?: () => void; readonly onRetry?: () => void },
  ): boolean {
    const commitNow = (): void => {
      this.edit((b) =>
        b.batch(() => {
          b.setCellInput(sheetIdx, coord.row, coord.col, value, Date.now());
          this.callbacks.onCommitCell?.(coord, value);
        }),
      );
      this.updateAriaAnnouncement();
      opts?.onCommitted?.();
    };
    const alert = this.backend.validateInput?.(sheetIdx, coord.row, coord.col, value) ?? null;
    if (!alert) {
      commitNow();
      return true;
    }
    const { onInvalidInput } = this.callbacks;
    if (onInvalidInput) {
      onInvalidInput(alert, {
        accept: () => {
          if (alert.style !== 'stop') commitNow();
        },
        cancel: () => {},
        ...(opts?.onRetry ? { retry: opts.onRetry } : {}),
      });
    }
    return false;
  }

  /**
   * Handles Excel `F2` (`Enter` <-> `Edit` mode toggle) and `Arrow` / `Shift+Arrow` Point Mode
   * cell/range reference insertion when focus is inside the Formula Bar (`fx`).
   */
  handleFormulaBarEditKey(ev: GridKeyEventLike): boolean {
    if (this.readOnly) return false;
    const ctrl = Boolean(ev.ctrlKey || ev.metaKey);
    const alt = Boolean(ev.altKey);
    const shift = Boolean(ev.shiftKey);

    if (ev.key === 'F2' && !ctrl && !alt && !shift) {
      ev.preventDefault?.();
      if (!this.editing) {
        this.startEdit({ byTyping: false, focusMirror: false });
      } else {
        this.editNavigationMode = this.editNavigationMode === 'enter' ? 'edit' : 'enter';
        this.pointModeSpan = null;
        this.pointModeAnchor = null;
        this.pointModeCursor = null;
      }
      this.lastEditSource = 'formula-bar';
      return true;
    }

    if (
      !alt &&
      (ev.key === 'ArrowUp' ||
        ev.key === 'ArrowDown' ||
        ev.key === 'ArrowLeft' ||
        ev.key === 'ArrowRight')
    ) {
      if (!this.editing) {
        const fb = this.callbacks.getFormulaBarState?.();
        if (!fb || !fb.value.trimStart().startsWith('=')) return false;
        this.setDraftFromFormulaBar(fb.value, fb.selectionStart);
      }
      if (this.pointModeSpan === null && this.editNavigationMode !== 'enter') {
        return false;
      }
      this.lastEditSource = 'formula-bar';
      const dr = ev.key === 'ArrowDown' ? 1 : ev.key === 'ArrowUp' ? -1 : 0;
      const dc = ev.key === 'ArrowRight' ? 1 : ev.key === 'ArrowLeft' ? -1 : 0;
      return this.tryHandleEditArrowPointOrCommit(ev, dr, dc, shift, ctrl);
    }

    return false;
  }

  private tryHandleEditArrowPointOrCommit(
    ev: GridKeyEventLike,
    dr: number,
    dc: number,
    shift: boolean,
    ctrl: boolean,
  ): boolean {
    const fbState = this.callbacks.getFormulaBarState?.() ?? null;
    const source: 'mirror' | 'formula-bar' =
      fbState?.focused || (this.lastEditSource === 'formula-bar' && fbState !== null)
        ? 'formula-bar'
        : 'mirror';
    const draft = source === 'formula-bar' && fbState ? fbState.value : this.textarea.value;
    const selStart =
      source === 'formula-bar' && fbState ? fbState.selectionStart : this.textarea.selectionStart;
    const selEnd =
      source === 'formula-bar' && fbState ? fbState.selectionEnd : this.textarea.selectionEnd;

    const continuingSpan =
      this.pointModeSpan !== null &&
      selStart === this.pointModeSpan.end &&
      selEnd === this.pointModeSpan.end &&
      this.pointModeSpan.end <= draft.length;

    if (
      draft.trimStart().startsWith('=') &&
      (continuingSpan || (this.editNavigationMode === 'enter' && canInsertFormulaReferenceAt(draft, selStart)))
    ) {
      ev.preventDefault?.();
      const sheetIdx = this.backend.getActiveSheetIndex();
      const metrics = this.backend.getSheetMetrics(sheetIdx);
      const originBase =
        sheetIdx === this.editSheetIdx && this.editCoord
          ? this.editCoord
          : (this.activeCell ?? { row: 0, col: 0 });
      const stepFrom = continuingSpan ? (this.pointModeCursor ?? originBase) : originBase;
      const stepped = ctrl
        ? this.computeCtrlArrowTarget(sheetIdx, stepFrom.row, stepFrom.col, dr, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, stepFrom.row, stepFrom.col, dr, dc, metrics.rowCount, metrics.colCount);
      const nextCursor = resolveMergedMasterCoord(this.backend, sheetIdx, stepped);
      const anchor =
        continuingSpan && shift ? (this.pointModeAnchor ?? nextCursor) : nextCursor;
      this.pointModeAnchor = anchor;
      this.pointModeCursor = nextCursor;

      const refRange =
        anchor.row === nextCursor.row && anchor.col === nextCursor.col
          ? { startRow: nextCursor.row, startCol: nextCursor.col, endRow: nextCursor.row, endCol: nextCursor.col }
          : expandRangeToMergedClosure(this.backend, sheetIdx, {
              startRow: anchor.row,
              startCol: anchor.col,
              endRow: nextCursor.row,
              endCol: nextCursor.col,
            });
      const replaceStart = continuingSpan ? this.pointModeSpan!.start : selStart;
      const replaceEnd = continuingSpan ? this.pointModeSpan!.end : selEnd;
      const targetSheetName =
        sheetIdx !== this.editSheetIdx ? (this.backend.listSheets()[sheetIdx]?.name ?? null) : null;
      const inserted = insertOrReplaceFormulaReference(
        draft,
        replaceStart,
        replaceEnd,
        refRange,
        this.backend.getLocale(),
        targetSheetName,
      );
      this.applyPointModeInsert(inserted.text, inserted.tokenStart, inserted.tokenEnd, sheetIdx, source);
      this.ensureCellVisible(nextCursor.row, nextCursor.col);
      return true;
    }

    if (this.editNavigationMode === 'enter' && source === 'mirror' && !shift) {
      ev.preventDefault?.();
      const move = (): void => this.navigateByArrow(dr, dc, false, ctrl);
      if (this.leaveEdit(move)) move();
      return true;
    }
    return false;
  }

  private applyClosedCellSelection(sheetIdx: number, anchor: CellCoord, rawEnd: CellCoord): void {
    const ac = this.activeCell ?? anchor;
    const closed = expandRangeToMergedClosure(this.backend, sheetIdx, {
      startRow: anchor.row,
      startCol: anchor.col,
      endRow: rawEnd.row,
      endCol: rawEnd.col,
    });
    const down = rawEnd.row >= ac.row;
    const right = rawEnd.col >= ac.col;
    this.selectionAnchor = {
      row: down ? closed.startRow : closed.endRow,
      col: right ? closed.startCol : closed.endCol,
    };
    this.selectionEnd = {
      row: down ? closed.endRow : closed.startRow,
      col: right ? closed.endCol : closed.startCol,
    };
  }

  private extendSelectionTo(row: number, col: number): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const r = clamp(row, 0, metrics.rowCount - 1);
    const c = clamp(col, 0, metrics.colCount - 1);
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();
    const origin = resolveMergedMasterCoord(this.backend, sheetIdx, ac);

    this.selectionScope = 'cells';
    this.rawSelectionLead = { row: r, col: c };
    this.applyClosedCellSelection(sheetIdx, origin, this.rawSelectionLead);
    this.ensureCellVisible(r, c);
    this.syncSelectionToBackend();
    this.updateAriaAnnouncement();
  }

  private navigateByArrow(dr: number, dc: number, extendSelection: boolean, jumpEdge: boolean): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();

    if (!extendSelection) {
      let baseRow = ac.row;
      let baseCol = ac.col;
      const merge = this.backend.getMergedRegionAt(sheetIdx, baseRow, baseCol);
      if (merge && !jumpEdge) {
        if (dr > 0) baseRow = merge.endRow;
        if (dr < 0) baseRow = merge.startRow;
        if (dc > 0) baseCol = merge.endCol;
        if (dc < 0) baseCol = merge.startCol;
      }

      const target = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, ac.row, ac.col, dr, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, baseRow, baseCol, dr, dc, metrics.rowCount, metrics.colCount);

      this.selectCell(target.row, target.col, false);
      return;
    }

    const origin = resolveMergedMasterCoord(this.backend, sheetIdx, ac);
    const anchor = this.selectionAnchor ?? ac;
    const moving = this.selectionEnd ?? ac;

    let nextEnd: CellCoord;
    if (this.selectionScope === 'whole-rows' && dc === 0) {
      const target = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, moving.row, ac.col, dr, 0, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, moving.row, ac.col, dr, 0, metrics.rowCount, metrics.colCount);
      nextEnd = { row: target.row, col: metrics.colCount - 1 };
      this.selectionAnchor = anchor;
      this.selectionEnd = nextEnd;
    } else if (this.selectionScope === 'whole-cols' && dr === 0) {
      const target = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, ac.row, moving.col, 0, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, ac.row, moving.col, 0, dc, metrics.rowCount, metrics.colCount);
      nextEnd = { row: metrics.rowCount - 1, col: target.col };
      this.selectionAnchor = anchor;
      this.selectionEnd = nextEnd;
    } else {
      this.selectionScope = 'cells';
      const lead = this.rawSelectionLead ?? origin;
      let stepRow = lead.row;
      let stepCol = lead.col;
      if (!jumpEdge) {
        const leadMerge = this.backend.getMergedRegionAt(sheetIdx, lead.row, lead.col);
        if (leadMerge) {
          if (dr < 0) stepRow = leadMerge.startRow;
          else if (dr > 0) stepRow = leadMerge.endRow;
          if (dc < 0) stepCol = leadMerge.startCol;
          else if (dc > 0) stepCol = leadMerge.endCol;
        }
      }
      nextEnd = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, stepRow, stepCol, dr, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, stepRow, stepCol, dr, dc, metrics.rowCount, metrics.colCount);
      this.rawSelectionLead = nextEnd;
      this.applyClosedCellSelection(sheetIdx, origin, nextEnd);
    }

    this.ensureCellVisible(
      this.selectionScope === 'whole-cols' ? ac.row : nextEnd.row,
      this.selectionScope === 'whole-rows' ? ac.col : nextEnd.col,
    );
    this.syncSelectionToBackend();
    this.updateAriaAnnouncement();
  }

  private stepVisibleAxis(
    sheetIdx: number,
    row: number,
    col: number,
    dr: number,
    dc: number,
    rowCount: number,
    colCount: number,
  ): CellCoord {
    return stepVisibleGridAxis(this.backend, sheetIdx, row, col, dr, dc, rowCount, colCount);
  }

  private computeCtrlArrowTarget(
    sheetIdx: number,
    row: number,
    col: number,
    dr: number,
    dc: number,
    rowCount: number,
    colCount: number,
  ): CellCoord {
    const isOccupied = (r: number, c: number): boolean => {
      const m = this.backend.getMergedRegionAt(sheetIdx, r, c);
      const mr = m ? m.startRow : r;
      const mc = m ? m.startCol : c;
      return this.backend.getCellSnapshot(sheetIdx, mr, mc).valueKind !== 'empty';
    };

    const startMerge = this.backend.getMergedRegionAt(sheetIdx, row, col);
    const originR = startMerge ? (dr > 0 ? startMerge.endRow : dr < 0 ? startMerge.startRow : row) : row;
    const originC = startMerge ? (dc > 0 ? startMerge.endCol : dc < 0 ? startMerge.startCol : col) : col;

    const firstStep = this.stepVisibleAxis(sheetIdx, originR, originC, dr, dc, rowCount, colCount);
    if (firstStep.row === originR && firstStep.col === originC) {
      return { row, col };
    }

    const edgeFallback = (): CellCoord => {
      if (dr > 0) return this.stepVisibleAxis(sheetIdx, rowCount, col, -1, 0, rowCount, colCount);
      if (dr < 0) return this.stepVisibleAxis(sheetIdx, -1, col, 1, 0, rowCount, colCount);
      if (dc > 0) return this.stepVisibleAxis(sheetIdx, row, colCount, 0, -1, rowCount, colCount);
      return this.stepVisibleAxis(sheetIdx, row, -1, 0, 1, rowCount, colCount);
    };

    const last = this.backend.getLastUsedCell(sheetIdx);
    const maxDataRow = Math.min(rowCount - 1, Math.max(0, last.row));
    const maxDataCol = Math.min(colCount - 1, Math.max(0, last.col));

    if (dr > 0 && firstStep.row > maxDataRow) return edgeFallback();
    if (dc > 0 && firstStep.col > maxDataCol) return edgeFallback();

    const curHas = isOccupied(row, col);
    const nextHas = isOccupied(firstStep.row, firstStep.col);
    let r = firstStep.row;
    let c = firstStep.col;

    if (curHas && nextHas) {
      while (true) {
        const cand = this.stepVisibleAxis(sheetIdx, r, c, dr, dc, rowCount, colCount);
        if (cand.row === r && cand.col === c) break;
        if ((dr > 0 && cand.row > maxDataRow) || (dc > 0 && cand.col > maxDataCol)) break;
        if (!isOccupied(cand.row, cand.col)) break;
        r = cand.row;
        c = cand.col;
      }
      return { row: r, col: c };
    }

    if (dr < 0 && r > maxDataRow) {
      r = snapToNearestVisibleRow(this.backend, sheetIdx, maxDataRow, -1, r, rowCount);
    }
    if (dc < 0 && c > maxDataCol) {
      let cc = maxDataCol;
      while (cc > 0 && this.backend.isColHidden(sheetIdx, cc)) cc--;
      c = cc;
    }

    while (!isOccupied(r, c)) {
      const cand = this.stepVisibleAxis(sheetIdx, r, c, dr, dc, rowCount, colCount);
      if (cand.row === r && cand.col === c) return edgeFallback();
      if ((dr > 0 && cand.row > maxDataRow) || (dc > 0 && cand.col > maxDataCol)) {
        return edgeFallback();
      }
      r = cand.row;
      c = cand.col;
    }
    return { row: r, col: c };
  }

  moveByTabOrEnter(dr: number, dc: number): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();
    const range = this.currentPrimaryRange;
    const activeMerge = this.backend.getMergedRegionAt(sheetIdx, ac.row, ac.col);
    const isSingleMerge =
      activeMerge !== null &&
      range !== null &&
      range.startRow === activeMerge.startRow &&
      range.endRow === activeMerge.endRow &&
      range.startCol === activeMerge.startCol &&
      range.endCol === activeMerge.endCol;

    const isMultiCell =
      !isSingleMerge &&
      range !== null &&
      this.selectionScope === 'cells' &&
      (range.endRow > range.startRow || range.endCol > range.startCol);

    if (isMultiCell && range) {
      const nextInside = stepInsideMultiCellSelection(this.backend, sheetIdx, range, ac, dr, dc);
      this.activeCell = nextInside;
      this.ensureCellVisible(nextInside.row, nextInside.col);
      this.syncSelectionToBackend();
      this.repositionTextareaMirror();
      this.updateAriaAnnouncement();
      return;
    }

    const inTabRun = this.tabRun?.row === ac.row && this.tabRun.col === ac.col;
    const startCol = inTabRun ? this.tabRun!.startCol : ac.col;
    const stepFromRow =
      activeMerge && dr !== 0 ? (dr > 0 ? activeMerge.endRow : activeMerge.startRow) : ac.row;
    const stepFromCol =
      dr !== 0
        ? startCol
        : activeMerge && dc !== 0
          ? dc > 0
            ? activeMerge.endCol
            : activeMerge.startCol
          : ac.col;
    const next = this.stepVisibleAxis(
      sheetIdx,
      stepFromRow,
      stepFromCol,
      dr,
      dc,
      metrics.rowCount,
      metrics.colCount,
    );
    this.selectCell(next.row, next.col, false);
    this.tabRun = dc !== 0 ? { ...next, startCol } : null;
  }

  private movePage(direction: 1 | -1, extend: boolean): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const { rowCount, frozenHeightPx, colHeaderHeightPx } = this.backend.getSheetMetrics(sheetIdx);
    const from = (extend ? this.selectionEnd : null) ?? this.activeCell ?? this.getTopLeftVisibleCell();
    const vp = this.renderer?.viewport;
    const gridLogicalH = vp
      ? Math.max(1, vp.viewportHeight - SCROLLBAR_GUTTER_PX) / (vp.zoom ?? 1)
      : 500 - SCROLLBAR_GUTTER_PX;
    const page = gridLogicalH - colHeaderHeightPx - frozenHeightPx;
    const target = this.backend.getRowOffsetPx(sheetIdx, from.row) + direction * Math.max(0, page);
    const { row } = this.backend.rowAtContentY(sheetIdx, Math.max(0, target));
    const rawTargetRow = clamp(row === from.row ? row + direction : row, 0, rowCount - 1);
    const targetRow = snapToNearestVisibleRow(
      this.backend,
      sheetIdx,
      rawTargetRow,
      direction,
      from.row,
      rowCount,
    );
    if (extend) {
      this.extendSelectionTo(targetRow, from.col);
    } else {
      this.selectCell(targetRow, from.col, false);
    }
  }

  /* --------------------------------------------------------------------------
   * Docked Scrollbar Geometry & Track Auto-Repeat Helpers
   * -------------------------------------------------------------------------- */

  private getCurrentScrollbarLayout(
    metrics?: ReturnType<SheetBackend['getSheetMetrics']>,
  ): DockedScrollbarLayout {
    if (this.renderer) {
      return this.renderer.getScrollbarLayout(metrics);
    }
    const resolved = metrics ?? this.backend.getSheetMetrics(this.backend.getActiveSheetIndex());
    return computeDockedScrollbarLayout({
      viewportWidthCss: 800,
      viewportHeightCss: 500,
      zoom: 1,
      scrollX: 0,
      scrollY: 0,
      metrics: resolved,
    });
  }

  private clearTrackRepeatTimers(): void {
    if (this.trackRepeatDelayTimer !== null) {
      clearTimeout(this.trackRepeatDelayTimer);
      this.trackRepeatDelayTimer = null;
    }
    if (this.trackRepeatIntervalTimer !== null) {
      clearInterval(this.trackRepeatIntervalTimer);
      this.trackRepeatIntervalTimer = null;
    }
  }

  /**
   * Advances `scrollX` or `scrollY` by one page (`±0.9 * visibleContentPx`) toward `pointerPosCss`
   * and returns `true` if further auto-repeat steps remain before the thumb reaches `pointerPosCss`.
   */
  private stepScrollbarTrackPage(
    axis: ScrollbarAxis,
    direction: -1 | 1,
    pointerPosCss: number,
  ): boolean {
    if (!this.renderer) return false;
    const sb = this.getCurrentScrollbarLayout();
    const al = axis === 'y' ? sb.vertical : sb.horizontal;
    if (!al.hasThumb || al.maxScrollPx <= 0) return false;

    if (
      (direction < 0 && pointerPosCss >= al.thumbStart) ||
      (direction > 0 && pointerPosCss <= al.thumbStart + al.thumbLen)
    ) {
      return false;
    }

    const cur = axis === 'y' ? this.renderer.viewport.scrollY : this.renderer.viewport.scrollX;
    const delta = direction * SCROLLBAR_PAGE_STEP_RATIO * al.visibleContentPx;
    const next = clamp(cur + delta, 0, al.maxScrollPx);
    if (Math.abs(next - cur) < 0.01) {
      return false;
    }

    this.renderer.setViewport(axis === 'y' ? { scrollY: next } : { scrollX: next });
    this.repositionTextareaMirror();

    const updated = this.getCurrentScrollbarLayout();
    const after = axis === 'y' ? updated.vertical : updated.horizontal;
    if (!after.hasThumb) return false;
    if (
      (direction < 0 && pointerPosCss >= after.thumbStart) ||
      (direction > 0 && pointerPosCss <= after.thumbStart + after.thumbLen)
    ) {
      return false;
    }
    return direction < 0 ? next > 0 : next < after.maxScrollPx;
  }

  private startTrackRepeatTimers(): void {
    this.clearTrackRepeatTimers();
    this.trackRepeatDelayTimer = setTimeout(() => {
      this.trackRepeatDelayTimer = null;
      if (!this.dragMode || this.dragMode.kind !== 'scrollbar-track') return;
      this.trackRepeatIntervalTimer = setInterval(() => {
        if (!this.dragMode || this.dragMode.kind !== 'scrollbar-track') {
          this.clearTrackRepeatTimers();
          return;
        }
        const keepGoing = this.stepScrollbarTrackPage(
          this.dragMode.axis,
          this.dragMode.direction,
          this.dragMode.pointerPosCss,
        );
        if (!keepGoing) {
          this.clearTrackRepeatTimers();
        }
      }, SCROLLBAR_REPEAT_INTERVAL_MS);
    }, SCROLLBAR_REPEAT_DELAY_MS);
  }

  private stopDragAnimationLoops(): void {
    if (this.autoScrollRafId !== null) {
      this.canFrame(this.autoScrollRafId);
      this.autoScrollRafId = null;
    }
    if (this.thumbExpandRafId !== null) {
      this.canFrame(this.thumbExpandRafId);
      this.thumbExpandRafId = null;
    }
  }

  private abortActiveDragWithRevert(): void {
    const drag = this.dragMode;
    this.clearTrackRepeatTimers();
    this.stopDragAnimationLoops();
    this.dragMode = null;
    this.resizedTo = null;
    this.pendingCheckboxClick = null;
    this.lastDragPointerCss = null;
    this.downPointerCss = null;
    this.hasDraggedMove = false;
    this.renderer?.unlockScrollbarHorizon();
    this.renderer?.setActiveScrollbar(null);
    this.renderer?.setHoveredScrollbar(null);
    if (!drag) return;

    const sheetIdx = this.backend.getActiveSheetIndex();
    if (drag.kind === 'resize-col') {
      for (const item of drag.initialSizes) {
        this.backend.previewColWidth(sheetIdx, item.index, item.size);
      }
      this.repositionTextareaMirror();
      this.renderer?.invalidate();
    } else if (drag.kind === 'resize-row') {
      for (const item of drag.initialSizes) {
        this.backend.previewRowHeight(sheetIdx, item.index, item.size);
      }
      this.repositionTextareaMirror();
      this.renderer?.invalidate();
    } else if (drag.kind === 'fill-handle') {
      this.selectionAnchor = { row: drag.sourceRange.startRow, col: drag.sourceRange.startCol };
      this.selectionEnd = { row: drag.sourceRange.endRow, col: drag.sourceRange.endCol };
      this.syncSelectionToBackend();
    } else if (drag.kind === 'drawing') {
      this.selectDrawing(drag.item.id);
    } else if (drag.kind === 'page') {
      this.renderer?.setPageBreakOverlay(drag.before);
    } else if (drag.kind === 'move-selection') {
      this.renderer?.setDragMovePreview(null);
      this.activeCell = { ...drag.initialActiveCell };
      this.selectionAnchor = { row: drag.sourceRange.startRow, col: drag.sourceRange.startCol };
      this.selectionEnd = { row: drag.sourceRange.endRow, col: drag.sourceRange.endCol };
      this.syncSelectionToBackend();
      this.repositionTextareaMirror();
    } else if (drag.kind === 'scrollbar-thumb') {
      this.renderer?.setViewport(
        drag.axis === 'y' ? { scrollY: drag.initialScrollPx } : { scrollX: drag.initialScrollPx },
      );
      this.repositionTextareaMirror();
    }
  }

  /** Cancels any in-progress pointer drag or track auto-repeat timer (e.g. on tab switch, window blur, or unmount). */
  cancelActivePointerInteraction(): void {
    this.abortActiveDragWithRevert();
  }

  handlePointerLeave(): void {
    if (!this.dragMode) {
      this.renderer?.setHoveredScrollbar(null);
    }
  }

  /* --------------------------------------------------------------------------
   * Pointer Hit-Testing (Scrollbars, Cells, Headers, Resize Handles, Checkboxes, Filter, Fill Handle)
   * -------------------------------------------------------------------------- */

  /** The column edge, row edge or fill handle at a point, in unzoomed pixels. */
  private handleAt(x: number, y: number): Handle | null {
    if (this.readOnly) return null;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const m = this.backend.getSheetMetrics(sheetIdx);
    const sb = this.getCurrentScrollbarLayout(m);
    if (x >= sb.gridLogicalW || y >= sb.gridLogicalH) return null;
    const { scrollX, scrollY } = this.renderer?.viewport ?? { scrollX: 0, scrollY: 0 };
    const headerW = m.rowHeaderWidthPx;
    const headerH = m.colHeaderHeightPx;
    if (y < headerH && x >= headerW) {
      const contentX = x - headerW + (x < headerW + m.frozenWidthPx ? 0 : scrollX);
      const { col, offsetPx } = this.backend.colAtContentX(sheetIdx, contentX);
      if (this.backend.getColWidthPx(sheetIdx, col) - offsetPx <= 4) return { kind: 'col-edge', col };
      if (offsetPx <= 4 && col > 0) return { kind: 'col-edge', col: col - 1 };
    }
    if (x < headerW && y >= headerH) {
      const contentY = y - headerH + (y < headerH + m.frozenHeightPx ? 0 : scrollY);
      const { row, offsetPx } = this.backend.rowAtContentY(sheetIdx, contentY);
      if (this.backend.getRowHeightPx(sheetIdx, row) - offsetPx <= 4) return { kind: 'row-edge', row };
      if (offsetPx <= 4 && row > 0) return { kind: 'row-edge', row: row - 1 };
    }
    if (x < headerW || y < headerH) return null;
    const grip = this.pageBreakGripAt(sheetIdx, m, x, y, scrollX, scrollY);
    const pageHandle: Handle | null = grip && { kind: 'page', grip };
    const range = this.currentPrimaryRange;
    if (!range) return pageHandle;
    const { left, top, right, bottom } = this.rangeBox(range, m, scrollX, scrollY);
    if (Math.abs(x - right) <= 5.5 && Math.abs(y - bottom) <= 5.5) {
      return { kind: 'fill', range };
    }
    if (pageHandle) return pageHandle;
    const inFillCornerZone = Math.abs(x - right) <= 7 && Math.abs(y - bottom) <= 7;
    if (
      this.selectionScope === 'cells' &&
      !inFillCornerZone &&
      x >= left - 2.0 &&
      x <= right + 2.0 &&
      y >= top - 2.0 &&
      y <= bottom + 2.0 &&
      ((x >= left - 2.0 && x <= left + 1.5) ||
        (x >= right - 1.5 && x <= right + 2.0) ||
        (y >= top - 2.0 && y <= top + 1.5) ||
        (y >= bottom - 1.5 && y <= bottom + 2.0))
    ) {
      return { kind: 'move', range };
    }
    return null;
  }

  /**
   * What a finger that starts to move at a point takes along: a scrollbar, the corner or edge of the
   * selection, a selected drawing, or the reference being picked. `dx` and `dy` lead from the finger to the
   * spot it holds. `null` when it scrolls the sheet.
   */
  touchGripAt(
    offsetX: number,
    offsetY: number,
    picksRange: boolean,
  ): { readonly dx: number; readonly dy: number; readonly extends: boolean } | null {
    const whereItIs = { dx: 0, dy: 0, extends: false };
    if (hitTestDockedScrollbar(this.getCurrentScrollbarLayout(), offsetX, offsetY)) return whereItIs;
    const { scrollX, scrollY, zoom = 1 } = this.renderer?.viewport ?? { scrollX: 0, scrollY: 0 };
    const [x, y] = [offsetX / zoom, offsetY / zoom];
    const m = this.backend.getSheetMetrics(this.backend.getActiveSheetIndex());
    const inCells = x >= m.rowHeaderWidthPx && y >= m.colHeaderHeightPx;
    if (inCells && (picksRange || this.isPickingReference())) return whereItIs;
    if (this.editing) return null;
    const drawing = this.drawingUnder({ offsetX, offsetY });
    if (drawing) return drawing.item.id === this.currentDrawing?.id ? whereItIs : null;
    if (inCells && this.handleAt(x, y)?.kind === 'page') return whereItIs;

    const range = this.currentPrimaryRange;
    if (!range) return null;
    const reach = TOUCH_REACH_PX / zoom;
    const { right, bottom } = this.rangeBox(range, m, scrollX, scrollY);
    const [toRight, toBottom] = [right - x, bottom - y];
    if (this.selectionScope === 'whole-cols') {
      if (y >= m.colHeaderHeightPx || Math.abs(toRight) > reach || this.readOnly) return null;
      return { dx: (toRight - 1) * zoom, dy: 0, extends: false };
    }
    if (this.selectionScope === 'whole-rows') {
      if (x >= m.rowHeaderWidthPx || Math.abs(toBottom) > reach || this.readOnly) return null;
      return { dx: 0, dy: (toBottom - 1) * zoom, extends: false };
    }
    if (!inCells || Math.abs(toRight) > reach || Math.abs(toBottom) > reach) return null;
    this.selectRange(range, { row: range.startRow, col: range.startCol });
    return { dx: (toRight - 4) * zoom, dy: (toBottom - 4) * zoom, extends: true };
  }

  /** The box of a range on screen, in sheet pixels from the corner of the grid. */
  private rangeBox(
    range: CellRange,
    m: ReturnType<SheetBackend['getSheetMetrics']>,
    scrollX: number,
    scrollY: number,
  ): { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number } {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const xOf = (col: number): number =>
      m.rowHeaderWidthPx + this.backend.getColOffsetPx(sheetIdx, col) - (col < m.frozenCols ? 0 : scrollX);
    const yOf = (row: number): number =>
      m.colHeaderHeightPx + this.backend.getRowOffsetPx(sheetIdx, row) - (row < m.frozenRows ? 0 : scrollY);
    return {
      left: xOf(range.startCol),
      top: yOf(range.startRow),
      right: xOf(range.endCol) + this.backend.getColWidthPx(sheetIdx, range.endCol),
      bottom: yOf(range.endRow) + this.backend.getRowHeightPx(sheetIdx, range.endRow),
    };
  }

  /** The page break or edge of the printed area at a point of the page break preview. */
  private pageBreakGripAt(
    sheetIdx: number,
    m: ReturnType<SheetBackend['getSheetMetrics']>,
    x: number,
    y: number,
    scrollX: number,
    scrollY: number,
  ): PageBreakGrip | null {
    const shown = this.renderer?.pageBreaks;
    const area = shown?.explicitPrintArea ?? shown?.printArea;
    if (!shown || !area || shown.mode !== 'page-break' || shown.sheetIndex !== sheetIdx) return null;
    const at = this.sheetPointAt(m, x, y, scrollX, scrollY);
    const reach = 4 / (this.renderer?.viewport.zoom ?? 1);
    const rowTop = (row: number): number => this.backend.getRowOffsetPx(sheetIdx, row);
    const colLeft = (col: number): number => this.backend.getColOffsetPx(sheetIdx, col);
    const [top, left] = [rowTop(area.startRow), colLeft(area.startCol)];
    const bottom = rowTop(area.endRow) + this.backend.getRowHeightPx(sheetIdx, area.endRow);
    const right = colLeft(area.endCol) + this.backend.getColWidthPx(sheetIdx, area.endCol);
    if (at.x < left - reach || at.x > right + reach || at.y < top - reach || at.y > bottom + reach) return null;

    const near = (a: number, b: number): boolean => Math.abs(a - b) <= reach;
    const row = near(at.y, bottom) ? 'endRow' : near(at.y, top) ? 'startRow' : null;
    const col = near(at.x, right) ? 'endCol' : near(at.x, left) ? 'startCol' : null;
    if (row || col) return { kind: 'area', row, col };
    const rowBreak = shown.rowBreaks.find((b) => near(at.y, rowTop(b)));
    if (rowBreak !== undefined) return { kind: 'break', axis: 'row', index: rowBreak };
    const colBreak = shown.colBreaks.find((b) => near(at.x, colLeft(b)));
    if (colBreak !== undefined) return { kind: 'break', axis: 'col', index: colBreak };
    return null;
  }

  /** The row or column whose leading edge is nearest to a point; hidden ones are passed over. */
  private nearestBoundary(sheetIdx: number, axis: Axis, contentPx: number): number {
    const b = this.backend;
    if (axis === 'row') {
      const { row, offsetPx } = b.rowAtContentY(sheetIdx, contentPx);
      const height = b.getRowHeightPx(sheetIdx, row);
      if (offsetPx <= height / 2) return row;
      return Math.max(row + 1, b.rowAtContentY(sheetIdx, b.getRowOffsetPx(sheetIdx, row) + height + 0.5).row);
    }
    const { col, offsetPx } = b.colAtContentX(sheetIdx, contentPx);
    const width = b.getColWidthPx(sheetIdx, col);
    if (offsetPx <= width / 2) return col;
    return Math.max(col + 1, b.colAtContentX(sheetIdx, b.getColOffsetPx(sheetIdx, col) + width + 0.5).col);
  }

  private dragPageBreak(
    drag: { readonly grip: PageBreakGrip; readonly before: PageBreakGridOverlay; drop: PageBreakDrop | null },
    sheetIdx: number,
    at: { readonly x: number; readonly y: number },
  ): void {
    const area = drag.before.explicitPrintArea ?? drag.before.printArea;
    if (!area) return;
    const { grip } = drag;
    if (grip.kind === 'break') {
      const [first, last] = areaSpan(area, grip.axis);
      const boundary = this.nearestBoundary(sheetIdx, grip.axis, grip.axis === 'row' ? at.y : at.x);
      const to = boundary > first && boundary <= last ? boundary : null;
      drag.drop = { kind: 'break', axis: grip.axis, from: grip.index, to };
      this.renderer?.setPageBreakOverlay({ ...drag.before, dragged: { axis: grip.axis, from: grip.index, to } });
      return;
    }
    const range = { ...area };
    const row = this.nearestBoundary(sheetIdx, 'row', at.y);
    const col = this.nearestBoundary(sheetIdx, 'col', at.x);
    if (grip.row === 'startRow') range.startRow = Math.min(row, area.endRow);
    if (grip.row === 'endRow') range.endRow = Math.max(row - 1, area.startRow);
    if (grip.col === 'startCol') range.startCol = Math.min(col, area.endCol);
    if (grip.col === 'endCol') range.endCol = Math.max(col - 1, area.startCol);
    drag.drop = { kind: 'area', range };
    this.renderer?.setPageBreakOverlay({ ...drag.before, printArea: range, explicitPrintArea: range });
  }

  /** Point of the sheet, in its own pixels, that is drawn at (`x`, `y`). */
  private sheetPointAt(
    metrics: ReturnType<SheetBackend['getSheetMetrics']>,
    x: number,
    y: number,
    scrollX: number,
    scrollY: number,
  ): { readonly x: number; readonly y: number } {
    const inX = x - metrics.rowHeaderWidthPx;
    const inY = y - metrics.colHeaderHeightPx;
    return {
      x: inX + (inX < metrics.frozenWidthPx ? 0 : scrollX),
      y: inY + (inY < metrics.frozenHeightPx ? 0 : scrollY),
    };
  }

  /** The drawing under the pointer, and which of its handles when it is the selected one. */
  private drawingUnder(
    ev: GridPointerEventLike,
  ): { readonly item: SheetDrawingItem; readonly handle: DrawingHandle | null } | null {
    if (this.readOnly || this.formatPainter || !this.backend.placeDrawing) return null;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const drawings = this.backend.getSheetDrawings?.(sheetIdx) ?? [];
    if (drawings.length === 0) return null;
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const { scrollX, scrollY, zoom = 1 } = this.renderer?.viewport ?? { scrollX: 0, scrollY: 0 };
    const [x, y] = [ev.offsetX / zoom, ev.offsetY / zoom];
    if (x < metrics.rowHeaderWidthPx || y < metrics.colHeaderHeightPx) return null;
    const at = this.sheetPointAt(metrics, x, y, scrollX, scrollY);
    const selected = this.currentDrawing;
    const handle = selected && drawingHandleAt(selected, at.x, at.y, zoom);
    if (handle) return { item: selected, handle };
    const item = drawingAt(drawings, at.x, at.y, zoom);
    return item && { item, handle: null };
  }

  private get currentDrawing(): SheetDrawingItem | null {
    const selected = this.selectedDrawing;
    if (!selected || selected.sheetIdx !== this.backend.getActiveSheetIndex()) return null;
    const drawings = this.backend.getSheetDrawings?.(selected.sheetIdx) ?? [];
    return drawings.find((d) => d.id === selected.id && !d.hidden) ?? null;
  }

  selectDrawing(id: number | null, placement: DrawingRect | null = null): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    this.selectedDrawing = id === null ? null : { sheetIdx, id };
    this.renderer?.setDrawingSelection(id === null ? null : { sheetIndex: sheetIdx, id, placement });
  }

  private placeDrawing(item: SheetDrawingItem, rect: DrawingRect | null): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    this.edit((b) => b.placeDrawing?.(sheetIdx, item.id, rect));
    this.selectDrawing(rect ? item.id : null);
  }

  deleteSelectedDrawing(): void {
    const item = this.currentDrawing;
    if (item) this.placeDrawing(item, null);
  }

  private handleDrawingKey(ev: GridKeyEventLike): boolean {
    if (this.dragMode?.kind === 'drawing') {
      if (ev.key === 'Escape') this.cancelActivePointerInteraction();
      ev.preventDefault?.();
      return true;
    }
    const item = this.currentDrawing;
    if (!item || ev.altKey || ev.shiftKey) return false;
    const step = ev.ctrlKey || ev.metaKey ? 1 : 5;
    const nudge = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] }[ev.key];
    if (nudge) {
      this.placeDrawing(item, dragDrawingRect(drawingFrame(item), null, nudge[0]!, nudge[1]!, false));
    } else if (ev.key === 'Delete' || ev.key === 'Backspace') {
      this.placeDrawing(item, null);
    } else if (ev.key === 'Escape') {
      this.selectDrawing(null);
    } else if (ev.key === 'Enter' && item.chart) {
      this.callbacks.onRequestChartEdit?.(item.id);
    } else {
      return false;
    }
    ev.preventDefault?.();
    return true;
  }

  /** CSS cursor for the pointer over the grid (`'default'` over headers & docked scrollbars). */
  cursorAt(ev: GridPointerEventLike): string {
    if (this.dragMode?.kind === 'scrollbar-thumb' || this.dragMode?.kind === 'scrollbar-track') {
      return 'default';
    }
    if (this.dragMode?.kind === 'move-selection') {
      return ev.ctrlKey || ev.metaKey ? 'copy' : 'move';
    }
    if (this.dragMode?.kind === 'drawing') return drawingCursor(this.dragMode.handle);
    if (this.dragMode?.kind === 'page') return pageBreakCursor(this.dragMode.grip);
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const sb = this.getCurrentScrollbarLayout(metrics);
    if (ev.offsetX >= sb.gridVwCss || ev.offsetY >= sb.gridVhCss) {
      return 'default';
    }
    if (this.dragMode) return '';
    const drawing = this.drawingUnder(ev);
    if (drawing) return drawingCursor(drawing.handle);
    const zoom = this.renderer?.viewport.zoom ?? 1;
    const x = ev.offsetX / zoom;
    const y = ev.offsetY / zoom;
    const handle = this.handleAt(x, y);
    if (handle) {
      if (handle.kind === 'move') return ev.ctrlKey || ev.metaKey ? 'copy' : 'move';
      if (handle.kind === 'page') return pageBreakCursor(handle.grip);
      return { 'col-edge': 'col-resize', 'row-edge': 'row-resize', fill: 'crosshair' }[handle.kind];
    }
    if (x < metrics.rowHeaderWidthPx || y < metrics.colHeaderHeightPx) {
      return 'default';
    }
    if (this.formatPainter) {
      return FORMAT_PAINTER_CURSOR;
    }
    return '';
  }

  /** The cell under the pointer, `null` over a drawing, the headers or docked `14px` scrollbars. */
  cellAt(ev: GridPointerEventLike): CellCoord | null {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const sb = this.getCurrentScrollbarLayout(metrics);
    if (ev.offsetX >= sb.gridVwCss || ev.offsetY >= sb.gridVhCss) return null;
    const { scrollX, scrollY, zoom = 1 } = this.renderer?.viewport ?? { scrollX: 0, scrollY: 0 };
    const [x, y] = [ev.offsetX / zoom, ev.offsetY / zoom];
    if (x < metrics.rowHeaderWidthPx || y < metrics.colHeaderHeightPx) return null;
    if (this.drawingUnder(ev)) return null;
    return this.hitTestGridCoord(sheetIdx, metrics, x, y, scrollX, scrollY);
  }

  /** All selected rows or columns when `index` is one of them: they are sized together. */
  private spansAround(axis: Axis, index: number): readonly AxisSpan[] {
    const { rowCount, colCount } = this.backend.getSheetMetrics(this.backend.getActiveSheetIndex());
    const spans = this.allSelectedRanges
      .filter((r) =>
        axis === 'col'
          ? r.startRow === 0 && r.endRow === rowCount - 1
          : r.startCol === 0 && r.endCol === colCount - 1,
      )
      .map((r): AxisSpan => (axis === 'col' ? [r.startCol, r.endCol] : [r.startRow, r.endRow]));
    return spans.some(([first, last]) => index >= first && index <= last) ? spans : [[index, index]];
  }

  /** The part of `spans` a drag has to preview live: the rest of a long selection is sized on release. */
  private spansNearView(axis: Axis, dragged: number, spans: readonly AxisSpan[]): readonly AxisSpan[] {
    const vp = this.renderer?.viewport;
    if (!vp) return spans;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const m = this.backend.getSheetMetrics(sheetIdx);
    const zoom = vp.zoom ?? 1;
    const isRow = axis === 'row';
    const frozen = isRow ? m.frozenRows : m.frozenCols;
    const first = isRow
      ? this.backend.rowAtContentY(sheetIdx, m.frozenHeightPx + vp.scrollY).row
      : this.backend.colAtContentX(sheetIdx, m.frozenWidthPx + vp.scrollX).col;
    const shown = Math.ceil((isRow ? vp.viewportHeight / MIN_ROW_PX : vp.viewportWidth / MIN_COL_PX) / zoom);
    const windows: readonly AxisSpan[] = [
      [0, frozen - 1],
      [Math.max(frozen, first), first + shown],
      [dragged, dragged],
    ];
    return spans.flatMap(([from, to]) =>
      windows
        .map(([start, end]): AxisSpan => [Math.max(from, start), Math.min(to, end)])
        .filter(([start, end]) => start <= end),
    );
  }

  private startMoveSelectionDrag(
    range: CellRange,
    offsetX: number,
    offsetY: number,
    hit: CellCoord,
  ): void {
    this.textarea.focus({ preventScroll: true });
    this.downPointerCss = { x: offsetX, y: offsetY };
    this.lastDragPointerCss = { x: offsetX, y: offsetY };
    this.hasDraggedMove = false;
    this.renderer?.setDragMovePreview(null);
    this.dragMode = {
      kind: 'move-selection',
      sourceRange: range,
      grabRowOffset: clamp(hit.row - range.startRow, 0, range.endRow - range.startRow),
      grabColOffset: clamp(hit.col - range.startCol, 0, range.endCol - range.startCol),
      initialActiveCell: this.activeCell
        ? { ...this.activeCell }
        : { row: range.startRow, col: range.startCol },
      downHit: hit,
      previewRange: null,
    };
  }

  /** The formula being typed and whether a cell pressed now becomes a reference in it. */
  private pickingState() {
    const fbState = this.callbacks.getFormulaBarState?.() ?? null;
    const source: 'mirror' | 'formula-bar' =
      fbState?.focused || (this.lastEditSource === 'formula-bar' && fbState !== null)
        ? 'formula-bar'
        : 'mirror';
    const draft = source === 'formula-bar' && fbState ? fbState.value : this.textarea.value;
    const selStart =
      source === 'formula-bar' && fbState ? fbState.selectionStart : this.textarea.selectionStart;
    const selEnd =
      source === 'formula-bar' && fbState ? fbState.selectionEnd : this.textarea.selectionEnd;
    const continuingSpan =
      this.pointModeSpan !== null &&
      selStart === this.pointModeSpan.end &&
      selEnd === this.pointModeSpan.end &&
      this.pointModeSpan.end <= draft.length;
    const picks = canInsertFormulaReferenceAt(draft, selStart) || continuingSpan;
    return { source, draft, selStart, selEnd, continuingSpan, picks };
  }

  private isPickingReference(): boolean {
    return this.editing && this.pickingState().picks;
  }

  handlePointerDown(ev: GridPointerEventLike): void {
    // Read now: the offsets of an event change once it has been handled.
    const { offsetX, offsetY, button, ctrlKey, metaKey, shiftKey, detail } = ev;

    // 0. Dedicated 14px Google Sheets Docked Scrollbar Hit-Test (blocks cell selection completely!)
    const sb = this.getCurrentScrollbarLayout();
    const sbHit = hitTestDockedScrollbar(sb, offsetX, offsetY);
    if (sbHit !== null) {
      ev.preventDefault?.();
      this.clearTrackRepeatTimers();
      if ((button ?? 0) !== 0) {
        return;
      }
      if (sbHit.zone === 'thumb') {
        const axis = sbHit.axis;
        const al = sbHit.axisLayout;
        const sheetIdx = this.backend.getActiveSheetIndex();
        const m = this.backend.getSheetMetrics(sheetIdx);
        const curScroll =
          axis === 'y'
            ? (this.renderer?.viewport.scrollY ?? 0)
            : (this.renderer?.viewport.scrollX ?? 0);
        const frozenSpan = axis === 'y' ? m.frozenHeightPx : m.frozenWidthPx;
        this.renderer?.lockScrollbarHorizon(axis, al.scrollableContentPx + frozenSpan);
        this.dragMode = {
          kind: 'scrollbar-thumb',
          axis,
          grabOffsetCss: sbHit.grabOffsetCss,
          trackStartCss: al.trackStart,
          trackLenCss: al.trackLen,
          thumbLenCss: al.thumbLen,
          maxScrollPx: al.maxScrollPx,
          initialScrollPx: curScroll,
          lastPosCss: axis === 'y' ? offsetY : offsetX,
        };
        this.renderer?.setHoveredScrollbar(axis);
        this.renderer?.setActiveScrollbar(axis);
        return;
      }
      if (sbHit.zone === 'track') {
        const axis = sbHit.axis;
        this.dragMode = {
          kind: 'scrollbar-track',
          axis,
          direction: sbHit.direction,
          pointerPosCss: sbHit.pointerPosCss,
        };
        this.renderer?.setHoveredScrollbar(axis);
        const keepRepeating = this.stepScrollbarTrackPage(axis, sbHit.direction, sbHit.pointerPosCss);
        if (keepRepeating) {
          this.startTrackRepeatTimers();
        }
        return;
      }
      return;
    }

    // RefEdit mode: clicking/dragging grid cells while an open dialog's range input is active
    // writes `$A$1:$B$5` directly into that input without altering the sheet's primary selection!
    if ((button ?? 0) === 0 && this.callbacks.onRefEditPointerRange) {
      const sheetIdxForRef = this.backend.getActiveSheetIndex();
      const mForRef = this.backend.getSheetMetrics(sheetIdxForRef);
      const vpForRef = this.renderer?.viewport ?? {
        scrollX: 0,
        scrollY: 0,
        viewportWidth: 800,
        viewportHeight: 500,
        dpr: 1,
        zoom: 1,
      };
      const rx = offsetX / (vpForRef.zoom ?? 1);
      const ry = offsetY / (vpForRef.zoom ?? 1);
      if (rx >= mForRef.rowHeaderWidthPx && ry >= mForRef.colHeaderHeightPx) {
        const rawHit = this.hitTestGridCoord(
          sheetIdxForRef,
          mForRef,
          rx,
          ry,
          vpForRef.scrollX,
          vpForRef.scrollY,
        );
        const masterHit = resolveMergedMasterCoord(this.backend, sheetIdxForRef, rawHit);
        const initRange: CellRange = {
          startRow: masterHit.row,
          startCol: masterHit.col,
          endRow: masterHit.row,
          endCol: masterHit.col,
        };
        if (this.callbacks.onRefEditPointerRange(initRange, 'start')) {
          ev.preventDefault?.();
          this.downPointerCss = { x: offsetX, y: offsetY };
          this.lastDragPointerCss = { x: offsetX, y: offsetY };
          this.hasDraggedMove = false;
          this.dragMode = { kind: 'ref-edit', anchor: masterHit, lastRange: initRange };
          return;
        }
      }
    }

    // Point Mode: clicking/dragging grid cells while editing a formula after an operator/delimiter
    // inserts or replaces a cell/range reference at the caret instead of committing the edit!
    if (this.editing && (button ?? 0) === 0) {
      const { source, draft, selStart, selEnd, continuingSpan, picks } = this.pickingState();
      const sheetIdx = this.backend.getActiveSheetIndex();
      const metrics = this.backend.getSheetMetrics(sheetIdx);
      const vp = this.renderer?.viewport ?? {
        scrollX: 0,
        scrollY: 0,
        viewportWidth: 800,
        viewportHeight: 500,
        dpr: 1,
        zoom: 1,
      };
      const x = offsetX / (vp.zoom ?? 1);
      const y = offsetY / (vp.zoom ?? 1);
      const inCellBody = x >= metrics.rowHeaderWidthPx && y >= metrics.colHeaderHeightPx;

      if (inCellBody && picks) {
        ev.preventDefault?.();
        this.lastPrimaryDownMs = 0;
        const rawHit = this.hitTestGridCoord(sheetIdx, metrics, x, y, vp.scrollX, vp.scrollY);
        const hit = resolveMergedMasterCoord(this.backend, sheetIdx, rawHit);
        const replaceStart = continuingSpan ? this.pointModeSpan!.start : selStart;
        const replaceEnd = continuingSpan ? this.pointModeSpan!.end : selEnd;
        const targetSheetName =
          sheetIdx !== this.editSheetIdx ? (this.backend.listSheets()[sheetIdx]?.name ?? null) : null;
        const inserted = insertOrReplaceFormulaReference(
          draft,
          replaceStart,
          replaceEnd,
          { startRow: hit.row, startCol: hit.col, endRow: hit.row, endCol: hit.col },
          this.backend.getLocale(),
          targetSheetName,
        );
        this.pointModeAnchor = hit;
        this.pointModeCursor = hit;
        this.applyPointModeInsert(inserted.text, inserted.tokenStart, inserted.tokenEnd, sheetIdx, source);
        this.downPointerCss = { x: offsetX, y: offsetY };
        this.lastDragPointerCss = { x: offsetX, y: offsetY };
        this.hasDraggedMove = false;
        this.dragMode = {
          kind: 'point-mode',
          anchor: hit,
          replaceStart: inserted.tokenStart,
          replaceEnd: inserted.tokenEnd,
          sheetIdx,
          source,
        };
        return;
      }
    }

    const pressAgain = (): void => {
      this.handlePointerDown({ offsetX, offsetY, button, ctrlKey, metaKey, shiftKey, detail });
      this.handlePointerUp();
    };
    if (!this.leaveEdit(pressAgain)) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const vp = this.renderer?.viewport ?? {
      scrollX: 0,
      scrollY: 0,
      viewportWidth: 800,
      viewportHeight: 500,
      dpr: 1,
      zoom: 1,
    };
    const x = ev.offsetX / (vp.zoom ?? 1);
    const y = ev.offsetY / (vp.zoom ?? 1);
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenX = headerW + metrics.frozenWidthPx;
    const frozenY = headerH + metrics.frozenHeightPx;
    const ctrl = Boolean(ev.ctrlKey || ev.metaKey);

    const drawing = this.drawingUnder({ offsetX, offsetY });
    if (drawing && (button === 2 || (button ?? 0) === 0)) {
      ev.preventDefault?.();
      const now = Date.now();
      const isClickOnChart = Boolean(drawing.item.chart) && button !== 2;
      const isDouble =
        isClickOnChart &&
        this.currentDrawing?.id === drawing.item.id &&
        ((ev.detail ?? 0) >= 2 ||
          (now - this.lastPrimaryDownMs <= 340 &&
            Math.abs(x - this.lastPrimaryDownX) <= 6 &&
            Math.abs(y - this.lastPrimaryDownY) <= 6));
      this.lastPrimaryDownMs = isClickOnChart && !isDouble ? now : 0;
      this.lastPrimaryDownX = x;
      this.lastPrimaryDownY = y;
      this.textarea.focus({ preventScroll: true });
      this.selectDrawing(drawing.item.id);
      if (isDouble) {
        this.callbacks.onRequestChartEdit?.(drawing.item.id);
        return;
      }
      if (button === 2) {
        this.callbacks.onRequestDrawingMenu?.({ clientX: offsetX, clientY: offsetY }, drawing.item);
        return;
      }
      this.downPointerCss = { x: offsetX, y: offsetY };
      this.lastDragPointerCss = { x: offsetX, y: offsetY };
      this.hasDraggedMove = false;
      this.dragMode = {
        kind: 'drawing',
        ...drawing,
        grabbed: this.sheetPointAt(metrics, x, y, vp.scrollX, vp.scrollY),
        placement: null,
      };
      return;
    }

    // Right-click opens Context Menu while keeping multi-cell selection if clicked inside it
    if (ev.button === 2) {
      ev.preventDefault?.();
      const hit = this.hitTestGridCoord(sheetIdx, metrics, x, y, vp.scrollX, vp.scrollY);
      if (y < headerH && x >= headerW) {
        if (this.selectionScope !== 'whole-cols' || !this.currentPrimaryRange || hit.col < this.currentPrimaryRange.startCol || hit.col > this.currentPrimaryRange.endCol) {
          this.selectWholeCols(hit.col, hit.col, false);
        }
        this.callbacks.onRequestContextMenu?.({
          target: 'col-header',
          clientX: ev.offsetX,
          clientY: ev.offsetY,
          row: 0,
          col: hit.col,
        });
        return;
      }
      if (x < headerW && y >= headerH) {
        if (this.selectionScope !== 'whole-rows' || !this.currentPrimaryRange || hit.row < this.currentPrimaryRange.startRow || hit.row > this.currentPrimaryRange.endRow) {
          this.selectWholeRows(hit.row, hit.row, false);
        }
        this.callbacks.onRequestContextMenu?.({
          target: 'row-header',
          clientX: ev.offsetX,
          clientY: ev.offsetY,
          row: hit.row,
          col: 0,
        });
        return;
      }
      const pr = this.currentPrimaryRange;
      if (
        !pr ||
        hit.row < pr.startRow ||
        hit.row > pr.endRow ||
        hit.col < pr.startCol ||
        hit.col > pr.endCol
      ) {
        this.selectCell(hit.row, hit.col, false);
      }
      this.callbacks.onRequestContextMenu?.({
        target: 'cell',
        clientX: ev.offsetX,
        clientY: ev.offsetY,
        row: hit.row,
        col: hit.col,
      });
      return;
    }

    // Primary button click on Canvas MUST call preventDefault() so the browser's default
    // mousedown focus-reset does not blur the inline `<textarea>` mirror back to `document.body`!
    if ((button ?? 0) !== 0) {
      return;
    }
    ev.preventDefault?.();

    const nowMs = Date.now();
    const isSyntheticDouble =
      (ev.detail ?? 0) >= 2 ||
      (nowMs - this.lastPrimaryDownMs <= 340 &&
        Math.abs(x - this.lastPrimaryDownX) <= 6 &&
        Math.abs(y - this.lastPrimaryDownY) <= 6);
    this.lastPrimaryDownMs = isSyntheticDouble ? 0 : nowMs;
    this.lastPrimaryDownX = x;
    this.lastPrimaryDownY = y;

    // 1. Lead Corner (Select All)
    if (x < headerW && y < headerH) {
      this.selectAll();
      this.textarea.focus({ preventScroll: true });
      return;
    }

    const handle = this.handleAt(x, y);

    // 2. Column Header (Resize ±4px, Double-Click AutoFit, or Whole-Column Selection)
    if (y < headerH && x >= headerW) {
      const scrollOffX = x < frozenX ? 0 : vp.scrollX;
      const contentX = x - headerW + scrollOffX;
      const colHit = this.backend.colAtContentX(sheetIdx, contentX);

      if (handle?.kind === 'col-edge') {
        const resizeCol = handle.col;
        const spans = this.spansAround('col', resizeCol);
        if (isSyntheticDouble) {
          this.edit((b) =>
            b.autoFit ? b.autoFit(sheetIdx, 'col', spans) : b.autoFitColumn(sheetIdx, resizeCol),
          );
          this.textarea.focus({ preventScroll: true });
          return;
        }
        const initialSizes: { readonly index: number; readonly size: number }[] = [];
        const previewSpans = this.spansNearView('col', resizeCol, spans);
        for (const [first, last] of previewSpans) {
          for (let c = first; c <= last; c++) {
            initialSizes.push({ index: c, size: this.backend.getColWidthPx(sheetIdx, c) });
          }
        }
        this.dragMode = {
          kind: 'resize-col',
          col: resizeCol,
          startX: x,
          startW: this.backend.getColWidthPx(sheetIdx, resizeCol),
          previewSpans,
          initialSizes,
        };
        this.textarea.focus({ preventScroll: true });
        return;
      }

      if (ev.shiftKey && this.selectionAnchor) {
        this.selectWholeCols(this.selectionAnchor.col, colHit.col, false);
      } else {
        this.selectWholeCols(colHit.col, colHit.col, ctrl, true);
      }
      this.downPointerCss = { x: offsetX, y: offsetY };
      this.lastDragPointerCss = { x: offsetX, y: offsetY };
      this.hasDraggedMove = false;
      this.dragMode = { kind: 'cols', anchorCol: colHit.col };
      this.textarea.focus({ preventScroll: true });
      return;
    }

    // 3. Row Header (Resize ±4px, Double-Click AutoFit, or Whole-Row Selection)
    if (x < headerW && y >= headerH) {
      const scrollOffY = y < frozenY ? 0 : vp.scrollY;
      const contentY = y - headerH + scrollOffY;
      const rowHit = this.backend.rowAtContentY(sheetIdx, contentY);

      if (handle?.kind === 'row-edge') {
        const spans = this.spansAround('row', handle.row);
        if (isSyntheticDouble) {
          this.edit((b) => b.autoFit?.(sheetIdx, 'row', spans));
          this.textarea.focus({ preventScroll: true });
          return;
        }
        const initialSizes: { readonly index: number; readonly size: number }[] = [];
        const previewSpans = this.spansNearView('row', handle.row, spans);
        for (const [first, last] of previewSpans) {
          for (let r = first; r <= last; r++) {
            initialSizes.push({ index: r, size: this.backend.getRowHeightPx(sheetIdx, r) });
          }
        }
        this.dragMode = {
          kind: 'resize-row',
          row: handle.row,
          startY: y,
          startH: this.backend.getRowHeightPx(sheetIdx, handle.row),
          previewSpans,
          initialSizes,
        };
        this.textarea.focus({ preventScroll: true });
        return;
      }

      if (ev.shiftKey && this.selectionAnchor) {
        this.selectWholeRows(this.selectionAnchor.row, rowHit.row, false);
      } else {
        this.selectWholeRows(rowHit.row, rowHit.row, ctrl, true);
      }
      this.downPointerCss = { x: offsetX, y: offsetY };
      this.lastDragPointerCss = { x: offsetX, y: offsetY };
      this.hasDraggedMove = false;
      this.dragMode = { kind: 'rows', anchorRow: rowHit.row };
      this.textarea.focus({ preventScroll: true });
      return;
    }

    // 4. Fill Handle (8x8px corner of primary selection); a double-click fills down beside the data
    if (handle?.kind === 'fill' && !ev.shiftKey) {
      this.textarea.focus({ preventScroll: true });
      if (isSyntheticDouble) {
        const endRow = this.backend.fillDownEnd?.(sheetIdx, handle.range) ?? handle.range.endRow;
        if (endRow <= handle.range.endRow) return;
        const target = { ...handle.range, endRow };
        this.selectRange(target, this.activeCell ?? undefined);
        this.fill(handle.range, target, 'auto');
        return;
      }
      this.downPointerCss = { x: offsetX, y: offsetY };
      this.lastDragPointerCss = { x: offsetX, y: offsetY };
      this.hasDraggedMove = false;
      this.dragMode = { kind: 'fill-handle', sourceRange: handle.range };
      return;
    }

    if (handle?.kind === 'page') {
      const before = this.renderer?.pageBreaks;
      if (!before) return;
      this.textarea.focus({ preventScroll: true });
      this.downPointerCss = { x: offsetX, y: offsetY };
      this.lastDragPointerCss = { x: offsetX, y: offsetY };
      this.hasDraggedMove = false;
      this.dragMode = { kind: 'page', grip: handle.grip, before, drop: null };
      return;
    }

    // 5. Cell Body (Filter Button, Checkbox, Double-Click Edit, or Selection)
    const hit = this.hitTestGridCoord(sheetIdx, metrics, x, y, vp.scrollX, vp.scrollY);
    const cellOffX = hit.col < metrics.frozenCols ? 0 : vp.scrollX;
    const cellOffY = hit.row < metrics.frozenRows ? 0 : vp.scrollY;
    const cellX = headerW + this.backend.getColOffsetPx(sheetIdx, hit.col) - cellOffX;
    const cellY = headerH + this.backend.getRowOffsetPx(sheetIdx, hit.row) - cellOffY;
    const cellW = this.backend.getColWidthPx(sheetIdx, hit.col);
    const cellH = this.backend.getRowHeightPx(sheetIdx, hit.row);

    // Filter button inside AutoFilter header row
    const filterRange = this.backend.getAutoFilterRange(sheetIdx);
    if (
      filterRange &&
      hit.row === filterRange.startRow &&
      hit.col >= filterRange.startCol &&
      hit.col <= filterRange.endCol &&
      x >= cellX + cellW - 24
    ) {
      const zoom = vp.zoom ?? 1;
      this.callbacks.onRequestFilterPopup?.(hit.col, {
        x: cellX * zoom,
        y: (cellY + cellH) * zoom,
        w: cellW * zoom,
        h: cellH * zoom,
      });
      return;
    }

    // 4b. Selection Border Drag (`±3.5px` on 4 edges of primaryRange -> Move, or `Ctrl+Drag` -> Copy)
    if (handle?.kind === 'move' && !isSyntheticDouble && !ev.shiftKey) {
      this.startMoveSelectionDrag(handle.range, offsetX, offsetY, hit);
      return;
    }

    // Interactive checkbox toggle: defer to pointerup (<4px travel) so click-dragging across
    // checkbox columns (e.g. E2:E6) starts a range selection instead of toggling immediately!
    this.pendingCheckboxClick = null;
    const snap = this.backend.getCellSnapshot(sheetIdx, hit.row, hit.col);
    if (
      snap.style.checkbox &&
      !this.readOnly &&
      !ev.shiftKey &&
      !ctrl &&
      !isSyntheticDouble &&
      Math.abs(x - (cellX + cellW / 2)) <= 10 &&
      Math.abs(y - (cellY + cellH / 2)) <= 10
    ) {
      this.pendingCheckboxClick = {
        sheetIdx,
        row: hit.row,
        col: hit.col,
        startX: x,
        startY: y,
        nextVal: !(snap.rawValue === true || snap.displayText.toUpperCase() === 'TRUE'),
        cancelled: false,
      };
    }

    if (isSyntheticDouble && !this.readOnly) {
      this.selectCell(hit.row, hit.col, false);
      this.startEdit({ byTyping: false });
      return;
    }

    if (ev.shiftKey && (this.activeCell || this.selectionAnchor)) {
      const origin = resolveMergedMasterCoord(
        this.backend,
        sheetIdx,
        this.activeCell ?? this.selectionAnchor!,
      );
      this.selectionScope = 'cells';
      this.rawSelectionLead = hit;
      this.applyClosedCellSelection(sheetIdx, origin, hit);
      this.syncSelectionToBackend();
      this.updateAriaAnnouncement();
    } else {
      this.selectCell(hit.row, hit.col, ctrl);
    }

    this.downPointerCss = { x: offsetX, y: offsetY };
    this.lastDragPointerCss = { x: offsetX, y: offsetY };
    this.hasDraggedMove = false;
    this.dragMode = { kind: 'cells' };
    this.textarea.focus({ preventScroll: true });
  }

  private ensureThumbHorizonExpandLoop(): void {
    if (this.thumbExpandRafId !== null || !this.renderer) return;
    const tick = (): void => {
      this.thumbExpandRafId = null;
      if (!this.renderer || !this.dragMode || this.dragMode.kind !== 'scrollbar-thumb') return;
      if (this.backend.hasExplicitFixedScrollFloor?.()) return;
      const d = this.dragMode;
      const travel = Math.max(1, d.trackLenCss - d.thumbLenCss);
      const rawRatio = (d.lastPosCss - d.grabOffsetCss - d.trackStartCss) / travel;
      if (rawRatio < 0.985) return;

      const sheetIdx = this.backend.getActiveSheetIndex();
      let metrics = this.backend.getSheetMetrics(sheetIdx);
      const sbCur = this.getCurrentScrollbarLayout(metrics);
      const alCur = d.axis === 'y' ? sbCur.vertical : sbCur.horizontal;
      const overshootCss = Math.max(0, d.lastPosCss - d.grabOffsetCss - (d.trackStartCss + travel));
      const stepLogical = Math.min(alCur.visibleContentPx * 1.4, 24 + overshootCss * 2.2);

      if (d.axis === 'y') {
        const nextTotalH = metrics.frozenHeightPx + d.maxScrollPx + alCur.visibleContentPx + stepLogical;
        if (nextTotalH > metrics.totalContentHeightPx - 4 * Math.max(20, metrics.defaultRowHeightPx)) {
          const addRows = Math.max(60, Math.ceil(stepLogical / Math.max(1, metrics.defaultRowHeightPx)) + 40);
          this.backend.ensureGridSize?.(sheetIdx, Math.min(EXCEL_MAX_ROWS, metrics.rowCount + addRows), metrics.colCount);
          metrics = this.backend.getSheetMetrics(sheetIdx);
        }
        this.renderer.lockScrollbarHorizon('y', nextTotalH);
      } else {
        const nextTotalW = metrics.frozenWidthPx + d.maxScrollPx + alCur.visibleContentPx + stepLogical;
        if (nextTotalW > metrics.totalContentWidthPx - 2 * Math.max(48, metrics.defaultColWidthPx)) {
          const addCols = Math.max(8, Math.ceil(stepLogical / Math.max(1, metrics.defaultColWidthPx)) + 6);
          this.backend.ensureGridSize?.(sheetIdx, metrics.rowCount, Math.min(EXCEL_MAX_COLS, metrics.colCount + addCols));
          metrics = this.backend.getSheetMetrics(sheetIdx);
        }
        this.renderer.lockScrollbarHorizon('x', nextTotalW);
      }

      const sbNew = this.getCurrentScrollbarLayout(metrics);
      const alNew = d.axis === 'y' ? sbNew.vertical : sbNew.horizontal;
      if (alNew.maxScrollPx > d.maxScrollPx + 0.1) {
        this.renderer.setViewport(
          d.axis === 'y' ? { scrollY: alNew.maxScrollPx } : { scrollX: alNew.maxScrollPx },
        );
        const sbPinned = this.getCurrentScrollbarLayout(metrics);
        const alPinned = d.axis === 'y' ? sbPinned.vertical : sbPinned.horizontal;
        d.maxScrollPx = alPinned.maxScrollPx;
        d.trackStartCss = alPinned.trackStart;
        d.trackLenCss = alPinned.trackLen;
        d.thumbLenCss = alPinned.thumbLen;
        d.grabOffsetCss = clamp(d.lastPosCss - alPinned.thumbStart, 0, alPinned.thumbLen);
        this.repositionTextareaMirror();
        this.thumbExpandRafId = this.reqFrame(tick);
      }
    };
    this.thumbExpandRafId = this.reqFrame(tick);
  }

  private applyDragTargetAtLogical(
    sheetIdx: number,
    metrics: ReturnType<SheetBackend['getSheetMetrics']>,
    logicalX: number,
    logicalY: number,
    scrollX: number,
    scrollY: number,
  ): void {
    if (!this.dragMode) return;
    if (this.dragMode.kind === 'drawing') {
      if (!this.hasDraggedMove) return;
      const { item, handle, grabbed } = this.dragMode;
      const at = this.sheetPointAt(metrics, logicalX, logicalY, scrollX, scrollY);
      const keepRatio = item.kind === 'picture' || item.frame !== undefined;
      const from = drawingFrame(item);
      this.dragMode.placement = dragDrawingRect(from, handle, at.x - grabbed.x, at.y - grabbed.y, keepRatio);
      this.selectDrawing(item.id, this.dragMode.placement);
      return;
    }
    if (this.dragMode.kind === 'page') {
      if (!this.hasDraggedMove) return;
      this.dragPageBreak(this.dragMode, sheetIdx, this.sheetPointAt(metrics, logicalX, logicalY, scrollX, scrollY));
      return;
    }
    const hit = this.hitTestGridCoord(sheetIdx, metrics, logicalX, logicalY, scrollX, scrollY);

    if (this.dragMode.kind === 'point-mode') {
      const fbState = this.callbacks.getFormulaBarState?.() ?? null;
      const draft =
        this.dragMode.source === 'formula-bar' && fbState ? fbState.value : this.textarea.value;
      const targetSheetName =
        this.dragMode.sheetIdx !== this.editSheetIdx
          ? (this.backend.listSheets()[this.dragMode.sheetIdx]?.name ?? null)
          : null;
      const anchorMaster = resolveMergedMasterCoord(this.backend, sheetIdx, this.dragMode.anchor);
      const hitMaster = resolveMergedMasterCoord(this.backend, sheetIdx, hit);
      const refRange =
        anchorMaster.row === hitMaster.row && anchorMaster.col === hitMaster.col
          ? { startRow: hitMaster.row, startCol: hitMaster.col, endRow: hitMaster.row, endCol: hitMaster.col }
          : expandRangeToMergedClosure(this.backend, sheetIdx, {
              startRow: anchorMaster.row,
              startCol: anchorMaster.col,
              endRow: hit.row,
              endCol: hit.col,
            });
      const inserted = insertOrReplaceFormulaReference(
        draft,
        this.dragMode.replaceStart,
        this.dragMode.replaceEnd,
        refRange,
        this.backend.getLocale(),
        targetSheetName,
      );
      this.dragMode.replaceEnd = inserted.tokenEnd;
      this.pointModeCursor = hitMaster;
      this.applyPointModeInsert(
        inserted.text,
        inserted.tokenStart,
        inserted.tokenEnd,
        this.dragMode.sheetIdx,
        this.dragMode.source,
      );
      return;
    }

    if (this.dragMode.kind === 'rows') {
      this.selectionEnd = { row: hit.row, col: metrics.colCount - 1 };
      this.syncSelectionToBackend();
    } else if (this.dragMode.kind === 'cols') {
      this.selectionEnd = { row: metrics.rowCount - 1, col: hit.col };
      this.syncSelectionToBackend();
    } else if (this.dragMode.kind === 'cells') {
      if (
        this.pendingCheckboxClick &&
        !this.pendingCheckboxClick.cancelled &&
        (hit.row !== this.pendingCheckboxClick.row || hit.col !== this.pendingCheckboxClick.col)
      ) {
        this.pendingCheckboxClick.cancelled = true;
      }
      const origin = resolveMergedMasterCoord(
        this.backend,
        sheetIdx,
        this.activeCell ?? this.selectionAnchor ?? hit,
      );
      this.rawSelectionLead = hit;
      this.applyClosedCellSelection(sheetIdx, origin, hit);
      this.syncSelectionToBackend();
    } else if (this.dragMode.kind === 'fill-handle') {
      const src = this.dragMode.sourceRange;
      const down = Math.max(hit.row - src.endRow, src.startRow - hit.row, 0);
      const across = Math.max(hit.col - src.endCol, src.startCol - hit.col, 0);
      const vertical = down * metrics.defaultRowHeightPx >= across * metrics.defaultColWidthPx;
      const { row, col } = vertical ? { row: hit.row, col: src.startCol } : { row: src.startRow, col: hit.col };
      this.selectionAnchor = { row: Math.min(src.startRow, row), col: Math.min(src.startCol, col) };
      this.selectionEnd = { row: Math.max(src.endRow, row), col: Math.max(src.endCol, col) };
      this.syncSelectionToBackend();
    } else if (this.dragMode.kind === 'ref-edit') {
      const anchorMaster = resolveMergedMasterCoord(this.backend, sheetIdx, this.dragMode.anchor);
      const hitMaster = resolveMergedMasterCoord(this.backend, sheetIdx, hit);
      const refRange =
        anchorMaster.row === hitMaster.row && anchorMaster.col === hitMaster.col
          ? {
              startRow: hitMaster.row,
              startCol: hitMaster.col,
              endRow: hitMaster.row,
              endCol: hitMaster.col,
            }
          : expandRangeToMergedClosure(this.backend, sheetIdx, {
              startRow: anchorMaster.row,
              startCol: anchorMaster.col,
              endRow: hit.row,
              endCol: hit.col,
            });
      this.dragMode.lastRange = refRange;
      this.callbacks.onRefEditPointerRange?.(refRange, 'move');
      return;
    } else if (this.dragMode.kind === 'move-selection') {
      if (!this.hasDraggedMove) return;
      const src = this.dragMode.sourceRange;
      const rowSpan = src.endRow - src.startRow;
      const colSpan = src.endCol - src.startCol;
      const destRow = clamp(
        hit.row - this.dragMode.grabRowOffset,
        0,
        Math.max(0, metrics.rowCount - 1 - rowSpan),
      );
      const destCol = clamp(
        hit.col - this.dragMode.grabColOffset,
        0,
        Math.max(0, metrics.colCount - 1 - colSpan),
      );
      const preview: CellRange = {
        startRow: destRow,
        startCol: destCol,
        endRow: destRow + rowSpan,
        endCol: destCol + colSpan,
      };
      this.dragMode.previewRange = preview;
      this.renderer?.setDragMovePreview({ sheetIndex: sheetIdx, range: preview });
    }
  }

  private ensureDragEdgeAutoScrollLoop(): void {
    if (this.autoScrollRafId !== null || !this.renderer || !this.hasDraggedMove) return;
    const kind = this.dragMode?.kind;
    if (
      kind !== 'cells' &&
      kind !== 'rows' &&
      kind !== 'cols' &&
      kind !== 'point-mode' &&
      kind !== 'ref-edit' &&
      kind !== 'fill-handle' &&
      kind !== 'drawing' &&
      kind !== 'page' &&
      kind !== 'move-selection'
    ) {
      return;
    }

    const tick = (): void => {
      this.autoScrollRafId = null;
      if (!this.renderer || !this.lastDragPointerCss || !this.dragMode) return;
      const curKind = this.dragMode.kind;
      if (
        curKind !== 'cells' &&
        curKind !== 'rows' &&
        curKind !== 'cols' &&
        curKind !== 'point-mode' &&
        curKind !== 'ref-edit' &&
        curKind !== 'fill-handle' &&
        curKind !== 'drawing' &&
        curKind !== 'page' &&
        curKind !== 'move-selection'
      ) {
        return;
      }
      const sheetIdx = this.backend.getActiveSheetIndex();
      let metrics = this.backend.getSheetMetrics(sheetIdx);
      let sb = this.getCurrentScrollbarLayout(metrics);
      const vp = this.renderer.viewport;
      const step = computeDragEdgeAutoScrollStep({
        pointerXCss: this.lastDragPointerCss.x,
        pointerYCss: this.lastDragPointerCss.y,
        dragKind: edgeScrollKind(this.dragMode),
        metrics,
        sb,
        scrollX: vp.scrollX,
        scrollY: vp.scrollY,
      });

      if (Math.abs(step.deltaScrollX) < 0.05 && Math.abs(step.deltaScrollY) < 0.05) {
        return;
      }

      let targetScrollX = Math.max(0, vp.scrollX + step.deltaScrollX);
      let targetScrollY = Math.max(0, vp.scrollY + step.deltaScrollY);
      const needGrowX =
        step.deltaScrollX > 0 &&
        targetScrollX + sb.horizontal.visibleContentPx > metrics.totalContentWidthPx - 2 * Math.max(48, metrics.defaultColWidthPx) &&
        metrics.colCount < EXCEL_MAX_COLS;
      const needGrowY =
        step.deltaScrollY > 0 &&
        targetScrollY + sb.vertical.visibleContentPx > metrics.totalContentHeightPx - 4 * Math.max(20, metrics.defaultRowHeightPx) &&
        metrics.rowCount < EXCEL_MAX_ROWS;
      if ((needGrowX || needGrowY) && this.backend.ensureGridSize) {
        const extraRows = needGrowY ? 60 : 0;
        const extraCols = needGrowX ? 10 : 0;
        if (
          this.backend.ensureGridSize(
            sheetIdx,
            Math.min(EXCEL_MAX_ROWS, metrics.rowCount + extraRows),
            Math.min(EXCEL_MAX_COLS, metrics.colCount + extraCols),
          )
        ) {
          metrics = this.backend.getSheetMetrics(sheetIdx);
          sb = this.getCurrentScrollbarLayout(metrics);
        }
      }

      const hardMaxX = Math.max(0, metrics.totalContentWidthPx - metrics.frozenWidthPx - sb.horizontal.visibleContentPx);
      const hardMaxY = Math.max(0, metrics.totalContentHeightPx - metrics.frozenHeightPx - sb.vertical.visibleContentPx);
      targetScrollX = Math.min(hardMaxX, targetScrollX);
      targetScrollY = Math.min(hardMaxY, targetScrollY);

      if (Math.abs(targetScrollX - vp.scrollX) < 0.05 && Math.abs(targetScrollY - vp.scrollY) < 0.05) {
        return;
      }

      this.renderer.setViewport({ scrollX: targetScrollX, scrollY: targetScrollY });
      this.repositionTextareaMirror();
      this.applyDragTargetAtLogical(
        sheetIdx,
        metrics,
        step.hitLogicalX,
        step.hitLogicalY,
        targetScrollX,
        targetScrollY,
      );
      this.autoScrollRafId = this.reqFrame(tick);
    };

    this.autoScrollRafId = this.reqFrame(tick);
  }

  handlePointerMove(ev: GridPointerEventLike): void {
    if (this.dragMode && typeof ev.buttons === 'number' && (ev.buttons & 1) === 0) {
      this.handlePointerUp(ev);
      return;
    }

    if (this.dragMode?.kind === 'scrollbar-thumb') {
      const d = this.dragMode;
      const posCss = d.axis === 'y' ? ev.offsetY : ev.offsetX;
      d.lastPosCss = posCss;
      const nextScroll = computeThumbDragScrollPx(
        posCss,
        d.grabOffsetCss,
        d.trackStartCss,
        d.trackLenCss,
        d.thumbLenCss,
        d.maxScrollPx,
      );
      this.renderer?.setViewport(
        d.axis === 'y' ? { scrollY: nextScroll } : { scrollX: nextScroll },
      );
      this.repositionTextareaMirror();
      const travel = Math.max(1, d.trackLenCss - d.thumbLenCss);
      const rawRatio = (posCss - d.grabOffsetCss - d.trackStartCss) / travel;
      if (rawRatio >= 0.99 && !this.backend.hasExplicitFixedScrollFloor?.()) {
        this.ensureThumbHorizonExpandLoop();
      } else if (rawRatio < 0.98 && this.thumbExpandRafId !== null) {
        this.canFrame(this.thumbExpandRafId);
        this.thumbExpandRafId = null;
      }
      return;
    }

    if (this.dragMode?.kind === 'scrollbar-track') {
      this.dragMode.pointerPosCss =
        this.dragMode.axis === 'y' ? ev.offsetY : ev.offsetX;
      return;
    }

    if (!this.dragMode) {
      const sb = this.getCurrentScrollbarLayout();
      const sbHit = hitTestDockedScrollbar(sb, ev.offsetX, ev.offsetY);
      const hoverAxis =
        sbHit && (sbHit.zone === 'thumb' || sbHit.zone === 'track') ? sbHit.axis : null;
      this.renderer?.setHoveredScrollbar(hoverAxis);
      return;
    }

    this.lastDragPointerCss = { x: ev.offsetX, y: ev.offsetY };
    const dragThresholdCss = this.dragMode.kind === 'move-selection' ? 6 : 3;
    if (
      !this.hasDraggedMove &&
      this.downPointerCss &&
      Math.hypot(ev.offsetX - this.downPointerCss.x, ev.offsetY - this.downPointerCss.y) >=
        dragThresholdCss
    ) {
      this.hasDraggedMove = true;
    }

    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const vp = this.renderer?.viewport ?? {
      scrollX: 0,
      scrollY: 0,
      viewportWidth: 800,
      viewportHeight: 500,
      dpr: 1,
      zoom: 1,
    };
    const x = ev.offsetX / (vp.zoom ?? 1);
    const y = ev.offsetY / (vp.zoom ?? 1);
    if (Math.abs(x - this.lastPrimaryDownX) > 6 || Math.abs(y - this.lastPrimaryDownY) > 6) {
      this.lastPrimaryDownMs = 0;
    }
    if (
      this.pendingCheckboxClick &&
      !this.pendingCheckboxClick.cancelled &&
      Math.hypot(x - this.pendingCheckboxClick.startX, y - this.pendingCheckboxClick.startY) >= 4
    ) {
      this.pendingCheckboxClick.cancelled = true;
    }

    if (this.dragMode.kind === 'resize-col') {
      const nextW = Math.max(MIN_COL_PX, this.dragMode.startW + (x - this.dragMode.startX));
      this.resizedTo = nextW;
      for (const [first, last] of this.dragMode.previewSpans) {
        for (let c = first; c <= last; c++) {
          this.backend.previewColWidth(sheetIdx, c, nextW);
        }
      }
      this.repositionTextareaMirror();
      this.renderer?.invalidate();
      return;
    }
    if (this.dragMode.kind === 'resize-row') {
      const nextH = Math.max(MIN_ROW_PX, this.dragMode.startH + (y - this.dragMode.startY));
      this.resizedTo = nextH;
      for (const [first, last] of this.dragMode.previewSpans) {
        for (let r = first; r <= last; r++) {
          this.backend.previewRowHeight(sheetIdx, r, nextH);
        }
      }
      this.repositionTextareaMirror();
      this.renderer?.invalidate();
      return;
    }

    const sb = this.getCurrentScrollbarLayout(metrics);
    const step = computeDragEdgeAutoScrollStep({
      pointerXCss: ev.offsetX,
      pointerYCss: ev.offsetY,
      dragKind: edgeScrollKind(this.dragMode),
      metrics,
      sb,
      scrollX: vp.scrollX,
      scrollY: vp.scrollY,
    });
    this.applyDragTargetAtLogical(
      sheetIdx,
      metrics,
      step.hitLogicalX,
      step.hitLogicalY,
      vp.scrollX,
      vp.scrollY,
    );
    if (Math.abs(step.deltaScrollX) >= 0.05 || Math.abs(step.deltaScrollY) >= 0.05) {
      this.ensureDragEdgeAutoScrollLoop();
    } else if (this.autoScrollRafId !== null) {
      this.canFrame(this.autoScrollRafId);
      this.autoScrollRafId = null;
    }
  }

  handlePointerUp(
    ev?: {
      readonly ctrlKey?: boolean;
      readonly metaKey?: boolean;
      readonly offsetX?: number;
      readonly offsetY?: number;
    },
  ): void {
    const movedDuringDrag = this.hasDraggedMove;
    this.clearTrackRepeatTimers();
    this.stopDragAnimationLoops();
    this.lastDragPointerCss = null;
    this.downPointerCss = null;
    this.hasDraggedMove = false;
    this.renderer?.unlockScrollbarHorizon();
    this.renderer?.setActiveScrollbar(null);
    const pendingCb = this.pendingCheckboxClick;
    this.pendingCheckboxClick = null;
    if (!this.dragMode) return;
    const drag = this.dragMode;
    const size = this.resizedTo;
    this.dragMode = null;
    this.resizedTo = null;
    if (drag.kind === 'scrollbar-thumb' || drag.kind === 'scrollbar-track') {
      if (typeof ev?.offsetX === 'number' && typeof ev?.offsetY === 'number') {
        const sb = this.getCurrentScrollbarLayout();
        const sbHit = hitTestDockedScrollbar(sb, ev.offsetX, ev.offsetY);
        const hoverAxis =
          sbHit && (sbHit.zone === 'thumb' || sbHit.zone === 'track') ? sbHit.axis : null;
        this.renderer?.setHoveredScrollbar(hoverAxis);
      } else {
        this.renderer?.setHoveredScrollbar(null);
      }
      return;
    }
    const sheetIdx = this.backend.getActiveSheetIndex();
    if (drag.kind === 'point-mode') {
      return;
    }
    if (drag.kind === 'ref-edit') {
      this.callbacks.onRefEditPointerRange?.(drag.lastRange, 'end');
      return;
    }
    if (
      drag.kind === 'cells' &&
      pendingCb &&
      !pendingCb.cancelled &&
      !this.formatPainter &&
      this.activeCell?.row === pendingCb.row &&
      this.activeCell?.col === pendingCb.col &&
      this.selectionEnd?.row === pendingCb.row &&
      this.selectionEnd?.col === pendingCb.col
    ) {
      this.writeValidatedCell(
        pendingCb.sheetIdx,
        { row: pendingCb.row, col: pendingCb.col },
        pendingCb.nextVal ? 'TRUE' : 'FALSE',
      );
      this.textarea.focus({ preventScroll: true });
      return;
    }
    if (drag.kind === 'resize-col' && size !== null) {
      const spans = this.spansAround('col', drag.col);
      this.edit((b) =>
        b.setAxisSize ? b.setAxisSize(sheetIdx, 'col', spans, size) : b.setColWidth(sheetIdx, drag.col, size),
      );
    } else if (drag.kind === 'resize-row' && size !== null) {
      const spans = this.spansAround('row', drag.row);
      this.edit((b) =>
        b.setAxisSize ? b.setAxisSize(sheetIdx, 'row', spans, size) : b.setRowHeight(sheetIdx, drag.row, size),
      );
    } else if (drag.kind === 'fill-handle') {
      const src = drag.sourceRange;
      const dest = this.currentPrimaryRange;
      const grown = dest && (['startRow', 'startCol', 'endRow', 'endCol'] as const).some((k) => dest[k] !== src[k]);
      if (grown) this.fill(src, dest, ev?.ctrlKey ? 'inverted' : 'auto');
    } else if (drag.kind === 'drawing') {
      if (drag.placement) this.placeDrawing(drag.item, drag.placement);
    } else if (drag.kind === 'page') {
      this.renderer?.setPageBreakOverlay(drag.before);
      if (drag.drop) this.callbacks.onPageBreakDrop?.(drag.drop);
    } else if (drag.kind === 'move-selection') {
      this.renderer?.setDragMovePreview(null);
      const src = drag.sourceRange;
      if (!movedDuringDrag) {
        this.selectCell(drag.downHit.row, drag.downHit.col, false);
        this.textarea.focus({ preventScroll: true });
        return;
      }
      const dest = drag.previewRange;
      if (!dest || (dest.startRow === src.startRow && dest.startCol === src.startCol)) {
        return;
      }
      const isCopy = Boolean(ev?.ctrlKey || ev?.metaKey);
      if (
        this.callbacks.onConfirmMoveOverwrite &&
        this.destinationHasNonEmptyCellsOutsideSource(sheetIdx, src, dest)
      ) {
        this.callbacks.onConfirmMoveOverwrite({ sheetIdx, src, dest, isCopy }, () => {
          this.moveOrCopyRangeByDrag(sheetIdx, src, dest, isCopy);
        });
        return;
      }
      this.moveOrCopyRangeByDrag(sheetIdx, src, dest, isCopy);
    } else if (this.formatPainter) {
      this.paintFormat(this.formatPainter);
    }
  }

  private destinationHasNonEmptyCellsOutsideSource(
    sheetIdx: number,
    src: CellRange,
    dest: CellRange,
  ): boolean {
    const used = this.backend.getUsedVisualBounds?.(sheetIdx);
    if (used === null) return false;
    const last = used
      ? { row: used.endRow, col: used.endCol }
      : this.backend.getLastUsedCell(sheetIdx);
    const rStart = Math.max(dest.startRow, used?.startRow ?? 0);
    const cStart = Math.max(dest.startCol, used?.startCol ?? 0);
    const rEnd = Math.min(dest.endRow, last.row);
    const cEnd = Math.min(dest.endCol, last.col);
    for (let r = rStart; r <= rEnd; r++) {
      for (let c = cStart; c <= cEnd; c++) {
        if (cellInRange(r, c, src)) continue;
        const snap = this.backend.getCellSnapshot(sheetIdx, r, c);
        if (snap.valueKind !== 'empty' || snap.formula) {
          return true;
        }
      }
    }
    return false;
  }

  private hasActiveFilteredHiddenRowsInSpan(sheetIdx: number, startRow: number, endRow: number): boolean {
    const af = this.backend.getAutoFilterRange(sheetIdx);
    const hasActiveFv = Boolean(this.backend.listFilterViews?.(sheetIdx).some((v) => v.active));
    if (!af && !hasActiveFv) return false;
    const lo = af ? Math.max(startRow, af.startRow + 1) : startRow;
    const hi = af ? Math.min(endRow, af.endRow) : endRow;
    for (let r = lo; r <= hi; r++) {
      if (this.backend.isRowHidden(sheetIdx, r)) return true;
    }
    return false;
  }

  private moveOrCopyRangeByDrag(
    sheetIdx: number,
    src: CellRange,
    dest: CellRange,
    isCopy: boolean,
  ): void {
    this.copyRange = null;
    this.isCutMode = false;
    const destTopLeft = {
      startRow: dest.startRow,
      startCol: dest.startCol,
      endRow: dest.startRow,
      endCol: dest.startCol,
    };
    let didSucceed = false;
    const pasted = this.edit((b) => {
      if (
        !isCopy &&
        (this.hasActiveFilteredHiddenRowsInSpan(sheetIdx, src.startRow, src.endRow) ||
          this.hasActiveFilteredHiddenRowsInSpan(sheetIdx, dest.startRow, dest.endRow))
      ) {
        const lc = b.getLocale().toLowerCase();
        throw new Error(
          lc.startsWith('vi')
            ? 'Không thể di chuyển vùng cắt ngang các dòng đang bị ẩn bởi bộ lọc.'
            : lc.startsWith('zh')
              ? '无法移动跨越筛选隐藏行的区域。'
              : 'Cannot move a selection across rows hidden by an active filter.',
        );
      }
      if (b.copyRange && b.paste) {
        b.copyRange(sheetIdx, src, !isCopy);
        const res = b.paste(sheetIdx, destTopLeft, null, { ...PASTE_ALL, sameWorkbook: true });
        didSucceed = true;
        return res;
      }
      const sheetLocale = b.getLocale();
      const block = b.getClipboardBlock(sheetIdx, src);
      const serialized = serializeClipboardData(block, {
        sheetLocale,
        machineLocale: sheetLocale,
      });
      const parsed = parseClipboardData(serialized, {
        sourceLocale: sheetLocale,
        targetLocale: sheetLocale,
      });
      let applied: CellRange | null = null;
      const now = Date.now();
      b.batch(() => {
        if (!isCopy) b.clearRangeContents(sheetIdx, src, now);
        const { sourceOrigin: _origin, ...moved } = parsed;
        applied = b.applyParsedClipboard(
          sheetIdx,
          dest.startRow,
          dest.startCol,
          isCopy ? parsed : moved,
          now,
        );
      });
      didSucceed = true;
      return applied;
    });
    if (!didSucceed) return;
    const finalRange = pasted ?? dest;
    this.selectRange(finalRange, { row: finalRange.startRow, col: finalRange.startCol }, false);
  }

  private stepHistory(redo: boolean): void {
    const done = this.callbacks.onRequestHistoryStep
      ? this.callbacks.onRequestHistoryStep(redo)
      : this.edit((b) => (redo ? b.redo(Date.now()) : b.undo(Date.now())));
    if (done) this.updateAriaAnnouncement();
  }

  private fill(source: CellRange, target: CellRange, mode: FillMode): void {
    const sheet = this.backend.getActiveSheetIndex();
    const done = this.edit((b) => {
      b.fillRange(sheet, source, target, Date.now(), mode);
      return true;
    });
    if (done) this.callbacks.onFilled?.({ sheet, source, target });
  }

  /** Gives the formatting of the selection to the cells selected next; with `keep` until it is stopped. */
  startFormatPainter(keep: boolean): void {
    const range = this.currentPrimaryRange;
    if (!range || this.readOnly) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    this.formatPainter = { sheetId: this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx, range, keep };
    this.callbacks.onFormatPainterChange?.(true, keep);
    this.syncSelectionToBackend();
  }

  stopFormatPainter(): void {
    if (!this.formatPainter) return;
    this.formatPainter = null;
    this.callbacks.onFormatPainterChange?.(false, false);
    this.syncSelectionToBackend();
  }

  private paintFormat({ sheetId, range, keep }: NonNullable<typeof this.formatPainter>): void {
    const from = this.backend.listSheets().findIndex((s) => s.id === sheetId);
    const target = this.currentPrimaryRange;
    if (from >= 0 && target) {
      const sheet = this.backend.getActiveSheetIndex();
      this.edit((b) => b.paintFormat?.(from, range, sheet, target));
    }
    if (!keep || from < 0) this.stopFormatPainter();
  }

  /** Runs an edit unless read-only. A refused edit is reported and changes nothing. */
  private edit<T>(run: (backend: SheetBackend) => T): T | undefined {
    if (this.readOnly) return undefined;
    let result: T | undefined;
    try {
      result = run(this.backend);
    } catch (err) {
      if (!this.callbacks.onEditError) throw err;
      this.callbacks.onEditError(err);
    }
    this.callbacks.onDataMutated?.();
    this.renderer?.invalidate();
    return result;
  }

  private applyPointModeInsert(
    nextText: string,
    tokenStart: number,
    tokenEnd: number,
    sheetIdx: number,
    source: 'mirror' | 'formula-bar',
  ): void {
    this.textarea.value = nextText;
    this.textarea.selectionStart = tokenEnd;
    this.textarea.selectionEnd = tokenEnd;
    this.textarea.setSelectionRange?.(tokenEnd, tokenEnd);
    this.editDirty = true;
    this.pointModeSpan = { start: tokenStart, end: tokenEnd, sheetIdx, source };
    this.repositionTextareaMirror();
    this.callbacks.onPointModeDraftUpdate?.(nextText, tokenEnd, source);
    this.callbacks.onEditDraftChange?.(nextText, true, tokenEnd);
    if (source === 'mirror') {
      this.textarea.focus({ preventScroll: true });
    }
  }

  /* --------------------------------------------------------------------------
   * Clipboard Integration (`Ctrl+C`, `Ctrl+X`, `Ctrl+V`) & Remote Collab Safety
   * -------------------------------------------------------------------------- */

  /** `write` sends the copy to `onClipboardWrite`; clipboard events carry it themselves. */
  copySelection(
    isCut = false,
    machineLocale?: SupportedLocaleId,
    write = true,
  ): ClipboardSerializedPayload | null {
    const range = this.currentPrimaryRange;
    if (!range) return null;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const block = this.backend.getClipboardBlock(sheetIdx, range);
    const sheetLocale = this.backend.getLocale();
    const wbId = this.backend.getWorkbookInstanceId?.();
    const payload = serializeClipboardData(
      wbId ? { ...block, workbookId: wbId } : block,
      {
        sheetLocale,
        machineLocale: machineLocale ?? sheetLocale,
      },
    );

    this.backend.copyRange?.(sheetIdx, range, isCut);
    this.copyRange = range;
    this.copySheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    this.copyWorkbookId = wbId;
    this.isCutMode = isCut;
    this.internalClipboard = payload;
    this.syncSelectionToBackend();
    if (write) this.callbacks.onClipboardWrite?.(payload);
    return payload;
  }

  /** Answers the paste event of Ctrl+V or Ctrl+Shift+V. */
  pasteFromKeys(input: { readonly html?: string; readonly plainText?: string }): void {
    const what = this.pastesValues ? 'values' : 'all';
    this.pastesValues = false;
    this.pasteClipboardData(input, undefined, { ...PASTE_ALL, what });
  }

  pasteClipboardData(
    input: { readonly html?: string; readonly plainText?: string },
    sourceLocale?: SupportedLocaleId,
    options: PasteOptions = PASTE_ALL,
  ): CellRange | null {
    if (this.readOnly) return null;
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();
    const sheetIdx = this.backend.getActiveSheetIndex();
    const targetLocale = this.backend.getLocale();
    const currentWbId = this.backend.getWorkbookInstanceId?.();
    // Browsers rewrite the HTML on its way through the clipboard, so use the original if it is ours
    // AND came from the same loaded workbook instance (reloading a different workbook invalidates `isOwn`).
    const own = this.internalClipboard;
    const sameOwnWorkbook =
      this.copyWorkbookId === undefined ||
      currentWbId === undefined ||
      this.copyWorkbookId === currentWbId;
    const isOwn = own !== null && sameOwnWorkbook && lines(own.plainText) === lines(input.plainText ?? '');
    const fastPlainOnly =
      !isOwn &&
      options.what === 'values' &&
      Boolean(input.plainText && input.plainText.length > 0);
    const parsedRaw = parseClipboardData(
      isOwn ? own : fastPlainOnly ? { plainText: input.plainText } : input,
      {
        sourceLocale: sourceLocale ?? targetLocale,
        targetLocale,
      },
    );
    if (parsedRaw.rowCount === 0 || parsedRaw.colCount === 0) return null;

    const isSameWorkbook =
      isOwn ||
      (currentWbId !== undefined &&
        parsedRaw.sourceWorkbookId !== undefined &&
        parsedRaw.sourceWorkbookId === currentWbId);

    // Cross-workbook paste: downgrade foreign `[n]` external formulas to cached values so they
    // never silently rebind to the destination workbook's `[n]` link table.
    let parsed = parsedRaw;
    let downgradedExternalCount = 0;
    if (!isSameWorkbook) {
      const stripped = stripCrossWorkbookExternalFormulas(parsedRaw);
      parsed = stripped.grid;
      downgradedExternalCount = stripped.downgradedCount;
    }

    const cut = this.isCutMode && isOwn ? this.copyRange : null;
    const cutSheetIdx = this.backend.listSheets().findIndex((s) => s.id === this.copySheetId);
    const place = (b: SheetBackend): CellRange | null => {
      if (b.paste) {
        const target = this.pasteTarget(ac);
        const pasteOpts = isSameWorkbook ? { ...options, sameWorkbook: true } : options;
        const spread = parsed.rowCount === 1 && !cut && target.endRow > target.startRow;
        const runs = spread ? withoutFilteredRows(b, sheetIdx, [target]) : [target];
        if (runs.length > 1) {
          b.batch(() => runs.forEach((run) => b.paste!(sheetIdx, run, isOwn ? null : parsed, pasteOpts)));
          return target;
        }
        return (isOwn && b.paste(sheetIdx, target, null, pasteOpts)) || b.paste(sheetIdx, target, parsed, pasteOpts);
      }
      let range: CellRange | null = null;
      b.batch(() => {
        if (cut && cutSheetIdx >= 0) b.clearRangeContents(cutSheetIdx, cut, Date.now());
        // Moved formulas keep pointing at the same cells.
        const { sourceOrigin: _origin, ...moved } = parsed;
        range = b.applyParsedClipboard(sheetIdx, ac.row, ac.col, cut ? moved : parsed, Date.now());
      });
      return range;
    };
    // As in Excel, a pasted value with a line break shows all its lines.
    const broken = isOwn
      ? []
      : parsed.cells.flatMap((row, r) => row.flatMap((cell, c) => (cell.inputText.includes('\n') ? [[r, c] as const] : [])));
    const pastedRange = this.edit((b) => {
      if (broken.length === 0) return place(b);
      let range: CellRange | null = null;
      b.batch(() => {
        range = place(b);
        if (!range) return;
        const { startRow, startCol } = range;
        for (const [r, c] of broken) {
          const at = { row: startRow + r, col: startCol + c };
          b.setRangeStyle(sheetIdx, { startRow: at.row, startCol: at.col, endRow: at.row, endCol: at.col }, { wrap: true }, Date.now());
        }
      });
      return range;
    });
    if (!pastedRange) return null;
    const backendNotice = this.backend.takeLastPasteNotice?.();
    const totalNoticeCount =
      downgradedExternalCount +
      (backendNotice?.code === 'EXTERNAL_FORMULA_PASTED_AS_VALUES' ? backendNotice.count : 0);
    if (totalNoticeCount > 0) {
      this.callbacks.onPasteNotice?.({
        code: 'EXTERNAL_FORMULA_PASTED_AS_VALUES',
        count: totalNoticeCount,
      });
    }
    if (this.isCutMode) {
      this.copyRange = null;
      this.isCutMode = false;
    }
    this.selectRange(pastedRange, ac, false);
    return pastedRange;
  }

  /** The selection; a merged cell counts as one. */
  private pasteTarget({ row, col }: CellCoord): CellRange {
    const cell = { startRow: row, startCol: col, endRow: row, endCol: col };
    const selected = this.currentPrimaryRange ?? cell;
    const merge = this.backend.getMergedRegionAt(this.backend.getActiveSheetIndex(), row, col);
    return merge?.endRow === selected.endRow && merge.endCol === selected.endCol && merge.startRow === selected.startRow
      ? cell
      : selected;
  }

  /**
   * Invoked when a remote collaboration delta arrives:
   * - Preserves the user's current selection and scroll offset.
   * - NEVER overwrites or cancels an in-progress `<textarea>` edit or IME composition!
   */
  notifyRemoteDeltaApplied(): void {
    this.syncSelectionToBackend();
    if (!this.editing) {
      this.updateAriaAnnouncement();
    }
    this.renderer?.invalidate();
  }

  /* --------------------------------------------------------------------------
   * Internal Helpers (Scrolling, ARIA Live Region, Formatting Toggles)
   * -------------------------------------------------------------------------- */

  private toggleSelectionStyleFlag(flag: 'bold' | 'italic' | 'underline' | 'strike'): void {
    const ac = this.activeCell;
    if (!ac) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);
    const nextVal = !Boolean(snap.style[flag]);
    const ranges = this.editableRanges;
    this.edit((b) =>
      b.batch(() =>
        ranges.forEach((r) => b.setRangeStyle(sheetIdx, r, { [flag]: nextVal }, Date.now())),
      ),
    );
  }

  private getTopLeftVisibleCell(): CellCoord {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const vp = this.renderer?.viewport ?? {
      scrollX: 0,
      scrollY: 0,
      viewportWidth: 800,
      viewportHeight: 500,
      dpr: 1,
    };
    const row =
      metrics.frozenRows > 0
        ? 0
        : this.backend.rowAtContentY(sheetIdx, vp.scrollY).row;
    const col =
      metrics.frozenCols > 0
        ? 0
        : this.backend.colAtContentX(sheetIdx, vp.scrollX).col;
    return { row, col };
  }

  private hitTestGridCoord(
    sheetIdx: number,
    metrics: ReturnType<SheetBackend['getSheetMetrics']>,
    x: number,
    y: number,
    scrollX: number,
    scrollY: number,
  ): CellCoord {
    const headerW = metrics.rowHeaderWidthPx;
    const headerH = metrics.colHeaderHeightPx;
    const frozenX = headerW + metrics.frozenWidthPx;
    const frozenY = headerH + metrics.frozenHeightPx;

    const offX = x < frozenX ? 0 : scrollX;
    const offY = y < frozenY ? 0 : scrollY;
    const contentX = Math.max(0, x - headerW + offX);
    const contentY = Math.max(0, y - headerH + offY);

    return {
      row: this.backend.rowAtContentY(sheetIdx, contentY).row,
      col: this.backend.colAtContentX(sheetIdx, contentX).col,
    };
  }

  private ensureCellVisible(row: number, col: number): void {
    if (!this.renderer) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const vp = this.renderer.viewport;
    const zoom = vp.zoom ?? 1;
    const vw = Math.max(1, vp.viewportWidth - SCROLLBAR_GUTTER_PX) / zoom;
    const vh = Math.max(1, vp.viewportHeight - SCROLLBAR_GUTTER_PX) / zoom;

    let nextScrollX = vp.scrollX;
    let nextScrollY = vp.scrollY;

    if (col >= metrics.frozenCols) {
      const colLeft = this.backend.getColOffsetPx(sheetIdx, col) - metrics.frozenWidthPx;
      const colRight = colLeft + this.backend.getColWidthPx(sheetIdx, col);
      const visibleW = Math.max(40, vw - metrics.rowHeaderWidthPx - metrics.frozenWidthPx);
      if (colLeft < nextScrollX) {
        nextScrollX = colLeft;
      } else if (colRight > nextScrollX + visibleW) {
        nextScrollX = colRight - visibleW;
      }
    }

    if (row >= metrics.frozenRows) {
      const rowTop = this.backend.getRowOffsetPx(sheetIdx, row) - metrics.frozenHeightPx;
      const rowBottom = rowTop + this.backend.getRowHeightPx(sheetIdx, row);
      const visibleH = Math.max(30, vh - metrics.colHeaderHeightPx - metrics.frozenHeightPx);
      if (rowTop < nextScrollY) {
        nextScrollY = rowTop;
      } else if (rowBottom > nextScrollY + visibleH) {
        nextScrollY = rowBottom - visibleH;
      }
    }

    if (nextScrollX !== vp.scrollX || nextScrollY !== vp.scrollY) {
      this.renderer.setViewport({ scrollX: nextScrollX, scrollY: nextScrollY });
    }
  }

  private syncSelectionToBackend(): void {
    this.selectDrawing(null);
    const primary = this.currentPrimaryRange;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const sheetId = this.backend.listSheets()[sheetIdx]?.id ?? sheetIdx;
    const marked =
      this.formatPainter ?? (this.copyRange && { sheetId: this.copySheetId, range: this.copyRange });
    this.backend.setSelectionState({
      activeCell: this.activeCell,
      primaryRange: primary,
      extraRanges: this.extraRanges,
      copyRange: marked?.sheetId === sheetId ? marked.range : null,
      isCut: this.isCutMode && !this.formatPainter,
    });
    this.renderer?.invalidateOverlay();

    const locale = this.backend.getLocale();
    const lowLocale = locale.toLowerCase();
    let addressLabel = lowLocale.startsWith('vi') ? 'Trống' : lowLocale.startsWith('zh') ? '空' : 'Empty';
    if (primary) {
      addressLabel =
        this.activeCell &&
        primary.startRow === primary.endRow &&
        primary.startCol === primary.endCol
          ? formatCellAddress(this.activeCell.row, this.activeCell.col, false, false, locale)
          : formatRangeAddress(primary, locale);
    }

    this.callbacks.onSelectionChange?.({
      activeCell: this.activeCell,
      primaryRange: primary,
      extraRanges: this.extraRanges,
      scope: this.selectionScope,
      addressLabel,
    });
  }

  private updateAriaAnnouncement(): void {
    const lowLocale = this.backend.getLocale().toLowerCase();
    const isVi = lowLocale.startsWith('vi');
    const isZh = lowLocale.startsWith('zh');
    if (!this.activeCell) {
      if (this.ariaLive) {
        this.ariaLive.textContent = isVi
          ? 'Chưa chọn ô'
          : isZh
            ? '未选择单元格'
            : 'No cell selected';
      }
      return;
    }

    const sheetIdx = this.backend.getActiveSheetIndex();
    const { row, col } = this.activeCell;
    const snap = this.backend.getCellSnapshot(sheetIdx, row, col);
    const addr = formatCellAddress(row, col);

    this.ariaCellNode?.setAttribute?.('aria-rowindex', String(row + 1));
    this.ariaCellNode?.setAttribute?.('aria-colindex', String(col + 1));

    if (!this.ariaLive) return;

    const valPart =
      snap.displayText.length > 0
        ? snap.displayText
        : isVi
          ? 'trống'
          : isZh
            ? '空白'
            : 'blank';
    const formulaSuffix = snap.formula
      ? isVi
        ? ', chứa công thức'
        : isZh
          ? '，含公式'
          : ', has formula'
      : '';
    this.ariaLive.textContent = isVi
      ? `Ô ${addr}, ${valPart}${formulaSuffix}`
      : isZh
        ? `单元格 ${addr}，${valPart}${formulaSuffix}`
        : `Cell ${addr}, ${valPart}${formulaSuffix}`;
  }

  dispose(): void {
    this.clearTrackRepeatTimers();
    this.stopDragAnimationLoops();
    this.renderer?.unlockScrollbarHorizon();
    this.renderer?.setActiveScrollbar(null);
    this.renderer?.setHoveredScrollbar(null);
    if (this.textarea.removeEventListener) {
      for (const h of this.boundHandlers) {
        this.textarea.removeEventListener(h.type, h.fn);
      }
    }
    this.boundHandlers.length = 0;
  }
}

function clamp(v: number, lo: number, hi: number): number {
  return Math.min(hi, Math.max(lo, v));
}
