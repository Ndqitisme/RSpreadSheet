/**
 * @rspreadsheet/core — Excel-Grade Input Controller, Vietnamese/CJK IME `<textarea>` Mirror & ARIA Live Region
 *
 * Implements:
 * - Inline `<textarea>` mirror anchored at exact active cell coordinates (NEVER `-9999px`) so
 *   Windows Unikey/EVKey (Telex/VNI) and macOS/Windows CJK IME candidate windows stay pinned to the cell.
 * - Complete `compositionstart` / `compositionupdate` / `compositionend` + `beforeinput` + `input`
 *   state machine guaranteeing 0 dropped Vietnamese diacritics (`ệ`, `ộ`, `ữ`, `ẳ`) and 0 character duplication.
 * - ReoGrid `ArrowOrigin` (NOTICE.md 2026-10-30): plain Arrow after whole-row or whole-column selection
 *   steps 1 cell from the focused cell (`activeCell`) instead of jumping to `endCol = 16383` / `endRow = 1048575`,
 *   while `Shift+Arrow` continues extending from the moving selection end.
 * - `F4` reference lock cycling (`A1` -> `$A$1` -> `A$1` -> `$A1` -> `A1`) for cells & ranges.
 * - Multi-range selection (`Ctrl+Click`), `Ctrl+Arrow` data-edge jump, `Tab`/`Enter`/`Esc`, `F2`,
 *   `Ctrl+Z/Y`, `Ctrl+C/V/X`, `Ctrl+B/I/U`, `Ctrl+F`, `Ctrl+P`, `Delete`/`Backspace`, and ARIA live announcements.
 * - Remote collab edit protection: remote deltas never clobber selection or an active IME/text edit.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';
import {
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  formatCellAddress,
  formatRangeAddress,
  lettersToColIndex,
  normalizeRange,
  parseClipboardData,
  serializeClipboardData,
  stripCrossWorkbookExternalFormulas,
  type ClipboardSerializedPayload,
  type SupportedLocaleId,
} from './clipboard.js';
import { PASTE_ALL, type Axis, type AxisSpan, type FillMode, type PasteNotice, type PasteOptions, type SheetBackend } from './backend.js';
import type { CanvasViewportRenderer } from './canvas-renderer.js';
import {
  canInsertFormulaReferenceAt,
  insertOrReplaceFormulaReference,
} from './formula-refs.js';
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

export interface GridPointerEventLike {
  /** X coordinate relative to canvas top-left in CSS px. */
  readonly offsetX: number;
  /** Y coordinate relative to canvas top-left in CSS px. */
  readonly offsetY: number;
  readonly button?: number;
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
  'Ctrl+Alt+V': 'paste-special',
  'Shift+F2': 'edit-note',
  'Ctrl+K': 'edit-link',
  'Ctrl+F3': 'names',
};

/** View-only command shortcuts that stay available in `readOnly` mode. */
const READONLY_SAFE_COMMANDS = new Set<string>(['toggle-show-formulas']);

/** Part of the grid that is dragged by itself. */
type Handle =
  | { readonly kind: 'col-edge'; readonly col: number }
  | { readonly kind: 'row-edge'; readonly row: number }
  | { readonly kind: 'fill'; readonly range: CellRange };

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
  onRequestCommand?(featureId: string): void;
  onFilled?(fill: FillAction): void;
  onFormatPainterChange?(active: boolean): void;
  onSheetSwitched?(sheetIndex: number): void;
  onDataMutated?(): void;
  /** The workbook refused an edit. Without this callback the error is thrown. */
  onEditError?(err: unknown): void;
  /**
   * An entry breaks the validation rule of its cell. The editor stays open until one of `answers`
   * is called. Without this callback the entry is accepted.
   */
  onInvalidInput?(
    alert: ValidationAlert,
    answers: { readonly accept: () => void; readonly cancel: () => void },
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
  private pendingCheckboxClick: {
    readonly sheetIdx: number;
    readonly row: number;
    readonly col: number;
    readonly startX: number;
    readonly startY: number;
    readonly nextVal: boolean;
    cancelled: boolean;
  } | null = null;

  // Pointer drag tracking
  private dragMode:
    | null
    | { readonly kind: 'cells' }
    | { readonly kind: 'rows'; readonly anchorRow: number }
    | { readonly kind: 'cols'; readonly anchorCol: number }
    | { readonly kind: 'resize-col'; readonly col: number; readonly startX: number; readonly startW: number }
    | { readonly kind: 'resize-row'; readonly row: number; readonly startY: number; readonly startH: number }
    | { readonly kind: 'fill-handle'; readonly sourceRange: CellRange }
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
        startPosCss: number;
        readonly startedAtEnd: boolean;
      }
    | {
        readonly kind: 'scrollbar-track';
        readonly axis: ScrollbarAxis;
        readonly direction: -1 | 1;
        pointerPosCss: number;
      } = null;

  private trackRepeatDelayTimer: ReturnType<typeof setTimeout> | null = null;
  private trackRepeatIntervalTimer: ReturnType<typeof setInterval> | null = null;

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

  setRenderer(renderer: CanvasViewportRenderer | null): void {
    this.renderer = renderer;
    this.repositionTextareaMirror();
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
    this.dragMode = null;
    this.pendingCheckboxClick = null;
    this.tabRun = null;
    this.stopFormatPainter();

    const sheetCount = Math.max(1, this.backend.listSheets().length);
    const sheetIdx = clamp(this.backend.getActiveSheetIndex(), 0, sheetCount - 1);
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const maxR = Math.max(0, metrics.rowCount - 1);
    const maxC = Math.max(0, metrics.colCount - 1);
    const clampCoord = (c: CellCoord | null): CellCoord | null =>
      c ? { row: clamp(c.row, 0, maxR), col: clamp(c.col, 0, maxC) } : null;

    if (!snapshot) {
      this.editing = false;
      this.editCoord = null;
      this.editDirty = false;
      this.editOpenedByTyping = false;
      this.editNeedsWrap = false;
      this.textarea.value = '';
      const merge0 = this.backend.getMergedRegionAt(sheetIdx, 0, 0);
      this.activeCell = merge0
        ? { row: merge0.startRow, col: merge0.startCol }
        : { row: 0, col: 0 };
      this.selectionAnchor = { ...this.activeCell };
      this.selectionEnd = merge0
        ? { row: merge0.endRow, col: merge0.endCol }
        : { row: 0, col: 0 };
      this.selectionScope = 'cells';
      this.extraRanges = [];
      this.callbacks.onEditDraftChange?.('', false);
      this.syncSelectionToBackend();
      this.repositionTextareaMirror();
      this.updateAriaAnnouncement();
      return;
    }

    this.activeCell = clampCoord(snapshot.activeCell);
    this.selectionAnchor = clampCoord(snapshot.selectionAnchor);
    this.selectionEnd = clampCoord(snapshot.selectionEnd);
    this.selectionScope = snapshot.selectionScope;
    this.extraRanges = snapshot.extraRanges.map((r) => ({
      startRow: clamp(r.startRow, 0, maxR),
      startCol: clamp(r.startCol, 0, maxC),
      endRow: clamp(r.endRow, 0, maxR),
      endCol: clamp(r.endCol, 0, maxC),
    }));

    if (snapshot.editing && !this.readOnly) {
      const ed = snapshot.editing;
      this.editing = true;
      this.editCoord = {
        row: clamp(ed.coord.row, 0, maxR),
        col: clamp(ed.coord.col, 0, maxC),
      };
      this.editSheetIdx = clamp(ed.sheetIdx, 0, sheetCount - 1);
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

  /** Refreshes locale-sensitive ARIA announcements and empty selection labels after a dynamic locale change. */
  refreshLocale(): void {
    this.syncSelectionToBackend();
    this.updateAriaAnnouncement();
  }

  /* --------------------------------------------------------------------------
   * Selection Management (`ClearSelection`, Whole Row/Col, Multi-Range, NameBox)
   * -------------------------------------------------------------------------- */

  /** Clears selection completely (ReoGrid `NOTICE.md` 2026-10-20: next arrow selects top-left visible cell). */
  clearSelection(): void {
    if (this.editing) {
      this.cancelEdit();
    }
    this.activeCell = null;
    this.selectionAnchor = null;
    this.selectionEnd = null;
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
    this.ensureCellVisible(r, c);
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  selectRange(range: CellRange, focusCell?: CellCoord, appendMultiRange = false): void {
    if (!this.leaveEdit(() => this.selectRange(range, focusCell, appendMultiRange))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const norm = normalizeRange(range);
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
    this.activeCell = focusCell
      ? { row: clamp(focusCell.row, r1, r2), col: clamp(focusCell.col, c1, c2) }
      : { row: r1, col: c1 };
    this.selectionScope = 'cells';
    this.ensureCellVisible(this.activeCell.row, this.activeCell.col);
    this.syncSelectionToBackend();
    this.repositionTextareaMirror();
    this.updateAriaAnnouncement();
  }

  /**
   * Selects entire row(s) (`startRow..endRow`, columns `0..colCount-1`), preserving
   * `activeCell` (`ArrowOrigin`) at `(startRow, focusedCol)` per ReoGrid `NOTICE.md` (2026-10-30).
   */
  selectWholeRows(startRow: number, endRow = startRow, appendMultiRange = false): void {
    if (!this.leaveEdit(() => this.selectWholeRows(startRow, endRow, appendMultiRange))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const r1 = clamp(startRow, 0, metrics.rowCount - 1);
    const r2 = clamp(endRow, 0, metrics.rowCount - 1);

    if (appendMultiRange && this.currentPrimaryRange) {
      this.extraRanges.push(this.currentPrimaryRange);
    } else if (!appendMultiRange) {
      this.extraRanges = [];
    }

    const originCol = this.activeCell ? this.activeCell.col : this.getTopLeftVisibleCell().col;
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
   * `activeCell` (`ArrowOrigin`) at `(focusedRow, startCol)` per ReoGrid `NOTICE.md` (2026-10-30).
   */
  selectWholeCols(startCol: number, endCol = startCol, appendMultiRange = false): void {
    if (!this.leaveEdit(() => this.selectWholeCols(startCol, endCol, appendMultiRange))) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const c1 = clamp(startCol, 0, metrics.colCount - 1);
    const c2 = clamp(endCol, 0, metrics.colCount - 1);

    if (appendMultiRange && this.currentPrimaryRange) {
      this.extraRanges.push(this.currentPrimaryRange);
    } else if (!appendMultiRange) {
      this.extraRanges = [];
    }

    const originRow = this.activeCell ? this.activeCell.row : this.getTopLeftVisibleCell().row;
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

    const sheetIdx = this.backend.getActiveSheetIndex();
    const coord = { ...this.activeCell };
    const snap = this.backend.getCellSnapshot(sheetIdx, coord.row, coord.col);
    const shouldFocusMirror = options.focusMirror !== false;

    this.editing = true;
    this.editCoord = coord;
    this.editSheetIdx = sheetIdx;
    this.lastEditSource = shouldFocusMirror ? 'mirror' : 'formula-bar';
    this.editOpenedByTyping = Boolean(options.byTyping);
    this.editOpeningText = snap.editText;
    this.editDirty = Boolean(options.byTyping);
    this.editNeedsWrap = false;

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

  /** Whether Point Mode can insert or replace a cell/range reference at the current edit caret. */
  canPointModeAcceptReference(): boolean {
    if (!this.editing) return false;
    const fbState = this.callbacks.getFormulaBarState?.() ?? null;
    const source: 'mirror' | 'formula-bar' = fbState?.focused ? 'formula-bar' : 'mirror';
    const draft = source === 'formula-bar' ? fbState!.value : this.textarea.value;
    const selStart = source === 'formula-bar' ? fbState!.selectionStart : this.textarea.selectionStart;
    const selEnd = source === 'formula-bar' ? fbState!.selectionEnd : this.textarea.selectionEnd;
    const continuingSpan =
      this.pointModeSpan !== null &&
      selStart === this.pointModeSpan.end &&
      selEnd === this.pointModeSpan.end &&
      this.pointModeSpan.end <= draft.length;
    return canInsertFormulaReferenceAt(draft, selStart) || continuingSpan;
  }

  /** Replaces inline mirror text & caret position (used by inline formula autocomplete). */
  applyInlineEditText(nextText: string, caretPos: number): void {
    if (this.readOnly) return;
    this.pointModeSpan = null;
    this.lastEditSource = 'mirror';
    if (!this.editing) {
      this.startEdit({ initialText: nextText, byTyping: false, focusMirror: true });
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
  setDraftFromFormulaBar(nextText: string, caretPos?: number): void {
    if (this.readOnly) return;
    this.pointModeSpan = null;
    this.lastEditSource = 'formula-bar';
    const clamped = clamp(caretPos ?? nextText.length, 0, nextText.length);
    if (!this.editing) {
      this.startEdit({ initialText: nextText, byTyping: false, focusMirror: false });
      this.textarea.selectionStart = clamped;
      this.textarea.selectionEnd = clamped;
      this.editDirty = true;
    } else {
      this.textarea.value = nextText;
      this.textarea.selectionStart = clamped;
      this.textarea.selectionEnd = clamped;
      this.editDirty = true;
      this.repositionTextareaMirror();
      this.callbacks.onEditDraftChange?.(this.textarea.value, true, clamped);
    }
  }

  /**
   * Commits the current `<textarea>` value into the worksheet.
   * Respects ReoGrid `NOTICE.md` (B64 review 2026-10-18): opening an edit with `F2`/double-click
   * and committing with the opening text untouched writes nothing!
   *
   * An entry that breaks a validation rule keeps the editor open while the user is asked; `then`
   * runs once they accept it.
   */
  commitEdit(then?: () => void): boolean {
    if (!this.editing || !this.editCoord) return false;
    const { onInvalidInput } = this.callbacks;
    if (onInvalidInput && this.hasDraft) {
      const { row, col } = this.editCoord;
      const alert = this.backend.validateInput?.(this.editSheetIdx, row, col, this.textarea.value);
      if (alert) {
        onInvalidInput(alert, {
          accept: () => {
            this.closeEdit();
            then?.();
          },
          cancel: () => this.cancelEdit(),
        });
        return false;
      }
    }
    return this.closeEdit();
  }

  /** Commits an open edit. `false` while the user is asked about it; `then` runs if they accept. */
  leaveEdit(then: () => void): boolean {
    this.commitEdit(then);
    return !this.editing;
  }

  /** Whether the open edit has something to write. */
  private get hasDraft(): boolean {
    return this.editOpenedByTyping || this.editDirty || this.textarea.value !== this.editOpeningText;
  }

  private closeEdit(): boolean {
    if (!this.editing || !this.editCoord) return false;
    if (this.composing) {
      this.composing = false;
    }

    const finalValue = this.textarea.value;
    const coord = this.editCoord;
    const sheetIdx = this.editSheetIdx;
    const shouldWrite = this.hasDraft;
    const needsWrap = this.editNeedsWrap;

    this.editing = false;
    this.editCoord = null;
    this.editDirty = false;
    this.editOpenedByTyping = false;
    this.editNeedsWrap = false;
    this.pointModeSpan = null;
    this.textarea.value = '';

    if (shouldWrite) {
      const enableWrap = needsWrap || finalValue.includes('\n');
      this.edit((b) =>
        b.batch(() => {
          b.setCellInput(sheetIdx, coord.row, coord.col, finalValue, Date.now());
          if (enableWrap) {
            const cell = { startRow: coord.row, startCol: coord.col, endRow: coord.row, endCol: coord.col };
            b.setRangeStyle(sheetIdx, cell, { wrap: true }, Date.now());
          }
          this.callbacks.onCommitCell?.(coord, finalValue);
        }),
      );
    }
    // Cross-sheet Point Mode: return to the origin sheet owning the edited cell.
    if (this.backend.getActiveSheetIndex() !== sheetIdx) {
      this.backend.setActiveSheetIndex(sheetIdx);
      this.syncSelectionToBackend();
      this.callbacks.onSheetSwitched?.(sheetIdx);
      this.renderer?.renderNow();
    }
    this.repositionTextareaMirror();
    this.callbacks.onEditDraftChange?.('', false);
    this.updateAriaAnnouncement();
    return shouldWrite;
  }

  cancelEdit(): void {
    if (!this.editing) return;
    const returnSheetIdx = this.editSheetIdx;
    this.editing = false;
    this.composing = false;
    this.compositionJustEnded = false;
    this.editCoord = null;
    this.editDirty = false;
    this.editOpenedByTyping = false;
    this.editNeedsWrap = false;
    this.pointModeSpan = null;
    this.textarea.value = '';
    if (this.backend.getActiveSheetIndex() !== returnSheetIdx) {
      this.backend.setActiveSheetIndex(returnSheetIdx);
      this.syncSelectionToBackend();
      this.callbacks.onSheetSwitched?.(returnSheetIdx);
      this.renderer?.renderNow();
    }
    this.repositionTextareaMirror();
    this.callbacks.onEditDraftChange?.('', false);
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
   * (NEVER `-9999px`!), following theme colors live (ReoGrid `NOTICE.md` 2026-10-19).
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
    const baseHeight = Math.max(22, Math.round(cellH));

    st['position'] = 'absolute';
    st['left'] = `${Math.round(clampedX)}px`;
    st['top'] = `${Math.round(clampedY)}px`;
    st['width'] = `${Math.max(48, Math.round(cellW))}px`;
    st['height'] = `${baseHeight}px`;
    st['boxSizing'] = 'border-box';

    if (this.editing && sheetIdx === this.editSheetIdx) {
      const tokens = this.renderer?.themeTokens;
      const lineHeightPx = Math.max(18, Math.round(19 * zoom));
      const padV = Math.max(2, Math.round(3 * zoom));
      const padH = Math.max(4, Math.round(6 * zoom));
      st['opacity'] = '1';
      st['pointerEvents'] = 'auto';
      st['zIndex'] = '20';
      st['background'] = tokens ? tokens.cellBg : 'var(--rs-bg-surface, #FFFFFF)';
      st['color'] = tokens ? tokens.cellText : 'var(--rs-text-primary, #1F1F1F)';
      st['caretColor'] = tokens ? tokens.cellText : 'auto';
      st['border'] = `2px solid ${tokens ? tokens.accent : 'var(--rs-accent, #1A73E8)'}`;
      st['outline'] = 'none';
      st['fontSize'] = `${Math.round(13.5 * zoom * 10) / 10}px`;
      st['lineHeight'] = `${lineHeightPx}px`;
      st['padding'] = `${padV}px ${padH}px`;
      st['resize'] = 'none';

      const lineCount = this.textarea.value.split('\n').length;
      const minLinesH =
        lineCount > 1 ? lineCount * lineHeightPx + padV * 2 + 4 : baseHeight;
      const scrollH = (this.textarea as { readonly scrollHeight?: number }).scrollHeight;
      const desiredH = Math.max(
        baseHeight,
        minLinesH,
        typeof scrollH === 'number' && scrollH > 0 ? scrollH + 4 : 0,
      );
      const maxAvailableH = Math.max(baseHeight, Math.floor(gridVhCss - clampedY - 4));
      if (desiredH > maxAvailableH) {
        st['height'] = `${maxAvailableH}px`;
        st['overflow'] = 'auto';
      } else {
        st['height'] = `${Math.ceil(desiredH)}px`;
        st['overflow'] = 'hidden';
      }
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
      return false;
    }

    // 3. Recovery from `ClearSelection()` (ReoGrid NOTICE.md 2026-10-20)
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

    const digit = /^Digit(\d)$/.exec(ev.code ?? '')?.[1];
    const normalizedKey =
      ev.code === 'Backquote' || key === '`' ? '`' : (digit ?? key.toUpperCase());
    const command =
      COMMAND_KEYS[
        `${ctrl ? 'Ctrl+' : ''}${alt ? 'Alt+' : ''}${shift ? 'Shift+' : ''}${normalizedKey}`
      ];
    if (command && (!this.readOnly || READONLY_SAFE_COMMANDS.has(command))) {
      ev.preventDefault?.();
      this.callbacks.onRequestCommand?.(command);
      return true;
    }

    // 4. Global Grid Shortcuts (Ctrl+Z/Y, Ctrl+C/X/V, Ctrl+B/I/U, Ctrl+F, Ctrl+P, Ctrl+A)
    if (ctrl && !alt) {
      const lower = key.toLowerCase();
      if (lower === 'z' && !shift) {
        ev.preventDefault?.();
        if (this.edit((b) => b.undo(Date.now()))) this.updateAriaAnnouncement();
        return true;
      }
      if (lower === 'y' || (lower === 'z' && shift)) {
        ev.preventDefault?.();
        if (this.edit((b) => b.redo(Date.now()))) this.updateAriaAnnouncement();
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
        this.edit((b) =>
          b.batch(() => {
            b.setCellInput(sheetIdx, coord.row, coord.col, stamp, Date.now());
            this.callbacks.onCommitCell?.(coord, stamp);
          }),
        );
        this.updateAriaAnnouncement();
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
        this.syncSelectionToBackend();
        this.repositionTextareaMirror();
        this.updateAriaAnnouncement();
        this.callbacks.onSheetSwitched?.(next);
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
      this.moveByTabOrEnter(shift ? -1 : 1, 0);
      return true;
    }

    if (key === 'Escape') {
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
          // Atomic multi-checkbox rule: if ANY unchecked -> check all, else uncheck all
          const nextChecked = checkboxes.some((cb) => !cb.checked);
          const val = nextChecked ? 'TRUE' : 'FALSE';
          const now = Date.now();
          this.edit((b) =>
            b.batch(() => {
              for (const cb of checkboxes) {
                b.setCellInput(sheetIdx, cb.row, cb.col, val, now);
              }
            }),
          );
          this.updateAriaAnnouncement();
          return true;
        }
      }
    }

    if ((key === 'Delete' || key === 'Backspace') && !ctrl && !alt && !this.readOnly) {
      ev.preventDefault?.();
      const sheetIdx = this.backend.getActiveSheetIndex();
      const ranges = this.allSelectedRanges;
      this.edit((b) =>
        b.batch(() => ranges.forEach((r) => b.clearRangeContents(sheetIdx, r, Date.now()))),
      );
      this.updateAriaAnnouncement();
      return true;
    }

    if (key === 'Home' && this.activeCell) {
      ev.preventDefault?.();
      const targetRow = ctrl
        ? 0
        : shift
          ? (this.selectionEnd?.row ?? this.activeCell.row)
          : this.activeCell.row;
      if (shift) {
        this.extendSelectionTo(targetRow, 0);
      } else {
        this.selectCell(targetRow, 0, false);
      }
      return true;
    }

    return false;
  }

  private extendSelectionTo(row: number, col: number): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const r = clamp(row, 0, metrics.rowCount - 1);
    const c = clamp(col, 0, metrics.colCount - 1);
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();
    const anchor = this.selectionAnchor ?? ac;

    this.selectionScope = 'cells';
    this.selectionAnchor = anchor;
    this.selectionEnd = { row: r, col: c };
    this.ensureCellVisible(r, c);
    this.syncSelectionToBackend();
    this.updateAriaAnnouncement();
  }

  private navigateByArrow(dr: number, dc: number, extendSelection: boolean, jumpEdge: boolean): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();

    if (!extendSelection) {
      // Plain Arrow key:
      // Per ReoGrid NOTICE.md (2026-10-30), ALWAYS move from `activeCell` (`ArrowOrigin`),
      // even after a whole-row (`endCol = maxCols - 1`) or whole-column (`endRow = maxRows - 1`) selection!
      let baseRow = ac.row;
      let baseCol = ac.col;
      const merge = this.backend.getMergedRegionAt(sheetIdx, baseRow, baseCol);
      if (merge && !jumpEdge) {
        if (dr > 0) baseRow = merge.endRow;
        if (dc > 0) baseCol = merge.endCol;
      }

      const target = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, ac.row, ac.col, dr, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, baseRow, baseCol, dr, dc, metrics.rowCount, metrics.colCount);

      this.selectCell(target.row, target.col, false);
      return;
    }

    // Shift+Arrow: extends from the moving end (`selectionEnd`), leaving `selectionAnchor` and `activeCell` intact!
    const anchor = this.selectionAnchor ?? ac;
    const moving = this.selectionEnd ?? ac;

    let nextEnd: CellCoord;
    if (this.selectionScope === 'whole-rows' && dc === 0) {
      const target = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, moving.row, ac.col, dr, 0, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, moving.row, ac.col, dr, 0, metrics.rowCount, metrics.colCount);
      nextEnd = { row: target.row, col: metrics.colCount - 1 };
    } else if (this.selectionScope === 'whole-cols' && dr === 0) {
      const target = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, ac.row, moving.col, 0, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, ac.row, moving.col, 0, dc, metrics.rowCount, metrics.colCount);
      nextEnd = { row: metrics.rowCount - 1, col: target.col };
    } else {
      this.selectionScope = 'cells';
      nextEnd = jumpEdge
        ? this.computeCtrlArrowTarget(sheetIdx, moving.row, moving.col, dr, dc, metrics.rowCount, metrics.colCount)
        : this.stepVisibleAxis(sheetIdx, moving.row, moving.col, dr, dc, metrics.rowCount, metrics.colCount);
    }

    this.selectionAnchor = anchor;
    this.selectionEnd = nextEnd;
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
    let nr = clamp(row + dr, 0, rowCount - 1);
    let nc = clamp(col + dc, 0, colCount - 1);
    while (dr !== 0 && nr > 0 && nr < rowCount - 1 && this.backend.isRowHidden(sheetIdx, nr)) {
      nr += dr;
    }
    while (dc !== 0 && nc > 0 && nc < colCount - 1 && this.backend.isColHidden(sheetIdx, nc)) {
      nc += dc;
    }
    return { row: clamp(nr, 0, rowCount - 1), col: clamp(nc, 0, colCount - 1) };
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
    const isOccupied = (r: number, c: number): boolean =>
      this.backend.getCellSnapshot(sheetIdx, r, c).valueKind !== 'empty';

    const inBounds = (r: number, c: number): boolean =>
      r >= 0 && r < rowCount && c >= 0 && c < colCount;

    const nextR = row + dr;
    const nextC = col + dc;
    if (!inBounds(nextR, nextC)) {
      return { row, col };
    }

    const last = this.backend.getLastUsedCell(sheetIdx);
    const maxDataRow = Math.min(rowCount - 1, Math.max(0, last.row));
    const maxDataCol = Math.min(colCount - 1, Math.max(0, last.col));

    // O(1) jump to sheet boundary when moving away from all used cells
    if (dr > 0 && nextR > maxDataRow) return { row: rowCount - 1, col };
    if (dc > 0 && nextC > maxDataCol) return { row, col: colCount - 1 };

    const curHas = isOccupied(row, col);
    const nextHas = isOccupied(nextR, nextC);
    let r = nextR;
    let c = nextC;

    if (curHas && nextHas) {
      // Walk to the last consecutive non-empty cell within the true used bounds
      while (
        inBounds(r + dr, c + dc) &&
        (dr <= 0 || r + dr <= maxDataRow) &&
        (dc <= 0 || c + dc <= maxDataCol) &&
        isOccupied(r + dr, c + dc)
      ) {
        r += dr;
        c += dc;
      }
      return { row: r, col: c };
    }

    // Skip any empty tail past the last used row/col in O(1) when moving back toward origin
    if (dr < 0 && r > maxDataRow) r = maxDataRow;
    if (dc < 0 && c > maxDataCol) c = maxDataCol;

    // Walk across empty gap until the first non-empty cell or true data boundary
    while (
      inBounds(r, c) &&
      (dr <= 0 || r <= maxDataRow) &&
      (dc <= 0 || c <= maxDataCol) &&
      !isOccupied(r, c)
    ) {
      const nr = r + dr;
      const nc = c + dc;
      if (
        !inBounds(nr, nc) ||
        (dr > 0 && nr > maxDataRow) ||
        (dc > 0 && nc > maxDataCol)
      ) {
        return {
          row: dr > 0 ? rowCount - 1 : dr < 0 ? 0 : row,
          col: dc > 0 ? colCount - 1 : dc < 0 ? 0 : col,
        };
      }
      r = nr;
      c = nc;
    }
    if (!inBounds(r, c) || !isOccupied(r, c)) {
      return {
        row: dr > 0 ? rowCount - 1 : dr < 0 ? 0 : row,
        col: dc > 0 ? colCount - 1 : dc < 0 ? 0 : col,
      };
    }
    return { row: r, col: c };
  }

  private moveByTabOrEnter(dr: number, dc: number): void {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const ac = this.activeCell ?? this.getTopLeftVisibleCell();
    const range = this.currentPrimaryRange;

    const isMultiCell =
      range !== null &&
      this.selectionScope === 'cells' &&
      (range.endRow > range.startRow || range.endCol > range.startCol);

    if (isMultiCell && range) {
      let nr = ac.row + dr;
      let nc = ac.col + dc;
      if (dc !== 0) {
        if (nc > range.endCol) {
          nc = range.startCol;
          nr = nr + 1 > range.endRow ? range.startRow : nr + 1;
        } else if (nc < range.startCol) {
          nc = range.endCol;
          nr = nr - 1 < range.startRow ? range.endRow : nr - 1;
        }
      } else if (dr !== 0) {
        if (nr > range.endRow) {
          nr = range.startRow;
          nc = nc + 1 > range.endCol ? range.startCol : nc + 1;
        } else if (nr < range.startRow) {
          nr = range.endRow;
          nc = nc - 1 < range.startCol ? range.endCol : nc - 1;
        }
      }
      this.activeCell = { row: nr, col: nc };
      this.ensureCellVisible(nr, nc);
      this.syncSelectionToBackend();
      this.repositionTextareaMirror();
      this.updateAriaAnnouncement();
      return;
    }

    const inTabRun = this.tabRun?.row === ac.row && this.tabRun.col === ac.col;
    const startCol = inTabRun ? this.tabRun!.startCol : ac.col;
    const next = this.stepVisibleAxis(
      sheetIdx,
      ac.row,
      dr !== 0 ? startCol : ac.col,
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
    const targetRow = clamp(row === from.row ? row + direction : row, 0, rowCount - 1);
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

  /** Cancels any in-progress pointer drag or track auto-repeat timer (e.g. on tab switch or unmount). */
  cancelActivePointerInteraction(): void {
    this.clearTrackRepeatTimers();
    this.dragMode = null;
    this.resizedTo = null;
    this.pendingCheckboxClick = null;
    this.renderer?.setActiveScrollbar(null);
    this.renderer?.setHoveredScrollbar(null);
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
      return offsetPx <= 4 && col > 0 ? { kind: 'col-edge', col: col - 1 } : null;
    }
    if (x < headerW && y >= headerH) {
      const contentY = y - headerH + (y < headerH + m.frozenHeightPx ? 0 : scrollY);
      const { row, offsetPx } = this.backend.rowAtContentY(sheetIdx, contentY);
      return this.backend.getRowHeightPx(sheetIdx, row) - offsetPx <= 4 ? { kind: 'row-edge', row } : null;
    }
    const range = this.currentPrimaryRange;
    if (!range || x < headerW) return null;
    const right =
      headerW +
      this.backend.getColOffsetPx(sheetIdx, range.endCol) +
      this.backend.getColWidthPx(sheetIdx, range.endCol) -
      (range.endCol < m.frozenCols ? 0 : scrollX);
    const bottom =
      headerH +
      this.backend.getRowOffsetPx(sheetIdx, range.endRow) +
      this.backend.getRowHeightPx(sheetIdx, range.endRow) -
      (range.endRow < m.frozenRows ? 0 : scrollY);
    return Math.abs(x - right) <= 6 && Math.abs(y - bottom) <= 6 ? { kind: 'fill', range } : null;
  }

  /** CSS cursor for the pointer over the grid (`'default'` over docked scrollbars/caps/corner). */
  cursorAt(ev: GridPointerEventLike): string {
    if (this.dragMode?.kind === 'scrollbar-thumb' || this.dragMode?.kind === 'scrollbar-track') {
      return 'default';
    }
    const sb = this.getCurrentScrollbarLayout();
    if (ev.offsetX >= sb.gridVwCss || ev.offsetY >= sb.gridVhCss) {
      return 'default';
    }
    if (this.dragMode) return '';
    if (this.formatPainter) return 'copy';
    const zoom = this.renderer?.viewport.zoom ?? 1;
    const handle = this.handleAt(ev.offsetX / zoom, ev.offsetY / zoom);
    return handle ? { 'col-edge': 'col-resize', 'row-edge': 'row-resize', fill: 'crosshair' }[handle.kind] : '';
  }

  /** The cell under the pointer, `null` over the headers or docked `14px` scrollbars. */
  cellAt(ev: GridPointerEventLike): CellCoord | null {
    const sheetIdx = this.backend.getActiveSheetIndex();
    const metrics = this.backend.getSheetMetrics(sheetIdx);
    const sb = this.getCurrentScrollbarLayout(metrics);
    if (ev.offsetX >= sb.gridVwCss || ev.offsetY >= sb.gridVhCss) return null;
    const { scrollX, scrollY, zoom = 1 } = this.renderer?.viewport ?? { scrollX: 0, scrollY: 0 };
    const [x, y] = [ev.offsetX / zoom, ev.offsetY / zoom];
    if (x < metrics.rowHeaderWidthPx || y < metrics.colHeaderHeightPx) return null;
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
        const curScroll =
          axis === 'y'
            ? (this.renderer?.viewport.scrollY ?? 0)
            : (this.renderer?.viewport.scrollX ?? 0);
        this.dragMode = {
          kind: 'scrollbar-thumb',
          axis,
          grabOffsetCss: sbHit.grabOffsetCss,
          trackStartCss: al.trackStart,
          trackLenCss: al.trackLen,
          thumbLenCss: al.thumbLen,
          maxScrollPx: al.maxScrollPx,
          startPosCss: axis === 'y' ? offsetY : offsetX,
          startedAtEnd: al.maxScrollPx > 0 && curScroll >= al.maxScrollPx - 0.5,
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

    // Point Mode: clicking/dragging grid cells while editing a formula after an operator/delimiter
    // inserts or replaces a cell/range reference at the caret instead of committing the edit!
    if (this.editing && (button ?? 0) === 0) {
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

      const continuingSpan =
        this.pointModeSpan !== null &&
        selStart === this.pointModeSpan.end &&
        selEnd === this.pointModeSpan.end &&
        this.pointModeSpan.end <= draft.length;

      if (inCellBody && (canInsertFormulaReferenceAt(draft, selStart) || continuingSpan)) {
        ev.preventDefault?.();
        const hit = this.hitTestGridCoord(sheetIdx, metrics, x, y, vp.scrollX, vp.scrollY);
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
        this.applyPointModeInsert(inserted.text, inserted.tokenStart, inserted.tokenEnd, sheetIdx, source);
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
        if (isSyntheticDouble) {
          const spans = this.spansAround('col', resizeCol);
          this.edit((b) =>
            b.autoFit ? b.autoFit(sheetIdx, 'col', spans) : b.autoFitColumn(sheetIdx, resizeCol),
          );
          this.textarea.focus({ preventScroll: true });
          return;
        }
        this.dragMode = {
          kind: 'resize-col',
          col: resizeCol,
          startX: x,
          startW: this.backend.getColWidthPx(sheetIdx, resizeCol),
        };
        this.textarea.focus({ preventScroll: true });
        return;
      }

      if (ev.shiftKey && this.selectionAnchor) {
        this.selectWholeCols(this.selectionAnchor.col, colHit.col, false);
      } else {
        this.selectWholeCols(colHit.col, colHit.col, ctrl);
      }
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
        if (isSyntheticDouble) {
          const spans = this.spansAround('row', handle.row);
          this.edit((b) => b.autoFit?.(sheetIdx, 'row', spans));
          this.textarea.focus({ preventScroll: true });
          return;
        }
        this.dragMode = {
          kind: 'resize-row',
          row: handle.row,
          startY: y,
          startH: this.backend.getRowHeightPx(sheetIdx, handle.row),
        };
        this.textarea.focus({ preventScroll: true });
        return;
      }

      if (ev.shiftKey && this.selectionAnchor) {
        this.selectWholeRows(this.selectionAnchor.row, rowHit.row, false);
      } else {
        this.selectWholeRows(rowHit.row, rowHit.row, ctrl);
      }
      this.dragMode = { kind: 'rows', anchorRow: rowHit.row };
      this.textarea.focus({ preventScroll: true });
      return;
    }

    // 4. Fill Handle (8x8px corner of primary selection); a double-click fills down beside the data
    if (handle?.kind === 'fill') {
      this.textarea.focus({ preventScroll: true });
      if (isSyntheticDouble) {
        const endRow = this.backend.fillDownEnd?.(sheetIdx, handle.range) ?? handle.range.endRow;
        if (endRow <= handle.range.endRow) return;
        const target = { ...handle.range, endRow };
        this.selectRange(target, this.activeCell ?? undefined);
        this.fill(handle.range, target, 'auto');
        return;
      }
      this.dragMode = { kind: 'fill-handle', sourceRange: handle.range };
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

    if (ev.shiftKey && this.selectionAnchor) {
      this.selectionEnd = { row: hit.row, col: hit.col };
      this.selectionScope = 'cells';
      this.syncSelectionToBackend();
      this.updateAriaAnnouncement();
    } else {
      this.selectCell(hit.row, hit.col, ctrl);
    }

    this.dragMode = { kind: 'cells' };
    this.textarea.focus({ preventScroll: true });
  }

  handlePointerMove(ev: GridPointerEventLike): void {
    if (this.dragMode?.kind === 'scrollbar-thumb') {
      const d = this.dragMode;
      const posCss = d.axis === 'y' ? ev.offsetY : ev.offsetX;
      if (d.startedAtEnd && posCss - d.startPosCss > 8) {
        const sheetIdx = this.backend.getActiveSheetIndex();
        const m = this.backend.getSheetMetrics(sheetIdx);
        const expanded =
          d.axis === 'y'
            ? (this.backend.ensureGridSize?.(
                sheetIdx,
                Math.min(EXCEL_MAX_ROWS, m.rowCount + 100),
                m.colCount,
              ) ?? false)
            : (this.backend.ensureGridSize?.(
                sheetIdx,
                m.rowCount,
                Math.min(EXCEL_MAX_COLS, m.colCount + 10),
              ) ?? false);
        if (expanded) {
          const sb2 = this.getCurrentScrollbarLayout();
          const al2 = d.axis === 'y' ? sb2.vertical : sb2.horizontal;
          d.maxScrollPx = al2.maxScrollPx;
          d.trackStartCss = al2.trackStart;
          d.trackLenCss = al2.trackLen;
          d.thumbLenCss = al2.thumbLen;
          d.grabOffsetCss = posCss - al2.thumbStart;
          d.startPosCss = posCss;
        }
      }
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
      const nextW = Math.max(36, this.dragMode.startW + (x - this.dragMode.startX));
      this.resizedTo = nextW;
      this.backend.previewColWidth(sheetIdx, this.dragMode.col, nextW);
      this.repositionTextareaMirror();
      this.renderer?.invalidate();
      return;
    }
    if (this.dragMode.kind === 'resize-row') {
      const nextH = Math.max(20, this.dragMode.startH + (y - this.dragMode.startY));
      this.resizedTo = nextH;
      this.backend.previewRowHeight(sheetIdx, this.dragMode.row, nextH);
      this.repositionTextareaMirror();
      this.renderer?.invalidate();
      return;
    }

    const hit = this.hitTestGridCoord(sheetIdx, metrics, x, y, vp.scrollX, vp.scrollY);
    if (this.dragMode.kind === 'point-mode') {
      const fbState = this.callbacks.getFormulaBarState?.() ?? null;
      const draft =
        this.dragMode.source === 'formula-bar' && fbState ? fbState.value : this.textarea.value;
      const targetSheetName =
        this.dragMode.sheetIdx !== this.editSheetIdx
          ? (this.backend.listSheets()[this.dragMode.sheetIdx]?.name ?? null)
          : null;
      const inserted = insertOrReplaceFormulaReference(
        draft,
        this.dragMode.replaceStart,
        this.dragMode.replaceEnd,
        {
          startRow: this.dragMode.anchor.row,
          startCol: this.dragMode.anchor.col,
          endRow: hit.row,
          endCol: hit.col,
        },
        this.backend.getLocale(),
        targetSheetName,
      );
      this.dragMode.replaceEnd = inserted.tokenEnd;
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
      this.selectionEnd = { row: hit.row, col: hit.col };
      this.syncSelectionToBackend();
    } else if (this.dragMode.kind === 'fill-handle') {
      const src = this.dragMode.sourceRange;
      // One direction at a time: the one the pointer has gone further in.
      const down = Math.max(hit.row - src.endRow, src.startRow - hit.row, 0);
      const across = Math.max(hit.col - src.endCol, src.startCol - hit.col, 0);
      const vertical = down * metrics.defaultRowHeightPx >= across * metrics.defaultColWidthPx;
      const { row, col } = vertical ? { row: hit.row, col: src.startCol } : { row: src.startRow, col: hit.col };
      this.selectionAnchor = { row: Math.min(src.startRow, row), col: Math.min(src.startCol, col) };
      this.selectionEnd = { row: Math.max(src.endRow, row), col: Math.max(src.endCol, col) };
      this.syncSelectionToBackend();
    }
  }

  handlePointerUp(ev?: { readonly ctrlKey?: boolean; readonly offsetX?: number; readonly offsetY?: number }): void {
    this.clearTrackRepeatTimers();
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
      this.edit((b) =>
        b.setCellInput(
          pendingCb.sheetIdx,
          pendingCb.row,
          pendingCb.col,
          pendingCb.nextVal ? 'TRUE' : 'FALSE',
          Date.now(),
        ),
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
    } else if (this.formatPainter) {
      this.paintFormat(this.formatPainter);
    }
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
    this.callbacks.onFormatPainterChange?.(true);
    this.syncSelectionToBackend();
  }

  stopFormatPainter(): void {
    if (!this.formatPainter) return;
    this.formatPainter = null;
    this.callbacks.onFormatPainterChange?.(false);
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
    const parsedRaw = parseClipboardData(isOwn ? own : input, {
      sourceLocale: sourceLocale ?? targetLocale,
      targetLocale,
    });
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
    const pastedRange = this.edit((b) => {
      if (b.paste) {
        const target = this.pasteTarget(ac);
        const pasteOpts = isSameWorkbook ? { ...options, sameWorkbook: true } : options;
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

  private toggleSelectionStyleFlag(flag: 'bold' | 'italic' | 'underline'): void {
    const ac = this.activeCell;
    if (!ac) return;
    const sheetIdx = this.backend.getActiveSheetIndex();
    const snap = this.backend.getCellSnapshot(sheetIdx, ac.row, ac.col);
    const nextVal = !Boolean(snap.style[flag]);
    const ranges = this.allSelectedRanges;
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
