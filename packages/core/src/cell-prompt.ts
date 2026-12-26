/**
 * What data validation shows at the active cell: the message, the dropdown arrow and its list.
 * Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg } from '@rspreadsheet/theme';
import type { SheetBackend } from './backend.js';
import type { ViewportScrollState } from './canvas-renderer.js';
import type { CellCoord } from '@rspreadsheet/plugin-sdk';

const ARROW_WIDTH_PX = 20;
const LIST_ROWS = 8;
const LIST_MIN_WIDTH_PX = 120;
const GAP_PX = 4;

export interface CellPromptHost {
  readonly backend: SheetBackend;
  readonly viewport: ViewportScrollState;
  /** `null` while nothing may be entered. */
  readonly activeCell: CellCoord | null;
  readonly texts: { readonly openList: string; readonly emptyList: string };
  /** Shows an element above the grid and closes what was open there. */
  openPopup(popup: HTMLElement): void;
  closePopup(): void;
  enter(cell: CellCoord, input: string): void;
}

interface Box {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export class CellPrompt {
  private readonly arrow = document.createElement('button');
  private readonly message = document.createElement('div');
  private list: HTMLSelectElement | null = null;
  private box: Box | null = null;

  constructor(
    private readonly stage: HTMLElement,
    private readonly host: CellPromptHost,
  ) {
    this.arrow.type = 'button';
    this.arrow.className = 'rs-list-arrow';
    this.arrow.tabIndex = -1;
    this.arrow.innerHTML = renderIconSvg('chevron-down', { size: 14 });
    this.arrow.hidden = true;
    // The keyboard stays in the cell, and the press is not one outside an open list.
    this.arrow.addEventListener('mousedown', (e) => e.preventDefault());
    this.arrow.addEventListener('pointerdown', (e) => {
      e.stopPropagation();
      if (this.list?.isConnected) this.host.closePopup();
      else this.openList();
    });
    this.message.className = 'rs-cell-message';
    this.message.setAttribute('role', 'status');
    this.message.hidden = true;
    stage.append(this.arrow, this.message);
  }

  /** Follows the active cell. Call it when the cell, its place or its rule may have changed. */
  update(): void {
    const { backend, activeCell: cell } = this.host;
    const sheet = backend.getActiveSheetIndex();
    const rule = cell && backend.getDataValidationAt?.(sheet, cell.row, cell.col);
    const box = rule ? this.boxOf(sheet, cell) : null;
    if (this.list?.isConnected && !(box && this.box && box.x === this.box.x && box.y === this.box.y)) {
      this.host.closePopup();
    }
    this.box = box;

    const { clientWidth, clientHeight } = this.stage;
    this.arrow.hidden = !(box && rule?.kind === 'list' && rule.dropdown);
    if (box && !this.arrow.hidden) {
      this.arrow.setAttribute('aria-label', this.host.texts.openList);
      this.arrow.style.left = `${Math.min(box.x + box.width, clientWidth - ARROW_WIDTH_PX)}px`;
      this.arrow.style.top = `${box.y}px`;
      this.arrow.style.height = `${box.height}px`;
    }

    this.message.hidden = !(box && rule?.showInput && (rule.inputTitle || rule.inputMessage));
    if (box && rule && !this.message.hidden) {
      const title = document.createElement('strong');
      title.textContent = rule.inputTitle;
      this.message.replaceChildren(...(rule.inputTitle ? [title] : []), rule.inputMessage);
      const { offsetWidth, offsetHeight } = this.message;
      const below = box.y + box.height + GAP_PX;
      const fitsBelow = below + offsetHeight <= clientHeight;
      this.message.style.left = `${Math.max(GAP_PX, Math.min(box.x + GAP_PX, clientWidth - offsetWidth - GAP_PX))}px`;
      this.message.style.top = `${fitsBelow ? below : Math.max(GAP_PX, box.y - offsetHeight - GAP_PX)}px`;
    }
  }

  /** Opens the list of the active cell. `false` when it has none. */
  openList(): boolean {
    const { backend, activeCell: cell } = this.host;
    if (!cell || !this.box || this.arrow.hidden) return false;
    const sheet = backend.getActiveSheetIndex();
    const items = backend.getValidationList!(sheet, cell.row, cell.col) ?? [];
    const current = backend.getCellSnapshot(sheet, cell.row, cell.col).displayText;

    const list = document.createElement('select');
    list.className = 'rs-list-popup';
    list.setAttribute('aria-label', this.host.texts.openList);
    list.size = Math.max(2, Math.min(LIST_ROWS, items.length));
    list.append(...items.map(({ label }) => new Option(label, '', false, label === current)));
    if (items.length === 0) {
      const none = new Option(this.host.texts.emptyList);
      none.disabled = true;
      list.append(none);
    } else if (list.selectedIndex < 0) {
      list.selectedIndex = 0;
    }

    const choose = (): void => {
      const item = items[list.selectedIndex];
      this.host.closePopup();
      if (item) this.host.enter(cell, item.input);
    };
    list.addEventListener('click', (e) => {
      if ((e.target as Element).tagName === 'OPTION') choose();
    });
    list.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') {
        e.preventDefault();
        choose();
      } else if (e.key === 'Escape' || e.key === 'Tab' || (e.altKey && e.key === 'ArrowUp')) {
        e.preventDefault();
        this.host.closePopup();
      }
    });

    this.host.openPopup(list);
    this.list = list;
    const root = (list.offsetParent ?? this.stage).getBoundingClientRect();
    const stage = this.stage.getBoundingClientRect();
    list.style.minWidth = `${Math.max(LIST_MIN_WIDTH_PX, this.box.width)}px`;
    const x = stage.left - root.left + this.box.x;
    const y = stage.top - root.top + this.box.y;
    const below = y + this.box.height;
    const fitsBelow = below + list.offsetHeight <= root.height - GAP_PX;
    list.style.left = `${Math.max(GAP_PX, Math.min(x, root.width - list.offsetWidth - GAP_PX))}px`;
    list.style.top = `${fitsBelow ? below : Math.max(GAP_PX, y - list.offsetHeight)}px`;
    list.focus({ preventScroll: true });
    return true;
  }

  /** Where the cell is in the stage, or `null` when it is scrolled out of sight. */
  private boxOf(sheet: number, cell: CellCoord): Box | null {
    const { backend, viewport } = this.host;
    const { zoom = 1, scrollX, scrollY } = viewport;
    const metrics = backend.getSheetMetrics(sheet);
    const merged = backend.getMergedRegionAt(sheet, cell.row, cell.col);
    const { startRow, startCol, endRow, endCol } = merged ?? {
      startRow: cell.row, startCol: cell.col, endRow: cell.row, endCol: cell.col,
    };
    const frozenCol = startCol < metrics.frozenCols;
    const frozenRow = startRow < metrics.frozenRows;
    const left = metrics.rowHeaderWidthPx + backend.getColOffsetPx(sheet, startCol) - (frozenCol ? 0 : scrollX);
    const top = metrics.colHeaderHeightPx + backend.getRowOffsetPx(sheet, startRow) - (frozenRow ? 0 : scrollY);
    const right = left + backend.getColOffsetPx(sheet, endCol) - backend.getColOffsetPx(sheet, startCol) + backend.getColWidthPx(sheet, endCol);
    const bottom = top + backend.getRowOffsetPx(sheet, endRow) - backend.getRowOffsetPx(sheet, startRow) + backend.getRowHeightPx(sheet, endRow);
    const minX = metrics.rowHeaderWidthPx + (frozenCol ? 0 : metrics.frozenWidthPx);
    const minY = metrics.colHeaderHeightPx + (frozenRow ? 0 : metrics.frozenHeightPx);
    if (right <= minX || bottom <= minY || left * zoom >= this.stage.clientWidth || top * zoom >= this.stage.clientHeight) {
      return null;
    }
    return { x: left * zoom, y: top * zoom, width: (right - left) * zoom, height: (bottom - top) * zoom };
  }
}
