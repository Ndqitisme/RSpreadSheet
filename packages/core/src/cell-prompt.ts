/**
 * What data validation shows at the active cell: the message, the dropdown arrow and its
 * searchable colored-chip list popup.
 * Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg, type ThemeMode } from '@rspreadsheet/theme';
import type { CellCoord } from '@rspreadsheet/plugin-sdk';
import { SCROLLBAR_GUTTER_PX } from './scrollbar.js';
import type { SheetBackend } from './backend.js';
import type { ViewportScrollState } from './canvas-renderer.js';
import {
  findDiacriticInsensitiveMatch,
  resolveDvChipColors,
} from './dv-chips.js';
import type { ValidationListItem } from './rules.js';

const ARROW_SIZE_PX = 18;
const ARROW_INSET_RIGHT_PX = 2;
const LIST_MIN_WIDTH_PX = 160;
const GAP_PX = 6;

export interface CellPromptHost {
  readonly backend: SheetBackend;
  readonly viewport: ViewportScrollState;
  /** Cached stage dimensions populated from ResizeObserver so wheel ticks avoid layout reflow. */
  readonly stageSize?: { readonly width: number; readonly height: number };
  /** `null` while nothing may be entered. */
  readonly activeCell: CellCoord | null;
  /** `true` while the user is actively typing/editing inside the cell or Formula Bar. */
  readonly isEditing?: boolean;
  readonly themeMode?: ThemeMode;
  readonly texts: {
    readonly openList: string;
    readonly emptyList: string;
    readonly searchList?: string;
    readonly noListMatch?: string;
    readonly clearSearch?: string;
  };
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
  private list: HTMLElement | null = null;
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
    if (!rule && !this.box && this.arrow.hidden && this.message.hidden && !this.list?.isConnected) {
      return;
    }
    const stageSize = this.host.stageSize;
    const stageW = stageSize && stageSize.width > 0 ? stageSize.width : this.stage.clientWidth;
    const stageH = stageSize && stageSize.height > 0 ? stageSize.height : this.stage.clientHeight;
    const box = rule ? this.boxOf(sheet, cell, stageW, stageH) : null;
    if (this.list?.isConnected && !(box && this.box && box.x === this.box.x && box.y === this.box.y)) {
      this.host.closePopup();
    }
    this.box = box;

    const editing = Boolean(this.host.isEditing);
    this.arrow.hidden = editing || !(box && rule?.kind === 'list' && rule.dropdown);
    if (box && !this.arrow.hidden) {
      const arrowSize = Math.max(14, Math.min(ARROW_SIZE_PX, Math.floor(box.height - 2)));
      const idealLeft = Math.max(box.x, box.x + box.width - ARROW_SIZE_PX - ARROW_INSET_RIGHT_PX);
      const maxLeft = Math.max(0, stageW - ARROW_SIZE_PX - ARROW_INSET_RIGHT_PX);
      this.arrow.setAttribute('aria-label', this.host.texts.openList);
      this.arrow.style.left = `${Math.round(Math.min(idealLeft, maxLeft))}px`;
      this.arrow.style.top = `${Math.round(box.y + Math.max(0, (box.height - arrowSize) / 2))}px`;
      this.arrow.style.width = `${arrowSize}px`;
      this.arrow.style.height = `${arrowSize}px`;
    }

    this.message.hidden =
      editing || !(box && rule?.showInput && (rule.inputTitle || rule.inputMessage));
    if (box && rule && !this.message.hidden) {
      const title = document.createElement('strong');
      title.textContent = rule.inputTitle;
      this.message.replaceChildren(...(rule.inputTitle ? [title] : []), rule.inputMessage);
      const { offsetWidth, offsetHeight } = this.message;
      const rightSideX = box.x + box.width + GAP_PX;
      if (offsetWidth > 0 && rightSideX + offsetWidth <= stageW - GAP_PX) {
        this.message.style.left = `${Math.round(rightSideX)}px`;
        this.message.style.top = `${Math.round(Math.max(GAP_PX, Math.min(box.y, stageH - offsetHeight - GAP_PX)))}px`;
      } else {
        const below = box.y + box.height + GAP_PX;
        const fitsBelow = below + offsetHeight <= stageH;
        this.message.style.left = `${Math.round(Math.max(GAP_PX, Math.min(box.x + GAP_PX, stageW - offsetWidth - GAP_PX)))}px`;
        this.message.style.top = `${Math.round(fitsBelow ? below : Math.max(GAP_PX, box.y - offsetHeight - GAP_PX))}px`;
      }
    }
  }

  /** Opens the searchable colored-chip list of the active cell. `false` when it has none. */
  openList(): boolean {
    const { backend, activeCell: cell } = this.host;
    if (!cell || !this.box || this.arrow.hidden) return false;
    const sheet = backend.getActiveSheetIndex();
    const items = backend.getValidationList?.(sheet, cell.row, cell.col) ?? [];
    const current = backend.getCellSnapshot(sheet, cell.row, cell.col).displayText;
    const lowLocale = backend.getLocale().toLowerCase();
    const isVi = lowLocale.startsWith('vi');
    const isZh = lowLocale.startsWith('zh');
    const themeMode: ThemeMode = this.host.themeMode ?? 'light';

    const searchPlaceholder =
      this.host.texts.searchList ?? (isVi ? 'Tìm giá trị…' : isZh ? '搜索值…' : 'Search values…');
    const noMatchText =
      this.host.texts.noListMatch ??
      (isVi ? 'Không có giá trị khớp.' : isZh ? '无匹配值。' : 'No matching values.');
    const clearSearchText =
      this.host.texts.clearSearch ?? (isVi ? 'Xóa từ khóa tìm kiếm' : isZh ? '清除搜索' : 'Clear search');

    const popup = document.createElement('div');
    popup.className = 'rs-list-popup';
    popup.setAttribute('role', 'dialog');
    popup.setAttribute('aria-label', this.host.texts.openList);

    // Search header (Vietnamese diacritic-insensitive NFD filter)
    const searchWrap = document.createElement('div');
    searchWrap.className = 'rs-list-search-wrap';
    const searchInput = document.createElement('input');
    searchInput.type = 'text';
    searchInput.className = 'rs-input rs-list-search';
    searchInput.placeholder = searchPlaceholder;
    searchInput.setAttribute('aria-label', searchPlaceholder);

    const clearBtn = document.createElement('button');
    clearBtn.type = 'button';
    clearBtn.className = 'rs-btn rs-list-clear-btn';
    clearBtn.title = clearSearchText;
    clearBtn.setAttribute('aria-label', clearSearchText);
    clearBtn.innerHTML = renderIconSvg('x', { size: 12 });
    clearBtn.hidden = true;
    searchWrap.append(searchInput, clearBtn);

    const optionsBox = document.createElement('div');
    optionsBox.className = 'rs-list-items';
    optionsBox.setAttribute('role', 'listbox');
    optionsBox.setAttribute('aria-label', this.host.texts.openList);

    if (items.length > 0) {
      popup.append(searchWrap, optionsBox);
    } else {
      popup.append(optionsBox);
    }

    interface RenderedEntry {
      readonly item: ValidationListItem;
      readonly optionEl: HTMLDivElement;
    }

    let rendered: RenderedEntry[] = [];
    let activeIndex = -1;

    const syncActiveOption = (): void => {
      rendered.forEach((entry, idx) => {
        const isActive = idx === activeIndex;
        entry.optionEl.setAttribute('aria-selected', isActive ? 'true' : 'false');
        entry.optionEl.classList.toggle('rs-list-option-active', isActive);
        if (isActive && typeof entry.optionEl.scrollIntoView === 'function') {
          entry.optionEl.scrollIntoView({ block: 'nearest' });
        }
      });
    };

    const chooseActive = (): void => {
      const chosen = activeIndex >= 0 ? rendered[activeIndex] : undefined;
      this.host.closePopup();
      if (chosen) this.host.enter(cell, chosen.item.input);
    };

    const renderOptions = (query: string): void => {
      if (typeof optionsBox.replaceChildren === 'function') optionsBox.replaceChildren();
      else optionsBox.innerHTML = '';
      rendered = [];

      if (items.length === 0) {
        const empty = document.createElement('div');
        empty.className = 'rs-list-empty';
        empty.textContent = this.host.texts.emptyList;
        optionsBox.append(empty);
        activeIndex = -1;
        return;
      }

      const trimmed = query.trim();
      let preferredIndex = -1;

      for (const item of items) {
        const match = trimmed.length > 0 ? findDiacriticInsensitiveMatch(item.label, trimmed) : null;
        if (trimmed.length > 0 && !match) continue;

        const optionEl = document.createElement('div');
        optionEl.className = 'rs-list-option';
        optionEl.setAttribute('role', 'option');
        optionEl.dataset['value'] = item.input;

        const chip = document.createElement('span');
        chip.className = 'rs-dv-chip';
        const colors = resolveDvChipColors(item.label, themeMode);
        chip.style.background = colors.bg;
        chip.style.color = colors.text;
        chip.style.borderColor = colors.border;

        if (match) {
          const before = item.label.slice(0, match.start);
          const hit = item.label.slice(match.start, match.end);
          const after = item.label.slice(match.end);
          if (before) chip.append(before);
          const mark = document.createElement('mark');
          mark.className = 'rs-list-match';
          mark.textContent = hit;
          chip.append(mark);
          if (after) chip.append(after);
        } else {
          chip.textContent = item.label;
        }

        optionEl.append(chip);
        const entryIdx = rendered.length;
        if (item.label === current && preferredIndex < 0) {
          preferredIndex = entryIdx;
        }
        optionEl.addEventListener('pointerenter', () => {
          activeIndex = entryIdx;
          syncActiveOption();
        });
        optionEl.addEventListener('click', (e) => {
          e.stopPropagation();
          activeIndex = entryIdx;
          chooseActive();
        });

        rendered.push({ item, optionEl });
        optionsBox.append(optionEl);
      }

      if (rendered.length === 0) {
        const empty = document.createElement('div');
        empty.className = 'rs-list-empty';
        empty.textContent = noMatchText;
        optionsBox.append(empty);
        activeIndex = -1;
        return;
      }

      activeIndex = preferredIndex >= 0 ? preferredIndex : 0;
      syncActiveOption();
    };

    // Preserve `.selectedOptions` compatibility for E2E & host scripts inspecting active choice
    Object.defineProperty(popup, 'selectedOptions', {
      configurable: true,
      get: () => {
        const active = activeIndex >= 0 ? rendered[activeIndex]?.optionEl : undefined;
        return active ? [active] : [];
      },
    });

    searchInput.addEventListener('input', () => {
      clearBtn.hidden = searchInput.value.length === 0;
      renderOptions(searchInput.value);
    });

    clearBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      searchInput.value = '';
      clearBtn.hidden = true;
      renderOptions('');
      searchInput.focus({ preventScroll: true });
    });

    popup.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        if (rendered.length > 0) {
          activeIndex = (activeIndex + 1) % rendered.length;
          syncActiveOption();
        }
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        if (e.altKey) {
          this.host.closePopup();
          return;
        }
        if (rendered.length > 0) {
          activeIndex = (activeIndex - 1 + rendered.length) % rendered.length;
          syncActiveOption();
        }
      } else if (e.key === 'Home' && e.target !== searchInput) {
        e.preventDefault();
        if (rendered.length > 0) {
          activeIndex = 0;
          syncActiveOption();
        }
      } else if (e.key === 'End' && e.target !== searchInput) {
        e.preventDefault();
        if (rendered.length > 0) {
          activeIndex = rendered.length - 1;
          syncActiveOption();
        }
      } else if (e.key === 'Enter') {
        e.preventDefault();
        if (rendered.length > 0) chooseActive();
      } else if (e.key === 'Escape' || e.key === 'Tab') {
        e.preventDefault();
        this.host.closePopup();
      }
    });

    renderOptions('');
    this.host.openPopup(popup);
    this.list = popup;

    const root = (popup.offsetParent ?? this.stage).getBoundingClientRect();
    const stage = this.stage.getBoundingClientRect();
    popup.style.minWidth = `${Math.max(LIST_MIN_WIDTH_PX, this.box.width)}px`;
    const x = stage.left - root.left + this.box.x;
    const y = stage.top - root.top + this.box.y;
    const below = y + this.box.height;
    const fitsBelow = below + popup.offsetHeight <= root.height - GAP_PX;
    popup.style.left = `${Math.max(GAP_PX, Math.min(x, root.width - popup.offsetWidth - GAP_PX))}px`;
    popup.style.top = `${fitsBelow ? below : Math.max(GAP_PX, y - popup.offsetHeight)}px`;

    if (items.length > 0) {
      searchInput.focus({ preventScroll: true });
    } else {
      popup.tabIndex = -1;
      popup.focus({ preventScroll: true });
    }
    return true;
  }

  /** Where the cell is in the stage, or `null` when it is scrolled out of sight. */
  private boxOf(sheet: number, cell: CellCoord, stageW: number, stageH: number): Box | null {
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
    const usableW = Math.max(1, stageW - SCROLLBAR_GUTTER_PX);
    const usableH = Math.max(1, stageH - SCROLLBAR_GUTTER_PX);
    if (right <= minX || bottom <= minY || left * zoom >= usableW || top * zoom >= usableH) {
      return null;
    }
    return { x: left * zoom, y: top * zoom, width: (right - left) * zoom, height: (bottom - top) * zoom };
  }
}
