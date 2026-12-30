/**
 * Excel-standard Merged-Cell Closure, Visible-Axis Stepping, Multi-Cell Tab/Enter Cycling,
 * and 60 FPS Drag-to-Edge Auto-Scroll Velocity Math.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';
import type { SheetBackend, SheetLayoutMetrics } from './backend.js';
import { normalizeRange, rangesIntersect } from './clipboard.js';
import type { DockedScrollbarLayout } from './scrollbar.js';

function clamp(v: number, lo: number, hi: number): number {
  return Math.min(hi, Math.max(lo, v));
}

/**
 * Computes the minimal rectangular bounding box containing `rawRange` and every merged region on
 * `sheetIdx` that overlaps it (fixed-point closure matching Microsoft Excel selection rules).
 */
export function expandRangeToMergedClosure(
  backend: SheetBackend,
  sheetIdx: number,
  rawRange: CellRange,
): CellRange {
  const merges = backend.listMergedRegions(sheetIdx);
  let cur = normalizeRange(rawRange);
  if (merges.length === 0) return cur;

  let changed = true;
  while (changed) {
    changed = false;
    for (const m of merges) {
      if (!rangesIntersect(cur, m)) continue;
      const startRow = Math.min(cur.startRow, m.startRow);
      const startCol = Math.min(cur.startCol, m.startCol);
      const endRow = Math.max(cur.endRow, m.endRow);
      const endCol = Math.max(cur.endCol, m.endCol);
      if (
        startRow !== cur.startRow ||
        startCol !== cur.startCol ||
        endRow !== cur.endRow ||
        endCol !== cur.endCol
      ) {
        cur = { startRow, startCol, endRow, endCol };
        changed = true;
      }
    }
  }
  return cur;
}

/** Resolves `(row, col)` to the top-left master cell when covered by a merged region. */
export function resolveMergedMasterCoord(
  backend: SheetBackend,
  sheetIdx: number,
  coord: CellCoord,
): CellCoord {
  const m = backend.getMergedRegionAt(sheetIdx, coord.row, coord.col);
  return m ? { row: m.startRow, col: m.startCol } : coord;
}

/**
 * Steps one visible row (`dr !== 0`) or visible column (`dc !== 0`), never landing on a hidden
 * row or column — including when row `0` or the trailing boundary rows/columns are hidden.
 */
export function stepVisibleGridAxis(
  backend: SheetBackend,
  sheetIdx: number,
  row: number,
  col: number,
  dr: number,
  dc: number,
  rowCount: number,
  colCount: number,
): CellCoord {
  let finalRow = clamp(row, 0, Math.max(0, rowCount - 1));
  let finalCol = clamp(col, 0, Math.max(0, colCount - 1));

  if (dr !== 0) {
    let nr = finalRow + dr;
    while (nr >= 0 && nr < rowCount) {
      if (!backend.isRowHidden(sheetIdx, nr)) {
        finalRow = nr;
        break;
      }
      nr += dr;
    }
  }

  if (dc !== 0) {
    let nc = finalCol + dc;
    while (nc >= 0 && nc < colCount) {
      if (!backend.isColHidden(sheetIdx, nc)) {
        finalCol = nc;
        break;
      }
      nc += dc;
    }
  }

  return { row: finalRow, col: finalCol };
}

/** Snaps `targetRow` to the nearest visible row when `PageUp`/`PageDown` lands on a hidden row. */
export function snapToNearestVisibleRow(
  backend: SheetBackend,
  sheetIdx: number,
  targetRow: number,
  preferredDir: 1 | -1,
  fallbackRow: number,
  rowCount: number,
): number {
  const clamped = clamp(targetRow, 0, Math.max(0, rowCount - 1));
  if (!backend.isRowHidden(sheetIdx, clamped)) return clamped;

  let forward = clamped + preferredDir;
  while (forward >= 0 && forward < rowCount) {
    if (!backend.isRowHidden(sheetIdx, forward)) return forward;
    forward += preferredDir;
  }

  let backward = clamped - preferredDir;
  while (backward >= 0 && backward < rowCount) {
    if (!backend.isRowHidden(sheetIdx, backward)) return backward;
    backward -= preferredDir;
  }
  return clamp(fallbackRow, 0, Math.max(0, rowCount - 1));
}

/**
 * Advances `(activeCell)` inside a multi-cell `range` on `Tab` (`dc = ±1`) or `Enter` (`dr = ±1`),
 * skipping hidden rows/columns and interior slave cells of merged regions.
 */
export function stepInsideMultiCellSelection(
  backend: SheetBackend,
  sheetIdx: number,
  range: CellRange,
  activeCell: CellCoord,
  dr: number,
  dc: number,
): CellCoord {
  const spanRows = range.endRow - range.startRow + 1;
  const spanCols = range.endCol - range.startCol + 1;
  const maxSteps = Math.max(1, Math.min(200_000, spanRows * spanCols));
  let nr = clamp(activeCell.row, range.startRow, range.endRow);
  let nc = clamp(activeCell.col, range.startCol, range.endCol);

  const curMerge = backend.getMergedRegionAt(sheetIdx, nr, nc);
  if (curMerge && dc > 0 && curMerge.endCol <= range.endCol) nc = curMerge.endCol;
  if (curMerge && dr > 0 && curMerge.endRow <= range.endRow) nr = curMerge.endRow;

  for (let step = 0; step < maxSteps; step++) {
    nr += dr;
    nc += dc;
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
    if (backend.isRowHidden(sheetIdx, nr) || backend.isColHidden(sheetIdx, nc)) continue;
    const m = backend.getMergedRegionAt(sheetIdx, nr, nc);
    if (m && (m.startRow !== nr || m.startCol !== nc)) continue;
    return { row: nr, col: nc };
  }
  return activeCell;
}

export interface DragEdgeAutoScrollStep {
  readonly deltaScrollX: number;
  readonly deltaScrollY: number;
  /** Clamped unzoomed logical X strictly inside the usable visible grid area (excluding scrollbar). */
  readonly hitLogicalX: number;
  /** Clamped unzoomed logical Y strictly inside the usable visible grid area (excluding scrollbar). */
  readonly hitLogicalY: number;
}

function edgeSpeedCssPerFrame(overshootCss: number): number {
  if (overshootCss <= 0) return 0;
  return Math.min(96, 3.2 + 0.34 * overshootCss + 0.0042 * overshootCss * overshootCss);
}

/**
 * Computes one 60 FPS drag-to-edge auto-scroll frame step and clamped logical hit coordinates:
 * - Accelerates smoothly with distance past the usable grid boundary.
 * - Respects Frozen Panes (scrolls `scrollX`/`scrollY` back to `0` before crossing into frozen headers/rows/cols).
 * - Isolates axis for `'rows'` (`deltaScrollX = 0`) and `'cols'` (`deltaScrollY = 0`).
 * - Clamps hit coordinates strictly inside `[minX, gridLogicalW - 1] × [minY, gridLogicalH - 1]`
 *   so cells occluded beneath the `14px` docked scrollbars are never selected blindly.
 */
export function computeDragEdgeAutoScrollStep(input: {
  readonly pointerXCss: number;
  readonly pointerYCss: number;
  readonly dragKind: 'cells' | 'rows' | 'cols' | 'point-mode' | 'fill-handle' | 'move-selection';
  readonly metrics: SheetLayoutMetrics;
  readonly sb: DockedScrollbarLayout;
  readonly scrollX: number;
  readonly scrollY: number;
}): DragEdgeAutoScrollStep {
  const { pointerXCss, pointerYCss, dragKind, metrics, sb, scrollX, scrollY } = input;
  const zoom = sb.zoom;
  const headerW = metrics.rowHeaderWidthPx;
  const headerH = metrics.colHeaderHeightPx;
  const frozenX = headerW + metrics.frozenWidthPx;
  const frozenY = headerH + metrics.frozenHeightPx;

  const leftScrollEdgeCss = frozenX * zoom;
  const topScrollEdgeCss = frozenY * zoom;
  const rightEdgeCss = sb.gridVwCss;
  const bottomEdgeCss = sb.gridVhCss;
  const innerRimCss = 6;

  let dxCss = 0;
  if (dragKind !== 'rows') {
    if (pointerXCss >= rightEdgeCss - innerRimCss) {
      dxCss = edgeSpeedCssPerFrame(pointerXCss - (rightEdgeCss - innerRimCss));
    } else if (pointerXCss < leftScrollEdgeCss && scrollX > 0) {
      dxCss = -edgeSpeedCssPerFrame(leftScrollEdgeCss - pointerXCss);
    }
  }

  let dyCss = 0;
  if (dragKind !== 'cols') {
    if (pointerYCss >= bottomEdgeCss - innerRimCss) {
      dyCss = edgeSpeedCssPerFrame(pointerYCss - (bottomEdgeCss - innerRimCss));
    } else if (pointerYCss < topScrollEdgeCss && scrollY > 0) {
      dyCss = -edgeSpeedCssPerFrame(topScrollEdgeCss - pointerYCss);
    }
  }

  const nextScrollX = Math.max(0, scrollX + dxCss / zoom);
  const nextScrollY = Math.max(0, scrollY + dyCss / zoom);

  const minLogicalX = nextScrollX > 0 ? frozenX + 0.5 : headerW + 0.5;
  const minLogicalY = nextScrollY > 0 ? frozenY + 0.5 : headerH + 0.5;
  const maxLogicalX = Math.max(minLogicalX, sb.gridLogicalW - 1);
  const maxLogicalY = Math.max(minLogicalY, sb.gridLogicalH - 1);

  return {
    deltaScrollX: nextScrollX - scrollX,
    deltaScrollY: nextScrollY - scrollY,
    hitLogicalX: clamp(pointerXCss / zoom, minLogicalX, maxLogicalX),
    hitLogicalY: clamp(pointerYCss / zoom, minLogicalY, maxLogicalY),
  };
}
