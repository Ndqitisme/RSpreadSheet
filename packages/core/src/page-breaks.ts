/**
 * Manual page breaks: what moving, adding or removing one changes in the page setup of a sheet.
 *
 * A break is the 0-based index of the first row (or column) of the page after it. Breaks come from
 * the print plan of the engine, which already moved them off merged cells and hidden rows.
 */
import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { PrintPageSetup, PrintPlanSummary, PrintRenderOverride } from './print.js';

export type BreakAxis = 'row' | 'col';

/** The part of the page break preview under the pointer. */
export type PageBreakGrip =
  | { readonly kind: 'break'; readonly axis: BreakAxis; readonly index: number }
  | {
      readonly kind: 'area';
      readonly row: 'startRow' | 'endRow' | null;
      readonly col: 'startCol' | 'endCol' | null;
    };

/** What a drag in the page break preview asks for; `to` is `null` once dropped off the printed area. */
export type PageBreakDrop =
  | { readonly kind: 'break'; readonly axis: BreakAxis; readonly from: number; readonly to: number | null }
  | { readonly kind: 'area'; readonly range: CellRange };

export type SetupPatch = Partial<PrintPageSetup>;

const MIN_SCALE_PERCENT = 10;
const KEYS = { row: 'manualRowBreaks', col: 'manualColBreaks' } as const;

export function areaSpan(area: CellRange, axis: BreakAxis): readonly [first: number, last: number] {
  return axis === 'row' ? [area.startRow, area.endRow] : [area.startCol, area.endCol];
}

/** Whether the setup squeezes this axis into a number of pages: the engine then ignores its manual breaks. */
export function isAxisFitted(setup: PrintPageSetup, axis: BreakAxis): boolean {
  switch (setup.fitMode) {
    case 'fit-sheet':
      return true;
    case 'fit-columns':
      return axis === 'col';
    case 'fit-rows':
      return axis === 'row';
    case 'fit-custom':
      return ((axis === 'col' ? setup.fitToWidth : setup.fitToHeight) ?? 0) > 0;
    default:
      return false;
  }
}

/** The scale pages have now, as a percentage that never makes them larger. */
function currentScale(setup: PrintPageSetup, plan: PrintPlanSummary): number {
  if (setup.fitMode === 'actual') return setup.scalePercent;
  return Math.max(MIN_SCALE_PERCENT, Math.floor(plan.scale * 100 + 1e-6));
}

/** The patch that stores `breaks`, leaving "fit" for a fixed scale when "fit" would ignore them. */
function withBreaks(
  setup: PrintPageSetup,
  plan: PrintPlanSummary,
  axis: BreakAxis,
  breaks: readonly number[],
): SetupPatch {
  const patch: SetupPatch = { [KEYS[axis]]: [...new Set(breaks)].sort((a, b) => a - b) };
  if (!isAxisFitted(setup, axis)) return patch;
  return { ...patch, fitMode: 'actual', scalePercent: currentScale(setup, plan) };
}

/**
 * Moves the break before `from` to `to`. Breaks it passes over go away. When the page it enlarges no
 * longer fits on the paper, the sheet is printed smaller until it does, as Excel does.
 */
export function movePageBreak(
  setup: PrintPageSetup,
  plan: PrintPlanSummary,
  axis: BreakAxis,
  from: number,
  to: number | null,
  planFor: (override: PrintRenderOverride) => PrintPlanSummary,
): SetupPatch | null {
  if (!plan.printArea || to === from) return null;
  const manual = plan[KEYS[axis]];
  if (to === null) {
    return manual.includes(from) ? { [KEYS[axis]]: manual.filter((b) => b !== from) } : null;
  }
  const [lo, hi] = [Math.min(from, to), Math.max(from, to)];
  const patch = withBreaks(setup, plan, axis, [...manual.filter((b) => b < lo || b > hi), to]);
  if (to < from) return patch;

  const isWhole = (candidate: SetupPatch): boolean => {
    const next = planFor(candidate);
    return !(axis === 'row' ? next.rowBreaks : next.colBreaks).some((b) => b >= from && b < to);
  };
  if (isWhole(patch)) return patch;
  let best: SetupPatch = patch;
  let [low, high] = [MIN_SCALE_PERCENT, currentScale(setup, plan) - 1];
  while (low <= high) {
    const scalePercent = Math.floor((low + high) / 2);
    const smaller: SetupPatch = { ...patch, fitMode: 'actual', scalePercent };
    if (isWhole(smaller)) {
      best = smaller;
      low = scalePercent + 1;
    } else {
      high = scalePercent - 1;
    }
  }
  return best;
}

/**
 * Adds breaks above and left of a cell; `null` for an axis that is selected whole. An axis that is
 * fitted to the paper is left alone unless it is the only one asked for.
 */
export function insertPageBreaks(
  setup: PrintPageSetup,
  plan: PrintPlanSummary,
  at: { readonly row: number | null; readonly col: number | null },
): SetupPatch | null {
  const area = plan.printArea;
  if (!area) return null;
  const inside = (['row', 'col'] as const).filter((axis) => {
    const [first, last] = areaSpan(area, axis);
    const index = at[axis];
    return index !== null && index > first && index <= last;
  });
  const free = inside.filter((axis) => !isAxisFitted(setup, axis));
  const patches = (free.length > 0 ? free : inside).map((axis) =>
    withBreaks(setup, plan, axis, [...plan[KEYS[axis]], at[axis]!]),
  );
  return patches.length > 0 ? Object.assign({}, ...patches) : null;
}

/** Removes the manual breaks above and left of a cell; `null` when there is none. */
export function removePageBreaks(
  plan: PrintPlanSummary,
  at: { readonly row: number | null; readonly col: number | null },
): SetupPatch | null {
  const patches = (['row', 'col'] as const)
    .filter((axis) => plan[KEYS[axis]].includes(at[axis] ?? -1))
    .map((axis): SetupPatch => ({ [KEYS[axis]]: plan[KEYS[axis]].filter((b) => b !== at[axis]) }));
  return patches.length > 0 ? Object.assign({}, ...patches) : null;
}

export const NO_MANUAL_BREAKS: SetupPatch = Object.freeze({ manualRowBreaks: [], manualColBreaks: [] });

export function hasManualBreaks(setup: PrintPageSetup): boolean {
  return (setup.manualRowBreaks?.length ?? 0) + (setup.manualColBreaks?.length ?? 0) > 0;
}
