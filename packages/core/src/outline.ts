/** Groups of rows and columns as the engine reports them. Licensed under MIT OR Apache-2.0. */

/** Stands for a missing summary line. */
export const NO_LINE = 0xffffffff;

export interface OutlineGroup {
  readonly level: number;
  readonly first: number;
  readonly last: number;
  readonly summary: number;
  readonly shut: boolean;
}

export interface AxisOutline {
  readonly depth: number;
  /** Summaries stand above or left of their group. */
  readonly summaryFirst: boolean;
  /** Groups by level and position, without those inside a shut group. */
  readonly levels: readonly (readonly OutlineGroup[])[];
  readonly bySummary: ReadonlyMap<number, readonly OutlineGroup[]>;
}

/** Reads what `WorkbookEngine.outline` returns. */
export function parseOutline(flat: ArrayLike<number>): AxisOutline {
  const levels: OutlineGroup[][] = [];
  const bySummary = new Map<number, OutlineGroup[]>();
  let depth = 0;
  let around: OutlineGroup | null = null;
  // Outer groups come after the inner ones they end with.
  for (let i = flat.length - 5; i > 0; i -= 5) {
    const group: OutlineGroup = {
      level: flat[i]!,
      first: flat[i + 1]!,
      last: flat[i + 2]!,
      summary: flat[i + 3]!,
      shut: flat[i + 4] === 1,
    };
    depth = Math.max(depth, group.level);
    if (around && group.first >= around.first && group.summary !== around.summary) continue;
    if (group.shut) around = group;
    (levels[group.level] ??= []).push(group);
    const sharing = bySummary.get(group.summary);
    if (sharing) sharing.push(group);
    else if (group.summary !== NO_LINE) bySummary.set(group.summary, [group]);
  }
  for (const groups of levels) groups?.reverse();
  return { depth, summaryFirst: flat[0] === 1, levels, bySummary };
}
