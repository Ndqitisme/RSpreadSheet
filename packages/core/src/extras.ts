/** Everything that loads on demand, in one file. Reached only through `lazy-extras.ts`. Licensed under MIT OR Apache-2.0. */

export { openColumnStatsDialog } from './features/column-stats.js';
export { openTextToColumns } from './features/text-to-columns.js';
export { openFilterCondition } from './features/filter-condition.js';
export { openFilterViewsDialog } from './features/filter-views.js';
export { openGoalSeek } from './features/goal-seek.js';
export { openSubtotal } from './features/subtotal.js';
export { openPivot, openPivotEdit } from './features/pivot.js';
export { drawChart, printCharts } from './charts/index.js';
export { insertChart, openChart } from './charts/dialog.js';
export { openCleanupSuggestionsDialog, runTrimWhitespace, runConvertTextToNumbers, openChangeCaseDialog, runRemoveBlankRows, runRandomizeRange } from './features/data-cleanup.js';
export { OutlineGutter, changeOutline } from './outline-gutter.js';
export { newRule, openRuleManager } from './features/conditional-format.js';
export { openNames } from './features/names.js';
export { mountExcelPrintPreviewDialog } from './print-dialog.js';
export { describeFormulaParam } from './formula-params.js';
