/**
 * Commands whose dialogs load the first time they are used, so that a page opens without them.
 * What the menus show stays here; the work is in `extras.ts`. Licensed under MIT OR Apache-2.0.
 */

import type { SheetBackend } from '../backend.js';
import { withExtras, type Extras } from '../lazy-extras.js';
import type { Feature, FeatureHost, Localized } from './feature.js';
import { selectedRanges } from './ranges.js';

/** Names of the exports of `extras.ts` that run a command. */
type Command = {
  [K in keyof Extras]: Extras[K] extends (host: Parameters<Feature['run']>[0]) => void ? K : never;
}[keyof Extras];

const onDemand =
  (command: Command): Feature['run'] =>
  (host) =>
    withExtras(host, (extras) => extras[command](host));

export const columnStatsFeature: Feature = {
  id: 'column-stats',
  label: { vi: 'Thống kê cột…', en: 'Column stats…', zh: '列统计信息…' },
  icon: 'chart',
  menu: 'data',
  edits: false,
  isSupported: (backend) => typeof backend.columnStats === 'function',
  run: onDemand('openColumnStatsDialog'),
};

export const textToColumns: Feature = {
  id: 'text-to-columns',
  label: { vi: 'Tách văn bản thành cột…', en: 'Text to Columns…', zh: '分列…' },
  icon: 'table',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.splitText && backend.previewTextSplit),
  run: onDemand('openTextToColumns'),
};

export const filterViewsFeature: Feature = {
  id: 'filter-views',
  label: { vi: 'Chế độ xem bộ lọc…', en: 'Filter views…', zh: '筛选视图…' },
  icon: 'filter',
  menu: 'data',
  edits: false,
  isSupported: (backend) =>
    typeof backend.listFilterViews === 'function' &&
    typeof backend.saveLocalFilterView === 'function' &&
    typeof backend.applyLocalFilterView === 'function' &&
    typeof backend.exitLocalFilterView === 'function' &&
    typeof backend.deleteLocalFilterView === 'function',
  run: onDemand('openFilterViewsDialog'),
};

export const goalSeek: Feature = {
  id: 'goal-seek',
  label: { vi: 'Tìm mục tiêu…', en: 'Goal Seek…', zh: '单变量求解…' },
  icon: 'search',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.goalSeek),
  run: onDemand('openGoalSeek'),
};

export const subtotal: Feature = {
  id: 'subtotal',
  label: { vi: 'Tổng phụ…', en: 'Subtotal…', zh: '分类汇总…' },
  icon: 'sum',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.addSubtotals && backend.describeData),
  run: onDemand('openSubtotal'),
};

export const pivot: Feature = {
  id: 'pivot',
  label: { vi: 'Bảng tổng hợp…', en: 'Pivot Table…', zh: '数据透视表…' },
  icon: 'table',
  menu: 'insert',
  edits: true,
  isSupported: (backend) => Boolean(backend.evaluate),
  run: onDemand('openPivot'),
};

export const pivotEdit: Feature = {
  id: 'pivot-edit',
  label: { vi: 'Sửa bảng tổng hợp…', en: 'Edit Pivot Table…', zh: '编辑数据透视表…' },
  icon: 'table',
  menu: 'insert',
  edits: true,
  isSupported: (backend) => Boolean(backend.evaluate),
  run: onDemand('openPivotEdit'),
};

const chartsSupported = (backend: SheetBackend): boolean => Boolean(backend.setChart && backend.chartValues && backend.getCurrentRegion);

export const chart: Feature = {
  id: 'chart',
  label: { vi: 'Biểu đồ…', en: 'Chart…', zh: '图表…' },
  icon: 'chart',
  menu: 'insert',
  edits: true,
  isSupported: chartsSupported,
  run: onDemand('openChart'),
};

/** Alt+F1 as in Excel; the menus show the command that asks. */
export const quickChart: Feature = {
  id: 'quick-chart',
  label: chart.label,
  icon: 'chart',
  edits: true,
  isSupported: chartsSupported,
  run: onDemand('insertChart'),
};

/** What the menu of a chart offers. */
export const editChart = (host: FeatureHost, id: number): void => withExtras(host, (extras) => extras.openChart(host, id));

export const EDIT_CHART: Localized = { vi: 'Sửa biểu đồ…', en: 'Edit Chart…', zh: '编辑图表…' };
export const DELETE_CHART: Localized = { vi: 'Xóa biểu đồ', en: 'Delete Chart', zh: '删除图表' };

export const cleanupSuggestions: Feature = {
  id: 'cleanup-suggestions',
  label: { vi: 'Làm sạch dữ liệu…', en: 'Data Cleanup…', zh: '数据清理…' },
  icon: 'rule-format',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.inspectCleanupSuggestions === 'function',
  run: onDemand('openCleanupSuggestionsDialog'),
};

export const trimWhitespace: Feature = {
  id: 'trim-whitespace',
  label: { vi: 'Cắt khoảng trắng', en: 'Trim whitespace', zh: '清除空格' },
  icon: 'align-left',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.trimWhitespace === 'function',
  run: onDemand('runTrimWhitespace'),
};

export const convertTextToNumbers: Feature = {
  id: 'convert-text-to-numbers',
  label: { vi: 'Chuyển văn bản thành số', en: 'Convert text to numbers', zh: '文本转数值' },
  icon: 'sum',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.convertTextToNumbers === 'function',
  run: onDemand('runConvertTextToNumbers'),
};

export const changeCase: Feature = {
  id: 'change-case',
  label: { vi: 'Đổi kiểu chữ…', en: 'Change case…', zh: '更改大小写…' },
  icon: 'text-color',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.changeCase === 'function',
  run: onDemand('openChangeCaseDialog'),
};

export const removeBlankRows: Feature = {
  id: 'remove-blank-rows',
  label: { vi: 'Xóa dòng trống', en: 'Remove blank rows', zh: '删除空行' },
  icon: 'delete',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.removeBlankRows === 'function',
  run: onDemand('runRemoveBlankRows'),
};

export const randomizeRange: Feature = {
  id: 'randomize-range',
  label: { vi: 'Đặt ngẫu nhiên phạm vi', en: 'Randomize range', zh: '随机排列范围' },
  icon: 'sort-desc',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.randomizeRange === 'function',
  run: onDemand('runRandomizeRange'),
};

export const dataCleanupFeatures: readonly Feature[] = [
  cleanupSuggestions,
  trimWhitespace,
  convertTextToNumbers,
  changeCase,
  removeBlankRows,
  randomizeRange,
];

const hasFormatRules: Feature['isSupported'] = (backend) => Boolean(backend.setConditionalFormat);

export const newFormatRule: Feature = {
  id: 'conditional-format',
  label: { vi: 'Định dạng có điều kiện…', en: 'Conditional Formatting…', zh: '条件格式…' },
  icon: 'rule-format',
  menu: 'format',
  edits: true,
  isSupported: hasFormatRules,
  isEnabled: (host) => host.selections.length > 0,
  run: onDemand('newRule'),
};

export const manageRules: Feature = {
  id: 'conditional-format-rules',
  label: { vi: 'Quản lý quy tắc định dạng…', en: 'Manage Formatting Rules…', zh: '管理格式规则…' },
  icon: 'settings',
  menu: 'format',
  edits: true,
  isSupported: hasFormatRules,
  run: onDemand('openRuleManager'),
};

export const clearFormatRules: Feature = {
  id: 'conditional-format-clear',
  label: { vi: 'Xóa định dạng có điều kiện', en: 'Clear Conditional Formatting', zh: '清除条件格式' },
  icon: 'delete',
  menu: 'format',
  edits: true,
  isSupported: hasFormatRules,
  isEnabled: (host) => host.selections.length > 0,
  run: (host) => {
    const ranges = selectedRanges(host);
    host.edit((b) => b.clearConditionalFormats!(host.sheet, ranges));
  },
};

export const nameManager: Feature = {
  id: 'names',
  label: { vi: 'Quản lý tên…', en: 'Name Manager…', zh: '名称管理器…' },
  icon: 'tag',
  menu: 'insert',
  shortcut: 'Ctrl+F3',
  edits: true,
  isSupported: (backend) => Boolean(backend.listDefinedNames && backend.setDefinedName),
  run: onDemand('openNames'),
};
