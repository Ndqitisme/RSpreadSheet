/**
 * Column Stats modal: summary KPI grid (Total rows, Non-empty, Empty, Unique, Sum, Average,
 * Median, Min, Max) + proportional horizontal Top-10 frequency bar chart (Light & Dark, 800×600).
 * Licensed under MIT OR Apache-2.0.
 */

import { colIndexToLetters, formatNumberForLocale, normalizeRange } from '../clipboard.js';
import type { Feature, FeatureHost } from './feature.js';

export function openColumnStatsDialog(host: FeatureHost): void {
  const { backend, sheet, activeCell, selection, locale } = host;
  const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
  const norm = normalizeRange(selection);
  const col = activeCell.col;
  const colLetter = colIndexToLetters(col);
  const last = backend.getLastUsedCell(sheet);
  const isSingle = norm.startRow === norm.endRow && norm.startCol === norm.endCol;
  const baseStartRow = isSingle ? 0 : norm.startRow;
  const baseEndRow = isSingle
    ? Math.max(0, last.row)
    : Math.min(norm.endRow, Math.max(norm.startRow, last.row));

  const headerGuess =
    baseStartRow === 0 &&
    baseEndRow > 0 &&
    backend.getCellSnapshot(sheet, 0, col).valueKind === 'text';

  const fmtNum = (val: number | null): string =>
    val === null
      ? '—'
      : formatNumberForLocale(val, locale, { useGrouping: true, maxFractionDigits: 4 });

  const isViLocale = locale.toLowerCase().startsWith('vi');
  const formatBarLabel = (raw: string): string => {
    if (!raw) return host.messages.blankValue;
    const trimmed = raw.trim();
    // Format ungrouped numeric values identically to KPI cards while keeping leading-zero IDs/phones untouched.
    const plainNumRe = isViLocale
      ? /^-?(?:0|[1-9]\d*)(?:,\d+)?$/
      : /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/;
    if (plainNumRe.test(trimmed)) {
      const parsed = Number(isViLocale ? trimmed.replace(',', '.') : trimmed);
      if (Number.isFinite(parsed) && Math.abs(parsed) >= 1000) {
        return fmtNum(parsed);
      }
    }
    return raw;
  };

  host.openDialog({
    title: t(`Thống kê cột ${colLetter}`, `Column ${colLetter} stats`, `列 ${colLetter} 统计`),
    literalTitle: true,
    okLabel: host.messages.close,
    cancel: false,
    widthPx: 540,
    build(form) {
      let skipHeaderCb: HTMLInputElement | null = null;
      if (baseEndRow > baseStartRow) {
        skipHeaderCb = form.check(
          t('Bỏ qua dòng tiêu đề đầu tiên', 'Ignore first header row', '忽略首行标题'),
          headerGuess,
        );
      }

      const redraw = form.section((sec) => {
        const r1 = skipHeaderCb?.checked ? Math.min(baseEndRow, baseStartRow + 1) : baseStartRow;
        const r2 = baseEndRow;
        const stats = backend.columnStats!(sheet, col, r1, r2);

        const scopeLine = document.createElement('div');
        scopeLine.className = 'rs-stats-scope rs-tabular-nums';
        const headerTitle = backend.getCellSnapshot(sheet, baseStartRow, col).displayText;
        scopeLine.textContent = headerTitle && skipHeaderCb?.checked
          ? `${headerTitle} (${colLetter}${r1 + 1}:${colLetter}${r2 + 1})`
          : `${colLetter}${r1 + 1}:${colLetter}${r2 + 1}`;
        sec.body.append(scopeLine);

        // Summary KPI grid (balanced 3x3 for 9 numeric cards, 4x1 for 4 non-numeric cards — zero orphan!)
        const grid = document.createElement('div');
        grid.className =
          stats.numericCount > 0
            ? 'rs-stats-grid rs-stats-grid-3col'
            : 'rs-stats-grid rs-stats-grid-4col';

        const addMetric = (label: string, value: string): void => {
          const card = document.createElement('div');
          card.className = 'rs-stats-card';
          const lbl = document.createElement('span');
          lbl.className = 'rs-stats-label';
          lbl.textContent = label;
          const val = document.createElement('strong');
          val.className = 'rs-stats-value rs-tabular-nums';
          val.textContent = value;
          card.append(lbl, val);
          grid.append(card);
        };

        addMetric(t('Tổng dòng', 'Total rows', '总行数'), fmtNum(stats.totalRows));
        addMetric(t('Có dữ liệu', 'Non-empty', '非空'), fmtNum(stats.nonEmpty));
        addMetric(t('Trống', 'Empty', '空白'), fmtNum(stats.empty));
        addMetric(t('Duy nhất', 'Unique', '唯一值'), fmtNum(stats.uniqueCount));
        if (stats.numericCount > 0) {
          addMetric(t('Tổng', 'Sum', '求和'), fmtNum(stats.sum));
          addMetric(t('Trung bình', 'Average', '平均值'), fmtNum(stats.average));
          addMetric(t('Trung vị', 'Median', '中位数'), fmtNum(stats.median));
          addMetric(t('Nhỏ nhất', 'Min', '最小值'), fmtNum(stats.min));
          addMetric(t('Lớn nhất', 'Max', '最大值'), fmtNum(stats.max));
        }
        sec.body.append(grid);

        // Type distribution strip
        const rawTypes: readonly (readonly [string, number])[] = [
          [t('Số', 'Numbers', '数值'), stats.numericCount],
          [t('Văn bản', 'Text', '文本'), stats.textCount],
          [t('Logic', 'Booleans', '逻辑值'), stats.boolCount],
          [t('Lỗi', 'Errors', '错误'), stats.errorCount],
        ];
        const typePills = rawTypes.filter(([, count]) => count > 0);

        if (typePills.length > 0) {
          const strip = document.createElement('div');
          strip.className = 'rs-stats-types rs-tabular-nums';
          for (const [label, count] of typePills) {
            const pill = document.createElement('span');
            pill.className = 'rs-stats-type-pill';
            pill.textContent = `${label}: ${count}`;
            strip.append(pill);
          }
          sec.body.append(strip);
        }

        // Top 10 horizontal frequency bar chart
        const chartHead = document.createElement('div');
        chartHead.className = 'rs-stats-chart-head';
        chartHead.textContent = t(
          'Tần suất giá trị (Top 10)',
          'Value frequency (Top 10)',
          '值分布频率（前 10 项）',
        );
        sec.body.append(chartHead);

        if (stats.topValues.length === 0) {
          const emptyNote = document.createElement('p');
          emptyNote.className = 'rs-dialog-note';
          emptyNote.textContent = t(
            'Cột chưa có dữ liệu. Nhập giá trị vào cột để hiển thị biểu đồ tần suất.',
            'Column has no values. Enter data in this column to view frequency distribution.',
            '该列无数据。请输入数据以查看频率分布。',
          );
          sec.body.append(emptyNote);
          return;
        }

        const chart = document.createElement('div');
        chart.className = 'rs-stats-bars';
        const maxCount = Math.max(1, ...stats.topValues.map((v) => v.count));

        for (const item of stats.topValues.slice(0, 10)) {
          const row = document.createElement('div');
          row.className = 'rs-stats-bar-row';

          const labelEl = document.createElement('span');
          labelEl.className = 'rs-stats-bar-label';
          const shownLabel = formatBarLabel(item.value);
          labelEl.textContent = shownLabel;
          labelEl.title = shownLabel;

          const track = document.createElement('div');
          track.className = 'rs-stats-bar-track';
          const fill = document.createElement('div');
          fill.className = 'rs-stats-bar-fill';
          fill.style.width = `${Math.max(4, Math.round((item.count / maxCount) * 100))}%`;
          track.append(fill);

          const metric = document.createElement('span');
          metric.className = 'rs-stats-bar-metric rs-tabular-nums';
          const pctStr = formatNumberForLocale(item.pct, locale, { maxFractionDigits: 1 });
          metric.textContent = `${item.count} (${pctStr}%)`;

          row.append(labelEl, track, metric);
          chart.append(row);
        }

        sec.body.append(chart);
      });

      skipHeaderCb?.addEventListener('change', () => redraw());
    },
    submit() {
      return undefined;
    },
  });
}

export const columnStatsFeature: Feature = {
  id: 'column-stats',
  label: { vi: 'Thống kê dạng cột…', en: 'Column stats…', zh: '列统计信息…' },
  icon: 'chart',
  menu: 'data',
  edits: false,
  isSupported: (backend) => typeof backend.columnStats === 'function',
  run: openColumnStatsDialog,
};
