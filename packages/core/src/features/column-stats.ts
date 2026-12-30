/**
 * Column Stats modal: summary KPI grid (Total rows, Non-empty, Empty, Unique, Sum, Average,
 * Median, Min, Max) + proportional horizontal Top-10 frequency bar chart (Light & Dark, 800×600).
 * Licensed under MIT OR Apache-2.0.
 */

import {
  colIndexToLetters,
  formatNumberForLocale,
  normalizeRange,
  tryParseLocaleNumber,
} from '../clipboard.js';
import type { Feature, FeatureHost } from './feature.js';

export function openColumnStatsDialog(host: FeatureHost): void {
  const { backend, locale } = host;
  const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
  const isViLocale = locale.toLowerCase().startsWith('vi');

  const computeBounds = () => {
    const curSheet = host.sheet;
    const curCol = host.activeCell.col;
    const curLetter = colIndexToLetters(curCol);
    const norm = normalizeRange(host.selection);
    const last = backend.getLastUsedCell(curSheet);
    const isSingle = norm.startRow === norm.endRow && norm.startCol === norm.endCol;
    const baseStartRow = isSingle ? 0 : norm.startRow;
    const baseEndRow = isSingle
      ? Math.max(0, last.row)
      : Math.min(norm.endRow, Math.max(norm.startRow, last.row));
    const headerGuess =
      baseStartRow === 0 &&
      baseEndRow > 0 &&
      backend.getCellSnapshot(curSheet, 0, curCol).valueKind === 'text';
    return { curSheet, curCol, curLetter, baseStartRow, baseEndRow, headerGuess };
  };

  const init = computeBounds();

  const fmtNum = (val: number | null): string =>
    val === null
      ? '—'
      : formatNumberForLocale(val, locale, { useGrouping: true, maxFractionDigits: 4 });

  const formatBarLabel = (raw: string): string => {
    if (!raw) return host.messages.blankValue;
    const trimmed = raw.trim();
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

  let unsubSelection: (() => void) | null = null;

  host.openDialog({
    title: t(`Thống kê cột ${init.curLetter}`, `Column ${init.curLetter} stats`, `列 ${init.curLetter} 统计`),
    literalTitle: true,
    okLabel: host.messages.close,
    cancel: false,
    dock: 'right',
    widthPx: 380,
    onDispose: () => {
      unsubSelection?.();
      unsubSelection = null;
    },
    build(form) {
      const skipHeaderCb = form.check(
        t('Bỏ qua dòng tiêu đề đầu tiên', 'Ignore first header row', '忽略首行标题'),
        init.headerGuess,
      );
      let userToggledHeader = false;

      const redraw = form.section((sec) => {
        const b = computeBounds();
        if (!userToggledHeader) {
          skipHeaderCb.checked = b.headerGuess;
        }
        skipHeaderCb.parentElement!.hidden = b.baseEndRow <= b.baseStartRow;
        let dialogEl: HTMLElement | null = sec.body;
        while (dialogEl && !dialogEl.classList?.contains('rs-dialog')) {
          dialogEl = dialogEl.parentElement;
        }
        const headTitleEl = dialogEl?.querySelector('.rs-dialog-head')?.children?.[0] as
          | HTMLElement
          | undefined;
        const nextTitle = t(
          `Thống kê cột ${b.curLetter}`,
          `Column ${b.curLetter} stats`,
          `列 ${b.curLetter} 统计`,
        );
        if (dialogEl) dialogEl.setAttribute('aria-label', nextTitle);
        if (headTitleEl) headTitleEl.textContent = nextTitle;

        const r1 =
          skipHeaderCb.checked && b.baseEndRow > b.baseStartRow
            ? Math.min(b.baseEndRow, b.baseStartRow + 1)
            : b.baseStartRow;
        const r2 = b.baseEndRow;
        const stats = backend.columnStats!(b.curSheet, b.curCol, r1, r2);

        const scopeLine = document.createElement('div');
        scopeLine.className = 'rs-stats-scope rs-tabular-nums';
        const headerTitle = backend.getCellSnapshot(b.curSheet, b.baseStartRow, b.curCol).displayText;
        scopeLine.textContent =
          headerTitle && skipHeaderCb.checked && b.baseEndRow > b.baseStartRow
            ? `${headerTitle} (${b.curLetter}${r1 + 1}:${b.curLetter}${r2 + 1})`
            : `${b.curLetter}${r1 + 1}:${b.curLetter}${r2 + 1}`;
        sec.body.append(scopeLine);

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

        // Numeric tie-break sort (`1.000.000` < `1.500.000` < `10.000.000`) when counts are equal
        const sortedTop = stats.topValues
          .slice()
          .sort((a, b) => {
            if (b.count !== a.count) return b.count - a.count;
            const na = tryParseLocaleNumber(a.value, locale, isViLocale);
            const nb = tryParseLocaleNumber(b.value, locale, isViLocale);
            if (na !== null && nb !== null) return na.value - nb.value;
            return a.value.localeCompare(b.value, locale);
          })
          .slice(0, 10);

        const chart = document.createElement('div');
        chart.className = 'rs-stats-bars';
        const maxCount = Math.max(1, ...sortedTop.map((v) => v.count));

        for (const item of sortedTop) {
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

      skipHeaderCb.addEventListener('change', () => {
        userToggledHeader = true;
        redraw();
      });

      let lastCol = init.curCol;
      let lastSheet = init.curSheet;
      unsubSelection =
        host.subscribeSelectionChange?.(() => {
          if (host.sheet !== lastSheet || host.activeCell.col !== lastCol) {
            lastSheet = host.sheet;
            lastCol = host.activeCell.col;
            userToggledHeader = false;
          }
          redraw();
        }) ?? null;
    },
    submit() {
      return undefined;
    },
  });
}

export const columnStatsFeature: Feature = {
  id: 'column-stats',
  label: { vi: 'Thống kê cột…', en: 'Column stats…', zh: '列统计信息…' },
  icon: 'chart',
  menu: 'data',
  edits: false,
  isSupported: (backend) => typeof backend.columnStats === 'function',
  run: openColumnStatsDialog,
};
