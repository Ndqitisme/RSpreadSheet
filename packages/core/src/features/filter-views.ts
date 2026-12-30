/**
 * Local Filter Views dialog: create, apply, exit, and delete per-viewer Filter Views
 * without broadcasting AutoFilter changes to collaborative LAN peers.
 * Licensed under MIT OR Apache-2.0.
 */

import { colIndexToLetters, formatRangeAddress } from '../clipboard.js';
import { resolveDataTargetRange } from './data-cleanup.js';
import type { FeatureHost } from './feature.js';
import { FILTER_PERIODS } from './period-names.js';

export function openFilterViewsDialog(host: FeatureHost): void {
  const { backend, sheet, locale } = host;
  const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
  const targetRange = resolveDataTargetRange(host);

  const colOptions: (readonly [string, string])[] = [];
  for (let c = targetRange.startCol; c <= targetRange.endCol; c++) {
    const header = backend.getCellSnapshot(sheet, targetRange.startRow, c).displayText;
    const letter = colIndexToLetters(c);
    colOptions.push([String(c), header ? `${letter} — ${header}` : t(`Cột ${letter}`, `Column ${letter}`, `列 ${letter}`)]);
  }

  host.openDialog({
    title: t('Chế độ xem bộ lọc', 'Filter views', '筛选视图'),
    okLabel: host.messages.close,
    cancel: false,
    widthPx: 500,
    build(form) {
      form.note(
        t(
          'Chế độ xem bộ lọc chỉ áp dụng cục bộ trên màn hình của bạn và không ảnh hưởng người dùng khác.',
          'Filter views apply locally on your screen without affecting other collaborators.',
          '筛选视图仅在本地屏幕生效，不影响其他协作者。',
        ),
      );

      let redrawList!: () => void;

      // Section 1: Create & apply a new Filter View
      const createForm = form.group();
      createForm.element.classList.add('rs-fv-create-box');

      const existingCount = backend.listFilterViews!(sheet).length;
      const nameInput = createForm.form.text(
        t('Tên chế độ xem mới', 'New filter view name', '新筛选视图名称'),
        t(`Chế độ xem ${existingCount + 1}`, `Filter view ${existingCount + 1}`, `筛选视图 ${existingCount + 1}`),
        60,
      );

      let colSelect!: HTMLSelectElement;
      let opSelect!: HTMLSelectElement;
      let valueInput!: HTMLInputElement;
      createForm.form.row((row) => {
        colSelect = row.select(t('Cột lọc', 'Filter column', '筛选列'), colOptions, colOptions[0]?.[0]);
        opSelect = row.select(
          t('Điều kiện', 'Condition', '条件'),
          [
            ['contains', t('Chứa', 'Contains', '包含')],
            ['equal', t('Bằng', 'Equals', '等于')],
            ['notEqual', t('Khác', 'Does not equal', '不等于')],
            ['greaterThan', t('Lớn hơn', 'Greater than', '大于')],
            ['lessThan', t('Nhỏ hơn', 'Less than', '小于')],
            ['notBlank', t('Không trống', 'Not blank', '非空')],
            ['blank', t('Trống', 'Blank', '空白')],
            ...FILTER_PERIODS.map(([period, name]) => [period, host.say(name)] as const),
          ],
          'contains',
        );
      });
      // Periods are for columns of dates.
      const periods = Array.from(opSelect.options).slice(-FILTER_PERIODS.length);
      const isPeriod = (): boolean => periods.some((option) => option.value === opSelect.value);
      const dataColumns = backend.describeData?.(sheet, targetRange).columns;
      const offerPeriods = (): void => {
        const dated = dataColumns?.[Number(colSelect.value) - targetRange.startCol]?.kind === 'date';
        if (!dated && isPeriod()) opSelect.value = 'contains';
        for (const option of periods) option.hidden = option.disabled = !dated;
      };

      valueInput = createForm.form.text(
        t(
          'Giá trị lọc (để trống để lưu phạm vi không lọc)',
          'Filter value (leave empty to save unfiltered view)',
          '筛选值（留空则保存未筛选视图）',
        ),
        '',
      );
      const syncValue = (): void => {
        valueInput.disabled = opSelect.value === 'blank' || opSelect.value === 'notBlank' || isPeriod();
      };
      opSelect.addEventListener('change', syncValue);
      colSelect.addEventListener('change', () => {
        offerPeriods();
        syncValue();
      });
      offerPeriods();

      const rangeHint = document.createElement('div');
      rangeHint.className = 'rs-fv-range-hint rs-tabular-nums';
      rangeHint.textContent = t(
        `Phạm vi: ${formatRangeAddress(targetRange, locale)}`,
        `Range: ${formatRangeAddress(targetRange, locale)}`,
        `范围：${formatRangeAddress(targetRange, locale)}`,
      );
      createForm.element.append(rangeHint);

      createForm.form.button(t('Lưu và áp dụng', 'Save and apply', '保存并应用'), () => {
        const viewName = nameInput.value.trim() || t('Chế độ xem bộ lọc', 'Filter view', '筛选视图');
        const col = Number(colSelect.value);
        const op = opSelect.value;
        const val = valueInput.value.trim();
        const criteria =
          op === 'blank'
            ? [{ col, values: [] as string[], includeBlanks: true }]
            : op === 'notBlank'
              ? [{ col, op: 'notEqual', value: '' }]
              : isPeriod()
                ? [{ col, op }]
                : val.length > 0
                  ? [{ col, op, value: val }]
                  : [];
        const saved = backend.saveLocalFilterView!(
          sheet,
          viewName,
          targetRange,
          JSON.stringify(criteria),
        );
        backend.applyLocalFilterView!(sheet, saved.id);
        host.syncViewState?.();
        const nextViewIndex = (backend.listFilterViews?.(sheet).length ?? 0) + 1;
        nameInput.value = t(
          `Chế độ xem ${nextViewIndex}`,
          `Filter view ${nextViewIndex}`,
          `筛选视图 ${nextViewIndex}`,
        );
        valueInput.value = '';
        redrawList();
      });

      // Section 2: Saved Filter Views list
      redrawList = form.section((sec) => {
        const views = backend.listFilterViews!(sheet);
        const listHead = document.createElement('div');
        listHead.className = 'rs-stats-chart-head';
        listHead.textContent = t(
          `Chế độ xem đã lưu (${views.length})`,
          `Saved filter views (${views.length})`,
          `已保存的筛选视图 (${views.length})`,
        );
        sec.body.append(listHead);

        if (views.length === 0) {
          const empty = document.createElement('p');
          empty.className = 'rs-dialog-note';
          empty.textContent = t(
            'Nhập tên và điều kiện ở trên, sau đó bấm "Lưu và áp dụng" để tạo chế độ xem bộ lọc.',
            'Enter a name and condition above, then click "Save and apply" to create a filter view.',
            '请在上方输入名称和条件，然后点击“保存并应用”创建筛选视图。',
          );
          sec.body.append(empty);
          return;
        }

        const list = document.createElement('div');
        list.className = 'rs-fv-list';

        for (const view of views) {
          const row = document.createElement('div');
          row.className = 'rs-fv-row';
          row.dataset['active'] = view.active ? 'true' : 'false';

          const info = document.createElement('div');
          info.className = 'rs-fv-info';
          const titleLine = document.createElement('div');
          titleLine.className = 'rs-fv-title-line';
          const title = document.createElement('strong');
          title.textContent = view.name;
          titleLine.append(title);
          if (view.active) {
            const badge = document.createElement('span');
            badge.className = 'rs-fv-active-badge';
            badge.textContent = t('Đang bật', 'Active', '已启用');
            titleLine.append(badge);
          }

          const meta = document.createElement('span');
          meta.className = 'rs-fv-meta rs-tabular-nums';
          meta.textContent = t(
            `${view.criteriaCount} điều kiện · ẩn ${view.hiddenCount} dòng`,
            `${view.criteriaCount} criteria · ${view.hiddenCount} rows hidden`,
            `${view.criteriaCount} 个条件 · 已隐藏 ${view.hiddenCount} 行`,
          );
          info.append(titleLine, meta);

          const actions = document.createElement('div');
          actions.className = 'rs-fv-actions';

          const toggleBtn = document.createElement('button');
          toggleBtn.type = 'button';
          toggleBtn.className = view.active ? 'rs-btn rs-btn-secondary' : 'rs-btn rs-btn-primary';
          toggleBtn.textContent = view.active ? t('Thoát', 'Exit', '退出') : t('Áp dụng', 'Apply', '应用');
          toggleBtn.addEventListener('click', () => {
            if (view.active) backend.exitLocalFilterView!(sheet);
            else backend.applyLocalFilterView!(sheet, view.id);
            host.syncViewState?.();
            redrawList();
          });

          const delBtn = document.createElement('button');
          delBtn.type = 'button';
          delBtn.className = 'rs-btn rs-btn-secondary';
          delBtn.textContent = t('Xóa', 'Delete', '删除');
          delBtn.addEventListener('click', () => {
            backend.deleteLocalFilterView!(sheet, view.id);
            host.syncViewState?.();
            redrawList();
          });

          actions.append(toggleBtn, delBtn);
          row.append(info, actions);
          list.append(row);
        }

        sec.body.append(list);
      });
    },
    submit() {
      return undefined;
    },
  });
}
