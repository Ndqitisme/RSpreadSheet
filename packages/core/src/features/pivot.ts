/**
 * Pivot table on a new sheet, written as a `GROUPBY` or `PIVOTBY` formula: it follows the data
 * without being refreshed. Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import { formatRangeAddress } from '../clipboard.js';
import { requireTable } from './data-range.js';
import type { Feature, FeatureHost, Localized } from './feature.js';
import { quoteSheet } from './links.js';

const FUNCTIONS: readonly (readonly [fn: string, name: Localized])[] = [
  ['SUM', { vi: 'Tổng', en: 'Sum', zh: '求和' }],
  ['COUNTA', { vi: 'Đếm', en: 'Count', zh: '计数' }],
  ['AVERAGE', { vi: 'Trung bình', en: 'Average', zh: '平均值' }],
  ['MAX', { vi: 'Lớn nhất', en: 'Max', zh: '最大值' }],
  ['MIN', { vi: 'Nhỏ nhất', en: 'Min', zh: '最小值' }],
];
const NONE = '';

function openPivot(host: FeatureHost): void {
  const table = requireTable(host);
  if (!table) return;
  const { backend, sheet } = host;
  const range = table.wider ?? table.range;
  const { columns } = backend.describeData!(sheet, range);
  if (columns.some((c) => !c.title)) {
    host.notify(
      host.say({
        vi: 'Nhập tiêu đề cho mọi cột của bảng, sau đó chạy lại lệnh.',
        en: 'Give every column of the data a title, then run the command again.',
        zh: '请为数据表的每一列输入标题，然后重新执行该命令。',
      }),
    );
    return;
  }

  const fields = columns.map((c, i): [string, string] => [String(i), c.title]);
  const none: [string, string] = [NONE, host.say({ vi: '(Không chọn)', en: '(None)', zh: '（无）' })];
  let rows!: HTMLSelectElement;
  let subRows!: HTMLSelectElement;
  let across!: HTMLSelectElement;
  let values!: HTMLSelectElement;
  let fn!: HTMLSelectElement;

  host.openDialog({
    title: host.say({ vi: 'Bảng tổng hợp', en: 'Pivot table', zh: '数据透视表' }),
    okLabel: host.say({ vi: 'Tạo', en: 'Create', zh: '创建' }),
    build(form) {
      form.note(`${host.say({ vi: 'Dữ liệu', en: 'Data', zh: '数据' })}: ${formatRangeAddress(range)}`);
      const isText = columns.findIndex((c) => c.kind === 'text');
      form.row((row) => {
        rows = row.select(host.say({ vi: 'Dòng', en: 'Rows', zh: '行' }), fields, String(Math.max(0, isText)));
        subRows = row.select(host.say({ vi: 'Dòng, cấp thứ hai', en: 'Rows, second level', zh: '二级行字段' }), [none, ...fields]);
      });
      across = form.select(host.say({ vi: 'Cột', en: 'Columns', zh: '列' }), [none, ...fields]);
      const lastNumber = columns.map((c) => c.kind).lastIndexOf('number');
      form.row((row) => {
        values = row.select(
          host.say({ vi: 'Giá trị', en: 'Values', zh: '值' }),
          fields,
          String(lastNumber < 0 ? columns.length - 1 : lastNumber),
        );
        fn = row.select(
          host.say({ vi: 'Cách tính', en: 'Summarize by', zh: '汇总方式' }),
          FUNCTIONS.map(([id, name]) => [id, host.say(name)]),
          lastNumber < 0 ? 'COUNTA' : 'SUM',
        );
      });
    },
    submit() {
      const keys = [rows.value, subRows.value, across.value].filter((key) => key !== NONE);
      if (new Set(keys).size < keys.length) {
        return host.say({
          vi: 'Chọn mỗi cột dữ liệu một lần cho Dòng và Cột.',
          en: 'Use each data column once in Rows and Columns.',
          zh: '每个数据列在“行”和“列”中仅可选择一次。',
        });
      }
      const source = quoteSheet(backend.listSheets()[sheet]!.name);
      const column = (field: string): CellRange => {
        const col = range.startCol + Number(field);
        return { ...range, startCol: col, endCol: col };
      };
      const ref = (field: string): string =>
        `${source}!${formatRangeAddress(column(field)).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`;
      const separator = host.locale === 'vi-VN' ? ';' : ',';
      const call = (name: string, ...args: readonly (string | number)[]): string => `${name}(${args.join(separator)})`;
      const blank = `"${host.say({ vi: '(trống)', en: '(blank)', zh: '（空白）' })}"`;
      const key = (field: string): string => call('IF', `${ref(field)}=""`, blank, ref(field));

      const rowKeys = subRows.value === NONE ? key(rows.value) : call('HSTACK', key(rows.value), key(subRows.value));
      const TITLES_SHOWN = 3;
      const totals = subRows.value === NONE ? 1 : 2;
      const formula =
        across.value === NONE
          ? call('GROUPBY', rowKeys, ref(values.value), fn.value, TITLES_SHOWN, totals)
          : call('PIVOTBY', rowKeys, key(across.value), ref(values.value), fn.value, TITLES_SHOWN, totals);

      const format = (field: string): string | undefined => {
        const { style } = backend.getCellSnapshot(sheet, range.startRow + 1, column(field).startCol);
        return style.numberFormatCode;
      };
      host.edit((b) => {
        const target = b.addSheet(nextName(host));
        b.setCellInput(target, 0, 0, `=${formula}`);
        const end = b.getLastUsedCell(target);
        const style = (area: Partial<CellRange>, patch: Parameters<typeof b.setRangeStyle>[2]): void =>
          b.setRangeStyle(target, { startRow: 0, startCol: 0, endRow: end.row, endCol: end.col, ...area }, patch);
        const labels = subRows.value === NONE ? 1 : 2;
        const formats: [string, Partial<CellRange>][] = [
          [rows.value, { startRow: 1, endCol: 0 }],
          [subRows.value, { startRow: 1, startCol: 1, endCol: 1 }],
          [across.value, { startCol: labels, endRow: 0 }],
          [fn.value === 'COUNTA' ? NONE : values.value, { startRow: 1, startCol: labels }],
        ];
        for (const [field, area] of formats) {
          const numberFormatCode = field === NONE ? undefined : format(field);
          if (numberFormatCode) style(area, { numberFormatCode });
        }
        style({ endRow: 0 }, { bold: true });
        style({ startCol: labels, endRow: 0 }, { hAlign: 'right' });
        for (let col = 0; col <= end.col; col += 1) b.autoFitColumn(target, col);
        b.setActiveSheetIndex(target);
      });
      host.select({ startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
    },
  });
}

function nextName(host: FeatureHost): string {
  const base = host.say({ vi: 'Tổng hợp', en: 'Pivot', zh: '透视表' });
  const taken = new Set(host.backend.listSheets().map((s) => s.name.toLowerCase()));
  for (let n = 1; ; n += 1) {
    const name = `${base} ${n}`;
    if (!taken.has(name.toLowerCase())) return name;
  }
}

export const pivot: Feature = {
  id: 'pivot',
  label: { vi: 'Bảng tổng hợp…', en: 'Pivot Table…', zh: '数据透视表…' },
  icon: 'table',
  menu: 'insert',
  edits: true,
  isSupported: (backend) => Boolean(backend.describeData),
  run: openPivot,
};
