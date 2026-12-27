/**
 * Smart Data Cleanup & Randomize commands (Google Sheets-style Data menu tools):
 * - Cleanup suggestions… (live inspection modal + 1-click Clean + live recount)
 * - Trim whitespace
 * - Convert text to numbers
 * - Change case… (UPPER / lower / Title / Sentence)
 * - Remove blank rows
 * - Randomize range
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { ChangeCaseMode, SheetBackend } from '../backend.js';
import { formatRangeAddress, normalizeRange } from '../clipboard.js';
import { editFromDialog } from './data-range.js';
import type { Feature, FeatureHost } from './feature.js';

/** Resolves the working range: multi-cell selection clipped to used bounds, or current region / used block for 1 cell. */
export function resolveDataTargetRange(host: FeatureHost): CellRange {
  const { backend, sheet, selection, activeCell } = host;
  const norm = normalizeRange(selection);
  const last = backend.getLastUsedCell(sheet);
  const isSingle = norm.startRow === norm.endRow && norm.startCol === norm.endCol;
  if (isSingle) {
    if (typeof backend.getCurrentRegion === 'function') {
      const region = backend.getCurrentRegion(sheet, activeCell.row, activeCell.col);
      if (region.endRow > region.startRow || region.endCol > region.startCol) {
        return region;
      }
    }
    return {
      startRow: 0,
      startCol: 0,
      endRow: Math.max(norm.endRow, last.row),
      endCol: Math.max(norm.endCol, last.col),
    };
  }
  const metrics = backend.getSheetMetrics(sheet);
  return {
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow:
      norm.endRow >= metrics.rowCount - 1
        ? Math.max(norm.startRow, last.row)
        : norm.endRow,
    endCol:
      norm.endCol >= metrics.colCount - 1
        ? Math.max(norm.startCol, last.col)
        : norm.endCol,
  };
}

export function runTrimWhitespace(host: FeatureHost): void {
  const range = resolveDataTargetRange(host);
  const res = host.edit((b) => b.trimWhitespace!(host.sheet, range));
  if (!res) return;
  host.notify(
    res.trimmedCells > 0
      ? host.say({
          vi: `Đã cắt khoảng trắng ở ${res.trimmedCells} ô.`,
          en: `Trimmed whitespace in ${res.trimmedCells} cells.`,
          zh: `已清除 ${res.trimmedCells} 个单元格的多余空格。`,
        })
      : host.say({
          vi: 'Không có ô chứa khoảng trắng thừa trong phạm vi.',
          en: 'No cells with extra whitespace found in range.',
          zh: '所选范围内无包含多余空格的单元格。',
        }),
  );
}

export function runConvertTextToNumbers(host: FeatureHost): void {
  const range = resolveDataTargetRange(host);
  const res = host.edit((b) => b.convertTextToNumbers!(host.sheet, range));
  if (!res) return;
  host.notify(
    res.convertedCells > 0
      ? host.say({
          vi: `Đã chuyển ${res.convertedCells} ô văn bản thành số.`,
          en: `Converted ${res.convertedCells} text cells to numbers.`,
          zh: `已将 ${res.convertedCells} 个文本单元格转换为数值。`,
        })
      : host.say({
          vi: 'Không có số lưu dạng văn bản trong phạm vi.',
          en: 'No text-formatted numbers found in range.',
          zh: '所选范围内无以文本格式存储的数字。',
        }),
  );
}

export function openChangeCaseDialog(host: FeatureHost, explicitRange?: CellRange, onApplied?: () => void): void {
  const range = explicitRange ?? resolveDataTargetRange(host);
  const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
  let modeChoice!: { readonly value: string };

  host.openDialog({
    title: t('Đổi kiểu chữ', 'Change case', '更改大小写'),
    widthPx: 380,
    build(form) {
      form.note(
        t(
          `Phạm vi áp dụng: ${formatRangeAddress(range, host.locale)}`,
          `Target range: ${formatRangeAddress(range, host.locale)}`,
          `目标范围：${formatRangeAddress(range, host.locale)}`,
        ),
      );
      modeChoice = form.choice(
        t('Chọn kiểu chữ', 'Select letter case', '选择大小写格式'),
        [
          ['upper', t('CHỮ HOA', 'UPPERCASE', '全部大写')],
          ['lower', t('chữ thường', 'lowercase', '全部小写')],
          ['title', t('Viết Hoa Đầu Từ', 'Title Case', '每个词首字母大写')],
          ['sentence', t('Viết hoa đầu câu', 'Sentence case', '句首字母大写')],
        ],
        'title',
      );
    },
    submit() {
      const mode = modeChoice.value as ChangeCaseMode;
      const res = editFromDialog(host, (b) => b.changeCase!(host.sheet, range, mode));
      if (!res) return;
      onApplied?.();
      host.notify(
        res.changedCells > 0
          ? t(
              `Đã đổi kiểu chữ ở ${res.changedCells} ô.`,
              `Changed letter case in ${res.changedCells} cells.`,
              `已更改 ${res.changedCells} 个单元格的大小写。`,
            )
          : t(
              'Không có ô văn bản cần đổi kiểu chữ.',
              'No text cells required case conversion.',
              '无需要更改大小写的文本单元格。',
            ),
      );
    },
  });
}

export function runRemoveBlankRows(host: FeatureHost): void {
  const range = resolveDataTargetRange(host);
  const res = host.edit((b) => b.removeBlankRows!(host.sheet, range));
  if (!res) return;
  host.notify(
    res.removedRows > 0
      ? host.say({
          vi: `Đã xóa ${res.removedRows} dòng trống.`,
          en: `Removed ${res.removedRows} blank rows.`,
          zh: `已删除 ${res.removedRows} 个空行。`,
        })
      : host.say({
          vi: 'Không có dòng trống trong phạm vi.',
          en: 'No blank rows found in range.',
          zh: '所选范围内无空行。',
        }),
  );
}

export function runRandomizeRange(host: FeatureHost): void {
  const range = resolveDataTargetRange(host);
  if (range.endRow <= range.startRow) {
    host.notify(
      host.say({
        vi: 'Chọn ít nhất 2 dòng dữ liệu để đặt ngẫu nhiên.',
        en: 'Select at least 2 rows of data to randomize.',
        zh: '请至少选择 2 行数据以随机排序。',
      }),
    );
    return;
  }
  const seed = (Date.now() ^ Math.floor(Math.random() * 0xffffffff)) >>> 0;
  const res = host.edit((b) => b.randomizeRange!(host.sheet, range, seed));
  if (!res) return;
  host.notify(
    res.shuffledRows > 0
      ? host.say({
          vi: `Đã xáo trộn ngẫu nhiên ${res.shuffledRows} dòng.`,
          en: `Shuffled ${res.shuffledRows} rows randomly.`,
          zh: `已随机打乱 ${res.shuffledRows} 行。`,
        })
      : host.say({
          vi: 'Không thể xáo trộn phạm vi đang chọn.',
          en: 'Could not randomize the selected range.',
          zh: '无法对所选范围进行随机排序。',
        }),
  );
}

/** Determines whether `range.startRow` is a table header row that inconsistent-case cleanup must preserve. */
function shouldSkipHeaderForCaseCleanup(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
  targetCols: readonly number[],
  locale: string,
): boolean {
  if (range.endRow <= range.startRow) return false;
  let topHasText = false;
  let styleDiffers = false;
  let otherColHasNonTextBelow = false;

  for (let c = range.startCol; c <= range.endCol; c++) {
    const top = backend.getCellSnapshot(sheet, range.startRow, c);
    const below = backend.getCellSnapshot(sheet, range.startRow + 1, c);
    if (top.valueKind === 'text' && top.displayText.trim().length > 0) {
      topHasText = true;
      if (below.valueKind === 'number' || below.valueKind === 'boolean') {
        otherColHasNonTextBelow = true;
      }
    }
    if (
      Boolean(top.style.bold) !== Boolean(below.style.bold) ||
      (top.style.bgColor ?? '') !== (below.style.bgColor ?? '') ||
      (top.style.fgColor ?? '') !== (below.style.fgColor ?? '') ||
      Boolean(top.style.borders?.bottom) !== Boolean(below.style.borders?.bottom)
    ) {
      styleDiffers = true;
    }
  }
  if (!topHasText) return false;

  // If a cell in `startRow` repeats case-insensitively in data rows below, it is data, not a header.
  for (const c of targetCols) {
    const top = backend.getCellSnapshot(sheet, range.startRow, c);
    if (top.valueKind !== 'text') continue;
    const topKey = top.displayText.trim().toLocaleLowerCase(locale);
    if (!topKey) continue;
    for (let r = range.startRow + 1; r <= range.endRow; r++) {
      const cell = backend.getCellSnapshot(sheet, r, c);
      if (cell.valueKind === 'text' && cell.displayText.trim().toLocaleLowerCase(locale) === topKey) {
        return false;
      }
    }
  }

  return styleDiffers || otherColHasNonTextBelow;
}

export function openCleanupSuggestionsDialog(host: FeatureHost): void {
  let activeRange = resolveDataTargetRange(host);
  const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
  let statusBanner: HTMLParagraphElement | null = null;

  host.openDialog({
    title: t('Gợi ý dọn dẹp', 'Cleanup suggestions', '清理建议'),
    okLabel: host.messages.close,
    cancel: false,
    widthPx: 500,
    build(form) {
      form.note(
        t(
          `Phạm vi quét: ${formatRangeAddress(activeRange, host.locale)}`,
          `Scanned range: ${formatRangeAddress(activeRange, host.locale)}`,
          `扫描范围：${formatRangeAddress(activeRange, host.locale)}`,
        ),
      );
      statusBanner = document.createElement('p');
      statusBanner.className = 'rs-cleanup-feedback';
      statusBanner.setAttribute('role', 'status');
      statusBanner.hidden = true;
      form.body.append(statusBanner);

      const redraw = form.section((sec) => {
        const range = activeRange;
        const stats = host.backend.inspectCleanupSuggestions!(host.sheet, range);
        const totalIssues =
          stats.duplicateRows +
          stats.whitespaceCells +
          stats.textNumberCells +
          stats.blankRows +
          stats.inconsistentCaseCols;

        const meta = document.createElement('div');
        meta.className = 'rs-cleanup-meta rs-tabular-nums';
        meta.textContent = t(
          `Đã quét ${stats.scannedRows} dòng × ${stats.scannedCols} cột`,
          `Scanned ${stats.scannedRows} rows × ${stats.scannedCols} columns`,
          `已扫描 ${stats.scannedRows} 行 × ${stats.scannedCols} 列`,
        );
        sec.body.append(meta);

        if (totalIssues === 0) {
          const clean = document.createElement('div');
          clean.className = 'rs-cleanup-clean';
          clean.textContent = t(
            'Dữ liệu đã sạch. Không phát hiện lỗi định dạng hoặc trùng lặp trong phạm vi.',
            'Data is clean. No cleanup issues detected in range.',
            '数据已整洁。所选范围内未发现清理问题。',
          );
          sec.body.append(clean);
          return;
        }

        const list = document.createElement('div');
        list.className = 'rs-cleanup-list';

        const addRow = (
          key: string,
          title: string,
          detail: string,
          count: number,
          canRun: boolean,
          onClean: () => string | void,
          badgeLabel?: string,
        ): void => {
          const row = document.createElement('div');
          row.className = 'rs-cleanup-row';
          row.dataset['cleanupKind'] = key;

          const info = document.createElement('div');
          info.className = 'rs-cleanup-info';
          const heading = document.createElement('strong');
          heading.textContent = title;
          const sub = document.createElement('span');
          sub.textContent = detail;
          info.append(heading, sub);

          const right = document.createElement('div');
          right.className = 'rs-cleanup-actions';
          const badge = document.createElement('span');
          badge.className = 'rs-cleanup-count rs-tabular-nums';
          badge.dataset['zero'] = count === 0 ? 'true' : 'false';
          badge.textContent = badgeLabel ?? String(count);

          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'rs-btn rs-btn-secondary';
          btn.textContent = t('Dọn ngay', 'Clean', '立即清理');
          btn.disabled = count === 0 || !canRun;
          btn.addEventListener('click', () => {
            const feedback = onClean();
            if (feedback && statusBanner) {
              statusBanner.textContent = feedback;
              statusBanner.hidden = false;
            }
            redraw();
          });

          right.append(badge, btn);
          row.append(info, right);
          list.append(row);
        };

        const cols = Array.from(
          { length: range.endCol - range.startCol + 1 },
          (_, i) => range.startCol + i,
        );

        addRow(
          'duplicates',
          t('Dòng trùng lặp', 'Duplicate rows', '重复行'),
          t(
            'Giữ dòng đầu tiên, xóa các dòng trùng lặp phía dưới.',
            'Keep the first occurrence and remove duplicate rows.',
            '保留首次出现的行，删除后续重复行。',
          ),
          stats.duplicateRows,
          typeof host.backend.removeDuplicates === 'function',
          () => {
            const removed = host.edit((b) => b.removeDuplicates!(host.sheet, range, cols)) ?? 0;
            return t(
              `Đã xóa ${removed} dòng trùng lặp.`,
              `Removed ${removed} duplicate rows.`,
              `已删除 ${removed} 个重复行。`,
            );
          },
        );

        addRow(
          'whitespace',
          t('Khoảng trắng thừa', 'Extra whitespace', '多余空格'),
          t(
            'Cắt khoảng trắng đầu, cuối và khoảng trắng lặp giữa các từ.',
            'Trim leading, trailing, and repeated spaces.',
            '清除首尾及词间重复空格。',
          ),
          stats.whitespaceCells,
          typeof host.backend.trimWhitespace === 'function',
          () => {
            const res = host.edit((b) => b.trimWhitespace!(host.sheet, range));
            const n = res?.trimmedCells ?? 0;
            return t(
              `Đã cắt khoảng trắng ở ${n} ô.`,
              `Trimmed whitespace in ${n} cells.`,
              `已清除 ${n} 个单元格的多余空格。`,
            );
          },
        );

        addRow(
          'text-numbers',
          t('Số lưu dạng văn bản', 'Text stored as numbers', '以文本格式存储的数字'),
          t(
            'Chuyển chuỗi số về đúng kiểu số để tính toán công thức.',
            'Convert numeric text strings into real numbers.',
            '将数字文本转换为真实数值以便公式计算。',
          ),
          stats.textNumberCells,
          typeof host.backend.convertTextToNumbers === 'function',
          () => {
            const res = host.edit((b) => b.convertTextToNumbers!(host.sheet, range));
            const n = res?.convertedCells ?? 0;
            return t(
              `Đã chuyển ${n} ô văn bản thành số.`,
              `Converted ${n} text cells to numbers.`,
              `已将 ${n} 个文本单元格转换为数值。`,
            );
          },
        );

        addRow(
          'blank-rows',
          t('Dòng trống', 'Blank rows', '空行'),
          t(
            'Xóa các dòng trống hoàn toàn nằm xen kẽ trong phạm vi.',
            'Remove completely blank rows inside the range.',
            '删除范围内完全为空的行。',
          ),
          stats.blankRows,
          typeof host.backend.removeBlankRows === 'function',
          () => {
            const res = host.edit((b) => b.removeBlankRows!(host.sheet, range));
            const n = res?.removedRows ?? 0;
            if (n > 0) {
              activeRange = {
                ...activeRange,
                endRow: Math.max(activeRange.startRow, activeRange.endRow - n),
              };
            }
            return t(
              `Đã xóa ${n} dòng trống.`,
              `Removed ${n} blank rows.`,
              `已删除 ${n} 个空行。`,
            );
          },
        );

        const caseColsLabel =
          stats.inconsistentCaseCols > 0
            ? t(
                `${stats.inconsistentCaseCols} cột`,
                `${stats.inconsistentCaseCols} ${stats.inconsistentCaseCols === 1 ? 'col' : 'cols'}`,
                `${stats.inconsistentCaseCols} 列`,
              )
            : '0';

        addRow(
          'case',
          t('Kiểu chữ không đồng nhất', 'Inconsistent letter case', '大小写不一致'),
          t(
            'Chuẩn hóa kiểu chữ (Viết Hoa Đầu Từ) ở các cột có chữ không đồng nhất, giữ nguyên tiêu đề.',
            'Normalize flagged columns to Title Case while preserving headers.',
            '将大小写不一致的列规范为词首大写，并保留标题行。',
          ),
          stats.inconsistentCaseCols,
          typeof host.backend.changeCase === 'function',
          () => {
            const flagged =
              stats.inconsistentCaseColIndices && stats.inconsistentCaseColIndices.length > 0
                ? stats.inconsistentCaseColIndices.filter((c) => c >= range.startCol && c <= range.endCol)
                : cols;
            const skipHeader = shouldSkipHeaderForCaseCleanup(
              host.backend,
              host.sheet,
              range,
              flagged,
              host.locale,
            );
            const dataStartRow = skipHeader ? Math.min(range.endRow, range.startRow + 1) : range.startRow;
            const totalChanged =
              host.edit((b) => {
                let sum = 0;
                for (const col of flagged) {
                  const res = b.changeCase!(
                    host.sheet,
                    { startRow: dataStartRow, startCol: col, endRow: range.endRow, endCol: col },
                    'title',
                  );
                  sum += res.changedCells;
                }
                return sum;
              }) ?? 0;
            return t(
              `Đã chuẩn hóa kiểu chữ ở ${totalChanged} ô.`,
              `Normalized letter case in ${totalChanged} cells.`,
              `已规范 ${totalChanged} 个单元格的大小写。`,
            );
          },
          caseColsLabel,
        );

        sec.body.append(list);
      });
    },
    submit() {
      return undefined;
    },
  });
}

export const cleanupSuggestions: Feature = {
  id: 'cleanup-suggestions',
  label: { vi: 'Gợi ý dọn dẹp…', en: 'Cleanup suggestions…', zh: '清理建议…' },
  icon: 'rule-format',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.inspectCleanupSuggestions === 'function',
  run: openCleanupSuggestionsDialog,
};

export const trimWhitespace: Feature = {
  id: 'trim-whitespace',
  label: { vi: 'Cắt bỏ khoảng trắng', en: 'Trim whitespace', zh: '清除空格' },
  icon: 'align-left',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.trimWhitespace === 'function',
  run: runTrimWhitespace,
};

export const convertTextToNumbers: Feature = {
  id: 'convert-text-to-numbers',
  label: { vi: 'Chuyển văn bản thành số', en: 'Convert text to numbers', zh: '文本转数值' },
  icon: 'sum',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.convertTextToNumbers === 'function',
  run: runConvertTextToNumbers,
};

export const changeCase: Feature = {
  id: 'change-case',
  label: { vi: 'Đổi kiểu chữ…', en: 'Change case…', zh: '更改大小写…' },
  icon: 'text-color',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.changeCase === 'function',
  run: (host) => openChangeCaseDialog(host),
};

export const removeBlankRows: Feature = {
  id: 'remove-blank-rows',
  label: { vi: 'Xóa dòng trống', en: 'Remove blank rows', zh: '删除空行' },
  icon: 'delete',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.removeBlankRows === 'function',
  run: runRemoveBlankRows,
};

export const randomizeRange: Feature = {
  id: 'randomize-range',
  label: { vi: 'Đặt ngẫu nhiên phạm vi', en: 'Randomize range', zh: '随机排列范围' },
  icon: 'sort-desc',
  menu: 'data',
  edits: true,
  isSupported: (backend: SheetBackend) => typeof backend.randomizeRange === 'function',
  run: runRandomizeRange,
};

export const dataCleanupFeatures: readonly Feature[] = [
  cleanupSuggestions,
  trimWhitespace,
  convertTextToNumbers,
  changeCase,
  removeBlankRows,
  randomizeRange,
];
