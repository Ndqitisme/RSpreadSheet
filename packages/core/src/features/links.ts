/** Links on cells, and the places inside a workbook they lead to. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { SheetBackend } from '../backend.js';
import { lettersToColIndex, parseRangeAddress } from '../clipboard.js';
import type { HyperlinkTarget } from '../rules.js';
import { editOrThrow, type Feature, type FeatureHost } from './feature.js';

const LINK_COLOR = '#0563C1';

export interface Place {
  readonly sheet: number;
  readonly range: CellRange;
  readonly axisScope?: 'whole-cols' | 'whole-rows';
}

export const quoteSheet = (name: string): string => `'${name.replaceAll("'", "''")}'`;

function parseWholeAxisRange(backend: SheetBackend, sheet: number, cleanAddr: string): Place | null {
  const colMatch = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(cleanAddr);
  if (colMatch) {
    const c1 = lettersToColIndex(colMatch[1]!);
    const c2 = lettersToColIndex(colMatch[2]!);
    if (c1 !== null && c2 !== null) {
      const { rowCount, colCount } = backend.getSheetMetrics(sheet);
      const lo = Math.max(0, Math.min(c1, c2, colCount - 1));
      const hi = Math.max(0, Math.min(Math.max(c1, c2), colCount - 1));
      return {
        sheet,
        range: { startRow: 0, startCol: lo, endRow: Math.max(0, rowCount - 1), endCol: hi },
        axisScope: 'whole-cols',
      };
    }
  }
  const rowMatch = /^(\d+):(\d+)$/.exec(cleanAddr);
  if (rowMatch) {
    const r1 = Number(rowMatch[1]) - 1;
    const r2 = Number(rowMatch[2]) - 1;
    if (Number.isInteger(r1) && Number.isInteger(r2) && r1 >= 0 && r2 >= 0) {
      const { rowCount, colCount } = backend.getSheetMetrics(sheet);
      if (Math.max(r1, r2) >= rowCount) {
        backend.ensureGridSize?.(sheet, Math.max(r1, r2) + 20, colCount);
      }
      const updated = backend.getSheetMetrics(sheet);
      const lo = Math.max(0, Math.min(r1, r2, updated.rowCount - 1));
      const hi = Math.max(0, Math.min(Math.max(r1, r2), updated.rowCount - 1));
      return {
        sheet,
        range: { startRow: lo, startCol: 0, endRow: hi, endCol: Math.max(0, updated.colCount - 1) },
        axisScope: 'whole-rows',
      };
    }
  }
  return null;
}

/** Finds `A1:B2`, `B:D`, `3:5`, `'Sheet 2'!A1` or a defined name. */
export function findPlace(backend: SheetBackend, text: string): Place | null {
  const active = backend.getActiveSheetIndex();
  const [, quoted, plain, address] = /^=?(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?(.+)$/.exec(text.trim()) ?? [];
  if (!address) return null;
  const cleanAddr = address.replaceAll('$', '').trim();
  const sheetName = (quoted?.replaceAll("''", "'") ?? plain)?.toLowerCase();
  const targetSheet =
    sheetName === undefined ? active : backend.listSheets().findIndex((s) => s.name.toLowerCase() === sheetName);
  if (sheetName !== undefined && targetSheet < 0) return null;

  const axisPlace = parseWholeAxisRange(backend, targetSheet, cleanAddr);
  if (axisPlace) return axisPlace;

  const range = parseRangeAddress(cleanAddr);
  if (range) {
    return { sheet: targetSheet, range };
  }
  if (sheetName !== undefined) return null;
  const named = (backend.listDefinedNames?.() ?? []).filter((n) => n.name.toLowerCase() === address.toLowerCase());
  const name = named.find((n) => n.sheet === active) ?? named.find((n) => n.sheet === null);
  // A name can also stand for a value or a calculation, which is no place.
  return name && /!(?:\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$/i.test(name.formula)
    ? findPlace(backend, name.formula)
    : null;
}

/** The address with the scheme people leave out. */
function completeAddress(text: string): string {
  const address = text.trim();
  if (/^[a-z][a-z\d+.-]*:/i.test(address)) return address;
  if (/^[^\s@/]+@[^\s@/]+\.[^\s@/]+$/.test(address)) return `mailto:${address}`;
  return /^(www\.|[\w-]+(\.[\w-]+)*\.[a-z]{2,}(\/|$))/i.test(address) && !/\.(xlsx?|docx?|pdf|csv)$/i.test(address)
    ? `https://${address}`
    : address;
}

const linkAt = ({ backend, sheet, activeCell }: FeatureHost): HyperlinkTarget | null =>
  backend.getHyperlink?.(sheet, activeCell.row, activeCell.col) ?? null;

const isSupported = (backend: SheetBackend): boolean => Boolean(backend.getHyperlink && backend.setHyperlink);

const isFormula = ({ backend, sheet, activeCell }: FeatureHost): boolean =>
  backend.getCellSnapshot(sheet, activeCell.row, activeCell.col).formula !== undefined;

function removeLink(host: FeatureHost): void {
  const { sheet, activeCell: at } = host;
  host.edit((b) => {
    b.setHyperlink!(sheet, at.row, at.col, null);
    b.setRangeStyle(
      sheet,
      { startRow: at.row, startCol: at.col, endRow: at.row, endCol: at.col },
      { fgColor: null, underline: false },
    );
  });
}

function openEditor(host: FeatureHost): void {
  const { backend, sheet, activeCell: at } = host;
  const link = linkAt(host);
  const cell = backend.getCellSnapshot(sheet, at.row, at.col);
  let kind!: { readonly value: string; onChange(run: () => void): void };
  let shown: HTMLInputElement | undefined;
  let target!: HTMLInputElement;
  let place!: HTMLInputElement;
  let tooltip!: HTMLInputElement;

  host.openDialog({
    title: link
      ? host.say({ vi: 'Sửa liên kết', en: 'Edit Link', zh: '编辑链接' })
      : host.say({ vi: 'Chèn liên kết', en: 'Insert Link', zh: '插入链接' }),
    build(form) {
      kind = form.choice(
        host.say({ vi: 'Liên kết tới', en: 'Link to', zh: '链接到' }),
        [
          ['web', host.say({ vi: 'Trang web, email hoặc tệp', en: 'Web page, email address or file', zh: '网页、电子邮件地址或文件' })],
          ['place', host.say({ vi: 'Vị trí trong bảng tính này', en: 'Place in this workbook', zh: '本文档中的位置' })],
        ],
        link && !link.target ? 'place' : 'web',
      );
      if (cell.formula === undefined) {
        shown = form.text(host.say({ vi: 'Nội dung hiển thị', en: 'Text to display', zh: '要显示的文字' }), cell.displayText);
      }
      target = form.text(host.say({ vi: 'Địa chỉ', en: 'Address', zh: '地址' }), link?.target ?? '');
      target.placeholder = 'https://example.com';
      target.inputMode = 'url';
      const elsewhere = backend.listSheets().find((s) => s.index !== sheet && !s.hidden) ?? backend.listSheets()[sheet]!;
      place = form.text(host.say({ vi: 'Ô, vùng hoặc tên', en: 'Cell, range or name', zh: '单元格、区域或名称' }), link?.location ?? '');
      place.placeholder = `${quoteSheet(elsewhere.name)}!A1`;
      tooltip = form.text(host.say({ vi: 'Chú thích khi trỏ chuột', en: 'ScreenTip', zh: '屏幕提示' }), link?.tooltip ?? '', 255);
      const sync = (): void => {
        target.parentElement!.hidden = kind.value !== 'web';
        place.parentElement!.hidden = kind.value !== 'place';
      };
      kind.onChange(sync);
      sync();
      queueMicrotask(() => (kind.value === 'web' ? target : place).focus());
    },
    submit() {
      const inside = kind.value === 'place';
      const address = completeAddress(target.value);
      if (inside && !findPlace(backend, place.value)) {
        return host.say({
          vi: "Nhập địa chỉ ô, vùng hoặc tên có trong bảng tính này, ví dụ 'Trang tính 2'!A1.",
          en: "Enter a cell, range or name in this workbook, such as 'Sheet 2'!A1.",
          zh: "请输入此工作簿中的单元格、区域或名称，例如 '工作表2'!A1。",
        });
      }
      if (!inside && !address) {
        return host.say({
          vi: 'Nhập địa chỉ trang web, email hoặc tệp.',
          en: 'Enter a web page, email address or file.',
          zh: '请输入网页地址、电子邮件地址或文件路径。',
        });
      }
      if (!inside && !canFollow(address) && /^[a-z][a-z\d+.-]*:/i.test(address) && !/^(file|ftp):/i.test(address)) {
        return host.say({
          vi: 'Địa chỉ này không mở được. Dùng địa chỉ bắt đầu bằng https://, http:// hoặc mailto:.',
          en: 'This address cannot be opened. Use one that starts with https://, http:// or mailto:.',
          zh: '无法打开此地址。请使用以 https://、http:// 或 mailto: 开头的地址。',
        });
      }
      const text = shown?.value.trim() || (inside ? place.value.trim() : target.value.trim());
      editOrThrow(host, (b) => {
        if (shown && text !== cell.displayText) b.setCellInput(sheet, at.row, at.col, text);
        b.setHyperlink!(sheet, at.row, at.col, {
          target: inside ? '' : address,
          ...(inside ? { location: place.value.trim().replace(/^=/, '') } : {}),
          ...(tooltip.value.trim() ? { tooltip: tooltip.value.trim() } : {}),
        });
        b.setRangeStyle(
          sheet,
          { startRow: at.row, startCol: at.col, endRow: at.row, endCol: at.col },
          { fgColor: LINK_COLOR, underline: true },
        );
      });
    },
    ...(link
      ? { secondary: { label: host.say({ vi: 'Gỡ liên kết', en: 'Remove Link', zh: '取消超链接' }), run: () => removeLink(host) } }
      : {}),
  });
}

/** Whether a link may be opened in a new tab: scripts and local files may not. */
export function canFollow(address: string): boolean {
  return /^(https?|mailto|tel):/i.test(address);
}

export const linkFeatures: readonly Feature[] = [
  {
    id: 'edit-link',
    label: { vi: 'Chèn hoặc sửa liên kết…', en: 'Insert or Edit Link…', zh: '插入或编辑链接…' },
    icon: 'link',
    menu: 'insert',
    contexts: ['cell'],
    shortcut: 'Ctrl+K',
    edits: true,
    isSupported,
    // The address of a HYPERLINK formula is changed in the formula.
    isEnabled: (host) => !isFormula(host) || !linkAt(host),
    run: openEditor,
  },
  {
    id: 'open-link',
    label: { vi: 'Mở liên kết', en: 'Open Link', zh: '打开链接' },
    icon: 'external-link',
    contexts: ['cell'],
    edits: false,
    isSupported,
    isEnabled: (host) => linkAt(host) !== null,
    run(host) {
      const link = linkAt(host);
      if (link) host.openLink(link, host.activeCell);
    },
  },
  {
    id: 'remove-link',
    label: { vi: 'Gỡ liên kết', en: 'Remove Link', zh: '取消超链接' },
    icon: 'unlink',
    contexts: ['cell'],
    edits: true,
    isSupported,
    isEnabled: (host) => linkAt(host) !== null && !isFormula(host),
    run: removeLink,
  },
];
