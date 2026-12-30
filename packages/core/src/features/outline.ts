/** Grouping rows and columns. Licensed under MIT OR Apache-2.0. */

import type { IconName } from '@rspreadsheet/theme';
import type { OutlineAction } from '../backend.js';
import { withExtras } from '../lazy-extras.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

const hasGroups = ({ backend, sheet }: FeatureHost): boolean =>
  backend.getOutline!(sheet)?.some((axis) => axis.depth > 0) ?? false;

const command = (
  id: string,
  action: OutlineAction,
  icon: IconName,
  label: Localized,
  shortcut?: string,
): Feature => ({
  id,
  label,
  icon,
  menu: 'data',
  contexts: ['row-header', 'col-header'],
  ...(shortcut ? { shortcut } : {}),
  edits: true,
  isSupported: (backend) => Boolean(backend.editOutline && backend.getOutline),
  ...(action === 'group' ? {} : { isEnabled: hasGroups }),
  run: (host) => withExtras(host, (extras) => extras.changeOutline(host, action)),
});

export const outlineFeatures: readonly Feature[] = [
  command('group', 'group', 'indent-increase', { vi: 'Nhóm', en: 'Group', zh: '组合' }, 'Shift+Alt+→'),
  command('ungroup', 'ungroup', 'indent-decrease', { vi: 'Bỏ nhóm', en: 'Ungroup', zh: '取消组合' }, 'Shift+Alt+←'),
  command('clear-outline', 'clear', 'eraser', { vi: 'Xóa mọi nhóm', en: 'Clear Outline', zh: '清除分级显示' }),
  command('show-detail', 'show', 'eye', { vi: 'Hiện chi tiết', en: 'Show Detail', zh: '显示明细数据' }),
  command('hide-detail', 'hide', 'eye-off', { vi: 'Ẩn chi tiết', en: 'Hide Detail', zh: '隐藏明细数据' }),
];
