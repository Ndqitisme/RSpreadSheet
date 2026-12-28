/**
 * View menu toggles:
 * - Focus crosshair (local UI highlight, safe in read-only mode)
 * - Gridlines (`showGridlines` sheet view flag)
 * - Show formulas (`Ctrl+\`` / `showFormulas` sheet view flag)
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { Feature, FeatureHost } from './feature.js';

export const toggleFocusCrosshair: Feature = {
  id: 'toggle-focus-crosshair',
  label: { vi: 'Đường dẫn tâm ô', en: 'Focus crosshair', zh: '焦点十字准线' },
  icon: 'borders',
  menu: 'view',
  edits: false,
  isSupported: () => true,
  isChecked: (host: FeatureHost) => Boolean(host.focusCrosshair),
  run(host) {
    host.setFocusCrosshair?.(!host.focusCrosshair);
  },
};

export const toggleGridlines: Feature = {
  id: 'toggle-gridlines',
  label: { vi: 'Đường lưới', en: 'Gridlines', zh: '网格线' },
  icon: 'table',
  menu: 'view',
  edits: false,
  isSupported: (backend) =>
    typeof backend.getSheetViewFlags === 'function' &&
    typeof backend.setSheetShowGridlines === 'function',
  isChecked: (host: FeatureHost) => host.backend.getSheetViewFlags?.(host.sheet)?.showGridlines ?? true,
  run(host) {
    const current = host.backend.getSheetViewFlags?.(host.sheet)?.showGridlines ?? true;
    host.backend.setSheetShowGridlines?.(host.sheet, !current, host.readOnly);
    host.syncViewState?.(host.readOnly);
  },
};

export const toggleShowFormulas: Feature = {
  id: 'toggle-show-formulas',
  label: { vi: 'Hiện công thức', en: 'Show formulas', zh: '显示公式' },
  icon: 'eye',
  menu: 'view',
  shortcut: 'Ctrl+`',
  edits: false,
  isSupported: (backend) =>
    typeof backend.getSheetViewFlags === 'function' &&
    typeof backend.setSheetShowFormulas === 'function',
  isChecked: (host: FeatureHost) => host.backend.getSheetViewFlags?.(host.sheet)?.showFormulas ?? false,
  run(host) {
    const current = host.backend.getSheetViewFlags?.(host.sheet)?.showFormulas ?? false;
    host.backend.setSheetShowFormulas?.(host.sheet, !current, host.readOnly);
    host.syncViewState?.(host.readOnly);
  },
};

export const viewFeatures: readonly Feature[] = [
  toggleFocusCrosshair,
  toggleGridlines,
  toggleShowFormulas,
];
