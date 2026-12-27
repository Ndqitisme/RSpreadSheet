/** Every command listed in the menus, in menu order. Licensed under MIT OR Apache-2.0. */

import type { SheetBackend } from '../backend.js';
import { columnStatsFeature } from './column-stats.js';
import { clearFormatRules, manageRules, newFormatRule } from './conditional-format.js';
import { dataCleanupFeatures } from './data-cleanup.js';
import { dataValidation } from './data-validation.js';
import type { Feature, FeatureContext, FeatureMenu } from './feature.js';
import { fillFeatures } from './fill.js';
import { clearFilters, reapplyFilters } from './filter.js';
import { filterViewsFeature } from './filter-views.js';
import { flashFill } from './flash-fill.js';
import { goalSeek } from './goal-seek.js';
import { linkFeatures } from './links.js';
import { nameManager } from './names.js';
import { noteFeatures } from './notes.js';
import { pasteSpecial } from './paste-special.js';
import { pivot } from './pivot.js';
import { removeDuplicates } from './remove-duplicates.js';
import { columnFeatures, rowFeatures } from './rows-columns.js';
import { sheetFeatures } from './sheets.js';
import { customSort } from './sort.js';
import { subtotal } from './subtotal.js';
import { textToColumns } from './text-to-columns.js';
import { viewFeatures } from './view.js';

/** A line is drawn between the groups. */
const GROUPS: readonly (readonly Feature[])[] = [
  [pasteSpecial, ...fillFeatures],
  [...noteFeatures, ...linkFeatures],
  [nameManager, pivot],
  rowFeatures,
  columnFeatures,
  [newFormatRule, manageRules, clearFormatRules],
  sheetFeatures,
  [customSort, clearFilters, reapplyFilters, filterViewsFeature],
  [flashFill, textToColumns, removeDuplicates, dataValidation],
  dataCleanupFeatures,
  [columnStatsFeature, subtotal, goalSeek],
  viewFeatures,
];

export function featureById(id: string): Feature | undefined {
  return GROUPS.flat().find((feature) => feature.id === id);
}

/** What a menu lists, without the groups that have nothing to offer. */
export function featuresFor(
  place: { readonly menu: FeatureMenu } | { readonly context: FeatureContext },
  backend: SheetBackend,
  readOnly: boolean,
): readonly (readonly Feature[])[] {
  const offered = (feature: Feature): boolean =>
    ('menu' in place ? feature.menu === place.menu : Boolean(feature.contexts?.includes(place.context))) &&
    !(readOnly && feature.edits) &&
    (feature.isSupported?.(backend) ?? true);
  return GROUPS.map((group) => group.filter(offered)).filter((group) => group.length > 0);
}

export type { Feature, FeatureContext, FeatureHost, FeatureMenu, Localized } from './feature.js';
export type { DialogForm, DialogSpec } from './dialog.js';
