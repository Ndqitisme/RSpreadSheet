/** Every command listed in the menus, in menu order. Licensed under MIT OR Apache-2.0. */

import type { SheetBackend } from '../backend.js';
import type { Feature, FeatureContext, FeatureMenu } from './feature.js';

const FEATURES: readonly Feature[] = [];

export function featuresFor(
  place: { readonly menu: FeatureMenu } | { readonly context: FeatureContext },
  backend: SheetBackend,
  readOnly: boolean,
): readonly Feature[] {
  return FEATURES.filter(
    (feature) =>
      ('menu' in place ? feature.menu === place.menu : feature.contexts?.includes(place.context)) &&
      !(readOnly && feature.edits) &&
      (feature.isSupported?.(backend) ?? true),
  );
}

export type { Feature, FeatureContext, FeatureHost, FeatureMenu, Localized } from './feature.js';
export type { DialogForm, DialogSpec } from './dialog.js';
