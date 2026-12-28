/**
 * Default fallback `SheetBackend` factory for `<r-spreadsheet>` when no explicit `.backend`
 * is passed. Replaced at bundle time with `empty-placeholder-backend.ts` inside the WASM-backed
 * `@rspreadsheet/embed` browser IIFE so `StandaloneLightBackend` is tree-shaken out completely.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { StandaloneLightBackend, type GridDisplayMode, type SheetBackend } from './backend.js';
import type { SupportedLocaleId } from './clipboard.js';

export function createDefaultSheetBackend(options: {
  readonly localeId: SupportedLocaleId;
  readonly mode: GridDisplayMode;
}): SheetBackend {
  return new StandaloneLightBackend(options);
}
