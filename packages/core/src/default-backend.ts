/**
 * Default fallback `SheetBackend` factory for `<r-spreadsheet>` when no explicit `.backend`
 * is passed. Replaced at bundle time with `empty-placeholder-backend.ts` inside the WASM-backed
 * `@rspreadsheet/embed` browser IIFE so `StandaloneLightBackend` is tree-shaken out completely.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { StandaloneLightBackend, type GridDisplayMode, type SheetBackend } from './backend.js';
import type { SupportedLocaleId } from './clipboard.js';

// hygiene-ignore: HYG-DUP-FUNC -- điểm hoán đổi module tại thời điểm đóng gói esbuild để loại bỏ StandaloneLightBackend khỏi bản IIFE WASM
export function createDefaultSheetBackend(options: {
  readonly localeId: SupportedLocaleId;
  readonly mode: GridDisplayMode;
}): SheetBackend {
  return new StandaloneLightBackend(options);
}
