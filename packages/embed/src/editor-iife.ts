/**
 * `@rspreadsheet/embed` — Single-`<script>` IIFE Bundle Entry (`window.RSpreadsheetEditor`).
 * Captures `document.currentScript.src` synchronously at parse time to resolve sibling
 * `rspreadsheet_wasm_bg.<hash>.wasm.gz` and the lazy `.xls` converter without external CSS links.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import * as wasmPkg from '../../wasm/dist/pkg/rspreadsheet_wasm.js';
import {
  setCollabLoader,
  setExtrasLoader,
  setLocaleLoader,
  type CollabModule,
  type Extras,
  type LocalePack,
} from '@rspreadsheet/core';
import { captureCurrentScriptBaseUrl, dynamicImportRuntime } from '@rspreadsheet/viewer/wasm-utils';
import {
  initEditorWasm,
  isWasmTrapError,
  registerEditorPkgLoader,
  resetEditorWasmRuntime,
  resolveEditorAssetBaseUrl,
  setDefaultEditorAssetBaseUrl,
} from './editor-wasm-loader.js';
import { SaveCancelledError, init, isSaveCancelled } from './editor.js';

// Capture script base URL synchronously before any async callbacks run!
setDefaultEditorAssetBaseUrl(captureCurrentScriptBaseUrl(/rspreadsheet[-_]?editor/i));

registerEditorPkgLoader(() => Promise.resolve(wasmPkg));

declare const __RS_EXTRAS_JS__: string;
declare const __RS_LOCALE_FILES__: Readonly<Record<string, string>>;
const importExtrasFile = (): Promise<unknown> =>
  dynamicImportRuntime([resolveEditorAssetBaseUrl(), __RS_EXTRAS_JS__]);
setExtrasLoader(() => importExtrasFile() as Promise<Extras>);
setCollabLoader(() => importExtrasFile() as Promise<CollabModule>);
setLocaleLoader(async (code) => {
  const relFile = __RS_LOCALE_FILES__[code];
  if (!relFile) return null;
  const mod = (await dynamicImportRuntime([resolveEditorAssetBaseUrl(), relFile])) as {
    readonly default?: LocalePack;
    readonly LOCALE_PACK?: LocalePack;
  };
  return mod.default ?? mod.LOCALE_PACK ?? null;
});

const api = {
  init,
  initWasm: initEditorWasm,
  resetWasmRuntime: resetEditorWasmRuntime,
  isWasmTrapError,
  isSaveCancelled,
  SaveCancelledError,
};

interface EditorIifeGlobalScope {
  RSpreadsheetEditor?: typeof api;
}

(globalThis as EditorIifeGlobalScope).RSpreadsheetEditor = api;

export default api;
