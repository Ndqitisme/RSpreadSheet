/**
 * `@rspreadsheet/embed` — Single-`<script>` IIFE Bundle Entry (`window.RSpreadsheetEditor`).
 *
 * Usage:
 * ```html
 * <script src="/lib/rspreadsheet/rspreadsheet-editor.iife.js"></script>
 * <script>
 *   var editor = RSpreadsheetEditor.init('#editor-box', { locale: 'zh-CN', theme: 'light' });
 *   await editor.load(fileBlob);
 *   var outBlob = await editor.saveBlob();
 * </script>
 * ```
 * Captures `document.currentScript.src` synchronously at parse time to auto-resolve sibling
 * content-hashed `rspreadsheet_wasm_bg.<hash>.wasm.gz` (inflated via `DecompressionStream`)
 * and lazy `.xls` loader with zero external CSS `<link>` and zero bundler requirements.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import * as wasmPkg from '../../wasm/dist/pkg/rspreadsheet_wasm.js';
import { captureCurrentScriptBaseUrl } from '@rspreadsheet/viewer/wasm-utils';
import {
  initEditorWasm,
  isWasmTrapError,
  registerEditorPkgLoader,
  resetEditorWasmRuntime,
  setDefaultEditorAssetBaseUrl,
} from './editor-wasm-loader.js';
import { SaveCancelledError, init, isSaveCancelled } from './editor.js';

// Capture script base URL synchronously before any async callbacks run!
setDefaultEditorAssetBaseUrl(captureCurrentScriptBaseUrl(/rspreadsheet[-_]?editor/i));

registerEditorPkgLoader(() => Promise.resolve(wasmPkg));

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
