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
import {
  initEditorWasm,
  isWasmTrapError,
  registerEditorPkgLoader,
  resetEditorWasmRuntime,
  setDefaultEditorAssetBaseUrl,
  type EditorPkgGlue,
} from './editor-wasm-loader.js';
import { SaveCancelledError, init, isSaveCancelled } from './editor.js';

// Capture script base URL synchronously before any async callbacks run!
(() => {
  try {
    if (typeof document !== 'undefined') {
      const cur = document.currentScript as HTMLScriptElement | null;
      if (cur?.src) {
        setDefaultEditorAssetBaseUrl(new URL('./', cur.src).href);
        return;
      }
      const scripts = document.scripts;
      for (let i = scripts.length - 1; i >= 0; i--) {
        const src = scripts[i]?.src;
        if (src && /rspreadsheet[-_]?editor/i.test(src)) {
          setDefaultEditorAssetBaseUrl(new URL('./', src).href);
          return;
        }
      }
    }
  } catch {
    // Fallback resolved lazily via resolveEditorAssetBaseUrl
  }
})();

registerEditorPkgLoader(() => Promise.resolve(wasmPkg as unknown as EditorPkgGlue));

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
