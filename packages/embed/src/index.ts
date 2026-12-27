/**
 * `@rspreadsheet/embed` — ESM Entry Point.
 * Licensed under MIT OR Apache-2.0.
 */

export { SaveCancelledError, init, isSaveCancelled } from './editor.js';
export {
  CodedEditorError,
  MAX_EDITOR_INPUT_BYTES,
  fetchEditorWasmBinary,
  inflateGzipBytes,
  initEditorWasm,
  isGzipBytes,
  isWasmMagic,
  isWasmTrapError,
  lazyConvertXlsToXlsx,
  registerEditorPkgLoader,
  resetEditorWasmRuntime,
  resolveEditorAssetBaseUrl,
  setDefaultEditorAssetBaseUrl,
  type EditorPkgGlue,
  type LoadEditorWasmOptions,
} from './editor-wasm-loader.js';
export type {
  EditorChangeEvent,
  EditorError,
  EditorErrorCode,
  EditorEventMap,
  EditorInstance,
  EditorLocale,
  EditorOptions,
  EditorSaveOptions,
  EditorSaveWarningDecision,
  EditorSaveWarningEvent,
  EditorSource,
  EditorTheme,
  EditorWasmBinaryInput,
} from './types.js';
