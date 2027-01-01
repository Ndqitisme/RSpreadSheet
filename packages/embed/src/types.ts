// hygiene-ignore: HYG-CMT-RATIO -- tệp định nghĩa hợp đồng API công khai cho RSpreadsheetEditor
/**
 * `@rspreadsheet/embed` — Public TypeScript API contracts for `RSpreadsheetEditor`.
 * Licensed under MIT OR Apache-2.0.
 */

import type { RSpreadsheetElement, RibbonBarItem, UnsupportedContentReport } from '@rspreadsheet/core';

export type EditorLocale = string;

export type EditorTheme = 'light' | 'dark' | 'auto';

export type EditorSource =
  | ArrayBuffer
  | Uint8Array
  | ArrayBufferView
  | Blob
  | File
  | string;

export type EditorWasmBinaryInput =
  | string
  | URL
  | ArrayBuffer
  | Uint8Array
  | WebAssembly.Module;

export type EditorErrorCode =
  | 'EMPTY_FILE'
  | 'CORRUPT_ZIP'
  | 'ENCRYPTED_FILE'
  | 'UNSUPPORTED_FORMAT'
  | 'FILE_TOO_LARGE'
  | 'BUDGET_EXCEEDED'
  | 'WASM_LOAD_FAILED'
  | 'WASM_TRAPPED'
  | 'FETCH_FAILED'
  | 'XLS_CONVERSION_FAILED'
  | 'SAVE_CANCELLED'
  | 'SAVE_FAILED'
  | 'INVALID_SOURCE'
  | 'EDITOR_ERROR';

export interface EditorError {
  readonly code: EditorErrorCode;
  readonly message: string;
  readonly cause?: unknown;
  readonly rejectedCount?: number;
  readonly localChangeUnsynced?: boolean;
}

export interface EditorChangeEvent {
  readonly kind: string;
  readonly sheetIndex: number;
  readonly dirty: boolean;
  readonly detail?: unknown;
}

export type EditorSaveWarningDecision = boolean | 'continue' | 'cancel' | 'save-as';

export interface EditorSaveOptions {
  /** Skip the unsupported-content warning prompt (e.g. after host already confirmed). */
  readonly skipWarning?: boolean;
}

export interface EditorSaveWarningEvent {
  readonly report: UnsupportedContentReport;
  readonly format: 'xlsx';
  /** Localized bullet descriptions of each unsupported feature that will be lost. */
  readonly items: readonly string[];
  /** Suppresses the built-in modal dialog; cancels the save unless `proceed()` or `respondWith()` is called. */
  preventDefault(): void;
  /** Suppresses the built-in modal dialog and cancels the save (`SaveCancelledError`). */
  cancel(): void;
  /** Suppresses the built-in modal dialog and proceeds with saving immediately. */
  proceed(): void;
  /**
   * Suppresses the built-in modal dialog and awaits an async host decision (`true` / `'continue'`
   * to save; `false` / `'cancel'` to reject with `SaveCancelledError`; `'save-as'` to invoke
   * `onSaveAs` when configured and cancel overwrite).
   */
  respondWith(decision: PromiseLike<EditorSaveWarningDecision>): void;
}

export interface EditorEventMap {
  readonly change: EditorChangeEvent;
  readonly error: EditorError;
  readonly saveWarning: EditorSaveWarningEvent;
}

export interface EditorOptions {
  /** UI and number/date formatting locale (defaults to browser language, falling back to `'en-US'`). */
  readonly locale?: EditorLocale;
  /** Light, Dark, or Auto theme (default: `'light'`). */
  readonly theme?: EditorTheme;
  /** Shows the LAN Share button, which connects to an `rspreadsheet-server` room. Default: `false`. */
  readonly isShareLan?: boolean;
  /** Starts with the ribbon folded to its tabs; choosing a tab unfolds it. Default: `true`. */
  readonly ribbonCollapsed?: boolean;
  /**
   * Order of the ribbon's tab row, with buttons of the page, such as Save, among the parts of the editor.
   * Default: `['undo', 'redo', 'tabs', 'locale', 'collapse']`, and `'share'` before the last with `isShareLan`.
   */
  readonly ribbonBar?: readonly RibbonBarItem[];
  /** Optional base URL override for sibling `.wasm.gz` and lazy `.xls` loader scripts. */
  readonly baseUrl?: string;
  /** Optional explicit URL or binary for `rspreadsheet_wasm_bg.wasm(.gz)`. */
  readonly wasmUrl?: EditorWasmBinaryInput;
  /** Optional explicit URL for the lazy `.xls` loader script. */
  readonly xlsLoaderUrl?: string;
  /** Optional custom `.xls` (OLE2) -> `.xlsx` converter hook. */
  readonly xlsConverter?: (ole2Bytes: Uint8Array) => Promise<Uint8Array>;
  /** Optional custom `fetch` implementation for URL loading and asset fetches. */
  readonly fetch?: typeof fetch;
  readonly onChange?: (event: EditorChangeEvent) => void;
  /** Called on Ctrl+S, for example to upload `saveBlob()`. When omitted, Ctrl+S downloads the workbook. */
  readonly onSave?: () => void;
  readonly onError?: (error: EditorError) => void;
  readonly onSaveWarning?: (event: EditorSaveWarningEvent) => void;
  /**
   * Optional Save-As handler. When omitted, the built-in save-warning modal hides the Save As
   * button (showing only Continue / Cancel). When provided, choosing Save As exports the `.xlsx`
   * `Blob` to this callback and still cancels the original overwrite save (`SaveCancelledError`).
   */
  readonly onSaveAs?: (blob: Blob, report: UnsupportedContentReport) => void | Promise<void>;
  /** Unknown legacy options (e.g. from x-data-spreadsheet) are safely ignored. */
  readonly [legacyOption: string]: unknown;
}

export interface EditorInstance {
  /** Loads an `.xlsx`, `.xls`, or `.csv` workbook from binary data, `Blob`, `File`, or URL. */
  load(source: EditorSource): Promise<void>;
  /**
   * Exports the current workbook as an `.xlsx` `Blob`. Warns before losing unsupported content;
   * rejects with `SaveCancelledError` (`RSpreadsheetEditor.isSaveCancelled(err) === true`) if cancelled.
   */
  saveBlob(options?: EditorSaveOptions): Promise<Blob>;
  /**
   * Exports the current workbook as `.xlsx` bytes (`Uint8Array`). Warns before losing unsupported
   * content; rejects with `SaveCancelledError` (`isSaveCancelled(err) === true`) if cancelled.
   */
  saveBytes(options?: EditorSaveOptions): Promise<Uint8Array>;
  /** Returns `true` when unsaved local edits exist since the last `load()` or `markSaved()`. */
  isDirty(): boolean;
  /** Marks the workbook clean (e.g. after uploading `saveBlob()` to the server). */
  markSaved(): void;
  /** Returns any unsupported `.xlsx` content detected when the file was opened. */
  getUnsupportedContent(): UnsupportedContentReport;
  /** Updates UI and formatting locale at runtime. */
  setLocale(locale: EditorLocale): void;
  /** Updates color theme at runtime. */
  setTheme(theme: EditorTheme): void;
  /** Re-measures the container and repaints (useful after unhiding a `display: none` tab). */
  resize(): void;
  /** Subscribes to `'change'`, `'error'`, or `'saveWarning'`. Returns an unsubscribe callback. */
  on<K extends keyof EditorEventMap>(
    event: K,
    listener: (payload: EditorEventMap[K]) => void,
  ): () => void;
  /** Unsubscribes a previously registered event listener. */
  off<K extends keyof EditorEventMap>(
    event: K,
    listener: (payload: EditorEventMap[K]) => void,
  ): void;
  /** Returns the underlying `<r-spreadsheet>` element, or `null` after `destroy()`. */
  getElement(): RSpreadsheetElement | null;
  /** Releases DOM nodes, event listeners, and Rust WASM memory. Idempotent. */
  destroy(): void;
}
