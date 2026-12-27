/**
 * `@rspreadsheet/embed` — Public TypeScript API contracts for `RSpreadsheetEditor`.
 * Licensed under MIT OR Apache-2.0.
 */

import type { RSpreadsheetElement, UnsupportedContentReport } from '@rspreadsheet/core';

export type EditorLocale = 'vi-VN' | 'en-US' | 'zh-CN' | (string & {});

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
  | 'SAVE_FAILED'
  | 'INVALID_SOURCE'
  | 'EDITOR_ERROR';

export interface EditorError {
  readonly code: EditorErrorCode;
  readonly message: string;
  readonly cause?: unknown;
}

export interface EditorChangeEvent {
  readonly kind: string;
  readonly sheetIndex: number;
  readonly dirty: boolean;
  readonly detail?: unknown;
}

export interface EditorSaveWarningEvent {
  readonly report: UnsupportedContentReport;
  readonly format: 'xlsx';
  preventDefault(): void;
}

export interface EditorEventMap {
  readonly change: EditorChangeEvent;
  readonly error: EditorError;
  readonly saveWarning: EditorSaveWarningEvent;
}

export interface EditorOptions {
  /** UI and number/date formatting locale (default: `'vi-VN'`). */
  readonly locale?: EditorLocale;
  /** Light, Dark, or Auto theme (default: `'light'`). */
  readonly theme?: EditorTheme;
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
  readonly onError?: (error: EditorError) => void;
  readonly onSaveWarning?: (event: EditorSaveWarningEvent) => void;
  /** Unknown legacy options (e.g. from x-data-spreadsheet) are safely ignored. */
  readonly [legacyOption: string]: unknown;
}

export interface EditorInstance {
  /** Loads an `.xlsx`, `.xls`, or `.csv` workbook from binary data, `Blob`, `File`, or URL. */
  load(source: EditorSource): Promise<void>;
  /** Exports the current workbook as a lossless `.xlsx` `Blob` preserving formatting & formulas. */
  saveBlob(): Promise<Blob>;
  /** Exports the current workbook as lossless `.xlsx` bytes (`Uint8Array`). */
  saveBytes(): Promise<Uint8Array>;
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
