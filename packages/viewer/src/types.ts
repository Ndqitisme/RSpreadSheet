/**
 * `@rspreadsheet/viewer` — Public TypeScript API contracts.
 * Licensed under MIT OR Apache-2.0.
 */

export type ViewerLocale = 'vi-VN' | 'en-US' | 'zh-CN' | (string & {});

export type ViewerTheme = 'light' | 'dark';

export type ViewerSource =
  | ArrayBuffer
  | Uint8Array
  | ArrayBufferView
  | Blob
  | File
  | string;

export type ViewerErrorCode =
  | 'EMPTY_FILE'
  | 'CORRUPT_ZIP'
  | 'ENCRYPTED_FILE'
  | 'UNSUPPORTED_FORMAT'
  | 'BUDGET_EXCEEDED'
  | 'WASM_LOAD_FAILED'
  | 'WASM_TRAPPED'
  | 'FETCH_FAILED'
  | 'XLS_CONVERSION_FAILED'
  | 'COPY_FAILED'
  | 'INVALID_SOURCE';

export interface ViewerError {
  readonly code: ViewerErrorCode;
  readonly message: string;
  readonly cause?: unknown;
}

export interface SheetInfo {
  readonly id: number;
  readonly index: number;
  readonly name: string;
  readonly hidden: boolean;
  readonly tabColor: string | null;
}

export interface SheetMetrics {
  readonly rowCount: number;
  readonly colCount: number;
  readonly defaultRowHeightPx: number;
  readonly defaultColWidthPx: number;
  readonly rowHeaderWidthPx: number;
  readonly colHeaderHeightPx: number;
  readonly frozenRows: number;
  readonly frozenCols: number;
  readonly frozenWidthPx: number;
  readonly frozenHeightPx: number;
  readonly totalWidth: number;
  readonly totalHeight: number;
  readonly showGridlines: boolean;
  readonly showFormulas: boolean;
}

export interface SheetDrawingCrop {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

export interface SheetDrawingShape {
  readonly prstGeom: string;
  readonly text: string;
  readonly fillCss?: string | null;
  readonly strokeCss?: string | null;
  readonly strokeWidthPx?: number;
  readonly fontCss?: string | null;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly hAlign?: 'left' | 'center' | 'right';
  readonly vAlign?: 'top' | 'middle' | 'bottom';
}

export interface SheetDrawingItem {
  readonly id: number;
  readonly zOrder: number;
  readonly kind: 'picture' | 'shape' | 'connector' | 'placeholder';
  readonly xPx: number;
  readonly yPx: number;
  readonly wPx: number;
  readonly hPx: number;
  readonly hidden: boolean;
  readonly fromRow: number;
  readonly fromCol: number;
  readonly toRow?: number;
  readonly toCol?: number;
  readonly mediaId?: number;
  readonly mime?: string;
  readonly crop?: SheetDrawingCrop | null;
  readonly rotDeg?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly shape?: SheetDrawingShape | null;
  readonly label?: string | null;
  readonly chart?: boolean;
}

export interface FindMatch {
  readonly row: number;
  readonly col: number;
  readonly text: string;
}

export interface ViewerReadyPayload {
  readonly sheetCount: number;
  readonly visibleSheetCount: number;
  readonly activeSheetIndex: number;
  readonly sheets: readonly SheetInfo[];
  readonly recalculated: boolean;
  readonly convertedFromXls: boolean;
}

export interface SheetChangePayload {
  readonly index: number;
  readonly name: string;
}

export interface ViewerEventMap {
  readonly ready: ViewerReadyPayload;
  readonly error: ViewerError;
  readonly sheetChange: SheetChangePayload;
}

export type WasmBinaryInput =
  | string
  | URL
  | ArrayBuffer
  | Uint8Array
  | WebAssembly.Module;

export interface ViewerOptions {
  /** UI and number/date formatting locale (defaults to browser language, falling back to `'en-US'`). */
  readonly locale?: ViewerLocale;
  /** Light or Dark color theme (default: `'light'`). */
  readonly theme?: ViewerTheme;
  /** Initial zoom factor in `0.25..4.0` (default: `1`). */
  readonly zoom?: number;
  /** Lists hidden sheets in the tab bar with a dimmed name (default: `false`, as in Excel). */
  readonly showHiddenSheets?: boolean;
  /** Optional explicit URL or binary for `rspreadsheet_viewer_bg.wasm(.gz)`. */
  readonly wasmUrl?: WasmBinaryInput;
  /** Optional base URL override for sibling `.wasm.gz` and lazy loader scripts. */
  readonly baseUrl?: string;
  /** Optional explicit URL for the lazy `.xls` loader script. */
  readonly xlsLoaderUrl?: string;
  /** Optional explicit URL for the lazy full-engine formula recalculator script. */
  readonly fullLoaderUrl?: string;
  /** Optional URL of the chart painter, loaded when a chart comes into view. */
  readonly chartsUrl?: string;
  /** Custom `.xls` (OLE2) -> `.xlsx` converter hook (overrides lazy `.xls` script fetch). */
  readonly xlsConverter?: (ole2Bytes: Uint8Array) => Promise<Uint8Array>;
  /** Custom uncached-formula recalculator hook (overrides lazy full-WASM script fetch). */
  readonly recalculateXlsx?: (xlsxBytes: Uint8Array) => Promise<Uint8Array>;
  /** Optional custom `fetch` implementation for URL loading and asset fetches. */
  readonly fetch?: typeof fetch;
  /** @internal Optional glue loader override for deterministic trap-recovery tests. */
  readonly pkgLoader?: () => Promise<import('./wasm-loader.js').ViewerPkgGlue>;
  readonly onReady?: (payload: ViewerReadyPayload) => void;
  readonly onError?: (error: ViewerError) => void;
  readonly onSheetChange?: (payload: SheetChangePayload) => void;
}

/**
 * Options accepted by `RSpreadsheetViewer.init(container, options)`, allowing unknown legacy
 * options (e.g. `showContextmenu`, `widthOffset`) to be passed and safely ignored.
 */
export type ViewerInitOptions = ViewerOptions & Record<string, unknown>;

export interface ViewerInstance {
  /** Loads a workbook from `ArrayBuffer`, `Uint8Array`, `Blob`, `File`, or URL string. */
  load(source: ViewerSource): Promise<ViewerReadyPayload>;
  /** Alias of `load(source)` for drop-in `jsPreviewExcel.init(el).preview(src)` compatibility. */
  preview(source: ViewerSource): Promise<ViewerReadyPayload>;
  /** Switches UI and number/date display locale across the 32 supported locales. */
  setLocale(locale: ViewerLocale): void;
  /** Switches between `'light'` and `'dark'` themes. */
  setTheme(theme: ViewerTheme): void;
  /** Sets viewport zoom level (clamped to `0.25..4.0`). */
  setZoom(zoom: number): void;
  /** Switches active worksheet by 0-based workbook sheet index. */
  selectSheet(index: number): void;
  /** Opens and focuses the Ctrl+F find bar. */
  openFind(): void;
  /** Closes the find bar and clears match highlights. */
  closeFind(): void;
  /** Copies the active selection to the system clipboard (HTML + TSV, HTTP-safe). */
  copySelection(): Promise<boolean>;
  /** Returns all worksheets in the currently loaded workbook. */
  getSheets(): readonly SheetInfo[];
  /** Returns the currently active 0-based worksheet index. */
  getActiveSheetIndex(): number;
  /** Subscribes to `'ready'`, `'error'`, or `'sheetChange'` events. Returns an unsubscribe fn. */
  on<K extends keyof ViewerEventMap>(
    event: K,
    listener: (payload: ViewerEventMap[K]) => void,
  ): () => void;
  /** Unsubscribes a previously registered event listener. */
  off<K extends keyof ViewerEventMap>(
    event: K,
    listener: (payload: ViewerEventMap[K]) => void,
  ): void;
  /** Releases DOM listeners, GPU/ImageBitmap caches, and WASM memory. */
  destroy(): void;
}
