// hygiene-ignore: HYG-CMT-RATIO -- tệp định nghĩa hợp đồng API công khai cho @rspreadsheet/react
/**
 * @rspreadsheet/react — Public TypeScript Contracts
 * Licensed under MIT OR Apache-2.0.
 */

import type { CSSProperties, RefObject } from 'react';
import type {
  CellSnapshot,
  ElementDisplayMode,
  GridDisplayMode,
  HyperlinkTarget,
  RSpreadsheetElement,
  SheetBackend,
  SheetEdit,
  SheetTabInfo,
  ThemePreference,
  UnsupportedContentReport,
} from '@rspreadsheet/core';
import type {
  CellCoord,
  CellRange,
  PluginRegistry,
  RSpreadsheetPlugin,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncAuthConfig,
  SyncConnectionState,
  SyncPeerPresence,
  SyncSessionConfig,
} from '@rspreadsheet/plugin-sdk';

export type {
  CellCoord,
  CellRange,
  CellSnapshot,
  ElementDisplayMode,
  GridDisplayMode,
  PluginRegistry,
  RSpreadsheetElement,
  RSpreadsheetPlugin,
  SheetBackend,
  SheetTabInfo,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncAuthConfig,
  SyncConnectionState,
  SyncPeerPresence,
  SyncSessionConfig,
  ThemePreference,
  UnsupportedContentReport,
};

/** Supported locale tag with autocomplete for built-in locales while accepting any BCP-47 string. */
export type RSpreadsheetLocale = 'vi-VN' | 'en-US' | 'zh-CN' | (string & {});

/** A link the user follows, passed to `onHyperlinkOpen`. */
export interface HyperlinkOpenEvent extends HyperlinkTarget {
  readonly sheetIndex: number;
  readonly row: number;
  readonly col: number;
  /** Keeps the grid from opening the link, for a page that opens it itself. */
  preventDefault(): void;
}

/** Print request emitted on Ctrl+P or toolbar Print click, passed to `onPrintRequest`. */
export interface PrintRequestEvent {
  readonly sheetIndex: number;
  readonly sheetName: string;
  /** Suppresses `<r-spreadsheet>`'s built-in Print Preview modal when the host handles printing. */
  preventDefault(): void;
}

/** Warning event emitted before overwriting/exporting an `.xlsx` that contains unsupported features. */
export interface SaveWarningEvent {
  readonly report: UnsupportedContentReport;
  readonly format: 'xlsx';
  /** Suppresses `<r-spreadsheet>`'s built-in overwrite warning modal when the host handles it. */
  preventDefault(): void;
  /** Optional host response resolving `<r-spreadsheet>.confirmOverwriteSave()` directly. */
  respondWith?(
    decision:
      | 'continue'
      | 'save-as'
      | 'cancel'
      | 'prompt'
      | PromiseLike<'continue' | 'save-as' | 'cancel' | 'prompt'>,
  ): void;
}

/** Export event emitted when the user clicks toolbar Export XLSX or Export CSV (`rs-export`). */
export interface ExportEvent {
  readonly format: 'xlsx' | 'csv';
  readonly bytes: Uint8Array;
  readonly saveAs?: boolean;
  readonly unsupportedContent?: UnsupportedContentReport;
  readonly suggestedFileName?: string;
}

/** Cell or workbook mutation event emitted via `onCellChange`. */
export interface CellChangeEvent extends SheetEdit {
  /** The cell after the edit, for `cell-input`. */
  readonly snapshot?: CellSnapshot;
}

/** Active selection state emitted via `onSelectionChange` and returned by `useSheetSelection`. */
export interface SheetSelectionState {
  readonly activeCell: CellCoord | null;
  readonly primaryRange: CellRange | null;
  readonly extraRanges: readonly CellRange[];
  readonly addressLabel: string;
  readonly sheetIndex: number;
  readonly sheetName: string;
}

export type SelectionChangeEvent = SheetSelectionState;

/** Sheet tab switch or structural mutation event emitted via `onSheetChange`. */
export interface SheetChangeEvent {
  readonly kind: 'switch' | 'add' | 'rename' | 'delete' | 'load' | 'custom';
  readonly activeSheetIndex: number;
  readonly sheets: readonly SheetTabInfo[];
}

/** Structured error payload forwarded via `onError` without crashing the React tree. */
export interface RSpreadsheetErrorEvent {
  readonly source: 'data' | 'plugin' | 'collab' | 'element' | 'unknown';
  readonly code?: string | number;
  readonly message: string;
  readonly cause?: unknown;
  readonly retryable?: boolean;
  readonly rejectedCount?: number;
  readonly localChangeUnsynced?: boolean;
}

/** Reactive collaboration status returned by `useSheetCollabStatus`. */
export interface SheetCollabStatus {
  readonly state: SyncConnectionState;
  readonly peers: readonly SyncPeerPresence[];
  readonly isConnected: boolean;
  readonly error: RSpreadsheetErrorEvent | null;
}

/**
 * Configuration for declarative LAN/WebSocket collaboration via the `collab` prop.
 * Dynamically consumes optional `@rspreadsheet/collab` unless a `session`, `adapter`,
 * or registered `SyncAdapterPlugin` is supplied.
 */
export interface LanCollabOptions {
  readonly endpointUrl: string;
  readonly roomId: string;
  readonly displayName: string;
  readonly auth?: SyncAuthConfig;
  readonly reconnect?: SyncSessionConfig['reconnect'] & { readonly multiplier?: number };
  /** Registered sync adapter protocol ID to use (defaults to `'rsws-lan'`). */
  readonly protocolId?: string;
  /** Automatically call `session.connect()` on mount. Defaults to `true`. */
  readonly autoConnect?: boolean;
  /** Minimum interval between outgoing presence frames in ms (>= 50 ms). */
  readonly presenceIntervalMs?: number;
  /** Time in ms before silent remote peers are evicted. */
  readonly presenceStaleTimeoutMs?: number;
  /** Handshake timeout in ms waiting for `SERVER_WELCOME`. */
  readonly handshakeTimeoutMs?: number;
  /** Maximum RSWS binary frame size in bytes (<= 16 MiB). */
  readonly maxFrameBytes?: number;
  /** Optional pre-created `SyncAdapterSession` instance. */
  readonly session?: SyncAdapterSession;
  /** Optional `SyncAdapterPlugin` used to instantiate the session. */
  readonly adapter?: SyncAdapterPlugin;
  /** Optional WebSocket constructor passed to `@rspreadsheet/collab`. */
  readonly WebSocket?: new (url: string, protocols?: string | string[]) => unknown;
  /** Optional WebSocket factory passed to `@rspreadsheet/collab`. */
  readonly webSocketFactory?: (url: string, protocols?: string | string[]) => unknown;
}

/** Imperative ref handle exposed by `<RSpreadsheet ref={...} />`. */
export interface RSpreadsheetHandle {
  loadBytes(bytes: Uint8Array | ArrayBuffer, recalculate?: boolean): Promise<void>;
  saveXlsx(): Promise<Uint8Array>;
  saveCsv(sheetIdx?: number, delimiter?: number, utf8Bom?: boolean): Promise<Uint8Array>;
  /** Reports unsupported `.xlsx` content detected when the current workbook was opened. */
  getUnsupportedContent(): UnsupportedContentReport;
  setCellInput(sheet: number, row: number, col: number, input: string, nowMs?: number): void;
  undo(nowMs?: number): boolean;
  redo(nowMs?: number): boolean;
  openPrintPreview(): void;
  setTheme(theme: ThemePreference): void;
  /** Pauses or resumes grid animations (e.g. Marching Ants) during host modal dialogs. */
  setAnimationsPaused(paused: boolean): void;
  getElement(): RSpreadsheetElement | null;
  getRegistry(): PluginRegistry | null;
}

/** Props accepted by `<RSpreadsheet />`. */
export interface RSpreadsheetProps {
  /** Binary `.xlsx`, `.xls`, or `.csv` bytes to load. Reloaded only when the reference changes. */
  readonly data?: Uint8Array | ArrayBuffer;
  /** Optional custom backend (`WasmBackendAdapter`, `RemoteHostBackendAdapter`, or `StandaloneLightBackend`). */
  readonly backend?: SheetBackend;
  /** UI and number/date formatting locale (e.g. `'vi-VN'`, `'en-US'`, `'zh-CN'`). */
  readonly locale?: RSpreadsheetLocale;
  /** Color theme preference (`'light' | 'dark' | 'auto'`). */
  readonly theme?: ThemePreference;
  /** Grid display mode (`'sheet'`, `'table'`, or `'viewer'`). */
  readonly mode?: ElementDisplayMode;
  /** Enables viewer-only mode (implies `readOnly`, hides toolbar and formula bar, keeps selection, Copy, Find, Zoom, and sheet tabs). */
  readonly viewer?: boolean;
  /** Renders the compact single-row formatting toolbar (40px). */
  readonly compactToolbar?: boolean;
  /** Prevents interactive cell edits while preserving selection and copying. */
  readonly readOnly?: boolean;
  /** Hides Group 7 app actions (Open, Save, Print, Theme) and suppresses core Ctrl+P dialog. */
  readonly hideAppActions?: boolean;
  /** Shows the LAN Share button and its File menu entry. Default: `false`. */
  readonly isShareLan?: boolean;
  /** Removes outer border, border-radius, and shadow for full-bleed embedded/desktop shells. */
  readonly flat?: boolean;
  /** Plugins registered into the element's `PluginRegistry` and cleaned up automatically. */
  readonly plugins?: readonly RSpreadsheetPlugin[];
  /** Declarative LAN collaboration options or a `SyncAdapterPlugin` to register. */
  readonly collab?: LanCollabOptions | SyncAdapterPlugin;
  readonly className?: string;
  readonly style?: CSSProperties;
  readonly onCellChange?: (event: CellChangeEvent) => void;
  readonly onSelectionChange?: (event: SelectionChangeEvent) => void;
  readonly onSheetChange?: (event: SheetChangeEvent) => void;
  readonly onHyperlinkOpen?: (event: HyperlinkOpenEvent) => void;
  readonly onPrintRequest?: (event: PrintRequestEvent) => void;
  readonly onSaveWarning?: (event: SaveWarningEvent) => void;
  /** Receives saved and exported files. Without it, the browser downloads them. */
  readonly onExport?: (event: ExportEvent) => void;
  readonly onCollabStateChange?: (state: SyncConnectionState) => void;
  readonly onPresenceChange?: (peers: readonly SyncPeerPresence[]) => void;
  readonly onError?: (error: RSpreadsheetErrorEvent) => void;
  readonly onReady?: (handle: RSpreadsheetHandle) => void;
}

/** Return value of `useRSpreadsheet()`. */
export interface UseRSpreadsheetResult {
  readonly ref: RefObject<RSpreadsheetHandle | null>;
  readonly api: RSpreadsheetHandle;
}
