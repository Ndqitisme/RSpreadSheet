/**
 * @rspreadsheet/react — Public TypeScript Contracts
 * Licensed under MIT OR Apache-2.0.
 */

import type { CSSProperties, RefObject } from 'react';
import type {
  CellSnapshot,
  GridDisplayMode,
  HyperlinkTarget,
  RSpreadsheetElement,
  SheetBackend,
  SheetEdit,
  SheetTabInfo,
  ThemePreference,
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
};

/** Supported locale tag with autocomplete for built-in locales while accepting any BCP-47 string. */
export type RSpreadsheetLocale = 'vi-VN' | 'en-US' | (string & {});

/** A link the user follows, passed to `onHyperlinkOpen`. */
export interface HyperlinkOpenEvent extends HyperlinkTarget {
  readonly sheetIndex: number;
  readonly row: number;
  readonly col: number;
  /** Keeps the grid from opening the link, for a page that opens it itself. */
  preventDefault(): void;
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
  setCellInput(sheet: number, row: number, col: number, input: string, nowMs?: number): void;
  undo(nowMs?: number): boolean;
  redo(nowMs?: number): boolean;
  openPrintPreview(): void;
  setTheme(theme: ThemePreference): void;
  getElement(): RSpreadsheetElement | null;
  getRegistry(): PluginRegistry | null;
}

/** Props accepted by `<RSpreadsheet />`. */
export interface RSpreadsheetProps {
  /** Binary `.xlsx`, `.xls`, or `.csv` bytes to load. Reloaded only when the reference changes. */
  readonly data?: Uint8Array | ArrayBuffer;
  /** Optional custom backend (`WasmBackendAdapter`, `RemoteHostBackendAdapter`, or `StandaloneLightBackend`). */
  readonly backend?: SheetBackend;
  /** UI and number/date formatting locale (e.g. `'vi-VN'`, `'en-US'`). */
  readonly locale?: RSpreadsheetLocale;
  /** Color theme preference (`'light' | 'dark' | 'auto'`). */
  readonly theme?: ThemePreference;
  /** Grid display mode (`'sheet'` or `'table'`). */
  readonly mode?: GridDisplayMode;
  /** Renders the compact single-row formatting toolbar (40px). */
  readonly compactToolbar?: boolean;
  /** Prevents interactive cell edits while preserving selection and copying. */
  readonly readOnly?: boolean;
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
