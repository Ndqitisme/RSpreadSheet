/**
 * @rspreadsheet/collab — Public TypeScript Contracts
 *
 * Structurally 100% compatible with `@rspreadsheet/plugin-sdk` (`SyncAdapterPlugin`
 * and `SyncAdapterSession`) while maintaining zero runtime dependencies.
 *
 * Licensed under MIT OR Apache-2.0.
 */

export type PluginLogLevel = 'debug' | 'info' | 'warn' | 'error';

export type ThemeMode = 'light' | 'dark';

export interface PluginManifest {
  readonly id: string;
  readonly name: string;
  readonly version: string;
  readonly apiVersion: string;
  readonly description?: string;
  readonly author?: string;
  readonly license?: string;
}

export interface PluginHostContext {
  readonly sdkApiVersion: string;
  getLocaleId(): string;
  getThemeMode(): ThemeMode;
  log(level: PluginLogLevel, message: string, details?: unknown): void;
  emitHostEvent?(eventName: string, payload?: unknown): void;
}

export interface PluginLifecycle {
  activate?(ctx: PluginHostContext): void;
  deactivate?(): void | Promise<void>;
}

export interface CellCoord {
  readonly row: number;
  readonly col: number;
}

export interface CellRange {
  readonly startRow: number;
  readonly startCol: number;
  readonly endRow: number;
  readonly endCol: number;
}

/** 64-bit CRDT StableId cell coordinate matching Rust `(RowId(u64), ColId(u64))`. */
export interface StableCellCoord {
  readonly rowId: bigint;
  readonly colId: bigint;
}

/** 64-bit CRDT StableId cell range matching Rust `(RowId, ColId)..=(RowId, ColId)`. */
export interface StableCellRange {
  readonly startRowId: bigint;
  readonly startColId: bigint;
  readonly endRowId: bigint;
  readonly endColId: bigint;
}

export type SyncConnectionState =
  | 'disconnected'
  | 'connecting'
  | 'connected'
  | 'reconnecting'
  | 'error';

export interface SyncAuthConfig {
  readonly kind: 'none' | 'pin' | 'bearer' | 'custom';
  readonly token?: string;
  readonly headers?: Readonly<Record<string, string>>;
}

export interface SyncPeerPresence {
  readonly peerId: number;
  readonly displayName: string;
  /** Color slot 0..11 aligned with `@rspreadsheet/theme` `PEER_PRESENCE_PALETTE`. */
  readonly colorSlot: number;
  readonly activeSheetId: number;
  /** Visual 0-based u32 cursor coordinate (wire `PRESENCE_UPDATE` flag `bit3 = 0`). */
  readonly cursor?: CellCoord;
  /** Visual 0-based u32 selection range (wire `PRESENCE_UPDATE` flag `bit3 = 0`). */
  readonly selection?: CellRange;
  /** CRDT 64-bit StableId cursor coordinate (wire `PRESENCE_UPDATE` flag `bit3 = 1`). */
  readonly stableCursor?: StableCellCoord;
  /** CRDT 64-bit StableId selection range (wire `PRESENCE_UPDATE` flag `bit3 = 1`). */
  readonly stableSelection?: StableCellRange;
}

export interface SyncDeltaEnvelope {
  readonly roomId: string;
  readonly delta: Uint8Array;
  readonly originPeerId?: number;
  readonly receivedAtMs: number;
}

export interface SyncAckPayload {
  readonly stateVector: Uint8Array;
  readonly serverTimestampMs: number;
  /** Exact client op sequence confirmed durable by the server WAL, if provided. */
  readonly ackedClientSeq?: number;
}

export interface SyncErrorPayload {
  readonly code: number | string;
  readonly message: string;
  readonly retryable: boolean;
  readonly clientProtocolVersion?: number;
  readonly serverProtocolVersion?: number;
  readonly upgradeTarget?: 'client' | 'server' | 'unknown';
  readonly rejectedSeq?: number;
  readonly rejectedCount?: number;
  readonly localChangeUnsynced?: boolean;
}

export interface SyncAdapterCallbacks {
  onStateChange?(state: SyncConnectionState): void;
  onWelcome?(info: {
    readonly assignedPeerId: number;
    readonly colorSlot: number;
    readonly missingDelta?: Uint8Array;
    readonly activePeers: readonly SyncPeerPresence[];
    readonly roomTimezoneOffsetMinutes?: number;
  }): void;
  onDelta?(envelope: SyncDeltaEnvelope): void;
  onPresence?(peers: readonly SyncPeerPresence[]): void;
  onAck?(ack: SyncAckPayload): void;
  onError?(err: SyncErrorPayload): void;
}

export interface SyncSessionConfig {
  readonly endpointUrl: string;
  readonly roomId: string;
  readonly displayName: string;
  readonly auth?: SyncAuthConfig;
  readonly reconnect?: {
    readonly enabled: boolean;
    readonly initialDelayMs?: number;
    readonly maxDelayMs?: number;
    readonly maxAttempts?: number;
    readonly multiplier?: number;
  };
}

export interface SyncAdapterSession {
  readonly state: SyncConnectionState;
  connect(initialStateVector: Uint8Array): Promise<void>;
  disconnect(): Promise<void>;
  sendDelta(delta: Uint8Array): Promise<void>;
  sendPresence(presence: SyncPeerPresence): void;
  subscribe(callbacks: SyncAdapterCallbacks): () => void;
  /** Tells the session what the workbook holds, so that a reconnect only asks for what is missing. */
  updateLocalStateVector?(stateVector: Uint8Array): void;
  /** Returns the number of local edits quarantined after server rejection. */
  getRejectedCount?(): Promise<number>;
  /** Re-queues quarantined rejected edits for retry and returns how many were queued. */
  requeueRejectedDeltas?(seqs?: readonly number[]): Promise<number>;
  /** Explicitly discards quarantined rejected edits and returns how many were removed. */
  discardRejectedDeltas?(seqs?: readonly number[]): Promise<number>;
  dispose?(): void | Promise<void>;
}

export interface SyncAdapterPlugin extends PluginManifest, PluginLifecycle {
  readonly kind: 'sync-adapter';
  readonly protocolId: string;
  readonly displayName: string;
  createSession(config: SyncSessionConfig): SyncAdapterSession;
}

/**
 * Minimal structural WebSocket interface accepted for dependency injection
 * (works with browser `WebSocket`, Node `WebSocket`, and unit test mocks).
 */
export interface WebSocketLike {
  readonly readyState: number;
  binaryType: string;
  onopen: ((event: unknown) => void) | null;
  onmessage: ((event: { readonly data: unknown }) => void) | null;
  onerror: ((event: unknown) => void) | null;
  onclose: ((event: { readonly code?: number; readonly reason?: string; readonly wasClean?: boolean }) => void) | null;
  send(data: Uint8Array | ArrayBuffer): void;
  close(code?: number, reason?: string): void;
}

export type WebSocketConstructor = new (url: string, protocols?: string | string[]) => WebSocketLike;

export type WebSocketFactory = (url: string, protocols?: string | string[]) => WebSocketLike;

export type CollabLogFn = (level: PluginLogLevel, message: string, details?: unknown) => void;
