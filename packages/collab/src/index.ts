/**
 * @rspreadsheet/collab — Public Entry Point
 * Licensed under MIT OR Apache-2.0.
 */

export {
  AckCheckpointFlags,
  ClientHelloFlags,
  ErrorFrameExtFlags,
  MAX_COLOR_SLOT,
  MAX_RSWS_FRAME_BYTES,
  OpDeltaFlags,
  PresenceFlags,
  RSWS_PROTOCOL_VERSION,
  RswsErrorCode,
  RswsFrameType,
  RswsProtocolError,
  decodeRswsFrame,
  encodeRswsFrame,
  isRetryableRswsErrorCode,
  type AckCheckpointFrame,
  type ClientHelloFrame,
  type ErrorFrame,
  type OpDeltaFrame,
  type PresenceUpdateFrame,
  type RswsCodecOptions,
  type RswsErrorCodeValue,
  type RswsFrame,
  type RswsFrameTypeValue,
  type RswsProtocolErrorCode,
  type ServerWelcomeFrame,
} from './protocol.js';

export {
  IndexedDbOpStore,
  MemoryOpStore,
  OfflineStoreError,
  createOfflineOpStore,
  type CreateOfflineOpStoreOptions,
  type IndexedDbOpStoreOptions,
  type MemoryOpStoreOptions,
  type OfflineOpStore,
  type OfflineStoreErrorCode,
  type PendingDeltaRecord,
  type RejectedDeltaRecord,
  type StoredSnapshotRecord,
} from './storage.js';

export {
  LAN_COLLAB_PLUGIN_ID,
  LAN_COLLAB_PROTOCOL_ID,
  MIN_PRESENCE_INTERVAL_MS,
  LanCollabClient,
  computeBackoffWithJitter,
  createLanCollabPlugin,
  type LanCollabClientOptions,
  type LanCollabPluginOptions,
} from './client.js';

export type {
  CellCoord,
  CellRange,
  CollabLogFn,
  PluginHostContext,
  PluginLifecycle,
  PluginLogLevel,
  PluginManifest,
  StableCellCoord,
  StableCellRange,
  SyncAckPayload,
  SyncAdapterCallbacks,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncAuthConfig,
  SyncConnectionState,
  SyncDeltaEnvelope,
  SyncErrorPayload,
  SyncPeerPresence,
  SyncSessionConfig,
  ThemeMode,
  WebSocketConstructor,
  WebSocketFactory,
  WebSocketLike,
} from './types.js';
