/**
 * @rspreadsheet/collab — Local-First LAN WebSocket Client & SyncAdapterPlugin
 *
 * Implements `@rspreadsheet/plugin-sdk` `SyncAdapterSession` and `SyncAdapterPlugin`
 * over the RSWS v1 binary protocol with:
 * - Persistent offline queue (`OfflineOpStore`: IndexedDB or Memory)
 * - Idempotent delta replay on reconnect, cleared only after `ACK_CHECKPOINT`
 * - Exponential backoff with jitter (stops retrying on non-retryable auth/protocol errors)
 * - Presence throttling <= 20 packets/s (>= 50 ms minimum interval) & stale peer cleanup
 * - Full dependency injection for `WebSocket` so 100% of logic is testable offline in Node
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  MAX_RSWS_FRAME_BYTES,
  RSWS_PROTOCOL_VERSION,
  RswsErrorCode,
  RswsFrameType,
  RswsProtocolError,
  decodeRswsFrame,
  encodeRswsFrame,
  isRetryableRswsErrorCode,
} from './protocol.js';
import {
  MemoryOpStore,
  type OfflineOpStore,
  type RejectedDeltaRecord,
  type StoredSnapshotRecord,
} from './storage.js';
import type {
  CollabLogFn,
  PluginHostContext,
  SyncAdapterCallbacks,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncAuthConfig,
  SyncConnectionState,
  SyncErrorPayload,
  SyncPeerPresence,
  SyncSessionConfig,
  WebSocketConstructor,
  WebSocketFactory,
  WebSocketLike,
} from './types.js';

/** WebSocket readyState constants (RFC 6455). */
const WS_OPEN = 1;
const WS_CLOSING = 2;
const WS_CLOSED = 3;

/** Hard minimum presence send interval: 50 ms (guarantees <= 20 packets/second). */
export const MIN_PRESENCE_INTERVAL_MS = 50;

const DEFAULT_INITIAL_RECONNECT_MS = 500;
const DEFAULT_MAX_RECONNECT_MS = 30_000;
const DEFAULT_RECONNECT_MULTIPLIER = 2;
const DEFAULT_HANDSHAKE_TIMEOUT_MS = 10_000;
const DEFAULT_PRESENCE_STALE_MS = 30_000;
const RESEND_DELAY_MS = 1_000;

export const LAN_COLLAB_PROTOCOL_ID = 'rsws-lan';
export const LAN_COLLAB_PLUGIN_ID = 'rspreadsheet.collab-lan';

export interface LanCollabClientOptions {
  /** Custom `OfflineOpStore` (defaults to `MemoryOpStore`). */
  readonly store?: OfflineOpStore;
  /** Optional `WebSocket` constructor for DI (e.g. MockWebSocket or `ws`). */
  readonly WebSocket?: WebSocketConstructor;
  /** Optional factory returning a `WebSocketLike` instance (takes priority over `WebSocket`). */
  readonly webSocketFactory?: WebSocketFactory;
  /** Minimum interval between outgoing `PRESENCE_UPDATE` frames in ms (clamped >= 50 ms). */
  readonly presenceIntervalMs?: number;
  /** Time in ms after which silent remote peers are evicted from `activePeers`. Default: 30,000 ms. */
  readonly presenceStaleTimeoutMs?: number;
  /** Timeout in ms waiting for `SERVER_WELCOME` after socket open. Default: 10,000 ms. */
  readonly handshakeTimeoutMs?: number;
  /** Maximum RSWS binary frame size in bytes (clamped <= 16 MiB). */
  readonly maxFrameBytes?: number;
  /**
   * Optional predicate that determines whether a queued delta is already
   * reflected in an `ACK_CHECKPOINT` `stateVector`.
   *
   * RSWS v1 ACK contract (zero-data-loss guarantee):
   * - Every outgoing `OP_DELTA` carries `clientSeq` (the monotonic `OfflineOpStore` seq).
   * - When `isDeltaCoveredByStateVector` is provided, pending deltas are pruned
   *   if and only if `isDeltaCoveredByStateVector(delta, serverStateVector)` returns `true`.
   * - Otherwise, pending deltas are pruned ONLY when `ACK_CHECKPOINT` carries an
   *   explicit `ackedClientSeq` matching that exact queued delta's `seq`.
   * - The client NEVER blindly shifts/drops the oldest in-flight op on an
   *   unattributed `ACK_CHECKPOINT` (preventing silent data loss after `ERROR_FRAME`).
   */
  readonly isDeltaCoveredByStateVector?: (
    delta: Uint8Array,
    serverStateVector: Uint8Array,
  ) => boolean;
  /** Optional clock provider for deterministic tests. */
  readonly now?: () => number;
  /** Optional PRNG in `[0, 1)` for deterministic backoff jitter tests. */
  readonly random?: () => number;
  /** Optional structured logger. */
  readonly log?: CollabLogFn;
}

interface TrackedPeer {
  readonly presence: SyncPeerPresence;
  lastSeenMs: number;
}

interface PendingConnectDeferred {
  resolve: () => void;
  reject: (err: Error) => void;
}

interface ActiveConnectionState {
  readonly gen: number;
  welcomed: boolean;
  closed: boolean;
  receivedFrameTooLargeError: boolean;
  readonly inFlightSeqs: number[];
  readonly inFlightSeqSet: Set<number>;
  readonly deferredRetrySeqSet: Set<number>;
}

function isNonRetryableOpRejectionError(errorCode: number): boolean {
  return (
    errorCode === RswsErrorCode.ForbiddenWrite ||
    errorCode === RswsErrorCode.FrameTooLarge ||
    errorCode === RswsErrorCode.MalformedFrame
  );
}

interface ProtocolMismatchMeta {
  readonly clientProtocolVersion?: number;
  readonly serverProtocolVersion?: number;
  readonly upgradeTarget?: 'client' | 'server' | 'unknown';
}

function parseProtocolVersionMismatchMeta(
  code: number | string,
  reason: string,
): ProtocolMismatchMeta {
  const match = /Unsupported RSWS protocol version (\d+);\s*expected (\d+)/i.exec(reason);
  if (match) {
    const clientVer = Number(match[1]);
    const serverVer = Number(match[2]);
    const upgradeTarget: 'client' | 'server' | 'unknown' =
      clientVer < serverVer ? 'client' : clientVer > serverVer ? 'server' : 'unknown';
    return {
      clientProtocolVersion: clientVer,
      serverProtocolVersion: serverVer,
      upgradeTarget,
    };
  }
  if (
    code === 'UNSUPPORTED_PROTOCOL_VERSION' ||
    (code === RswsErrorCode.InvalidProtocol && /protocol version/i.test(reason))
  ) {
    return { upgradeTarget: 'unknown' };
  }
  return {};
}

function attachErrorMeta(error: Error, payload: SyncErrorPayload): Error {
  const target = error as Error & {
    code?: number | string;
    retryable?: boolean;
    clientProtocolVersion?: number;
    serverProtocolVersion?: number;
    upgradeTarget?: 'client' | 'server' | 'unknown';
  };
  if (target.code === undefined) {
    target.code = payload.code;
  }
  target.retryable = payload.retryable;
  if (payload.clientProtocolVersion !== undefined) {
    target.clientProtocolVersion = payload.clientProtocolVersion;
  }
  if (payload.serverProtocolVersion !== undefined) {
    target.serverProtocolVersion = payload.serverProtocolVersion;
  }
  if (payload.upgradeTarget !== undefined) {
    target.upgradeTarget = payload.upgradeTarget;
  }
  return error;
}

/**
 * Local-First LAN WebSocket Collaboration Client implementing `SyncAdapterSession`.
 */
export class LanCollabClient implements SyncAdapterSession {
  readonly config: SyncSessionConfig;
  readonly store: OfflineOpStore;

  private readonly ownsStore: boolean;
  private readonly wsFactory: WebSocketFactory;
  private readonly presenceIntervalMs: number;
  private readonly presenceStaleTimeoutMs: number;
  private readonly handshakeTimeoutMs: number;
  private readonly maxFrameBytes: number;
  private readonly isDeltaCoveredByStateVector?: (
    delta: Uint8Array,
    serverStateVector: Uint8Array,
  ) => boolean;
  private readonly now: () => number;
  private readonly random: () => number;
  private readonly log?: CollabLogFn;

  private _state: SyncConnectionState = 'disconnected';
  private _peerId: number | null = null;
  private _colorSlot: number | null = null;
  private _lastServerStateVector: Uint8Array = new Uint8Array(0);
  private localStateVector: Uint8Array = new Uint8Array(0);

  private socket: WebSocketLike | null = null;
  private connectionGen = 0;
  private welcomed = false;
  private disposed = false;
  private manualDisconnect = false;
  private suppressReconnect = false;
  private reconnectAttempts = 0;

  private reconnectTimer: ReturnType<typeof setTimeout> | null = null;
  private handshakeTimer: ReturnType<typeof setTimeout> | null = null;
  private presenceTimer: ReturnType<typeof setTimeout> | null = null;
  private stalePeerTimer: ReturnType<typeof setInterval> | null = null;
  private resendTimer: ReturnType<typeof setTimeout> | null = null;

  private lastPresenceSentAtMs = Number.NEGATIVE_INFINITY;
  private queuedPresence: SyncPeerPresence | null = null;
  private lastLocalPresence: SyncPeerPresence | null = null;

  private readonly peers = new Map<number, TrackedPeer>();
  private readonly subscribers = new Set<SyncAdapterCallbacks>();
  private activeConn: ActiveConnectionState | null = null;
  private queueMutex: Promise<void> = Promise.resolve();
  private connectDeferred: PendingConnectDeferred | null = null;
  private consecutiveSendFailures = 0;

  constructor(config: SyncSessionConfig, options: LanCollabClientOptions = {}) {
    validateSessionConfig(config);
    validateClientOptions(options);
    this.config = {
      ...config,
      endpointUrl: config.endpointUrl.trim(),
      roomId: config.roomId.trim(),
    };

    if (options.store) {
      this.store = options.store;
      this.ownsStore = false;
    } else {
      this.store = new MemoryOpStore({
        ...(options.now ? { now: options.now } : {}),
        maxDeltaBytes: resolveClientMaxFrameBytes(options.maxFrameBytes),
      });
      this.ownsStore = true;
    }

    this.wsFactory = resolveWebSocketFactory(options);
    this.presenceIntervalMs = Math.max(
      MIN_PRESENCE_INTERVAL_MS,
      options.presenceIntervalMs ?? MIN_PRESENCE_INTERVAL_MS,
    );
    this.presenceStaleTimeoutMs = Math.max(
      1_000,
      options.presenceStaleTimeoutMs ?? DEFAULT_PRESENCE_STALE_MS,
    );
    this.handshakeTimeoutMs = Math.max(
      100,
      options.handshakeTimeoutMs ?? DEFAULT_HANDSHAKE_TIMEOUT_MS,
    );
    this.maxFrameBytes = resolveClientMaxFrameBytes(options.maxFrameBytes);
    if (options.isDeltaCoveredByStateVector) {
      this.isDeltaCoveredByStateVector = options.isDeltaCoveredByStateVector;
    }
    this.now = options.now ?? (() => Date.now());
    this.random = options.random ?? (() => Math.random());
    if (options.log) {
      this.log = options.log;
    }
  }

  get state(): SyncConnectionState {
    return this._state;
  }

  get peerId(): number | null {
    return this._peerId;
  }

  get colorSlot(): number | null {
    return this._colorSlot;
  }

  get activePeers(): readonly SyncPeerPresence[] {
    return Array.from(this.peers.values(), (entry) => entry.presence);
  }

  get lastServerStateVector(): Uint8Array {
    return this._lastServerStateVector.slice();
  }

  /** Updates the local engine state vector used in future `CLIENT_HELLO` reconnect handshakes. */
  updateLocalStateVector(stateVector: Uint8Array): void {
    this.localStateVector = stateVector.slice();
  }

  async saveLocalSnapshot(snapshot: Uint8Array, stateVector: Uint8Array): Promise<void> {
    this.assertNotDisposed();
    this.localStateVector = stateVector.slice();
    await this.store.saveSnapshot(this.config.roomId, snapshot, stateVector);
  }

  async loadLocalSnapshot(): Promise<StoredSnapshotRecord | null> {
    this.assertNotDisposed();
    return this.store.loadSnapshot(this.config.roomId);
  }

  async getPendingDeltaCount(): Promise<number> {
    this.assertNotDisposed();
    return this.store.getPendingCount(this.config.roomId);
  }

  /** Returns the number of local edits quarantined after server rejection. */
  async getRejectedCount(): Promise<number> {
    this.assertNotDisposed();
    return (await this.store.getRejectedCount?.(this.config.roomId)) ?? 0;
  }

  /** Lists all local edits quarantined after server rejection without deleting them. */
  async listRejectedDeltas(): Promise<readonly RejectedDeltaRecord[]> {
    this.assertNotDisposed();
    return (await this.store.listRejectedDeltas?.(this.config.roomId)) ?? [];
  }

  /** Explicitly discards quarantined rejected edits once the user exported or dismissed them. */
  async discardRejectedDeltas(seqs?: readonly number[]): Promise<number> {
    this.assertNotDisposed();
    return this.runSerializedQueueOp(async () => {
      this.assertNotDisposed();
      return (await this.store.discardRejectedDeltas?.(this.config.roomId, seqs)) ?? 0;
    });
  }

  /** Re-queues quarantined rejected edits (e.g. after permissions are restored) and flushes if connected. */
  async requeueRejectedDeltas(seqs?: readonly number[]): Promise<number> {
    this.assertNotDisposed();
    return this.runSerializedQueueOp(async () => {
      this.assertNotDisposed();
      const moved = (await this.store.requeueRejectedDeltas?.(this.config.roomId, seqs)) ?? [];
      if (moved.length > 0 && this.isReadyToSend()) {
        await this.flushPendingDeltas(this.connectionGen);
      }
      return moved.length;
    });
  }

  subscribe(callbacks: SyncAdapterCallbacks): () => void {
    this.subscribers.add(callbacks);
    return () => {
      this.subscribers.delete(callbacks);
    };
  }

  /**
   * Opens a WebSocket connection to the LAN sync server and resolves once
   * `SERVER_WELCOME` has been received and processed.
   */
  connect(initialStateVector: Uint8Array): Promise<void> {
    this.assertNotDisposed();
    this.localStateVector = initialStateVector.slice();
    this.manualDisconnect = false;
    this.suppressReconnect = false;
    this.reconnectAttempts = 0;

    if (this._state === 'connected' && this.welcomed && this.socket?.readyState === WS_OPEN) {
      return Promise.resolve();
    }

    this.clearAllTimers();
    this.rejectPendingConnect(new Error('Superseded by a new connect() call.'));
    this.teardownSocket(true);

    return new Promise<void>((resolve, reject) => {
      this.connectDeferred = { resolve, reject };
      this.openConnection(false);
    });
  }

  /**
   * Gracefully closes the active WebSocket connection, notifies peers of
   * departure when open, cancels all timers, and preserves any unacknowledged
   * pending deltas inside `OfflineOpStore`.
   */
  async disconnect(): Promise<void> {
    const prevSocket = this.socket;
    const wasWelcomed = this.welcomed;
    const leavePresence = this.lastLocalPresence;

    this.connectionGen += 1;
    const disconnectGen = this.connectionGen;
    this.manualDisconnect = true;
    this.suppressReconnect = true;
    this.welcomed = false;
    this.clearAllTimers();
    this.rejectPendingConnect(new Error('Disconnected before SERVER_WELCOME was received.'));

    if (prevSocket && prevSocket.readyState === WS_OPEN && wasWelcomed && leavePresence) {
      try {
        const leaveFrame = encodeRswsFrame(
          {
            type: RswsFrameType.PresenceUpdate,
            presence: leavePresence,
            leaving: true,
          },
          { maxFrameBytes: this.maxFrameBytes },
        );
        prevSocket.send(leaveFrame);
      } catch {
        // Best-effort leave notification on disconnect.
      }
    }

    this.teardownSocket(true);
    this.resetInFlightTracking();
    this.queuedPresence = null;

    this.transitionAndClearPeers('disconnected', disconnectGen, true);
  }

  /**
   * Persists a CRDT delta into `OfflineOpStore` and transmits it as an `OP_DELTA`
   * frame if connected. If offline or sending fails, the delta remains safely in
   * `OfflineOpStore` and is automatically replayed upon reconnect.
   *
   * Rejects the entire delta without truncation if the resulting frame exceeds
   * 16 MiB (`MAX_RSWS_FRAME_BYTES`).
   */
  async sendDelta(delta: Uint8Array): Promise<void> {
    this.assertNotDisposed();

    // Validate full wire size (including u64 clientSeq header) before persisting or sending (never truncate).
    try {
      encodeRswsFrame(
        { type: RswsFrameType.OpDelta, delta, clientSeq: 0 },
        { maxFrameBytes: this.maxFrameBytes },
      );
    } catch (err) {
      if (err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE') {
        this.emitError({
          code: RswsErrorCode.FrameTooLarge,
          message: err.message,
          retryable: false,
          localChangeUnsynced: true,
        });
      }
      throw err;
    }

    await this.store.appendPendingDelta(this.config.roomId, delta);

    if (this.isReadyToSend()) {
      await this.flushPendingDeltas(this.connectionGen);
    }
  }

  /**
   * Sends ephemeral cursor/selection awareness throttled to <= 20 packets/s
   * (>= 50 ms spacing) with trailing-edge coalescing so final cursor state is
   * never lost.
   */
  sendPresence(presence: SyncPeerPresence): void {
    if (this.disposed) {
      return;
    }

    const normalized: SyncPeerPresence = {
      ...presence,
      peerId: this._peerId ?? presence.peerId,
      colorSlot: this._colorSlot ?? presence.colorSlot,
    };
    this.lastLocalPresence = normalized;

    if (!this.isReadyToSend()) {
      this.queuedPresence = normalized;
      return;
    }

    const nowMs = this.now();
    const elapsed = nowMs - this.lastPresenceSentAtMs;
    if (elapsed < 0 || elapsed >= this.presenceIntervalMs) {
      this.clearPresenceTimer();
      this.queuedPresence = null;
      this.transmitPresenceNow(normalized, nowMs);
      return;
    }

    this.queuedPresence = normalized;
    if (this.presenceTimer === null) {
      this.schedulePresenceFlush(Math.max(1, this.presenceIntervalMs - elapsed));
    }
  }

  private schedulePresenceFlush(waitMs: number): void {
    this.presenceTimer = setTimeout(() => {
      this.presenceTimer = null;
      if (this.disposed || !this.isReadyToSend() || !this.queuedPresence) {
        return;
      }
      const nowMs = this.now();
      const elapsed = nowMs - this.lastPresenceSentAtMs;
      if (elapsed >= 0 && elapsed < this.presenceIntervalMs) {
        this.schedulePresenceFlush(Math.max(1, this.presenceIntervalMs - elapsed));
        return;
      }
      const latest = this.queuedPresence;
      this.queuedPresence = null;
      this.transmitPresenceNow(latest, nowMs);
    }, waitMs);
  }

  /** Explicitly notifies peers that the local user left the room (if connected). */
  leavePresence(): void {
    if (this.disposed || !this.isReadyToSend() || !this.lastLocalPresence) {
      return;
    }
    this.clearPresenceTimer();
    this.queuedPresence = null;
    try {
      const frame = encodeRswsFrame(
        {
          type: RswsFrameType.PresenceUpdate,
          presence: this.lastLocalPresence,
          leaving: true,
        },
        { maxFrameBytes: this.maxFrameBytes },
      );
      this.socket?.send(frame);
    } catch {
      // Ignore send errors on best-effort leave.
    }
  }

  async dispose(): Promise<void> {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    await this.disconnect();
    this.subscribers.clear();
    if (this.ownsStore) {
      await this.store.close();
    }
  }

  /* ============================================================================
   * Connection Lifecycle & Wire Handling
   * ============================================================================ */

  private openConnection(isReconnect: boolean): void {
    if (this.disposed || this.manualDisconnect) {
      return;
    }

    this.connectionGen += 1;
    const gen = this.connectionGen;
    const conn: ActiveConnectionState = {
      gen,
      welcomed: false,
      closed: false,
      receivedFrameTooLargeError: false,
      inFlightSeqs: [],
      inFlightSeqSet: new Set<number>(),
      deferredRetrySeqSet: new Set<number>(),
    };
    this.activeConn = conn;
    this.welcomed = false;
    this.setState(isReconnect ? 'reconnecting' : 'connecting');

    // Guard against disconnect()/dispose()/connect() invoked synchronously inside onStateChange.
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }

    let ws: WebSocketLike;
    try {
      ws = this.wsFactory(this.config.endpointUrl);
    } catch (err) {
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return;
      }
      const message = err instanceof Error ? err.message : String(err);
      this.emitError({
        code: 'WS_CREATE_FAILED',
        message: `Failed to create WebSocket for "${this.config.endpointUrl}": ${message}`,
        retryable: true,
      });
      this.handleConnectionFailure(gen, new Error(message));
      return;
    }

    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      try {
        ws.onopen = null;
        ws.onmessage = null;
        ws.onerror = null;
        ws.onclose = null;
        if (ws.readyState !== WS_CLOSING && ws.readyState !== WS_CLOSED) {
          ws.close(1000, 'Connection aborted');
        }
      } catch {
        // Ignore close errors on aborted socket.
      }
      return;
    }

    this.socket = ws;
    ws.binaryType = 'arraybuffer';

    // Strict per-connection FIFO queue ensuring sequential frame processing (even for async Blobs).
    let incomingChain: Promise<void> = Promise.resolve();
    let pendingIncoming = 0;

    this.startHandshakeTimer(gen);

    ws.onopen = () => {
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return;
      }
      this.sendClientHello(gen, ws);
    };

    ws.onmessage = (event) => {
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return;
      }
      const rawData = event.data;
      pendingIncoming += 1;
      let settled = false;
      const markSettled = () => {
        if (!settled) {
          settled = true;
          pendingIncoming -= 1;
        }
      };
      incomingChain = incomingChain
        .then(() => this.handleRawMessage(conn, rawData, markSettled))
        .catch((err) => {
          markSettled();
          if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
            return;
          }
          this.log?.('error', 'Unexpected error handling incoming RSWS frame', err);
          this.emitError({
            code: RswsErrorCode.MalformedFrame,
            message: err instanceof Error ? err.message : String(err),
            retryable: false,
          });
        })
        .finally(markSettled);
    };

    ws.onerror = () => {
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return;
      }
      this.log?.('warn', 'WebSocket transport error occurred', {
        endpointUrl: this.config.endpointUrl,
        roomId: this.config.roomId,
      });
    };

    ws.onclose = (event) => {
      if (gen !== this.connectionGen || this.disposed) {
        return;
      }
      conn.closed = true;
      ws.onopen = null;
      ws.onmessage = null;
      ws.onerror = null;
      ws.onclose = null;
      this.clearHandshakeTimer();
      this.clearStalePeerTimer();
      this.clearPresenceTimer();
      this.clearResendTimer();
      this.socket = null;
      this.welcomed = false;

      const finalizeClose = () => {
        if (gen !== this.connectionGen || this.disposed) {
          return;
        }
        if (this.manualDisconnect || this.suppressReconnect) {
          const nextState = this._state !== 'error' ? 'disconnected' : null;
          this.transitionAndClearPeers(nextState, gen);
          return;
        }

        const reason = event?.reason
          ? `WebSocket closed (code ${event.code ?? 1006}: ${event.reason})`
          : `WebSocket closed (code ${event?.code ?? 1006})`;

        // Proxy/transport-level 1009 (Message Too Big) without a preceding RSWS ERROR_FRAME(1003):
        // quarantine the rejected in-flight delta so reconnect does not enter an infinite kick loop
        // while preserving the rejected payload for inspection/export.
        if (
          event?.code === 1009 &&
          conn.welcomed &&
          !conn.receivedFrameTooLargeError &&
          conn.inFlightSeqs.length > 0
        ) {
          void this.quarantineRejectedInFlightDelta(
            conn,
            undefined,
            RswsErrorCode.FrameTooLarge,
            event.reason || reason,
          )
            .then((q) => {
              if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
                return;
              }
              this.emitError({
                code: RswsErrorCode.FrameTooLarge,
                message: event.reason || reason,
                retryable: false,
                ...(q.rejectedSeq !== undefined ? { rejectedSeq: q.rejectedSeq } : {}),
                ...(q.rejectedCount > 0 ? { rejectedCount: q.rejectedCount } : {}),
                localChangeUnsynced: true,
              });
              if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
                return;
              }
              this.handleConnectionFailure(gen, new Error(reason));
            })
            .catch(() => {
              if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
                return;
              }
              this.handleConnectionFailure(gen, new Error(reason));
            });
          return;
        }

        this.handleConnectionFailure(gen, new Error(reason));
      };

      // Drain queued incoming frames (e.g. same-tick ACK_CHECKPOINT / ERROR_FRAME arriving right
      // before Close(1009)) before scheduling reconnect or finalizing close state.
      if (pendingIncoming > 0) {
        void incomingChain.then(finalizeClose, finalizeClose);
      } else {
        finalizeClose();
      }
    };
  }

  private sendClientHello(gen: number, ws: WebSocketLike): void {
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }
    try {
      const helloFrame = encodeRswsFrame(
        {
          type: RswsFrameType.ClientHello,
          protocolVersion: RSWS_PROTOCOL_VERSION,
          roomId: this.config.roomId,
          authTokenOrPin: formatAuthTokenOrPin(this.config.auth),
          stateVector: this.localStateVector,
          displayName: this.config.displayName,
        },
        { maxFrameBytes: this.maxFrameBytes },
      );
      ws.send(helloFrame);
    } catch (err) {
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return;
      }
      const message = err instanceof Error ? err.message : String(err);
      if (err instanceof RswsProtocolError) {
        const deferred = this.connectDeferred;
        this.connectDeferred = null;
        this.suppressReconnect = true;
        this.connectionGen += 1;
        const fatalGen = this.connectionGen;
        this.clearAllTimers();
        this.teardownSocket(true);
        if (this.transitionAndClearPeers('error', fatalGen)) {
          this.emitError({
            code: err.code,
            message: `Failed to send CLIENT_HELLO: ${message}`,
            retryable: false,
          });
        }
        deferred?.reject(err);
      } else {
        this.teardownSocket(true);
        this.emitError({
          code: 'HELLO_SEND_FAILED',
          message: `Failed to send CLIENT_HELLO: ${message}`,
          retryable: true,
        });
        if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
          return;
        }
        this.handleConnectionFailure(gen, err instanceof Error ? err : new Error(message));
      }
    }
  }

  private failHandshakeProtocolError(payload: SyncErrorPayload, rejectionError: Error): void {
    const deferred = this.connectDeferred;
    this.connectDeferred = null;
    this.suppressReconnect = true;
    this.connectionGen += 1;
    const fatalGen = this.connectionGen;
    this.clearAllTimers();
    this.teardownSocket(true);
    this.resetInFlightTracking();
    if (this.transitionAndClearPeers('error', fatalGen)) {
      this.emitError(payload);
    }
    deferred?.reject(rejectionError);
  }

  private async handleRawMessage(
    conn: ActiveConnectionState,
    rawData: unknown,
    markSettled: () => void,
  ): Promise<void> {
    const gen = conn.gen;
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      markSettled();
      return;
    }

    let bytes: Uint8Array;
    try {
      bytes = await toUint8Array(rawData);
    } catch (err) {
      markSettled();
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) return;
      const message = err instanceof Error ? err.message : 'Received non-binary WebSocket message.';
      const payload: SyncErrorPayload = {
        code: RswsErrorCode.MalformedFrame,
        message,
        retryable: false,
      };
      if (!conn.welcomed) {
        this.failHandshakeProtocolError(payload, err instanceof Error ? err : new Error(message));
        return;
      }
      this.emitError(payload);
      return;
    }

    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      markSettled();
      return;
    }

    let frame;
    try {
      frame = decodeRswsFrame(bytes, { maxFrameBytes: this.maxFrameBytes });
    } catch (err) {
      markSettled();
      const isTooLarge = err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE';
      const isUnsupportedVer =
        err instanceof RswsProtocolError && err.code === 'UNSUPPORTED_PROTOCOL_VERSION';
      const code = isTooLarge
        ? RswsErrorCode.FrameTooLarge
        : isUnsupportedVer
          ? RswsErrorCode.InvalidProtocol
          : RswsErrorCode.MalformedFrame;
      const message = err instanceof Error ? err.message : String(err);
      const versionMeta = parseProtocolVersionMismatchMeta(code, message);
      const payload: SyncErrorPayload = {
        code,
        message,
        retryable: false,
        ...versionMeta,
      };
      if (!conn.welcomed) {
        const rejectionErr = attachErrorMeta(
          err instanceof Error ? err : new Error(message),
          payload,
        );
        this.failHandshakeProtocolError(payload, rejectionErr);
        return;
      }
      this.emitError(payload);
      return;
    }

    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      markSettled();
      return;
    }

    switch (frame.type) {
      case RswsFrameType.ServerWelcome:
        this.handleServerWelcome(conn, frame, markSettled);
        break;
      case RswsFrameType.OpDelta:
        markSettled();
        this.handleIncomingOpDelta(frame);
        break;
      case RswsFrameType.PresenceUpdate:
        markSettled();
        if (!conn.closed) {
          this.handleIncomingPresence(frame);
        }
        break;
      case RswsFrameType.AckCheckpoint:
        await this.handleAckCheckpoint(conn, frame, markSettled);
        break;
      case RswsFrameType.ErrorFrame:
        await this.handleServerErrorFrame(conn, frame, markSettled);
        break;
      case RswsFrameType.ClientHello: {
        markSettled();
        const message = 'Client unexpectedly received CLIENT_HELLO frame from server.';
        const payload: SyncErrorPayload = {
          code: RswsErrorCode.MalformedFrame,
          message,
          retryable: false,
        };
        if (!conn.welcomed) {
          this.failHandshakeProtocolError(
            payload,
            new RswsProtocolError('INVALID_FIELD', message),
          );
          return;
        }
        this.emitError(payload);
        break;
      }
    }
  }

  private handleServerWelcome(
    conn: ActiveConnectionState,
    frame: Extract<ReturnType<typeof decodeRswsFrame>, { type: typeof RswsFrameType.ServerWelcome }>,
    markSettled: () => void,
  ): void {
    const gen = conn.gen;
    if (conn.closed || gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      markSettled();
      return;
    }

    this.clearHandshakeTimer();
    this.welcomed = true;
    conn.welcomed = true;
    this.reconnectAttempts = 0;
    this.consecutiveSendFailures = 0;
    this._peerId = frame.assignedPeerId;
    this._colorSlot = frame.colorSlot;

    const nowMs = this.now();
    this.peers.clear();
    for (const peer of frame.activePeers) {
      if (peer.peerId !== frame.assignedPeerId) {
        this.peers.set(peer.peerId, { presence: peer, lastSeenMs: nowMs });
      }
    }

    markSettled();
    this.setState('connected');
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }

    this.startStalePeerTimer();

    const deferred = this.connectDeferred;
    this.connectDeferred = null;
    deferred?.resolve();

    const welcomePayload = {
      assignedPeerId: frame.assignedPeerId,
      colorSlot: frame.colorSlot,
      ...(frame.missingDelta.byteLength > 0 ? { missingDelta: frame.missingDelta } : {}),
      activePeers: this.activePeers,
      roomTimezoneOffsetMinutes: frame.roomTimezoneOffsetMinutes ?? 0,
    };

    for (const sub of [...this.subscribers]) {
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return;
      }
      try {
        sub.onWelcome?.(welcomePayload);
      } catch (err) {
        this.log?.('error', 'Subscriber onWelcome threw an error', err);
      }
    }
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }

    this.emitPresence();
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }

    // Replay all unacknowledged deltas persisted while offline (errors routed to onError, never unhandled).
    void this.flushPendingDeltas(gen).catch((err) => {
      if (this.disposed) return;
      this.log?.('error', 'Unexpected error flushing pending deltas after SERVER_WELCOME', err);
      this.emitError({
        code: 'OFFLINE_STORE_FLUSH_FAILED',
        message: err instanceof Error ? err.message : String(err),
        retryable: true,
      });
    });

    // Flush queued local presence if user moved cursor while reconnecting.
    if (this.queuedPresence) {
      const pending = this.queuedPresence;
      this.queuedPresence = null;
      this.sendPresence(pending);
    }
  }

  private handleIncomingOpDelta(
    frame: Extract<ReturnType<typeof decodeRswsFrame>, { type: typeof RswsFrameType.OpDelta }>,
  ): void {
    const envelope = {
      roomId: this.config.roomId,
      delta: frame.delta,
      ...(frame.originPeerId !== undefined ? { originPeerId: frame.originPeerId } : {}),
      receivedAtMs: this.now(),
    };
    for (const sub of [...this.subscribers]) {
      try {
        sub.onDelta?.(envelope);
      } catch (err) {
        this.log?.('error', 'Subscriber onDelta threw an error', err);
      }
    }
  }

  private handleIncomingPresence(
    frame: Extract<ReturnType<typeof decodeRswsFrame>, { type: typeof RswsFrameType.PresenceUpdate }>,
  ): void {
    const { presence, leaving } = frame;
    if (this._peerId !== null && presence.peerId === this._peerId) {
      return;
    }

    if (leaving) {
      if (this.peers.delete(presence.peerId)) {
        this.emitPresence();
      }
      return;
    }

    this.peers.set(presence.peerId, {
      presence,
      lastSeenMs: this.now(),
    });
    this.emitPresence();
  }

  private async handleAckCheckpoint(
    conn: ActiveConnectionState,
    frame: Extract<ReturnType<typeof decodeRswsFrame>, { type: typeof RswsFrameType.AckCheckpoint }>,
    markSettled: () => void,
  ): Promise<void> {
    const gen = conn.gen;
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      markSettled();
      return;
    }

    this._lastServerStateVector = frame.stateVector.slice();

    try {
      await this.runSerializedQueueOp(async () => {
        if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
          return;
        }
        if (this.isDeltaCoveredByStateVector) {
          const pending = await this.store.listPendingDeltas(this.config.roomId);
          const coveredSeqs: number[] = [];
          for (const rec of pending) {
            if (this.isDeltaCoveredByStateVector(rec.delta, frame.stateVector)) {
              coveredSeqs.push(rec.seq);
            }
          }
          if (coveredSeqs.length > 0) {
            await this.store.removePendingDeltas(this.config.roomId, coveredSeqs);
            if (gen === this.connectionGen) {
              this.removeFromInFlight(conn, coveredSeqs);
            }
          }
        } else if (frame.ackedClientSeq !== undefined) {
          const ackedSeq = frame.ackedClientSeq;
          await this.store.removePendingDeltas(this.config.roomId, [ackedSeq]);
          if (gen === this.connectionGen) {
            this.removeFromInFlight(conn, [ackedSeq]);
          }
        } else {
          // Safety: never blindly pop inFlightSeqs.shift() without either
          // an explicit ackedClientSeq or a state-vector coverage predicate.
          this.log?.(
            'warn',
            'Received ACK_CHECKPOINT without ackedClientSeq and no isDeltaCoveredByStateVector predicate configured; preserving pending deltas in OfflineOpStore.',
          );
        }
      });
    } catch (err) {
      if (this.disposed) {
        markSettled();
        return;
      }
      this.log?.('error', 'Failed to prune acknowledged deltas from OfflineOpStore', err);
      this.emitError({
        code: 'OFFLINE_STORE_ACK_FAILED',
        message: err instanceof Error ? err.message : String(err),
        retryable: true,
      });
    }

    markSettled();
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }

    const ackPayload = {
      stateVector: frame.stateVector.slice(),
      serverTimestampMs: frame.serverTimestampMs ?? this.now(),
      ...(frame.ackedClientSeq !== undefined ? { ackedClientSeq: frame.ackedClientSeq } : {}),
    };
    for (const sub of [...this.subscribers]) {
      try {
        sub.onAck?.(ackPayload);
      } catch (err) {
        this.log?.('error', 'Subscriber onAck threw an error', err);
      }
    }
  }

  private async handleServerErrorFrame(
    conn: ActiveConnectionState,
    frame: Extract<ReturnType<typeof decodeRswsFrame>, { type: typeof RswsFrameType.ErrorFrame }>,
    markSettled: () => void,
  ): Promise<void> {
    const gen = conn.gen;
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      markSettled();
      return;
    }

    const retryable = isRetryableRswsErrorCode(frame.errorCode);
    const reason =
      frame.reason.trim().length > 0
        ? frame.reason
        : `Server returned error code ${frame.errorCode}.`;

    const versionMeta = parseProtocolVersionMismatchMeta(frame.errorCode, reason);
    const payload: SyncErrorPayload = {
      code: frame.errorCode,
      message: reason,
      retryable,
      ...versionMeta,
    };

    const isFatalSessionError =
      frame.errorCode === RswsErrorCode.AuthFailed ||
      frame.errorCode === RswsErrorCode.AuthExpired ||
      frame.errorCode === RswsErrorCode.InvalidProtocol ||
      frame.errorCode === RswsErrorCode.RoomNotFound;

    if (isFatalSessionError || (!conn.welcomed && !retryable)) {
      markSettled();
      const deferred = this.connectDeferred;
      this.connectDeferred = null;
      this.suppressReconnect = true;
      this.connectionGen += 1;
      const fatalGen = this.connectionGen;
      this.clearAllTimers();
      this.teardownSocket(true);
      this.welcomed = false;
      this.resetInFlightTracking();
      if (this.transitionAndClearPeers('error', fatalGen)) {
        this.emitError(payload);
      }
      const rejectionErr = attachErrorMeta(
        new Error(`[RSWS ${frame.errorCode}] ${reason}`),
        payload,
      );
      deferred?.reject(rejectionErr);
      return;
    }

    // Non-fatal server error after SERVER_WELCOME:
    // - Retryable errors (RATE_LIMITED, SERVER_BUSY, INTERNAL_ERROR) keep the op in OfflineOpStore
    //   and defer resend until RESEND_DELAY_MS.
    // - Non-retryable op-rejection errors (FORBIDDEN_WRITE, FRAME_TOO_LARGE, MALFORMED_FRAME)
    //   quarantine the rejected in-flight delta into rejected_deltas so reconnect never loops on it
    //   while preserving 100% of user edits for local export or recovery.
    // - Room-wide alerts like SAVE_FAILED (4001) leave pending deltas untouched.
    let finalPayload: SyncErrorPayload = payload;
    if (retryable) {
      const retrySeq = this.takeInFlightSeq(conn, frame.rejectedClientSeq);
      if (retrySeq !== undefined) {
        conn.deferredRetrySeqSet.add(retrySeq);
      }
      if (!conn.closed) {
        this.scheduleResend(conn);
      }
    } else if (isNonRetryableOpRejectionError(frame.errorCode)) {
      if (frame.errorCode === RswsErrorCode.FrameTooLarge) {
        conn.receivedFrameTooLargeError = true;
      }
      const q = await this.quarantineRejectedInFlightDelta(
        conn,
        frame.rejectedClientSeq,
        frame.errorCode,
        reason,
      );
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        markSettled();
        return;
      }
      finalPayload = {
        ...payload,
        ...(q.rejectedSeq !== undefined ? { rejectedSeq: q.rejectedSeq } : {}),
        ...(q.rejectedCount > 0 ? { rejectedCount: q.rejectedCount } : {}),
        localChangeUnsynced: true,
      };
    }

    markSettled();
    this.emitError(finalPayload);
  }

  private takeInFlightSeq(conn: ActiveConnectionState, exactSeq?: number): number | undefined {
    if (exactSeq !== undefined) {
      const idx = conn.inFlightSeqs.indexOf(exactSeq);
      if (idx !== -1) {
        conn.inFlightSeqs.splice(idx, 1);
      }
      conn.inFlightSeqSet.delete(exactSeq);
      conn.deferredRetrySeqSet.delete(exactSeq);
      return exactSeq;
    }
    const oldest = conn.inFlightSeqs.shift();
    if (oldest !== undefined) {
      conn.inFlightSeqSet.delete(oldest);
      conn.deferredRetrySeqSet.delete(oldest);
    }
    return oldest;
  }

  private async quarantineRejectedInFlightDelta(
    conn: ActiveConnectionState,
    exactSeq: number | undefined,
    errorCode: number | string,
    reason: string,
  ): Promise<{ readonly rejectedSeq?: number; readonly rejectedCount: number }> {
    const gen = conn.gen;
    try {
      return await this.runSerializedQueueOp(async () => {
        if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
          return { rejectedCount: 0 };
        }
        const rejectedSeq = this.takeInFlightSeq(conn, exactSeq);
        if (rejectedSeq !== undefined) {
          if (this.store.movePendingDeltaToRejected) {
            await this.store.movePendingDeltaToRejected(
              this.config.roomId,
              rejectedSeq,
              errorCode,
              reason,
            );
          } else {
            await this.store.removePendingDeltas(this.config.roomId, [rejectedSeq]);
          }
        }
        const rejectedCount = (await this.store.getRejectedCount?.(this.config.roomId)) ?? 0;
        return {
          ...(rejectedSeq !== undefined ? { rejectedSeq } : {}),
          rejectedCount,
        };
      });
    } catch (err) {
      if (this.disposed) {
        return { rejectedCount: 0 };
      }
      this.log?.('error', 'Failed to quarantine rejected OP_DELTA in OfflineOpStore', err);
      return { rejectedCount: 0 };
    }
  }

  /* ============================================================================
   * Offline Queue Flush & Backoff Reconnect
   * ============================================================================ */

  private runSerializedQueueOp<T>(fn: () => Promise<T>): Promise<T> {
    const next = this.queueMutex.then(fn, fn);
    this.queueMutex = next.then(
      () => undefined,
      () => undefined,
    );
    return next;
  }

  private removeFromInFlight(conn: ActiveConnectionState, seqs: readonly number[]): void {
    const removeSet = new Set(seqs);
    for (let i = conn.inFlightSeqs.length - 1; i >= 0; i -= 1) {
      const seq = conn.inFlightSeqs[i]!;
      if (removeSet.has(seq)) {
        conn.inFlightSeqs.splice(i, 1);
        conn.inFlightSeqSet.delete(seq);
      }
    }
    for (const seq of seqs) {
      conn.inFlightSeqSet.delete(seq);
      conn.deferredRetrySeqSet.delete(seq);
    }
  }

  /**
   * Sends every unacknowledged delta again after a pause: the server does not say which one it
   * turned down, and one that did arrive has no effect the second time.
   */
  private scheduleResend(conn: ActiveConnectionState): void {
    const gen = conn.gen;
    this.resendTimer ??= setTimeout(() => {
      this.resendTimer = null;
      if (conn.closed || gen !== this.connectionGen) return;
      conn.inFlightSeqs.length = 0;
      conn.inFlightSeqSet.clear();
      conn.deferredRetrySeqSet.clear();
      void this.flushPendingDeltas(gen);
    }, RESEND_DELAY_MS);
  }

  private async flushPendingDeltas(gen: number): Promise<void> {
    await this.runSerializedQueueOp(async () => {
      const conn = this.activeConn;
      if (!conn || conn.gen !== gen || gen !== this.connectionGen || !this.isReadyToSend()) {
        return;
      }
      try {
        const pending = await this.store.listPendingDeltas(this.config.roomId);
        for (const rec of pending) {
          if (conn.closed || gen !== this.connectionGen || !this.isReadyToSend()) {
            return;
          }
          if (conn.inFlightSeqSet.has(rec.seq) || conn.deferredRetrySeqSet.has(rec.seq)) {
            continue;
          }
          let frameBytes: Uint8Array;
          try {
            frameBytes = encodeRswsFrame(
              { type: RswsFrameType.OpDelta, delta: rec.delta, clientSeq: rec.seq },
              { maxFrameBytes: this.maxFrameBytes },
            );
          } catch (err) {
            const errMsg = err instanceof Error ? err.message : String(err);
            const errCode =
              err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE'
                ? RswsErrorCode.FrameTooLarge
                : RswsErrorCode.MalformedFrame;
            let rejectedCount = 0;
            if (err instanceof RswsProtocolError) {
              if (this.store.movePendingDeltaToRejected) {
                await this.store.movePendingDeltaToRejected(
                  this.config.roomId,
                  rec.seq,
                  errCode,
                  errMsg,
                );
              } else {
                await this.store.removePendingDeltas(this.config.roomId, [rec.seq]);
              }
              rejectedCount = (await this.store.getRejectedCount?.(this.config.roomId)) ?? 0;
            }
            this.emitError({
              code: errCode,
              message: errMsg,
              retryable: false,
              rejectedSeq: rec.seq,
              ...(rejectedCount > 0 ? { rejectedCount } : {}),
              localChangeUnsynced: true,
            });
            continue;
          }
          const sent = this.transmitPendingFrame(conn, rec.seq, frameBytes);
          if (!sent) {
            return;
          }
        }
      } catch (err) {
        if (this.disposed) {
          return;
        }
        this.log?.('error', 'Failed to flush pending deltas from OfflineOpStore', err);
        this.emitError({
          code: 'OFFLINE_STORE_FLUSH_FAILED',
          message: err instanceof Error ? err.message : String(err),
          retryable: true,
        });
      }
    });
  }

  private transmitPendingFrame(
    conn: ActiveConnectionState,
    seq: number,
    frameBytes: Uint8Array,
  ): boolean {
    const gen = conn.gen;
    if (!this.socket || this.socket.readyState !== WS_OPEN || !this.welcomed || conn.closed) {
      return false;
    }
    try {
      conn.inFlightSeqs.push(seq);
      conn.inFlightSeqSet.add(seq);
      this.socket.send(frameBytes);
      this.consecutiveSendFailures = 0;
      return true;
    } catch (err) {
      // Remove from in-flight tracking, KEEP intact in OfflineOpStore for retry.
      const idx = conn.inFlightSeqs.lastIndexOf(seq);
      if (idx >= 0) {
        conn.inFlightSeqs.splice(idx, 1);
      }
      conn.inFlightSeqSet.delete(seq);
      this.consecutiveSendFailures += 1;
      const message = err instanceof Error ? err.message : String(err);
      // Close broken transport first so any re-entrant connect() inside onError is untouched.
      conn.closed = true;
      this.teardownSocket(true);
      this.welcomed = false;
      this.resetInFlightTracking();
      this.emitError({
        code: 'SEND_FAILED',
        message: `Failed to send OP_DELTA (attempt #${this.consecutiveSendFailures}); delta preserved in offline store: ${message}`,
        retryable: true,
      });
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
        return false;
      }
      this.handleConnectionFailure(gen, new Error(`WebSocket send failed: ${message}`));
      return false;
    }
  }

  private transmitPresenceNow(presence: SyncPeerPresence, nowMs: number): void {
    if (!this.socket || this.socket.readyState !== WS_OPEN || !this.welcomed) {
      return;
    }
    try {
      const frame = encodeRswsFrame(
        { type: RswsFrameType.PresenceUpdate, presence },
        { maxFrameBytes: this.maxFrameBytes },
      );
      this.socket.send(frame);
      this.lastPresenceSentAtMs = nowMs;
    } catch (err) {
      this.log?.('warn', 'Failed to send PRESENCE_UPDATE', err);
    }
  }

  private handleConnectionFailure(gen: number, cause: Error): void {
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect) {
      return;
    }

    const reconnectCfg = this.config.reconnect;
    const enabled = reconnectCfg ? reconnectCfg.enabled : true;
    const maxAttempts = reconnectCfg?.maxAttempts ?? Number.POSITIVE_INFINITY;

    if (!enabled || this.suppressReconnect || this.reconnectAttempts >= maxAttempts) {
      const deferred = this.connectDeferred;
      this.connectDeferred = null;
      this.clearAllTimers();
      if (this.transitionAndClearPeers('error', gen) && !this.manualDisconnect) {
        this.emitError({
          code: 'CONNECTION_FAILED',
          message: cause.message,
          retryable: false,
        });
      }
      deferred?.reject(cause);
      return;
    }

    const rawInitial = reconnectCfg?.initialDelayMs;
    const initialDelay =
      rawInitial !== undefined && Number.isFinite(rawInitial) && rawInitial > 0
        ? Math.max(1, rawInitial)
        : DEFAULT_INITIAL_RECONNECT_MS;
    const rawMax = reconnectCfg?.maxDelayMs;
    const maxDelay =
      rawMax !== undefined && Number.isFinite(rawMax) && rawMax > 0
        ? Math.max(initialDelay, rawMax)
        : Math.max(initialDelay, DEFAULT_MAX_RECONNECT_MS);
    const rawMultiplier = reconnectCfg?.multiplier;
    const multiplier =
      rawMultiplier !== undefined && Number.isFinite(rawMultiplier) && rawMultiplier >= 1
        ? rawMultiplier
        : DEFAULT_RECONNECT_MULTIPLIER;

    const delayMs = computeBackoffWithJitter(
      this.reconnectAttempts,
      initialDelay,
      maxDelay,
      this.random,
      multiplier,
    );
    this.reconnectAttempts += 1;

    this.setState('reconnecting');
    if (gen !== this.connectionGen || this.disposed || this.manualDisconnect || this.suppressReconnect) {
      return;
    }
    this.clearReconnectTimer();
    this.reconnectTimer = setTimeout(() => {
      this.reconnectTimer = null;
      if (gen !== this.connectionGen || this.disposed || this.manualDisconnect || this.suppressReconnect) {
        return;
      }
      this.openConnection(true);
    }, delayMs);
  }

  /* ============================================================================
   * Timers, Cleanup & Event Emitters
   * ============================================================================ */

  private startHandshakeTimer(gen: number): void {
    this.clearHandshakeTimer();
    this.handshakeTimer = setTimeout(() => {
      this.handshakeTimer = null;
      if (gen !== this.connectionGen || this.disposed || this.welcomed) {
        return;
      }
      this.teardownSocket(true);
      this.handleConnectionFailure(
        gen,
        new Error(`RSWS handshake timed out after ${this.handshakeTimeoutMs} ms waiting for SERVER_WELCOME.`),
      );
    }, this.handshakeTimeoutMs);
  }

  private startStalePeerTimer(): void {
    this.clearStalePeerTimer();
    const sweepInterval = Math.max(500, Math.min(5_000, Math.floor(this.presenceStaleTimeoutMs / 2)));
    this.stalePeerTimer = setInterval(() => {
      if (this.disposed || !this.welcomed) {
        return;
      }
      const nowMs = this.now();
      const cutoff = nowMs - this.presenceStaleTimeoutMs;
      let changed = false;
      for (const [peerId, entry] of this.peers) {
        if (entry.lastSeenMs > nowMs) {
          // Clamp if system clock jumped backwards so peer does not stay immortal.
          entry.lastSeenMs = nowMs;
        }
        if (entry.lastSeenMs <= cutoff) {
          this.peers.delete(peerId);
          changed = true;
        }
      }
      if (changed) {
        this.emitPresence();
      }
    }, sweepInterval);
  }

  private teardownSocket(sendClose: boolean): void {
    this.clearHandshakeTimer();
    this.clearStalePeerTimer();
    this.clearPresenceTimer();
    this.clearResendTimer();

    const ws = this.socket;
    this.socket = null;
    if (!ws) {
      return;
    }
    ws.onopen = null;
    ws.onmessage = null;
    ws.onerror = null;
    ws.onclose = null;
    if (sendClose && ws.readyState !== WS_CLOSING && ws.readyState !== WS_CLOSED) {
      try {
        ws.close(1000, 'Client disconnected');
      } catch {
        // Ignore close errors on already-broken sockets.
      }
    }
  }

  /**
   * Clears tracked peers, transitions connection state FIRST, and then emits
   * `onPresence([])` only if the connection generation has not changed.
   *
   * Ordering state transition before `onPresence([])` guarantees that a
   * synchronous `connect()` inside `onPresence([])` can never have its new
   * `'connecting'`/`'connected'` state overwritten by the retiring transition.
   */
  private transitionAndClearPeers(
    nextState: SyncConnectionState | null,
    expectedGen: number,
    allowWhenDisposed = false,
  ): boolean {
    const hadPeers = this.peers.size > 0;
    this.peers.clear();
    if (nextState !== null) {
      this.setState(nextState);
    }
    if (this.connectionGen !== expectedGen || (!allowWhenDisposed && this.disposed)) {
      return false;
    }
    if (hadPeers) {
      this.emitPresence();
    }
    return this.connectionGen === expectedGen && (allowWhenDisposed || !this.disposed);
  }

  private resetInFlightTracking(): void {
    if (this.activeConn) {
      this.activeConn.inFlightSeqs.length = 0;
      this.activeConn.inFlightSeqSet.clear();
      this.activeConn.deferredRetrySeqSet.clear();
    }
  }

  private clearAllTimers(): void {
    this.clearReconnectTimer();
    this.clearHandshakeTimer();
    this.clearPresenceTimer();
    this.clearStalePeerTimer();
    this.clearResendTimer();
  }

  private clearResendTimer(): void {
    if (this.resendTimer !== null) {
      clearTimeout(this.resendTimer);
      this.resendTimer = null;
    }
  }

  private clearReconnectTimer(): void {
    if (this.reconnectTimer !== null) {
      clearTimeout(this.reconnectTimer);
      this.reconnectTimer = null;
    }
  }

  private clearHandshakeTimer(): void {
    if (this.handshakeTimer !== null) {
      clearTimeout(this.handshakeTimer);
      this.handshakeTimer = null;
    }
  }

  private clearPresenceTimer(): void {
    if (this.presenceTimer !== null) {
      clearTimeout(this.presenceTimer);
      this.presenceTimer = null;
    }
  }

  private clearStalePeerTimer(): void {
    if (this.stalePeerTimer !== null) {
      clearInterval(this.stalePeerTimer);
      this.stalePeerTimer = null;
    }
  }

  private rejectPendingConnect(err: Error): void {
    const deferred = this.connectDeferred;
    this.connectDeferred = null;
    deferred?.reject(err);
  }

  private isReadyToSend(): boolean {
    return (
      !this.disposed &&
      this.welcomed &&
      this._state === 'connected' &&
      this.socket !== null &&
      this.socket.readyState === WS_OPEN
    );
  }

  private setState(next: SyncConnectionState): void {
    if (this._state === next) {
      return;
    }
    this._state = next;
    for (const sub of [...this.subscribers]) {
      try {
        sub.onStateChange?.(next);
      } catch (err) {
        this.log?.('error', 'Subscriber onStateChange threw an error', err);
      }
    }
  }

  private emitPresence(): void {
    const snapshot = this.activePeers;
    for (const sub of [...this.subscribers]) {
      try {
        sub.onPresence?.(snapshot);
      } catch (err) {
        this.log?.('error', 'Subscriber onPresence threw an error', err);
      }
    }
  }

  private emitError(payload: SyncErrorPayload): void {
    for (const sub of [...this.subscribers]) {
      try {
        sub.onError?.(payload);
      } catch (err) {
        this.log?.('error', 'Subscriber onError threw an error', err);
      }
    }
  }

  private assertNotDisposed(): void {
    if (this.disposed) {
      throw new Error('LanCollabClient has been disposed.');
    }
  }
}

/* ============================================================================
 * SyncAdapterPlugin Factory
 * ============================================================================ */

export interface LanCollabPluginOptions extends Omit<LanCollabClientOptions, 'store'> {
  /** Optional plugin manifest id override. Default: `'rspreadsheet.collab-lan'`. */
  readonly id?: string;
  /** Optional protocol id override. Default: `'rsws-lan'`. */
  readonly protocolId?: string;
  /** Optional store factory called for each created session. */
  readonly createStore?: (config: SyncSessionConfig) => OfflineOpStore;
}

/**
 * Creates a `SyncAdapterPlugin` compliant with `@rspreadsheet/plugin-sdk`
 * (`PluginRegistry.register(createLanCollabPlugin())`).
 */
export function createLanCollabPlugin(options: LanCollabPluginOptions = {}): SyncAdapterPlugin {
  let hostCtx: PluginHostContext | null = null;
  const activeSessions = new Set<LanCollabClient>();

  return {
    id: options.id ?? LAN_COLLAB_PLUGIN_ID,
    name: 'RSpreadsheet LAN Collaboration',
    version: '0.1.0',
    apiVersion: '^1.0.0',
    description: 'Local-First LAN WebSocket (RSWS v1) collaboration adapter with offline delta queue.',
    license: 'MIT OR Apache-2.0',
    kind: 'sync-adapter',
    protocolId: options.protocolId ?? LAN_COLLAB_PROTOCOL_ID,
    displayName: 'Local LAN WebSocket (RSWS v1)',

    activate(ctx: PluginHostContext): void {
      hostCtx = ctx;
    },

    async deactivate(): Promise<void> {
      const sessions = [...activeSessions];
      activeSessions.clear();
      hostCtx = null;
      await Promise.allSettled(sessions.map((s) => s.dispose()));
    },

    createSession(config: SyncSessionConfig): SyncAdapterSession {
      const store = options.createStore?.(config);
      const clientLog: CollabLogFn | undefined =
        options.log ?? (hostCtx ? (lvl, msg, details) => hostCtx?.log(lvl, msg, details) : undefined);

      const client = new LanCollabClient(config, {
        ...options,
        ...(store ? { store } : {}),
        ...(clientLog ? { log: clientLog } : {}),
      });

      const originalDispose = client.dispose.bind(client);
      client.dispose = async () => {
        activeSessions.delete(client);
        await originalDispose();
      };

      activeSessions.add(client);
      return client;
    },
  };
}

/* ============================================================================
 * Pure Utility Helpers
 * ============================================================================ */

export function computeBackoffWithJitter(
  attempt: number,
  initialDelayMs: number,
  maxDelayMs: number,
  random: () => number = Math.random,
  multiplier: number = DEFAULT_RECONNECT_MULTIPLIER,
): number {
  const safeInitial =
    typeof initialDelayMs === 'number' && Number.isFinite(initialDelayMs) && initialDelayMs > 0
      ? initialDelayMs
      : DEFAULT_INITIAL_RECONNECT_MS;
  const safeMax =
    typeof maxDelayMs === 'number' && Number.isFinite(maxDelayMs) && maxDelayMs > 0
      ? Math.max(safeInitial, maxDelayMs)
      : Math.max(safeInitial, DEFAULT_MAX_RECONNECT_MS);
  const safeMultiplier =
    typeof multiplier === 'number' && Number.isFinite(multiplier) && multiplier >= 1
      ? multiplier
      : DEFAULT_RECONNECT_MULTIPLIER;
  const safeAttempt =
    typeof attempt === 'number' && Number.isFinite(attempt)
      ? Math.max(0, Math.min(30, Math.floor(attempt)))
      : 0;
  const exp = Math.min(safeMax, safeInitial * Math.pow(safeMultiplier, safeAttempt));
  const rawR = random();
  const r = typeof rawR === 'number' && Number.isFinite(rawR) ? Math.min(1, Math.max(0, rawR)) : 0.5;
  // Equal jitter: [0.5 * exp, 1.0 * exp]
  return Math.max(1, Math.round(exp * (0.5 + 0.5 * r)));
}

function validateSessionConfig(config: SyncSessionConfig): void {
  if (!config || typeof config !== 'object') {
    throw new TypeError('SyncSessionConfig must be an object.');
  }
  if (typeof config.endpointUrl !== 'string' || config.endpointUrl.trim().length === 0) {
    throw new TypeError('SyncSessionConfig.endpointUrl must be a non-empty ws:// or wss:// URL.');
  }
  const url = config.endpointUrl.trim();
  if (!/^wss?:\/\//i.test(url)) {
    throw new RangeError(
      `SyncSessionConfig.endpointUrl must start with "ws://" or "wss://", got "${url}".`,
    );
  }
  if (typeof config.roomId !== 'string' || config.roomId.trim().length === 0) {
    throw new TypeError('SyncSessionConfig.roomId must be a non-empty string.');
  }
  if (typeof config.displayName !== 'string') {
    throw new TypeError('SyncSessionConfig.displayName must be a string.');
  }
  if (config.reconnect !== undefined) {
    const r = config.reconnect;
    if (
      r.initialDelayMs !== undefined &&
      (typeof r.initialDelayMs !== 'number' || !Number.isFinite(r.initialDelayMs) || r.initialDelayMs <= 0)
    ) {
      throw new RangeError(
        `SyncSessionConfig.reconnect.initialDelayMs must be a finite positive number, got ${String(r.initialDelayMs)}.`,
      );
    }
    if (
      r.maxDelayMs !== undefined &&
      (typeof r.maxDelayMs !== 'number' || !Number.isFinite(r.maxDelayMs) || r.maxDelayMs <= 0)
    ) {
      throw new RangeError(
        `SyncSessionConfig.reconnect.maxDelayMs must be a finite positive number, got ${String(r.maxDelayMs)}.`,
      );
    }
    if (
      r.multiplier !== undefined &&
      (typeof r.multiplier !== 'number' || !Number.isFinite(r.multiplier) || r.multiplier < 1)
    ) {
      throw new RangeError(
        `SyncSessionConfig.reconnect.multiplier must be a finite number >= 1, got ${String(r.multiplier)}.`,
      );
    }
    if (
      r.maxAttempts !== undefined &&
      (typeof r.maxAttempts !== 'number' || Number.isNaN(r.maxAttempts) || r.maxAttempts < 0)
    ) {
      throw new RangeError(
        `SyncSessionConfig.reconnect.maxAttempts must be a non-negative number (or Infinity), got ${String(r.maxAttempts)}.`,
      );
    }
  }
}

function validateClientOptions(options: LanCollabClientOptions): void {
  if (
    options.presenceIntervalMs !== undefined &&
    (typeof options.presenceIntervalMs !== 'number' ||
      !Number.isFinite(options.presenceIntervalMs) ||
      options.presenceIntervalMs <= 0)
  ) {
    throw new RangeError(
      `LanCollabClientOptions.presenceIntervalMs must be a finite positive number, got ${String(options.presenceIntervalMs)}.`,
    );
  }
  if (
    options.presenceStaleTimeoutMs !== undefined &&
    (typeof options.presenceStaleTimeoutMs !== 'number' ||
      !Number.isFinite(options.presenceStaleTimeoutMs) ||
      options.presenceStaleTimeoutMs <= 0)
  ) {
    throw new RangeError(
      `LanCollabClientOptions.presenceStaleTimeoutMs must be a finite positive number, got ${String(options.presenceStaleTimeoutMs)}.`,
    );
  }
  if (
    options.handshakeTimeoutMs !== undefined &&
    (typeof options.handshakeTimeoutMs !== 'number' ||
      !Number.isFinite(options.handshakeTimeoutMs) ||
      options.handshakeTimeoutMs <= 0)
  ) {
    throw new RangeError(
      `LanCollabClientOptions.handshakeTimeoutMs must be a finite positive number, got ${String(options.handshakeTimeoutMs)}.`,
    );
  }
}

function formatAuthTokenOrPin(auth?: SyncAuthConfig): string {
  if (!auth || auth.kind === 'none') {
    return '';
  }
  const token = auth.token ?? '';
  if (auth.kind === 'bearer') {
    const trimmed = token.trim();
    if (trimmed.length === 0) return '';
    return /^Bearer\s+/i.test(trimmed) ? trimmed : `Bearer ${trimmed}`;
  }
  return token;
}

function resolveWebSocketFactory(options: LanCollabClientOptions): WebSocketFactory {
  if (options.webSocketFactory) {
    return options.webSocketFactory;
  }
  if (options.WebSocket) {
    const Ctor = options.WebSocket;
    return (url, protocols) => new Ctor(url, protocols);
  }
  return (url, protocols) => {
    const GlobalWs = (globalThis as { WebSocket?: WebSocketConstructor }).WebSocket;
    if (typeof GlobalWs !== 'function') {
      throw new Error(
        'No WebSocket constructor available in globalThis. Pass `WebSocket` or `webSocketFactory` in LanCollabClientOptions.',
      );
    }
    return new GlobalWs(url, protocols);
  };
}

function resolveClientMaxFrameBytes(override?: number): number {
  if (override === undefined) {
    return MAX_RSWS_FRAME_BYTES;
  }
  if (!Number.isInteger(override) || override <= 0 || override > MAX_RSWS_FRAME_BYTES) {
    throw new RangeError(
      `maxFrameBytes must be an integer in 1..${MAX_RSWS_FRAME_BYTES}, got ${String(override)}.`,
    );
  }
  return override;
}

async function toUint8Array(data: unknown): Promise<Uint8Array> {
  if (data instanceof Uint8Array) {
    return data;
  }
  if (data instanceof ArrayBuffer) {
    return new Uint8Array(data);
  }
  if (ArrayBuffer.isView(data)) {
    return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  }
  if (
    typeof data === 'object' &&
    data !== null &&
    'arrayBuffer' in data &&
    typeof (data as { arrayBuffer?: unknown }).arrayBuffer === 'function'
  ) {
    const buf = await (data as { arrayBuffer(): Promise<ArrayBuffer> }).arrayBuffer();
    return new Uint8Array(buf);
  }
  throw new TypeError(`Expected binary WebSocket frame (ArrayBuffer/Uint8Array/Blob), got ${typeof data}.`);
}
