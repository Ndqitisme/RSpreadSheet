import test from 'node:test';
import assert from 'node:assert/strict';

import {
  AckCheckpointFlags,
  ClientHelloFlags,
  LAN_COLLAB_PLUGIN_ID,
  LAN_COLLAB_PROTOCOL_ID,
  MAX_COLOR_SLOT,
  MAX_RSWS_FRAME_BYTES,
  MIN_PRESENCE_INTERVAL_MS,
  OpDeltaFlags,
  PresenceFlags,
  RSWS_PROTOCOL_VERSION,
  IndexedDbOpStore,
  LanCollabClient,
  MemoryOpStore,
  OfflineStoreError,
  RswsErrorCode,
  RswsFrameType,
  RswsProtocolError,
  computeBackoffWithJitter,
  createLanCollabPlugin,
  createOfflineOpStore,
  decodeRswsFrame,
  encodeRswsFrame,
  isRetryableRswsErrorCode,
} from '../dist/index.js';

import { PluginRegistry } from '../../plugin-sdk/dist/index.js';

/* ============================================================================
 * Helpers & Realistic Mock LAN Broker (RSWS v1 Binary Protocol)
 * ============================================================================ */

const utf8Enc = new TextEncoder();
const utf8Dec = new TextDecoder('utf-8', { fatal: true });

function waitMs(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function waitUntil(predicate, timeoutMs = 2000, stepMs = 5) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (await predicate()) return;
    await waitMs(stepMs);
  }
  throw new Error(`waitUntil timed out after ${timeoutMs} ms`);
}

/**
 * In-memory WebSocket endpoint wired directly to `MockLanBroker`.
 * Runs asynchronously via microtasks/timers to mirror real socket semantics.
 */
class MockWebSocket {
  constructor(url, broker) {
    this.url = url;
    this.broker = broker;
    this.readyState = 0; // CONNECTING
    this.binaryType = 'arraybuffer';
    this.onopen = null;
    this.onmessage = null;
    this.onerror = null;
    this.onclose = null;
    this.sentFrames = [];
    this.throwOnNextSend = false;
    this._closed = false;

    queueMicrotask(() => {
      if (this._closed) return;
      if (broker.offline) {
        this.readyState = 3;
        this.onerror?.({ type: 'error' });
        this.onclose?.({ code: 1006, reason: 'LAN server unreachable', wasClean: false });
        return;
      }
      this.readyState = 1; // OPEN
      broker._attachSocket(this);
      this.onopen?.({ type: 'open' });
    });
  }

  send(data) {
    if (this.readyState !== 1) {
      throw new Error('WebSocket is not open.');
    }
    if (this.throwOnNextSend) {
      this.throwOnNextSend = false;
      throw new Error('Simulated TCP ECONNRESET during send');
    }
    const bytes = data instanceof Uint8Array ? data.slice() : new Uint8Array(data).slice();
    this.sentFrames.push(bytes);
    // Capture session delivery in FIFO order like real TCP/WebSocket (frames queued before close() still flush).
    queueMicrotask(() => {
      this.broker._onClientBytes(this, bytes);
    });
  }

  close(code = 1000, reason = '') {
    if (this._closed) return;
    this._closed = true;
    this.readyState = 3;
    queueMicrotask(() => {
      this.broker._detachSocket(this);
      this.onclose?.({ code, reason, wasClean: code === 1000 });
    });
  }

  /** Simulates server pushing a binary frame down to the client. */
  _deliverFromServer(bytes) {
    if (this._closed || this.readyState !== 1) return;
    const copy = bytes.slice();
    queueMicrotask(() => {
      if (this._closed || this.readyState !== 1) return;
      this.onmessage?.({ data: copy.buffer });
    });
  }

  /** Simulates abrupt network cut (no clean close handshake). */
  _abruptDrop(reason = 'Network connection lost') {
    if (this._closed) return;
    this._closed = true;
    this.readyState = 3;
    this.broker._detachSocket(this);
    queueMicrotask(() => {
      this.onclose?.({ code: 1006, reason, wasClean: false });
    });
  }
}

/**
 * Faithful RSWS v1 Mock LAN Sync Server with:
 * - Room PIN / Bearer auth verification
 * - Peer ID & colorSlot assignment (0..11)
 * - Idempotent WAL deduplication by delta UTF-8 op key (format `"opId:payload"`)
 * - Missing-delta catchup on SERVER_WELCOME
 * - Configurable ACK suppression / write-forbidden injection for fault tests
 */
class MockLanBroker {
  constructor(options = {}) {
    this.expectedAuth = options.expectedAuth ?? '';
    this.offline = false;
    this.suppressAck = false;
    this.forbidWrites = false;
    this.nextPeerId = 101;
    this.sockets = new Set();
    /** @type {Map<MockWebSocket, { roomId: string, peerId: number, colorSlot: number, displayName: string, presence: object }>} */
    this.sessions = new Map();
    /** @type {Map<string, { ops: { id: string, bytes: Uint8Array, originPeerId: number }[], seenIds: Set<string> }>} */
    this.rooms = new Map();
    this.receivedPresenceTimestamps = [];
    this.receivedPresenceFrames = [];
    this.receivedHelloFrames = [];
    this.connectionCount = 0;
  }

  createWebSocketFactory() {
    return (url) => {
      this.connectionCount += 1;
      return new MockWebSocket(url, this);
    };
  }

  getRoomOps(roomId) {
    return (this.rooms.get(roomId)?.ops ?? []).map((o) => o.id);
  }

  dropPeer(peerId) {
    for (const [ws, info] of this.sessions) {
      if (info.peerId === peerId) {
        ws._abruptDrop('Simulated Wi-Fi disconnect');
        return true;
      }
    }
    return false;
  }

  _attachSocket(ws) {
    this.sockets.add(ws);
  }

  _detachSocket(ws) {
    this.sockets.delete(ws);
    const session = this.sessions.get(ws);
    if (!session) return;
    this.sessions.delete(ws);
  }

  _getOrCreateRoom(roomId) {
    let room = this.rooms.get(roomId);
    if (!room) {
      room = { ops: [], seenIds: new Set() };
      this.rooms.set(roomId, room);
    }
    return room;
  }

  _encodeStateVector(room) {
    return utf8Enc.encode(room.ops.map((o) => o.id).join(','));
  }

  _onClientBytes(ws, rawBytes) {
    let frame;
    try {
      frame = decodeRswsFrame(rawBytes);
    } catch (err) {
      const code =
        err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE'
          ? RswsErrorCode.FrameTooLarge
          : RswsErrorCode.MalformedFrame;
      ws._deliverFromServer(
        encodeRswsFrame({
          type: RswsFrameType.ErrorFrame,
          errorCode: code,
          reason: err instanceof Error ? err.message : String(err),
        }),
      );
      return;
    }

    if (frame.type === RswsFrameType.ClientHello) {
      this.receivedHelloFrames.push(frame);
      if (this.expectedAuth && frame.authTokenOrPin !== this.expectedAuth) {
        ws._deliverFromServer(
          encodeRswsFrame({
            type: RswsFrameType.ErrorFrame,
            errorCode: RswsErrorCode.AuthFailed,
            reason: 'Invalid room PIN or authorization token',
          }),
        );
        return;
      }

      const peerId = this.nextPeerId++;
      const colorSlot = (peerId - 101) % (MAX_COLOR_SLOT + 1);
      const displayName = frame.displayName ?? `Peer-${peerId}`;
      const room = this._getOrCreateRoom(frame.roomId);

      // Compute missing deltas not present in client's stateVector.
      const knownText = utf8Dec.decode(frame.stateVector);
      const knownSet = new Set(knownText ? knownText.split(',') : []);
      const missingOps = room.ops.filter((o) => !knownSet.has(o.id));
      const missingDelta =
        missingOps.length > 0
          ? utf8Enc.encode(missingOps.map((o) => o.id).join('\n'))
          : new Uint8Array(0);

      const activePeers = [];
      for (const info of this.sessions.values()) {
        if (info.roomId === frame.roomId) {
          activePeers.push(info.presence);
        }
      }

      const presence = {
        peerId,
        displayName,
        colorSlot,
        activeSheetId: 0,
      };
      this.sessions.set(ws, {
        roomId: frame.roomId,
        peerId,
        colorSlot,
        displayName,
        presence,
      });

      ws._deliverFromServer(
        encodeRswsFrame({
          type: RswsFrameType.ServerWelcome,
          assignedPeerId: peerId,
          colorSlot,
          missingDelta,
          activePeers,
        }),
      );

      // Broadcast join presence to existing peers in the room.
      const joinBytes = encodeRswsFrame({
        type: RswsFrameType.PresenceUpdate,
        presence,
      });
      for (const [otherWs, info] of this.sessions) {
        if (otherWs !== ws && info.roomId === frame.roomId) {
          otherWs._deliverFromServer(joinBytes);
        }
      }
      return;
    }

    const session = this.sessions.get(ws);
    if (!session) {
      ws._deliverFromServer(
        encodeRswsFrame({
          type: RswsFrameType.ErrorFrame,
          errorCode: RswsErrorCode.AuthFailed,
          reason: 'Must complete CLIENT_HELLO handshake first',
        }),
      );
      return;
    }

    if (frame.type === RswsFrameType.OpDelta) {
      if (this.forbidWrites) {
        ws._deliverFromServer(
          encodeRswsFrame({
            type: RswsFrameType.ErrorFrame,
            errorCode: RswsErrorCode.ForbiddenWrite,
            reason: 'Read-only session: write permission denied',
          }),
        );
        return;
      }
      const room = this._getOrCreateRoom(session.roomId);
      const opId = utf8Dec.decode(frame.delta);
      const isNew = !room.seenIds.has(opId);
      if (isNew) {
        room.seenIds.add(opId);
        room.ops.push({ id: opId, bytes: frame.delta.slice(), originPeerId: session.peerId });

        const broadcastBytes = encodeRswsFrame({
          type: RswsFrameType.OpDelta,
          delta: frame.delta,
          originPeerId: session.peerId,
        });
        for (const [otherWs, info] of this.sessions) {
          if (otherWs !== ws && info.roomId === session.roomId) {
            otherWs._deliverFromServer(broadcastBytes);
          }
        }
      }

      if (!this.suppressAck) {
        ws._deliverFromServer(
          encodeRswsFrame({
            type: RswsFrameType.AckCheckpoint,
            stateVector: this._encodeStateVector(room),
            serverTimestampMs: Date.now(),
            ...(frame.clientSeq !== undefined ? { ackedClientSeq: frame.clientSeq } : {}),
          }),
        );
      }
      return;
    }

    if (frame.type === RswsFrameType.PresenceUpdate) {
      this.receivedPresenceTimestamps.push(Date.now());
      this.receivedPresenceFrames.push(frame);
      session.presence = frame.presence;
      const relay = encodeRswsFrame(frame);
      for (const [otherWs, info] of this.sessions) {
        if (otherWs !== ws && info.roomId === session.roomId) {
          otherWs._deliverFromServer(relay);
        }
      }
    }
  }
}

/**
 * Standards-faithful minimal in-memory `IDBFactory` to verify `IndexedDbOpStore`
 * transactions, schema upgrades, indexes, and persistence under Node.
 */
function createMockIndexedDbFactory() {
  const databases = new Map();

  function makeRequest() {
    return {
      result: undefined,
      error: null,
      onsuccess: null,
      onerror: null,
      onupgradeneeded: null,
      onblocked: null,
    };
  }

  return {
    open(name, version = 1) {
      const req = makeRequest();
      let dbState = databases.get(name);
      const needsUpgrade = !dbState || dbState.version < version;
      if (!dbState) {
        dbState = { name, version, stores: new Map() };
        databases.set(name, dbState);
      } else if (needsUpgrade) {
        dbState.version = version;
      }

      const dbApi = {
        name,
        version: dbState.version,
        onversionchange: null,
        objectStoreNames: {
          contains: (storeName) => dbState.stores.has(storeName),
        },
        createObjectStore(storeName, opts = {}) {
          const storeState = {
            name: storeName,
            keyPath: opts.keyPath,
            autoIncrement: Boolean(opts.autoIncrement),
            nextAutoKey: 1,
            rows: new Map(),
            indexes: new Map(),
          };
          dbState.stores.set(storeName, storeState);
          return {
            createIndex(indexName, keyPath) {
              storeState.indexes.set(indexName, { keyPath });
            },
          };
        },
        transaction(storeNames, mode) {
          let active = true;
          let pendingOps = 0;
          let finished = false;
          let aborted = false;

          const tx = {
            mode,
            error: null,
            oncomplete: null,
            onerror: null,
            onabort: null,
            abort() {
              if (finished) return;
              aborted = true;
              active = false;
              finished = true;
              queueMicrotask(() => tx.onabort?.());
            },
            objectStore(storeName) {
              if (!storeNames.includes(storeName)) {
                throw new Error(`Store "${storeName}" not in transaction scope`);
              }
              const storeState = dbState.stores.get(storeName);
              if (!storeState) {
                throw new Error(`Store "${storeName}" does not exist`);
              }

              const schedule = (fn) => {
                if (!active || aborted) {
                  throw new Error('TransactionInactiveError');
                }
                const opReq = makeRequest();
                pendingOps += 1;
                queueMicrotask(() => {
                  if (aborted) return;
                  try {
                    opReq.result = fn();
                    active = true;
                    opReq.onsuccess?.();
                  } catch (err) {
                    opReq.error = err;
                    tx.error = err;
                    opReq.onerror?.();
                    if (!finished) {
                      finished = true;
                      tx.onerror?.();
                    }
                    return;
                  }
                  pendingOps -= 1;
                  if (pendingOps === 0 && !finished && !aborted) {
                    active = false;
                    finished = true;
                    queueMicrotask(() => tx.oncomplete?.());
                  }
                });
                return opReq;
              };

              return {
                put(value) {
                  return schedule(() => {
                    const key = value[storeState.keyPath];
                    storeState.rows.set(key, structuredClone(value));
                    return key;
                  });
                },
                add(value) {
                  return schedule(() => {
                    const clone = structuredClone(value);
                    let key = clone[storeState.keyPath];
                    if (key === undefined && storeState.autoIncrement) {
                      key = storeState.nextAutoKey++;
                      clone[storeState.keyPath] = key;
                    }
                    if (storeState.rows.has(key)) {
                      throw new Error('ConstraintError: duplicate key');
                    }
                    storeState.rows.set(key, clone);
                    return key;
                  });
                },
                get(key) {
                  return schedule(() => {
                    const row = storeState.rows.get(key);
                    return row === undefined ? undefined : structuredClone(row);
                  });
                },
                delete(key) {
                  return schedule(() => {
                    storeState.rows.delete(key);
                    return undefined;
                  });
                },
                index(indexName) {
                  const idx = storeState.indexes.get(indexName);
                  if (!idx) {
                    throw new Error(`Index "${indexName}" does not exist`);
                  }
                  const matchEntries = (keyVal) => {
                    const out = [];
                    for (const [k, row] of storeState.rows) {
                      if (row[idx.keyPath] === keyVal) {
                        out.push([k, row]);
                      }
                    }
                    return out;
                  };
                  return {
                    getAll(keyVal) {
                      return schedule(() => matchEntries(keyVal).map(([, r]) => structuredClone(r)));
                    },
                    getAllKeys(keyVal) {
                      return schedule(() => matchEntries(keyVal).map(([k]) => k));
                    },
                    count(keyVal) {
                      return schedule(() => matchEntries(keyVal).length);
                    },
                  };
                },
              };
            },
          };

          // Real IndexedDB auto-commits if no request is issued synchronously!
          queueMicrotask(() => {
            if (pendingOps === 0 && !finished && !aborted) {
              active = false;
              finished = true;
              tx.oncomplete?.();
            }
          });

          return tx;
        },
        close() {
          // no-op in mock
        },
      };

      queueMicrotask(() => {
        req.result = dbApi;
        if (needsUpgrade) {
          req.onupgradeneeded?.();
        }
        req.onsuccess?.();
      });

      return req;
    },
  };
}

/* ============================================================================
 * 1. RSWS v1 Binary Protocol Round-Trip, Endianness & Subarray Offset Tests
 * ============================================================================ */

test('RSWS v1 round-trips all 6 frame types accurately (little-endian + Unicode)', () => {
  const frames = [
    {
      type: RswsFrameType.ClientHello,
      protocolVersion: RSWS_PROTOCOL_VERSION,
      roomId: 'phong-ke-toan-Q4',
      authTokenOrPin: '482910',
      stateVector: new Uint8Array([1, 2, 3, 255]),
      displayName: 'Nguyễn Minh Anh',
    },
    {
      type: RswsFrameType.ClientHello,
      protocolVersion: RSWS_PROTOCOL_VERSION,
      roomId: 'minimal-hello',
      authTokenOrPin: '',
      stateVector: new Uint8Array(0),
    },
    {
      type: RswsFrameType.ServerWelcome,
      assignedPeerId: 0x01020304,
      colorSlot: 11,
      missingDelta: new Uint8Array([0x52, 0x53, 0x4f, 0x50, 0x01]),
      activePeers: [
        {
          peerId: 7,
          displayName: 'Trần Hữu Lộc',
          colorSlot: 0,
          activeSheetId: 2,
          cursor: { row: 1024, col: 15 },
          selection: { startRow: 10, startCol: 1, endRow: 20, endCol: 5 },
        },
        {
          peerId: 8,
          displayName: 'Viewer',
          colorSlot: 5,
          activeSheetId: 0,
        },
      ],
    },
    {
      type: RswsFrameType.OpDelta,
      delta: new Uint8Array([10, 20, 30, 40, 50]),
      originPeerId: 42,
      clientSeq: 7,
    },
    {
      type: RswsFrameType.OpDelta,
      delta: new Uint8Array([99, 100]),
    },
    {
      type: RswsFrameType.PresenceUpdate,
      presence: {
        peerId: 101,
        displayName: 'Lê Thu Hà',
        colorSlot: 3,
        activeSheetId: 1,
        cursor: { row: 50000, col: 255 },
        selection: { startRow: 100, startCol: 2, endRow: 105, endCol: 4 },
      },
    },
    {
      type: RswsFrameType.PresenceUpdate,
      presence: {
        peerId: 102,
        displayName: 'Phạm Quốc Bảo',
        colorSlot: 6,
        activeSheetId: 2,
        stableCursor: {
          rowId: (8192n << 40n) | 12345n,
          colId: 0xffffffffffffffffn,
        },
        stableSelection: {
          startRowId: (9000n << 40n) | 1n,
          startColId: (9000n << 40n) | 2n,
          endRowId: (9000n << 40n) | 50n,
          endColId: (9000n << 40n) | 60n,
        },
      },
    },
    {
      type: RswsFrameType.PresenceUpdate,
      presence: {
        peerId: 101,
        displayName: 'Lê Thu Hà',
        colorSlot: 3,
        activeSheetId: 1,
      },
      leaving: true,
    },
    {
      type: RswsFrameType.AckCheckpoint,
      stateVector: new Uint8Array([9, 8, 7, 6]),
      serverTimestampMs: 1798180958123,
      ackedClientSeq: 42,
    },
    {
      type: RswsFrameType.AckCheckpoint,
      stateVector: new Uint8Array([1]),
    },
    {
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.AuthFailed,
      reason: 'Sai mã PIN phòng họp (thử lại sau)',
    },
  ];

  for (const original of frames) {
    const encoded = encodeRswsFrame(original);
    assert.equal(encoded[0], original.type);

    // Also test decoding from a Uint8Array subarray with non-zero byteOffset!
    const padded = new Uint8Array(encoded.byteLength + 11);
    padded.fill(0xaa);
    padded.set(encoded, 5);
    const sliced = padded.subarray(5, 5 + encoded.byteLength);

    const decoded = decodeRswsFrame(sliced);
    assert.deepEqual(decoded, original);
  }

  // Verify explicit little-endian wire layout for ERROR_FRAME(0x07D1 = 2001).
  const errBytes = encodeRswsFrame({
    type: RswsFrameType.ErrorFrame,
    errorCode: 0x07d1,
    reason: 'PIN',
  });
  assert.deepEqual(Array.from(errBytes), [0x7f, 0xd1, 0x07, 0x03, 0x00, 0x50, 0x49, 0x4e]);
});

/* ============================================================================
 * 2. 16 MiB Hard Ceiling (Reject Whole Frame, Never Truncate)
 * ============================================================================ */

test('RSWS v1 enforces strict 16 MiB ceiling: accepts exact 16 MiB, rejects 16 MiB + 1 byte without truncation', () => {
  // Exact 16 MiB OP_DELTA: 1 byte tag + 1 byte flags + 4 byte u32 len + payload
  const exactMaxPayload = new Uint8Array(MAX_RSWS_FRAME_BYTES - 6);
  exactMaxPayload[0] = 0xde;
  exactMaxPayload[exactMaxPayload.byteLength - 1] = 0xad;

  const exactFrame = encodeRswsFrame({
    type: RswsFrameType.OpDelta,
    delta: exactMaxPayload,
  });
  assert.equal(exactFrame.byteLength, MAX_RSWS_FRAME_BYTES);
  const decodedExact = decodeRswsFrame(exactFrame);
  assert.equal(decodedExact.type, RswsFrameType.OpDelta);
  assert.equal(decodedExact.delta.byteLength, exactMaxPayload.byteLength);
  assert.equal(decodedExact.delta[0], 0xde);
  assert.equal(decodedExact.delta[decodedExact.delta.byteLength - 1], 0xad);

  // 1 byte over 16 MiB MUST reject whole frame!
  const oversizedPayload = new Uint8Array(MAX_RSWS_FRAME_BYTES - 5);
  assert.throws(
    () => encodeRswsFrame({ type: RswsFrameType.OpDelta, delta: oversizedPayload }),
    (err) => err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE',
  );

  // Decoding a 16 MiB + 1 raw buffer MUST reject whole frame!
  const oversizedRaw = new Uint8Array(MAX_RSWS_FRAME_BYTES + 1);
  oversizedRaw[0] = RswsFrameType.OpDelta;
  assert.throws(
    () => decodeRswsFrame(oversizedRaw),
    (err) => err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE',
  );
});

/* ============================================================================
 * 3. Fuzzing: Truncated, Corrupted, Trailing Bytes, Invalid UTF-8 & Bounds
 * ============================================================================ */

test('RSWS v1 decoder rejects every truncated prefix, invalid UTF-8, bad tags, trailing bytes, and out-of-range fields', () => {
  assert.throws(
    () => decodeRswsFrame(new Uint8Array(0)),
    (err) => err instanceof RswsProtocolError && err.code === 'EMPTY_FRAME',
  );

  for (const badTag of [0x00, 0x06, 0x07, 0x7e, 0x80, 0xff]) {
    assert.throws(
      () => decodeRswsFrame(new Uint8Array([badTag, 0x01, 0x02])),
      (err) => err instanceof RswsProtocolError && err.code === 'UNKNOWN_FRAME_TYPE',
    );
  }

  const samples = [
    encodeRswsFrame({
      type: RswsFrameType.ClientHello,
      protocolVersion: RSWS_PROTOCOL_VERSION,
      roomId: 'room-1',
      authTokenOrPin: '123456',
      stateVector: new Uint8Array([1, 2, 3]),
      displayName: 'An',
    }),
    encodeRswsFrame({
      type: RswsFrameType.ServerWelcome,
      assignedPeerId: 10,
      colorSlot: 4,
      missingDelta: new Uint8Array([5, 6]),
      activePeers: [
        {
          peerId: 2,
          displayName: 'Binh',
          colorSlot: 1,
          activeSheetId: 0,
          cursor: { row: 1, col: 2 },
          selection: { startRow: 1, startCol: 2, endRow: 3, endCol: 4 },
        },
      ],
    }),
    encodeRswsFrame({
      type: RswsFrameType.OpDelta,
      delta: new Uint8Array([1, 2, 3, 4]),
      originPeerId: 5,
      clientSeq: 99,
    }),
    encodeRswsFrame({
      type: RswsFrameType.PresenceUpdate,
      presence: {
        peerId: 9,
        displayName: 'Chi',
        colorSlot: 7,
        activeSheetId: 3,
        cursor: { row: 0, col: 0 },
      },
    }),
    encodeRswsFrame({
      type: RswsFrameType.PresenceUpdate,
      presence: {
        peerId: 10,
        displayName: 'Dung',
        colorSlot: 2,
        activeSheetId: 1,
        stableCursor: { rowId: 0x0102030405060708n, colId: 0x1112131415161718n },
        stableSelection: {
          startRowId: 1n,
          startColId: 2n,
          endRowId: 3n,
          endColId: 4n,
        },
      },
    }),
    encodeRswsFrame({
      type: RswsFrameType.AckCheckpoint,
      stateVector: new Uint8Array([7, 8, 9]),
      serverTimestampMs: 1700000000000,
      ackedClientSeq: 99,
    }),
    encodeRswsFrame({
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.ForbiddenWrite,
      reason: 'No write access',
    }),
  ];

  // Exhaustively test EVERY single truncated prefix of every sample frame.
  // Because every optional field is gated by an explicit flags byte, ZERO
  // truncated prefixes may ever decode as valid!
  for (const valid of samples) {
    for (let cut = 1; cut < valid.byteLength; cut += 1) {
      const prefix = valid.subarray(0, cut);
      assert.throws(
        () => decodeRswsFrame(prefix),
        (err) => err instanceof RswsProtocolError,
        `Truncated frame type 0x${valid[0].toString(16)} cut=${cut}/${valid.byteLength} MUST throw RswsProtocolError`,
      );
    }

    // Trailing 1 garbage byte MUST always fail with TRAILING_BYTES or TRUNCATED_FRAME.
    const withGarbage = new Uint8Array(valid.byteLength + 1);
    withGarbage.set(valid, 0);
    withGarbage[valid.byteLength] = 0xfe;
    assert.throws(
      () => decodeRswsFrame(withGarbage),
      (err) => err instanceof RswsProtocolError,
    );
  }

  // Unsupported protocol version
  const badVer = encodeRswsFrame({
    type: RswsFrameType.ClientHello,
    protocolVersion: RSWS_PROTOCOL_VERSION,
    roomId: 'r',
    authTokenOrPin: '',
    stateVector: new Uint8Array(0),
  });
  badVer[1] = 1;
  assert.throws(
    () => decodeRswsFrame(badVer),
    (err) => err instanceof RswsProtocolError && err.code === 'UNSUPPORTED_PROTOCOL_VERSION',
  );

  // Invalid UTF-8 sequence inside ERROR_FRAME reason
  const badUtf8 = new Uint8Array([RswsFrameType.ErrorFrame, 0xd1, 0x07, 0x02, 0x00, 0xff, 0xfe]);
  assert.throws(
    () => decodeRswsFrame(badUtf8),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_UTF8',
  );

  // Out-of-range colorSlot (12 > 11) in SERVER_WELCOME
  const badColor = encodeRswsFrame({
    type: RswsFrameType.ServerWelcome,
    assignedPeerId: 1,
    colorSlot: 0,
    missingDelta: new Uint8Array(0),
    activePeers: [],
  });
  badColor[5] = 12;
  assert.throws(
    () => decodeRswsFrame(badColor),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  // Reserved presence flag bit (0x80)
  const badPresenceFlags = encodeRswsFrame({
    type: RswsFrameType.PresenceUpdate,
    presence: { peerId: 1, displayName: 'A', colorSlot: 0, activeSheetId: 0 },
  });
  badPresenceFlags[1] = 0x80;
  assert.throws(
    () => decodeRswsFrame(badPresenceFlags),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  // Length prefix u32 overflow / huge claimed size (0xFFFFFFFF)
  const hugeLen = new Uint8Array([RswsFrameType.OpDelta, 0x00, 0xff, 0xff, 0xff, 0xff, 0x01]);
  assert.throws(
    () => decodeRswsFrame(hugeLen),
    (err) => err instanceof RswsProtocolError && err.code === 'TRUNCATED_FRAME',
  );
});

/* ============================================================================
 * 4. OfflineOpStore: MemoryOpStore, IndexedDbOpStore & Safe Fallback
 * ============================================================================ */

test('MemoryOpStore and IndexedDbOpStore persist snapshots, queue ordered deltas, ack cleanly, and isolate rooms', async () => {
  const stores = [
    ['MemoryOpStore', new MemoryOpStore()],
    ['IndexedDbOpStore', new IndexedDbOpStore({ indexedDB: createMockIndexedDbFactory() })],
  ];

  for (const [label, store] of stores) {
    const snap = new Uint8Array([1, 2, 3]);
    const sv = new Uint8Array([9, 8]);
    await store.saveSnapshot('room-A', snap, sv);

    // Mutate caller buffers to verify defensive cloning.
    snap[0] = 99;
    sv[0] = 99;

    const loaded = await store.loadSnapshot('room-A');
    assert.ok(loaded, `${label}: snapshot should load`);
    assert.deepEqual(Array.from(loaded.snapshot), [1, 2, 3]);
    assert.deepEqual(Array.from(loaded.stateVector), [9, 8]);
    assert.equal(await store.loadSnapshot('room-missing'), null);

    const d1 = await store.appendPendingDelta('room-A', new Uint8Array([10]));
    const d2 = await store.appendPendingDelta('room-A', new Uint8Array([20]));
    const d3 = await store.appendPendingDelta('room-A', new Uint8Array([30]));
    const other = await store.appendPendingDelta('room-B', new Uint8Array([99]));

    assert.ok(d1.seq < d2.seq && d2.seq < d3.seq, `${label}: seq must increase monotonically`);
    assert.equal(await store.getPendingCount('room-A'), 3);
    assert.equal(await store.getPendingCount('room-B'), 1);

    const removed = await store.ackPendingDeltasUpTo('room-A', d2.seq);
    assert.equal(removed, 2, `${label}: should remove d1 and d2`);
    const remaining = await store.listPendingDeltas('room-A');
    assert.equal(remaining.length, 1);
    assert.equal(remaining[0].seq, d3.seq);
    assert.deepEqual(Array.from(remaining[0].delta), [30]);

    // Room B must remain untouched.
    assert.equal(await store.getPendingCount('room-B'), 1);
    assert.equal((await store.listPendingDeltas('room-B'))[0].seq, other.seq);

    // removePendingDeltas removes exact seqs.
    assert.equal(await store.removePendingDeltas('room-A', [d3.seq]), 1);
    assert.equal(await store.getPendingCount('room-A'), 0);

    // Oversized delta rejected cleanly.
    await assert.rejects(
      () => store.appendPendingDelta('room-A', new Uint8Array(MAX_RSWS_FRAME_BYTES + 1)),
      (err) => err instanceof OfflineStoreError && err.code === 'PAYLOAD_TOO_LARGE',
    );

    await store.clearRoom('room-B');
    assert.equal(await store.getPendingCount('room-B'), 0);
    await store.close();

    await assert.rejects(
      () => store.getPendingCount('room-A'),
      (err) => err instanceof OfflineStoreError && err.code === 'STORE_CLOSED',
    );
  }
});

test('createOfflineOpStore uses IndexedDbOpStore when available and falls back to MemoryOpStore when blocked', async () => {
  let fallbackReason = null;
  const blockedIdb = {
    open() {
      throw new Error('SecurityError: IndexedDB disabled in restricted WebView');
    },
  };
  const fallbackStore = await createOfflineOpStore({
    indexedDB: blockedIdb,
    onFallbackToMemory(reason) {
      fallbackReason = reason;
    },
  });
  assert.ok(fallbackStore instanceof MemoryOpStore);
  assert.ok(fallbackReason instanceof OfflineStoreError);
  await fallbackStore.close();

  const healthyStore = await createOfflineOpStore({
    indexedDB: createMockIndexedDbFactory(),
  });
  assert.ok(healthyStore instanceof IndexedDbOpStore);
  await healthyStore.appendPendingDelta('r1', new Uint8Array([1, 2]));
  assert.equal(await healthyStore.getPendingCount('r1'), 1);
  await healthyStore.close();
});

/* ============================================================================
 * 5. Two-Client LAN Collaboration: Offline Queue, Reconnect, Missing Delta & Idempotency
 * ============================================================================ */

test('2 clients via Mock LAN broker: offline edits persist in OfflineOpStore, reconnect replays idempotently without loss or duplication', async () => {
  const broker = new MockLanBroker({ expectedAuth: '482910' });
  const wsFactory = broker.createWebSocketFactory();

  const storeA = new MemoryOpStore();
  const storeB = new MemoryOpStore();

  const clientA = new LanCollabClient(
    {
      endpointUrl: 'ws://192.168.1.50:8787/collab',
      roomId: 'budget-2026',
      displayName: 'An',
      auth: { kind: 'pin', token: '482910' },
      reconnect: { enabled: true, initialDelayMs: 25, maxDelayMs: 100 },
    },
    { store: storeA, webSocketFactory: wsFactory, random: () => 0.5 },
  );

  const clientB = new LanCollabClient(
    {
      endpointUrl: 'ws://192.168.1.50:8787/collab',
      roomId: 'budget-2026',
      displayName: 'Bình',
      auth: { kind: 'pin', token: '482910' },
      reconnect: { enabled: true, initialDelayMs: 25, maxDelayMs: 100 },
    },
    { store: storeB, webSocketFactory: wsFactory, random: () => 0.5 },
  );

  const receivedByA = [];
  const receivedByB = [];
  const welcomesA = [];
  const acksA = [];
  const statesA = [];

  clientA.subscribe({
    onStateChange: (s) => statesA.push(s),
    onWelcome: (info) => {
      welcomesA.push(info);
      if (info.missingDelta && info.missingDelta.byteLength > 0) {
        const missed = utf8Dec.decode(info.missingDelta).split('\n');
        receivedByA.push(...missed);
      }
    },
    onDelta: (env) => receivedByA.push(utf8Dec.decode(env.delta)),
    onAck: (ack) => {
      acksA.push(ack);
      clientA.updateLocalStateVector(ack.stateVector);
    },
  });

  clientB.subscribe({
    onDelta: (env) => receivedByB.push(utf8Dec.decode(env.delta)),
    onAck: (ack) => clientB.updateLocalStateVector(ack.stateVector),
  });

  await clientA.connect(new Uint8Array(0));
  await clientB.connect(new Uint8Array(0));

  assert.equal(clientA.state, 'connected');
  assert.equal(clientB.state, 'connected');
  assert.notEqual(clientA.peerId, clientB.peerId);
  assert.ok(clientA.colorSlot !== null && clientA.colorSlot >= 0 && clientA.colorSlot <= 11);
  assert.equal(clientB.activePeers.length, 1);
  assert.equal(clientB.activePeers[0].displayName, 'An');

  // Online edit from A reaches B and clears A's pending queue after ACK_CHECKPOINT.
  await clientA.sendDelta(utf8Enc.encode('op-A0:cell=100'));
  await waitUntil(() => receivedByB.includes('op-A0:cell=100'));
  await waitUntil(async () => (await clientA.getPendingDeltaCount()) === 0);
  assert.equal(await storeA.getPendingCount('budget-2026'), 0);

  // Cut network for Client A (and make broker unreachable briefly while A edits offline).
  broker.offline = true;
  broker.dropPeer(clientA.peerId);
  await waitUntil(() => clientA.state === 'reconnecting');

  // Client A makes 3 offline edits -> all 3 persisted in OfflineOpStore.
  await clientA.sendDelta(utf8Enc.encode('op-A1:cell=200'));
  await clientA.sendDelta(utf8Enc.encode('op-A2:cell=300'));
  await clientA.sendDelta(utf8Enc.encode('op-A3:cell=400'));
  assert.equal(await storeA.getPendingCount('budget-2026'), 3);

  // Meanwhile Client B sends an online edit to the broker while A is offline.
  broker.offline = false;
  await clientB.sendDelta(utf8Enc.encode('op-B1:cell=999'));
  await waitUntil(() => broker.getRoomOps('budget-2026').includes('op-B1:cell=999'));

  // Client A automatically reconnects, receives missingDelta (op-B1), and replays op-A1..A3.
  await waitUntil(() => clientA.state === 'connected');
  await waitUntil(() => receivedByA.includes('op-B1:cell=999'));
  await waitUntil(
    () =>
      receivedByB.includes('op-A1:cell=200') &&
      receivedByB.includes('op-A2:cell=300') &&
      receivedByB.includes('op-A3:cell=400'),
  );
  await waitUntil(async () => (await storeA.getPendingCount('budget-2026')) === 0);

  assert.equal(await storeA.getPendingCount('budget-2026'), 0);
  assert.deepEqual(broker.getRoomOps('budget-2026'), [
    'op-A0:cell=100',
    'op-B1:cell=999',
    'op-A1:cell=200',
    'op-A2:cell=300',
    'op-A3:cell=400',
  ]);
  // Verify B received each of A's 4 ops exactly once (0 lost, 0 duplicated).
  assert.deepEqual(receivedByB, [
    'op-A0:cell=100',
    'op-A1:cell=200',
    'op-A2:cell=300',
    'op-A3:cell=400',
  ]);

  // Idempotency test: server receives op-A4, suppresses ACK_CHECKPOINT, then drops connection.
  broker.suppressAck = true;
  await clientA.sendDelta(utf8Enc.encode('op-A4:unacked'));
  await waitUntil(() => broker.getRoomOps('budget-2026').includes('op-A4:unacked'));
  // Without ACK_CHECKPOINT, op-A4 MUST remain safely in OfflineOpStore!
  assert.equal(await storeA.getPendingCount('budget-2026'), 1);

  broker.dropPeer(clientA.peerId);
  await waitUntil(() => clientA.state === 'reconnecting');
  broker.suppressAck = false;

  // On reconnect, A replays op-A4; broker deduplicates idempotently and sends ACK_CHECKPOINT.
  await waitUntil(() => clientA.state === 'connected');
  await waitUntil(async () => (await storeA.getPendingCount('budget-2026')) === 0);
  const countA4OnBroker = broker
    .getRoomOps('budget-2026')
    .filter((id) => id === 'op-A4:unacked').length;
  assert.equal(countA4OnBroker, 1, 'Idempotent replay must not duplicate op on broker');
  assert.equal(
    receivedByB.filter((id) => id === 'op-A4:unacked').length,
    1,
    'Peer B must not receive duplicate op after idempotent replay',
  );

  await clientA.dispose();
  await clientB.dispose();
  await storeA.close();
  await storeB.close();
});

/* ============================================================================
 * 6. Presence Throttling (<= 20 packets/s) & Peer Departure / Stale Eviction
 * ============================================================================ */

test('PRESENCE_UPDATE is throttled to <= 20 packets/s (>= 50 ms spacing), preserves final cursor, and cleans up departing/stale peers', async (t) => {
  const broker = new MockLanBroker();
  const wsFactory = broker.createWebSocketFactory();

  // Controllable monotonic clock for deterministic rate verification.
  let fakeNow = 10_000;
  const clientA = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'presence-room',
      displayName: 'An',
    },
    {
      webSocketFactory: wsFactory,
      presenceIntervalMs: 10, // Must be clamped up to MIN_PRESENCE_INTERVAL_MS (50 ms)!
      presenceStaleTimeoutMs: 1_000,
      now: () => fakeNow,
    },
  );

  const clientB = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'presence-room',
      displayName: 'Bình',
    },
    {
      webSocketFactory: wsFactory,
      presenceStaleTimeoutMs: 1_000,
      now: () => fakeNow,
    },
  );

  const presenceUpdatesSeenByB = [];
  clientB.subscribe({
    onPresence: (peers) => presenceUpdatesSeenByB.push(peers),
  });

  t.after(async () => {
    await clientA.dispose();
    await clientB.dispose();
  });

  await clientA.connect(new Uint8Array(0));
  await clientB.connect(new Uint8Array(0));

  // Fire 50 rapid presence updates across 250 simulated ms, capturing exact wire send timestamps.
  const sentTimes = [];
  const origSend = MockWebSocket.prototype.send;
  MockWebSocket.prototype.send = function (data) {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    if (bytes[0] === RswsFrameType.PresenceUpdate) {
      const decoded = decodeRswsFrame(bytes);
      if (!decoded.leaving) {
        sentTimes.push(fakeNow);
      }
    }
    return origSend.call(this, data);
  };

  try {
    for (let i = 0; i < 50; i += 1) {
      clientA.sendPresence({
        peerId: clientA.peerId,
        displayName: 'An',
        colorSlot: clientA.colorSlot,
        activeSheetId: 0,
        cursor: { row: i, col: i },
      });
      await waitMs(5);
      fakeNow += 5;
    }
    // Advance past trailing flush interval and allow trailing timer to fire.
    fakeNow += 60;
    await waitMs(80);
  } finally {
    MockWebSocket.prototype.send = origSend;
  }

  // Verify <= 20 packets/s invariant: every consecutive gap >= 50 ms.
  assert.ok(sentTimes.length >= 2, `Expected multiple throttled sends, got ${sentTimes.length}`);
  assert.ok(
    sentTimes.length <= 7,
    `50 updates across ~310ms must coalesce to <= 7 frames (<=20/s), got ${sentTimes.length}`,
  );
  for (let i = 1; i < sentTimes.length; i += 1) {
    const gap = sentTimes[i] - sentTimes[i - 1];
    assert.ok(
      gap >= MIN_PRESENCE_INTERVAL_MS,
      `Presence gap ${gap}ms violated >= ${MIN_PRESENCE_INTERVAL_MS}ms (20/s cap)`,
    );
  }

  // Final cursor { row: 49, col: 49 } MUST arrive via trailing-edge coalescing!
  await waitUntil(() =>
    clientB.activePeers.some((p) => p.peerId === clientA.peerId && p.cursor?.row === 49),
  );

  // Explicit departure on disconnect immediately removes A from B's activePeers.
  await clientA.disconnect();
  await waitUntil(() => clientB.activePeers.length === 0);
  assert.deepEqual(clientB.activePeers, []);

  // Re-join A, then advance clock past presenceStaleTimeoutMs to test stale peer eviction.
  await clientA.connect(new Uint8Array(0));
  await waitUntil(() => clientB.activePeers.length === 1);
  fakeNow += 2_000;
  await waitUntil(() => clientB.activePeers.length === 0, 2000);
  assert.deepEqual(clientB.activePeers, []);

  await clientA.dispose();
  await clientB.dispose();
});

/* ============================================================================
 * 7. ERROR_FRAME Handling (Wrong PIN, Forbidden Write, Oversized Delta) & Backoff
 * ============================================================================ */

test('ERROR_FRAME wrong PIN surfaces explicit UI error, rejects connect, and does not spin reconnects', async () => {
  const broker = new MockLanBroker({ expectedAuth: '999888' });
  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://10.0.0.5:9000',
      roomId: 'payroll',
      displayName: 'Guest',
      auth: { kind: 'pin', token: '000000' },
      reconnect: { enabled: true, initialDelayMs: 20, maxDelayMs: 50 },
    },
    { webSocketFactory: broker.createWebSocketFactory() },
  );

  const errors = [];
  client.subscribe({ onError: (e) => errors.push(e) });

  await assert.rejects(() => client.connect(new Uint8Array(0)), /2001/);
  assert.equal(client.state, 'error');
  assert.equal(errors.length, 1);
  assert.equal(errors[0].code, RswsErrorCode.AuthFailed);
  assert.equal(errors[0].retryable, false);
  assert.match(errors[0].message, /PIN/i);

  // Ensure client does NOT spin infinite reconnects on wrong PIN.
  const connBefore = broker.connectionCount;
  await waitMs(100);
  assert.equal(broker.connectionCount, connBefore, 'Non-retryable AUTH_FAILED must not reconnect');

  await client.dispose();
});

test('FORBIDDEN_WRITE, oversized sendDelta (>16 MiB), and Bearer auth formatting work cleanly', async () => {
  const broker = new MockLanBroker({ expectedAuth: 'Bearer secret-jwt-token' });
  const store = new MemoryOpStore();
  const client = new LanCollabClient(
    {
      endpointUrl: 'wss://intranet.local/ws',
      roomId: 'finance',
      displayName: 'Auditor',
      auth: { kind: 'bearer', token: 'secret-jwt-token' },
    },
    { store, webSocketFactory: broker.createWebSocketFactory() },
  );

  const errors = [];
  client.subscribe({ onError: (e) => errors.push(e) });

  await client.connect(new Uint8Array(0));
  assert.equal(broker.receivedHelloFrames[0].authTokenOrPin, 'Bearer secret-jwt-token');

  // Oversized delta > 16 MiB rejected BEFORE entering OfflineOpStore.
  await assert.rejects(
    () => client.sendDelta(new Uint8Array(MAX_RSWS_FRAME_BYTES)),
    (err) => err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE',
  );
  assert.equal(await store.getPendingCount('finance'), 0);
  assert.equal(errors[0].code, RswsErrorCode.FrameTooLarge);
  assert.equal(errors[0].retryable, false);

  // Server returns FORBIDDEN_WRITE -> UI gets explicit error, session stays clean.
  broker.forbidWrites = true;
  await client.sendDelta(utf8Enc.encode('op-forbidden'));
  await waitUntil(() => errors.some((e) => e.code === RswsErrorCode.ForbiddenWrite));
  const forbidErr = errors.find((e) => e.code === RswsErrorCode.ForbiddenWrite);
  assert.equal(forbidErr.retryable, false);
  assert.match(forbidErr.message, /write permission denied/i);

  assert.equal(isRetryableRswsErrorCode(RswsErrorCode.RateLimited), true);
  assert.equal(isRetryableRswsErrorCode(RswsErrorCode.AuthFailed), false);

  // Backoff with jitter stays strictly within [0.5 * base, 1.0 * base] and caps at maxDelay.
  assert.equal(computeBackoffWithJitter(0, 500, 30_000, () => 0), 250);
  assert.equal(computeBackoffWithJitter(0, 500, 30_000, () => 1), 500);
  assert.equal(computeBackoffWithJitter(2, 500, 30_000, () => 0.5), 1500);
  assert.equal(computeBackoffWithJitter(20, 500, 30_000, () => 1), 30_000);

  await client.dispose();
  await store.close();
});

test('Mid-send WebSocket throw preserves delta in OfflineOpStore and replays after reconnect', async () => {
  const broker = new MockLanBroker();
  let lastSocket = null;
  const baseFactory = broker.createWebSocketFactory();
  const wsFactory = (url) => {
    lastSocket = baseFactory(url);
    return lastSocket;
  };
  const store = new MemoryOpStore();
  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'resilience',
      displayName: 'Tester',
      reconnect: { enabled: true, initialDelayMs: 20, maxDelayMs: 50 },
    },
    { store, webSocketFactory: wsFactory },
  );

  const errors = [];
  client.subscribe({ onError: (e) => errors.push(e) });

  await client.connect(new Uint8Array(0));
  lastSocket.throwOnNextSend = true;

  await client.sendDelta(utf8Enc.encode('op-survive-send-throw'));
  assert.ok(errors.some((e) => e.code === 'SEND_FAILED' && e.retryable === true));
  assert.equal(await store.getPendingCount('resilience'), 1);

  // Client reconnects and replays the preserved delta cleanly!
  await waitUntil(() => client.state === 'connected');
  await waitUntil(async () => (await store.getPendingCount('resilience')) === 0);
  assert.deepEqual(broker.getRoomOps('resilience'), ['op-survive-send-throw']);

  await client.dispose();
  await store.close();
});

/* ============================================================================
 * 8. Clean Teardown (Zero Timer Leaks) & PluginRegistry Integration
 * ============================================================================ */

test('disconnect() and dispose() cancel all timers with zero leaks', async () => {
  const activeTimeouts = new Set();
  const activeIntervals = new Set();

  const origSetTimeout = globalThis.setTimeout;
  const origClearTimeout = globalThis.clearTimeout;
  const origSetInterval = globalThis.setInterval;
  const origClearInterval = globalThis.clearInterval;

  globalThis.setTimeout = (fn, delay, ...rest) => {
    let id;
    const wrapped = (...cbArgs) => {
      activeTimeouts.delete(id);
      return fn(...cbArgs);
    };
    id = origSetTimeout(wrapped, delay, ...rest);
    activeTimeouts.add(id);
    return id;
  };
  globalThis.clearTimeout = (id) => {
    activeTimeouts.delete(id);
    origClearTimeout(id);
  };
  globalThis.setInterval = (...args) => {
    const id = origSetInterval(...args);
    activeIntervals.add(id);
    return id;
  };
  globalThis.clearInterval = (id) => {
    activeIntervals.delete(id);
    origClearInterval(id);
  };

  try {
    const broker = new MockLanBroker();
    const client = new LanCollabClient(
      {
        endpointUrl: 'ws://127.0.0.1:8787',
        roomId: 'timer-leak-check',
        displayName: 'TimerCheck',
        reconnect: { enabled: true, initialDelayMs: 500, maxDelayMs: 5000 },
      },
      { webSocketFactory: broker.createWebSocketFactory(), presenceStaleTimeoutMs: 2_000 },
    );

    await client.connect(new Uint8Array(0));
    // Trigger presence throttle timer AND stale peer interval.
    client.sendPresence({
      peerId: client.peerId,
      displayName: 'TimerCheck',
      colorSlot: client.colorSlot,
      activeSheetId: 0,
      cursor: { row: 1, col: 1 },
    });
    client.sendPresence({
      peerId: client.peerId,
      displayName: 'TimerCheck',
      colorSlot: client.colorSlot,
      activeSheetId: 0,
      cursor: { row: 2, col: 2 },
    });

    assert.ok(activeIntervals.size > 0, 'Stale peer interval should be running while connected');

    // Drop peer to start reconnect backoff timer.
    broker.offline = true;
    broker.dropPeer(client.peerId);
    await waitUntil(() => client.state === 'reconnecting');
    assert.ok(activeTimeouts.size > 0, 'Reconnect timer should be active');

    // Dispose MUST clear every single timer and interval!
    await client.dispose();
    assert.equal(activeTimeouts.size, 0, 'Zero setTimeout leaks allowed after dispose()');
    assert.equal(activeIntervals.size, 0, 'Zero setInterval leaks allowed after dispose()');
  } finally {
    globalThis.setTimeout = origSetTimeout;
    globalThis.clearTimeout = origClearTimeout;
    globalThis.setInterval = origSetInterval;
    globalThis.clearInterval = origClearInterval;
  }
});

test('createLanCollabPlugin() integrates cleanly with @rspreadsheet/plugin-sdk PluginRegistry', async () => {
  const broker = new MockLanBroker({ expectedAuth: '123456' });
  const registry = new PluginRegistry();
  const plugin = createLanCollabPlugin({
    webSocketFactory: broker.createWebSocketFactory(),
  });

  const regResult = registry.register(plugin);
  assert.equal(regResult.ok, true);
  assert.equal(regResult.pluginId, LAN_COLLAB_PLUGIN_ID);

  const adapter = registry.getSyncAdapter(LAN_COLLAB_PROTOCOL_ID);
  assert.ok(adapter);
  assert.equal(adapter.kind, 'sync-adapter');

  const session = registry.createSyncSession(LAN_COLLAB_PROTOCOL_ID, {
    endpointUrl: 'ws://127.0.0.1:8787',
    roomId: 'sdk-integration',
    displayName: 'SDK User',
    auth: { kind: 'pin', token: '123456' },
  });
  assert.ok(session);

  await session.connect(new Uint8Array(0));
  assert.equal(session.state, 'connected');

  // Unregistering the plugin triggers deactivate() and disposes active sessions cleanly.
  assert.equal(registry.unregister(LAN_COLLAB_PLUGIN_ID), true);
  await waitUntil(() => session.state === 'disconnected');
  assert.equal(registry.getErrors().length, 0);
});

/* ============================================================================
 * 9. Additional Edge Cases: WebSocket Constructor DI, Handshake Timeout,
 *    Coalesced ACK Predicate, Snapshot Reload Persistence & Subpath Exports
 * ============================================================================ */

test('WebSocket class constructor DI, Blob messages, coalesced ACK state-vector predicate, and reload persistence', async (t) => {
  const broker = new MockLanBroker({ expectedAuth: '654321' });

  class InjectedWebSocket extends MockWebSocket {
    constructor(url) {
      super(url, broker);
    }
    _deliverFromServer(bytes) {
      if (this._closed || this.readyState !== 1) return;
      const blobLike = {
        async arrayBuffer() {
          return bytes.slice().buffer;
        },
      };
      queueMicrotask(() => {
        if (this._closed || this.readyState !== 1) return;
        this.onmessage?.({ data: blobLike });
      });
    }
  }

  const sharedStore = new IndexedDbOpStore({ indexedDB: createMockIndexedDbFactory() });
  t.after(async () => {
    await sharedStore.close();
  });

  // Session 1 saves a snapshot and queues 2 deltas while offline (simulating page close before reconnect).
  const client1 = new LanCollabClient(
    {
      endpointUrl: 'ws://192.168.10.2:8787',
      roomId: 'reload-room',
      displayName: 'User1',
      auth: { kind: 'pin', token: '654321' },
    },
    { store: sharedStore, WebSocket: InjectedWebSocket },
  );
  await client1.saveLocalSnapshot(new Uint8Array([7, 7, 7]), new Uint8Array(0));
  await client1.sendDelta(utf8Enc.encode('op-offline-1'));
  await client1.sendDelta(utf8Enc.encode('op-offline-2'));
  assert.equal(await client1.getPendingDeltaCount(), 2);
  await client1.dispose();

  // Session 2 reloads from the same persistent OfflineOpStore with coalesced ACK coverage predicate.
  const client2 = new LanCollabClient(
    {
      endpointUrl: 'ws://192.168.10.2:8787',
      roomId: 'reload-room',
      displayName: 'User1',
      auth: { kind: 'pin', token: '654321' },
    },
    {
      store: sharedStore,
      WebSocket: InjectedWebSocket,
      isDeltaCoveredByStateVector: (delta, sv) => {
        const opId = utf8Dec.decode(delta);
        const ids = utf8Dec.decode(sv).split(',');
        return ids.includes(opId);
      },
    },
  );
  t.after(async () => {
    await client2.dispose();
  });

  const snap = await client2.loadLocalSnapshot();
  assert.ok(snap);
  assert.deepEqual(Array.from(snap.snapshot), [7, 7, 7]);

  await client2.connect(snap.stateVector);
  await waitUntil(async () => (await client2.getPendingDeltaCount()) === 0);
  assert.deepEqual(broker.getRoomOps('reload-room'), ['op-offline-1', 'op-offline-2']);
});

test('Handshake timeout, disconnect during connect, invalid config, and bad decode input fail cleanly', async (t) => {
  // Invalid endpoint URLs rejected immediately
  assert.throws(
    () =>
      new LanCollabClient({
        endpointUrl: 'http://localhost:8787',
        roomId: 'r',
        displayName: 'x',
      }),
    RangeError,
  );
  assert.throws(
    () =>
      new LanCollabClient({
        endpointUrl: 'ws://localhost:8787',
        roomId: '   ',
        displayName: 'x',
      }),
    TypeError,
  );

  // Invalid runtime input to decodeRswsFrame rejected cleanly
  assert.throws(
    () => decodeRswsFrame(/** @type {any} */ (null)),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );
  assert.throws(
    () => decodeRswsFrame(/** @type {any} */ (123)),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  // Silent server that accepts WS open but never replies SERVER_WELCOME triggers handshake timeout.
  const silentWsFactory = () => {
    const ws = {
      readyState: 1,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      send() {},
      close() {
        ws.readyState = 3;
      },
    };
    queueMicrotask(() => ws.onopen?.({}));
    return ws;
  };

  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:9999',
      roomId: 'silent-room',
      displayName: 'Waiting',
      reconnect: { enabled: false },
    },
    { webSocketFactory: silentWsFactory, handshakeTimeoutMs: 100 },
  );
  t.after(async () => {
    await client.dispose();
  });

  await assert.rejects(() => client.connect(new Uint8Array(0)), /handshake timed out/i);
  assert.equal(client.state, 'error');

  // Verify subpath ESM exports resolve cleanly.
  const [protoMod, storageMod, clientMod] = await Promise.all([
    import('../dist/protocol.js'),
    import('../dist/storage.js'),
    import('../dist/client.js'),
  ]);
  assert.equal(typeof protoMod.encodeRswsFrame, 'function');
  assert.equal(typeof storageMod.IndexedDbOpStore, 'function');
  assert.equal(typeof clientMod.createLanCollabPlugin, 'function');
});

/* ============================================================================
 * 10. Regression Suite for Round 1 Audit Findings (N1..N5, V1..V3, H1..H3)
 * ============================================================================ */

test('[N1] ERROR_FRAME + ACK_CHECKPOINT interleaving & unattributed ACKs never delete rejected/unconfirmed ops', async (t) => {
  const sockets = [];
  const wsFactory = () => {
    const ws = {
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      sent: [],
      send(data) {
        ws.sent.push(decodeRswsFrame(data instanceof Uint8Array ? data : new Uint8Array(data)));
      },
      close() {
        ws.readyState = 3;
      },
      deliver(frame) {
        ws.onmessage?.({ data: encodeRswsFrame(frame).buffer });
      },
    };
    sockets.push(ws);
    queueMicrotask(() => {
      ws.readyState = 1;
      ws.onopen?.({});
      ws.deliver({
        type: RswsFrameType.ServerWelcome,
        assignedPeerId: 10,
        colorSlot: 1,
        missingDelta: new Uint8Array(0),
        activePeers: [],
      });
    });
    return ws;
  };

  const store = new MemoryOpStore();
  const client = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n1-room', displayName: 'N1' },
    { store, webSocketFactory: wsFactory },
  );
  t.after(async () => {
    await client.dispose();
    await store.close();
  });

  const errors = [];
  const acks = [];
  client.subscribe({
    onError: (e) => errors.push(e),
    onAck: (a) => acks.push(a),
  });

  await client.connect(new Uint8Array(0));
  const ws = sockets[0];

  await client.sendDelta(utf8Enc.encode('op1-rate-limited'));
  await client.sendDelta(utf8Enc.encode('op2-accepted'));

  const sentOps = ws.sent.filter((f) => f.type === RswsFrameType.OpDelta);
  assert.equal(sentOps.length, 2);
  assert.equal(sentOps[0].clientSeq, 1);
  assert.equal(sentOps[1].clientSeq, 2);

  // Server rejects op1 with non-fatal RATE_LIMITED (no ACK), then accepts op2 with ackedClientSeq=2.
  ws.deliver({
    type: RswsFrameType.ErrorFrame,
    errorCode: RswsErrorCode.RateLimited,
    reason: 'Slow down',
  });
  ws.deliver({
    type: RswsFrameType.AckCheckpoint,
    stateVector: utf8Enc.encode('op2-accepted'),
    ackedClientSeq: 2,
  });

  await waitUntil(() => acks.length === 1);
  const remaining = await store.listPendingDeltas('n1-room');
  assert.equal(remaining.length, 1, 'op1 MUST remain safely in OfflineOpStore');
  assert.equal(remaining[0].seq, 1);
  assert.equal(utf8Dec.decode(remaining[0].delta), 'op1-rate-limited');
  assert.equal(acks[0].ackedClientSeq, 2);

  // Unattributed heartbeat ACK_CHECKPOINT (no ackedClientSeq, no predicate) MUST NOT drop op1!
  ws.deliver({
    type: RswsFrameType.AckCheckpoint,
    stateVector: utf8Enc.encode('heartbeat-sv'),
  });
  await waitUntil(() => acks.length === 2);
  const stillRemaining = await store.listPendingDeltas('n1-room');
  assert.equal(stillRemaining.length, 1, 'Unattributed ACK must NEVER pop pending delta');
  assert.equal(stillRemaining[0].seq, 1);
});

test('[N2] disconnect() increments connectionGen, blocks late Blob SERVER_WELCOME, and aborts connect() from onStateChange', async (t) => {
  // Case A: Slow Blob SERVER_WELCOME resolves AFTER disconnect() -> must NOT revive session or leak timer.
  let resolveBlob;
  let wsInstance;
  const activeIntervals = new Set();
  const origSetInterval = globalThis.setInterval;
  const origClearInterval = globalThis.clearInterval;
  globalThis.setInterval = (...args) => {
    const id = origSetInterval(...args);
    activeIntervals.add(id);
    return id;
  };
  globalThis.clearInterval = (id) => {
    activeIntervals.delete(id);
    origClearInterval(id);
  };
  t.after(() => {
    globalThis.setInterval = origSetInterval;
    globalThis.clearInterval = origClearInterval;
  });

  const slowWelcomeBytes = encodeRswsFrame({
    type: RswsFrameType.ServerWelcome,
    assignedPeerId: 77,
    colorSlot: 2,
    missingDelta: new Uint8Array(0),
    activePeers: [{ peerId: 88, displayName: 'Ghost', colorSlot: 3, activeSheetId: 0 }],
  });

  const clientA = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n2-blob', displayName: 'N2A' },
    {
      webSocketFactory: () => {
        wsInstance = {
          readyState: 1,
          binaryType: 'arraybuffer',
          onopen: null,
          onmessage: null,
          onerror: null,
          onclose: null,
          send() {},
          close() {
            wsInstance.readyState = 3;
          },
        };
        queueMicrotask(() => {
          wsInstance.onopen?.({});
          wsInstance.onmessage?.({
            data: {
              arrayBuffer: () =>
                new Promise((res) => {
                  resolveBlob = () => res(slowWelcomeBytes.slice().buffer);
                }),
            },
          });
        });
        return wsInstance;
      },
    },
  );
  t.after(async () => {
    await clientA.dispose();
  });

  let welcomeCalled = false;
  clientA.subscribe({ onWelcome: () => { welcomeCalled = true; } });

  const connectPromiseA = clientA.connect(new Uint8Array(0));
  await waitUntil(() => typeof resolveBlob === 'function');

  await clientA.disconnect();
  await assert.rejects(() => connectPromiseA, /Disconnected/);

  // Now let the late Blob resolve!
  resolveBlob();
  await waitMs(30);
  assert.equal(clientA.state, 'disconnected', 'Late Blob welcome must not revive disconnected client');
  assert.equal(welcomeCalled, false, 'onWelcome must not fire after disconnect()');
  assert.equal(clientA.activePeers.length, 0);
  assert.equal(activeIntervals.size, 0, 'No stalePeerTimer interval may leak');

  // Case B: Calling disconnect() synchronously inside onStateChange('connecting') aborts socket creation.
  let wsFactoryCalls = 0;
  const clientB = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n2-cb', displayName: 'N2B' },
    {
      webSocketFactory: () => {
        wsFactoryCalls += 1;
        return {
          readyState: 1,
          binaryType: 'arraybuffer',
          onopen: null,
          onmessage: null,
          onerror: null,
          onclose: null,
          send() {},
          close() {},
        };
      },
    },
  );
  t.after(async () => {
    await clientB.dispose();
  });

  clientB.subscribe({
    onStateChange: (s) => {
      if (s === 'connecting') {
        void clientB.disconnect();
      }
    },
  });

  await assert.rejects(() => clientB.connect(new Uint8Array(0)), /Disconnected/);
  assert.equal(wsFactoryCalls, 0, 'WebSocket must not be opened if disconnect() ran in onStateChange("connecting")');
  assert.equal(clientB.state, 'disconnected');

  // Case C: Calling disconnect() synchronously inside onStateChange('connected') must not leak timer or fire onWelcome.
  const brokerC = new MockLanBroker();
  const clientC = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n2-conn', displayName: 'N2C' },
    { webSocketFactory: brokerC.createWebSocketFactory() },
  );
  t.after(async () => {
    await clientC.dispose();
  });
  let welcomeC = false;
  clientC.subscribe({
    onStateChange: (s) => {
      if (s === 'connected') {
        void clientC.disconnect();
      }
    },
    onWelcome: () => {
      welcomeC = true;
    },
  });
  await assert.rejects(() => clientC.connect(new Uint8Array(0)), /Disconnected/);
  await waitMs(20);
  assert.equal(clientC.state, 'disconnected');
  assert.equal(welcomeC, false);
  assert.equal(activeIntervals.size, 0, 'No stalePeerTimer may leak when disconnect() runs in onStateChange("connected")');
});

test('[N3] Serialized queue mutex prevents duplicate sends when sendDelta races with async removePendingDeltas', async (t) => {
  const baseStore = new MemoryOpStore();
  let releaseRemove;
  let removeInProgress = false;

  const delayedStore = {
    saveSnapshot: (...a) => baseStore.saveSnapshot(...a),
    loadSnapshot: (...a) => baseStore.loadSnapshot(...a),
    appendPendingDelta: (...a) => baseStore.appendPendingDelta(...a),
    listPendingDeltas: (...a) => baseStore.listPendingDeltas(...a),
    ackPendingDeltasUpTo: (...a) => baseStore.ackPendingDeltasUpTo(...a),
    getPendingCount: (...a) => baseStore.getPendingCount(...a),
    clearRoom: (...a) => baseStore.clearRoom(...a),
    close: (...a) => baseStore.close(...a),
    async removePendingDeltas(roomId, seqs) {
      if (seqs.includes(1)) {
        removeInProgress = true;
        await new Promise((res) => {
          releaseRemove = res;
        });
      }
      return baseStore.removePendingDeltas(roomId, seqs);
    },
  };

  let ws;
  const sentOps = [];
  const client = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n3-race', displayName: 'N3' },
    {
      store: delayedStore,
      webSocketFactory: () => {
        ws = {
          readyState: 1,
          binaryType: 'arraybuffer',
          onopen: null,
          onmessage: null,
          onerror: null,
          onclose: null,
          send(data) {
            const f = decodeRswsFrame(data instanceof Uint8Array ? data : new Uint8Array(data));
            if (f.type === RswsFrameType.OpDelta) {
              sentOps.push({ seq: f.clientSeq, text: utf8Dec.decode(f.delta) });
            }
          },
          close() {
            ws.readyState = 3;
          },
          deliver(frame) {
            ws.onmessage?.({ data: encodeRswsFrame(frame).buffer });
          },
        };
        queueMicrotask(() => {
          ws.onopen?.({});
          ws.deliver({
            type: RswsFrameType.ServerWelcome,
            assignedPeerId: 1,
            colorSlot: 0,
            missingDelta: new Uint8Array(0),
            activePeers: [],
          });
        });
        return ws;
      },
    },
  );
  t.after(async () => {
    await client.dispose();
    await delayedStore.close();
  });

  await client.connect(new Uint8Array(0));
  await client.sendDelta(utf8Enc.encode('op1'));
  assert.deepEqual(sentOps, [{ seq: 1, text: 'op1' }]);

  // Deliver ACK for op1 -> enters delayed removePendingDeltas([1]).
  ws.deliver({
    type: RswsFrameType.AckCheckpoint,
    stateVector: utf8Enc.encode('op1'),
    ackedClientSeq: 1,
  });
  await waitUntil(() => removeInProgress);

  // While op1 removal is mid-flight, send op2!
  const sendOp2Promise = client.sendDelta(utf8Enc.encode('op2'));
  await waitMs(15);

  // Now finish removing op1.
  releaseRemove();
  await sendOp2Promise;

  // op1 MUST NEVER be sent twice; op2 MUST be sent cleanly!
  assert.deepEqual(sentOps, [
    { seq: 1, text: 'op1' },
    { seq: 2, text: 'op2' },
  ]);

  // ACK op2 and confirm store empties cleanly.
  ws.deliver({
    type: RswsFrameType.AckCheckpoint,
    stateVector: utf8Enc.encode('op1,op2'),
    ackedClientSeq: 2,
  });
  await waitUntil(async () => (await baseStore.getPendingCount('n3-race')) === 0);
});

test('[N4] ws.onmessage processes mixed slow Blob + fast ArrayBuffer frames and ACKs strictly in arrival order', async (t) => {
  const baseStore = new MemoryOpStore();
  // Make ACK #1 slower to prune than ACK #2 to prove strict sequential ordering.
  const store = {
    ...baseStore,
    saveSnapshot: (...a) => baseStore.saveSnapshot(...a),
    loadSnapshot: (...a) => baseStore.loadSnapshot(...a),
    appendPendingDelta: (...a) => baseStore.appendPendingDelta(...a),
    listPendingDeltas: (...a) => baseStore.listPendingDeltas(...a),
    ackPendingDeltasUpTo: (...a) => baseStore.ackPendingDeltasUpTo(...a),
    getPendingCount: (...a) => baseStore.getPendingCount(...a),
    clearRoom: (...a) => baseStore.clearRoom(...a),
    close: (...a) => baseStore.close(...a),
    async removePendingDeltas(roomId, seqs) {
      if (seqs.includes(1)) {
        await waitMs(35);
      }
      return baseStore.removePendingDeltas(roomId, seqs);
    },
  };

  let ws;
  const client = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n4-order', displayName: 'N4' },
    {
      store,
      webSocketFactory: () => {
        ws = {
          readyState: 1,
          binaryType: 'arraybuffer',
          onopen: null,
          onmessage: null,
          onerror: null,
          onclose: null,
          send() {},
          close() {
            ws.readyState = 3;
          },
        };
        queueMicrotask(() => {
          ws.onopen?.({});
          // Frame 1: Slow Blob SERVER_WELCOME (30ms)
          const welcomeBytes = encodeRswsFrame({
            type: RswsFrameType.ServerWelcome,
            assignedPeerId: 5,
            colorSlot: 1,
            missingDelta: new Uint8Array(0),
            activePeers: [],
          });
          ws.onmessage?.({
            data: {
              async arrayBuffer() {
                await waitMs(30);
                return welcomeBytes.slice().buffer;
              },
            },
          });
          // Frame 2: Immediate ArrayBuffer OP_DELTA right after SERVER_WELCOME
          const deltaBytes = encodeRswsFrame({
            type: RswsFrameType.OpDelta,
            delta: utf8Enc.encode('remote-op-1'),
            originPeerId: 9,
          });
          ws.onmessage?.({ data: deltaBytes.slice().buffer });
        });
        return ws;
      },
    },
  );
  t.after(async () => {
    await client.dispose();
    await store.close();
  });

  const events = [];
  client.subscribe({
    onWelcome: () => events.push('welcome'),
    onDelta: (env) => events.push(`delta:${utf8Dec.decode(env.delta)}`),
    onAck: (ack) => events.push(`ack:${utf8Dec.decode(ack.stateVector)}`),
  });

  await client.connect(new Uint8Array(0));
  await waitUntil(() => events.includes('delta:remote-op-1'));
  assert.deepEqual(events.slice(0, 2), ['welcome', 'delta:remote-op-1']);

  await client.sendDelta(utf8Enc.encode('local-1'));
  await client.sendDelta(utf8Enc.encode('local-2'));

  // Send ACK #1 (slow store) followed immediately by ACK #2 (fast store).
  ws.onmessage?.({
    data: encodeRswsFrame({
      type: RswsFrameType.AckCheckpoint,
      stateVector: utf8Enc.encode('sv-1'),
      ackedClientSeq: 1,
    }).buffer,
  });
  ws.onmessage?.({
    data: encodeRswsFrame({
      type: RswsFrameType.AckCheckpoint,
      stateVector: utf8Enc.encode('sv-2'),
      ackedClientSeq: 2,
    }).buffer,
  });

  await waitUntil(() => events.includes('ack:sv-2'));
  assert.deepEqual(events, ['welcome', 'delta:remote-op-1', 'ack:sv-1', 'ack:sv-2']);
  assert.equal(utf8Dec.decode(client.lastServerStateVector), 'sv-2');
});

test('[N5] Failing OfflineOpStore during reconnect flush routes error to onError with 0 UnhandledPromiseRejection', async (t) => {
  const unhandled = [];
  const onUnhandled = (reason) => unhandled.push(reason);
  process.on('unhandledRejection', onUnhandled);
  t.after(() => process.off('unhandledRejection', onUnhandled));

  const brokenStore = {
    async saveSnapshot() {},
    async loadSnapshot() { return null; },
    async appendPendingDelta() { throw new Error('boom'); },
    async listPendingDeltas() { throw new Error('Simulated IndexedDB disk I/O error'); },
    async ackPendingDeltasUpTo() { return 0; },
    async removePendingDeltas() { return 0; },
    async getPendingCount() { return 0; },
    async clearRoom() {},
    async close() {},
  };

  const broker = new MockLanBroker();
  const client = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n5-store-fail', displayName: 'N5' },
    { store: brokenStore, webSocketFactory: broker.createWebSocketFactory() },
  );
  t.after(async () => {
    await client.dispose();
  });

  const errors = [];
  client.subscribe({ onError: (e) => errors.push(e) });

  await client.connect(new Uint8Array(0));
  await waitUntil(() => errors.some((e) => e.code === 'OFFLINE_STORE_FLUSH_FAILED'));
  await waitMs(30);

  assert.equal(unhandled.length, 0, 'Must emit zero UnhandledPromiseRejection events');
  assert.match(errors[0].message, /disk I\/O error/i);
  assert.equal(errors[0].retryable, true);
});

test('[V1] Overlapping connect() closes previous WebSocket cleanly with zero leaked sockets', async (t) => {
  const created = [];
  const wsFactory = () => {
    const ws = {
      readyState: 1,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      closeCalls: 0,
      send() {},
      close() {
        ws.closeCalls += 1;
        ws.readyState = 3;
      },
    };
    created.push(ws);
    if (created.length === 2) {
      queueMicrotask(() => {
        ws.onopen?.({});
        ws.onmessage?.({
          data: encodeRswsFrame({
            type: RswsFrameType.ServerWelcome,
            assignedPeerId: 2,
            colorSlot: 0,
            missingDelta: new Uint8Array(0),
            activePeers: [],
          }).buffer,
        });
      });
    }
    return ws;
  };

  const client = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'v1-overlap', displayName: 'V1' },
    { webSocketFactory: wsFactory },
  );
  t.after(async () => {
    await client.dispose();
  });

  const p1 = client.connect(new Uint8Array(0));
  const p2 = client.connect(new Uint8Array(0));

  await assert.rejects(() => p1, /Superseded/);
  await p2;

  assert.equal(created.length, 2);
  assert.equal(created[0].closeCalls, 1, 'First WebSocket MUST be closed before opening second');
  assert.equal(client.state, 'connected');
});

test('[V2] IndexedDbOpStore recovers from sync factory.open() throw and db.onclose eviction', async (t) => {
  const baseFactory = createMockIndexedDbFactory();
  let shouldThrow = true;
  let openCount = 0;
  let lastDb = null;

  const flakyIdb = {
    open(name, version) {
      openCount += 1;
      if (shouldThrow) {
        shouldThrow = false;
        throw new Error('Transient SecurityError on first open');
      }
      const req = baseFactory.open(name, version);
      const origOnSuccessSetter = Object.getOwnPropertyDescriptor(req, 'onsuccess');
      void origOnSuccessSetter;
      const wrapped = req;
      queueMicrotask(() => {
        if (wrapped.result) {
          lastDb = wrapped.result;
        }
      });
      return wrapped;
    },
  };

  const store = new IndexedDbOpStore({ indexedDB: flakyIdb });
  t.after(async () => {
    await store.close();
  });

  // First open fails synchronously -> dbPromise MUST NOT stay pinned to the rejected promise.
  await assert.rejects(
    () => store.getPendingCount('v2-room'),
    (err) => err instanceof OfflineStoreError && err.code === 'INDEXEDDB_UNAVAILABLE',
  );

  // Second call MUST retry open and succeed!
  assert.equal(await store.getPendingCount('v2-room'), 0);
  await store.appendPendingDelta('v2-room', new Uint8Array([1, 2, 3]));
  assert.equal(await store.getPendingCount('v2-room'), 1);
  assert.equal(openCount, 2);

  // Simulate browser closing DB unexpectedly via db.onclose -> next op re-opens cleanly.
  assert.ok(lastDb && typeof lastDb.onclose === 'function', 'db.onclose handler must be registered');
  lastDb.onclose();
  assert.equal(await store.getPendingCount('v2-room'), 1);
  assert.equal(openCount, 3, 'Store MUST re-open IndexedDB after db.onclose');
});

test('[V3] ws.send() throw clears stalePeerTimer and presenceTimer with zero timer leaks when reconnect is disabled', async (t) => {
  const activeTimeouts = new Set();
  const activeIntervals = new Set();
  const origSetTimeout = globalThis.setTimeout;
  const origClearTimeout = globalThis.clearTimeout;
  const origSetInterval = globalThis.setInterval;
  const origClearInterval = globalThis.clearInterval;

  globalThis.setTimeout = (fn, delay, ...rest) => {
    let id;
    const wrapped = (...cbArgs) => {
      activeTimeouts.delete(id);
      return fn(...cbArgs);
    };
    id = origSetTimeout(wrapped, delay, ...rest);
    activeTimeouts.add(id);
    return id;
  };
  globalThis.clearTimeout = (id) => {
    activeTimeouts.delete(id);
    origClearTimeout(id);
  };
  globalThis.setInterval = (...args) => {
    const id = origSetInterval(...args);
    activeIntervals.add(id);
    return id;
  };
  globalThis.clearInterval = (id) => {
    activeIntervals.delete(id);
    origClearInterval(id);
  };
  t.after(() => {
    globalThis.setTimeout = origSetTimeout;
    globalThis.clearTimeout = origClearTimeout;
    globalThis.setInterval = origSetInterval;
    globalThis.clearInterval = origClearInterval;
  });

  const broker = new MockLanBroker();
  let lastSocket = null;
  const baseFactory = broker.createWebSocketFactory();
  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'v3-send-throw',
      displayName: 'V3',
      reconnect: { enabled: false },
    },
    {
      webSocketFactory: (url) => {
        lastSocket = baseFactory(url);
        return lastSocket;
      },
    },
  );
  t.after(async () => {
    await client.dispose();
  });

  await client.connect(new Uint8Array(0));
  // Arm both presenceTimer (trailing throttle) and stalePeerTimer.
  client.sendPresence({ peerId: client.peerId, displayName: 'V3', colorSlot: 0, activeSheetId: 0, cursor: { row: 1, col: 1 } });
  client.sendPresence({ peerId: client.peerId, displayName: 'V3', colorSlot: 0, activeSheetId: 0, cursor: { row: 2, col: 2 } });
  assert.ok(activeIntervals.size > 0);
  assert.ok(activeTimeouts.size > 0);

  lastSocket.throwOnNextSend = true;
  await client.sendDelta(utf8Enc.encode('op-causes-send-throw'));

  assert.equal(client.state, 'error');
  assert.equal(activeIntervals.size, 0, 'Zero stalePeerTimer leaks after ws.send() throw');
  assert.equal(activeTimeouts.size, 0, 'Zero presenceTimer leaks after ws.send() throw');
});

test('[H1] RSWS v1 explicit flags lock PeerPresence u32 vs u64 StableId wire spec and reject mixed/reserved flags', () => {
  // Visual u32 cursor -> bit3 = 0, bit0 = 1 => flags = 0x01
  const visualBytes = encodeRswsFrame({
    type: RswsFrameType.PresenceUpdate,
    presence: {
      peerId: 1,
      displayName: 'V',
      colorSlot: 0,
      activeSheetId: 0,
      cursor: { row: 10, col: 20 },
    },
  });
  assert.equal(visualBytes[1], PresenceFlags.HasCursor);

  // StableId u64 cursor+selection+leaving -> bit0|bit1|bit2|bit3 = 0x0F
  const stableRow = (16384n << 40n) | 0xdeadbeefn;
  const stableCol = (16384n << 40n) | 0xcafebaben;
  const stableBytes = encodeRswsFrame({
    type: RswsFrameType.PresenceUpdate,
    presence: {
      peerId: 16384,
      displayName: 'RustPeer',
      colorSlot: 11,
      activeSheetId: 3,
      stableCursor: { rowId: stableRow, colId: stableCol },
      stableSelection: {
        startRowId: stableRow,
        startColId: stableCol,
        endRowId: stableRow + 5n,
        endColId: stableCol + 2n,
      },
    },
    leaving: true,
  });
  assert.equal(
    stableBytes[1],
    PresenceFlags.HasCursor |
      PresenceFlags.HasSelection |
      PresenceFlags.IsLeaving |
      PresenceFlags.CoordIsStableU64,
  );
  const decodedStable = decodeRswsFrame(stableBytes);
  assert.equal(decodedStable.type, RswsFrameType.PresenceUpdate);
  assert.equal(decodedStable.leaving, true);
  assert.equal(decodedStable.presence.stableCursor?.rowId, stableRow);
  assert.equal(decodedStable.presence.stableSelection?.endRowId, stableRow + 5n);

  // Mixing visual cursor + stableCursor in same frame MUST throw INVALID_FIELD.
  assert.throws(
    () =>
      encodeRswsFrame({
        type: RswsFrameType.PresenceUpdate,
        presence: {
          peerId: 1,
          displayName: 'Mix',
          colorSlot: 0,
          activeSheetId: 0,
          cursor: { row: 1, col: 1 },
          stableCursor: { rowId: 1n, colId: 1n },
        },
      }),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  // Rust server setting bit3=1 with no cursor/selection (flags=0x08) decodes cleanly.
  const emptyStable = encodeRswsFrame({
    type: RswsFrameType.PresenceUpdate,
    presence: { peerId: 2, displayName: 'Idle', colorSlot: 0, activeSheetId: 0 },
  });
  emptyStable[1] = PresenceFlags.CoordIsStableU64;
  const decodedEmptyStable = decodeRswsFrame(emptyStable);
  assert.equal(decodedEmptyStable.type, RswsFrameType.PresenceUpdate);
  assert.equal(decodedEmptyStable.presence.displayName, 'Idle');

  // Reserved flag bits on CLIENT_HELLO, OP_DELTA, ACK_CHECKPOINT MUST throw INVALID_FIELD.
  const hello = encodeRswsFrame({
    type: RswsFrameType.ClientHello,
    protocolVersion: RSWS_PROTOCOL_VERSION,
    roomId: 'r',
    authTokenOrPin: '',
    stateVector: new Uint8Array(0),
  });
  hello[2] = ClientHelloFlags.HasDisplayName | 0x80;
  assert.throws(
    () => decodeRswsFrame(hello),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  const op = encodeRswsFrame({ type: RswsFrameType.OpDelta, delta: new Uint8Array([1]) });
  op[1] = OpDeltaFlags.HasClientSeq | 0x40;
  assert.throws(
    () => decodeRswsFrame(op),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  const ack = encodeRswsFrame({ type: RswsFrameType.AckCheckpoint, stateVector: new Uint8Array([1]) });
  ack[1] = AckCheckpointFlags.HasAckedClientSeq | 0x20;
  assert.throws(
    () => decodeRswsFrame(ack),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );
});

test('[H2] Backoff NaN validation, presence clock rollback (elapsed < 0), and clearing peers on AuthExpired / non-reconnectable drop', async (t) => {
  // Backoff validation rejects NaN in config AND guards direct computeBackoffWithJitter calls.
  assert.throws(
    () =>
      new LanCollabClient({
        endpointUrl: 'ws://127.0.0.1:8787',
        roomId: 'r',
        displayName: 'x',
        reconnect: { enabled: true, initialDelayMs: Number.NaN },
      }),
    RangeError,
  );
  assert.throws(
    () =>
      new LanCollabClient({
        endpointUrl: 'ws://127.0.0.1:8787',
        roomId: 'r',
        displayName: 'x',
        reconnect: { enabled: true, maxDelayMs: 0 },
      }),
    RangeError,
  );
  assert.throws(
    () =>
      new LanCollabClient({
        endpointUrl: 'ws://127.0.0.1:8787',
        roomId: 'r',
        displayName: 'x',
        reconnect: { enabled: true, multiplier: 0.5 },
      }),
    RangeError,
  );
  const safeBackoff = computeBackoffWithJitter(
    Number.NaN,
    Number.NaN,
    Number.NaN,
    () => Number.NaN,
    Number.NaN,
  );
  assert.ok(Number.isFinite(safeBackoff) && safeBackoff >= 1);
  assert.equal(computeBackoffWithJitter(2, 100, 10_000, () => 1, 3), 900);

  // Clock rollback (elapsed < 0) in sendPresence sends immediately without hanging.
  let fakeNow = 50_000;
  let ws;
  const sentPresence = [];
  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'h2-room',
      displayName: 'H2',
      reconnect: { enabled: false },
    },
    {
      now: () => fakeNow,
      webSocketFactory: () => {
        ws = {
          readyState: 1,
          binaryType: 'arraybuffer',
          onopen: null,
          onmessage: null,
          onerror: null,
          onclose: null,
          send(data) {
            const f = decodeRswsFrame(data instanceof Uint8Array ? data : new Uint8Array(data));
            if (f.type === RswsFrameType.PresenceUpdate) {
              sentPresence.push(f);
            }
          },
          close() {
            ws.readyState = 3;
          },
          deliver(frame) {
            ws.onmessage?.({ data: encodeRswsFrame(frame).buffer });
          },
        };
        queueMicrotask(() => {
          ws.onopen?.({});
          ws.deliver({
            type: RswsFrameType.ServerWelcome,
            assignedPeerId: 1,
            colorSlot: 0,
            missingDelta: new Uint8Array(0),
            activePeers: [{ peerId: 2, displayName: 'Peer2', colorSlot: 1, activeSheetId: 0 }],
          });
        });
        return ws;
      },
    },
  );
  t.after(async () => {
    await client.dispose();
  });

  const peerSnapshots = [];
  client.subscribe({ onPresence: (peers) => peerSnapshots.push(peers) });

  await client.connect(new Uint8Array(0));
  assert.equal(client.activePeers.length, 1);

  client.sendPresence({ peerId: 1, displayName: 'H2', colorSlot: 0, activeSheetId: 0, cursor: { row: 1, col: 1 } });
  assert.equal(sentPresence.length, 1);

  // Jump clock backwards by 10 minutes!
  fakeNow -= 600_000;
  client.sendPresence({ peerId: 1, displayName: 'H2', colorSlot: 0, activeSheetId: 0, cursor: { row: 2, col: 2 } });
  assert.equal(sentPresence.length, 2, 'Clock rollback must send presence immediately, not hang for 600s');

  // AuthExpired mid-session MUST clear activePeers and emit empty presence!
  ws.deliver({
    type: RswsFrameType.ErrorFrame,
    errorCode: RswsErrorCode.AuthExpired,
    reason: 'Session token expired',
  });
  await waitUntil(() => client.state === 'error');
  assert.equal(client.activePeers.length, 0, 'AuthExpired must clear activePeers');
  assert.deepEqual(peerSnapshots.at(-1), []);

  // Reconnect and verify abrupt drop with reconnect.enabled: false ALSO clears activePeers!
  await client.connect(new Uint8Array(0));
  assert.equal(client.activePeers.length, 1);
  ws.readyState = 3;
  ws.onclose?.({ code: 1006, reason: 'Drop', wasClean: false });
  assert.equal(client.state, 'error');
  assert.equal(client.activePeers.length, 0, 'Abrupt disconnect with reconnect disabled must clear activePeers');
  assert.deepEqual(peerSnapshots.at(-1), []);
});

test('[H3] createOfflineOpStore probes read+write (catches ReadOnly/QuotaExceeded) and saveSnapshot rejects non-Uint8Array with TypeError', async () => {
  // Read-only mock IDB: readonly transactions work, readwrite throws QuotaExceededError!
  const baseFactory = createMockIndexedDbFactory();
  const readOnlyIdb = {
    open(name, version) {
      const req = baseFactory.open(name, version);
      queueMicrotask(() => {
        const db = req.result;
        if (!db) return;
        const origTx = db.transaction.bind(db);
        db.transaction = (storeNames, mode) => {
          if (mode === 'readwrite') {
            const err = new Error('QuotaExceededError: storage quota exceeded');
            err.name = 'QuotaExceededError';
            throw err;
          }
          return origTx(storeNames, mode);
        };
      });
      return req;
    },
  };

  let fallbackErr = null;
  const probedStore = await createOfflineOpStore({
    indexedDB: readOnlyIdb,
    onFallbackToMemory: (e) => {
      fallbackErr = e;
    },
  });
  assert.ok(probedStore instanceof MemoryOpStore, 'Read-only/QuotaExceeded IDB must fall back to MemoryOpStore during probe');
  assert.ok(fallbackErr !== null);
  await probedStore.close();

  // saveSnapshot type checks on BOTH MemoryOpStore and IndexedDbOpStore.
  const mem = new MemoryOpStore();
  const idb = new IndexedDbOpStore({ indexedDB: createMockIndexedDbFactory() });
  try {
    for (const store of [mem, idb]) {
      await assert.rejects(
        () => store.saveSnapshot('r1', /** @type {any} */ (null), new Uint8Array(0)),
        TypeError,
      );
      await assert.rejects(
        () => store.saveSnapshot('r1', /** @type {any} */ ([1, 2, 3]), new Uint8Array(0)),
        TypeError,
      );
      await assert.rejects(
        () => store.saveSnapshot('r1', new Uint8Array([1]), /** @type {any} */ ('bad-sv')),
        TypeError,
      );
    }
  } finally {
    await mem.close();
    await idb.close();
  }
});

/* ============================================================================
 * 11. Regression Suite for Round 2 Audit Findings (N2-R2, V2-R2)
 * ============================================================================ */

test('[N2-R2] Synchronous connect() inside onPresence([]) or onError never gets overwritten to disconnected/error', async (t) => {
  // Part A: disconnect() -> onPresence([]) calls connect() synchronously.
  const createdSockets = [];
  const wsFactoryA = () => {
    const ws = {
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      sent: [],
      send(data) {
        const bytes = data instanceof Uint8Array ? data.slice() : new Uint8Array(data).slice();
        ws.sent.push(decodeRswsFrame(bytes));
      },
      close() {
        ws.readyState = 3;
      },
      deliver(frame) {
        ws.onmessage?.({ data: encodeRswsFrame(frame).buffer });
      },
    };
    createdSockets.push(ws);

    queueMicrotask(() => {
      if (ws.readyState === 3) return;
      ws.readyState = 1;
      ws.onopen?.({});
      ws.deliver({
        type: RswsFrameType.ServerWelcome,
        assignedPeerId: createdSockets.length,
        colorSlot: 0,
        missingDelta: new Uint8Array(0),
        activePeers: [{ peerId: 99, displayName: 'Peer99', colorSlot: 1, activeSheetId: 0 }],
      });
    });
    return ws;
  };

  const clientA = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787', roomId: 'n2-r2-disconnect', displayName: 'A' },
    { webSocketFactory: wsFactoryA },
  );
  t.after(async () => {
    await clientA.dispose();
  });

  const statesA = [];
  let triggeredReconnect = false;
  let reconnectPromiseA = null;
  clientA.subscribe({
    onStateChange: (s) => statesA.push(s),
    onPresence: (peers) => {
      if (peers.length === 0 && !triggeredReconnect) {
        triggeredReconnect = true;
        reconnectPromiseA = clientA.connect(new Uint8Array(0));
      }
    },
  });

  await clientA.connect(new Uint8Array(0));
  assert.equal(clientA.activePeers.length, 1);

  await clientA.disconnect();
  // Immediately after disconnect() returns, state MUST NOT have been overwritten back to 'disconnected'!
  assert.equal(
    clientA.state,
    'connecting',
    `Expected client.state === 'connecting' after re-entrant connect() in onPresence([]), got '${clientA.state}' (history: ${JSON.stringify(statesA)})`,
  );
  assert.deepEqual(statesA, ['connecting', 'connected', 'disconnected', 'connecting']);

  assert.ok(reconnectPromiseA, 'Re-entrant connect() promise must exist');
  await reconnectPromiseA;
  assert.equal(clientA.state, 'connected');
  await clientA.sendDelta(utf8Enc.encode('op-after-reentrant-connect'));
  const liveSocket = createdSockets.at(-1);
  assert.ok(
    liveSocket.sent.some((f) => f.type === RswsFrameType.OpDelta),
    'Live session after re-entrant connect() must be ready to send OP_DELTA immediately',
  );

  // Part B: sendClientHello() throws RswsProtocolError while peers are populated (during reconnect),
  // and onPresence([]) synchronously calls connect() with a valid smaller stateVector.
  const socketsB = [];
  const wsFactoryB = () => {
    const ws = {
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      sent: [],
      send(data) {
        const bytes = data instanceof Uint8Array ? data.slice() : new Uint8Array(data).slice();
        const frame = decodeRswsFrame(bytes);
        ws.sent.push(frame);
        if (frame.type === RswsFrameType.ClientHello) {
          queueMicrotask(() => {
            if (ws.readyState !== 1) return;
            ws.onmessage?.({
              data: encodeRswsFrame({
                type: RswsFrameType.ServerWelcome,
                assignedPeerId: socketsB.length,
                colorSlot: 0,
                missingDelta: new Uint8Array(0),
                activePeers: [{ peerId: 50, displayName: 'Peer50', colorSlot: 2, activeSheetId: 0 }],
              }).buffer,
            });
          });
        }
      },
      close() {
        ws.readyState = 3;
      },
    };
    socketsB.push(ws);
    queueMicrotask(() => {
      if (ws.readyState === 3) return;
      ws.readyState = 1;
      ws.onopen?.({});
    });
    return ws;
  };

  const clientB = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'n2-r2-hello',
      displayName: 'B',
      reconnect: { enabled: true, initialDelayMs: 10, maxDelayMs: 20 },
    },
    { webSocketFactory: wsFactoryB, maxFrameBytes: 128 },
  );
  t.after(async () => {
    await clientB.dispose();
  });

  let recoveryFromPresence = null;
  clientB.subscribe({
    onPresence: (peers) => {
      if (peers.length === 0 && !recoveryFromPresence) {
        recoveryFromPresence = clientB.connect(new Uint8Array([1, 2]));
      }
    },
  });

  await clientB.connect(new Uint8Array([1]));
  assert.equal(clientB.activePeers.length, 1);

  // Oversize localStateVector so reconnect CLIENT_HELLO throws RswsProtocolError(FRAME_TOO_LARGE).
  clientB.updateLocalStateVector(new Uint8Array(200));
  const firstWsB = socketsB[0];
  firstWsB.readyState = 3;
  firstWsB.onclose?.({ code: 1006, reason: 'Drop to trigger reconnect', wasClean: false });

  await waitUntil(() => recoveryFromPresence !== null);
  assert.notEqual(
    clientB.state,
    'error',
    'sendClientHello RswsProtocolError must not overwrite re-entrant connect() state back to error',
  );
  await recoveryFromPresence;
  assert.equal(clientB.state, 'connected');

  // Part C: sendClientHello() throws RswsProtocolError on initial connect(), and onError synchronously recovers via connect().
  const clientC = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787',
      roomId: 'n2-r2-hello-err',
      displayName: 'C',
      reconnect: { enabled: false },
    },
    { webSocketFactory: wsFactoryB, maxFrameBytes: 128 },
  );
  t.after(async () => {
    await clientC.dispose();
  });

  let recoveryFromError = null;
  clientC.subscribe({
    onError: (err) => {
      if (err.code === 'FRAME_TOO_LARGE' && !recoveryFromError) {
        recoveryFromError = clientC.connect(new Uint8Array([1]));
      }
    },
  });

  await assert.rejects(
    () => clientC.connect(new Uint8Array(200)),
    (err) => err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE',
  );
  assert.ok(recoveryFromError, 'onError must have triggered recovery connect()');
  await recoveryFromError;
  assert.equal(clientC.state, 'connected');
});

test('[V2-R2] IndexedDbOpStore closes orphaned IDBDatabase handle when onsuccess fires after onblocked', async (t) => {
  const baseFactory = createMockIndexedDbFactory();
  // Pre-initialize schema (simulating an existing DB held open by another tab that blocks upgrade/open).
  const seedStore = new IndexedDbOpStore({ indexedDB: baseFactory });
  await seedStore.getPendingCount('blocked-room');
  await seedStore.close();

  const openedDbs = [];
  let releaseBlockedRequest = null;
  let openCalls = 0;

  const blockingIdbFactory = {
    open(name, version) {
      openCalls += 1;
      const callIdx = openCalls;
      const underlyingReq = baseFactory.open(name, version);

      // Wrap call #1 so it fires onblocked first, then fires onsuccess later
      // when the blocking connection releases its lock (per W3C IndexedDB spec).
      if (callIdx === 1) {
        const proxyReq = {
          result: undefined,
          error: null,
          onsuccess: null,
          onerror: null,
          onupgradeneeded: null,
          onblocked: null,
        };
        underlyingReq.onsuccess = () => {
          const capturedDb = underlyingReq.result;
          const origClose = capturedDb.close.bind(capturedDb);
          capturedDb.closeCalls = 0;
          capturedDb.close = () => {
            capturedDb.closeCalls += 1;
            origClose();
          };
          openedDbs.push(capturedDb);

          // Step 1: Fire onblocked immediately (request remains pending in browser).
          proxyReq.onblocked?.();

          // Step 2: Allow the test to release the lock later and fire delayed onsuccess.
          releaseBlockedRequest = () => {
            proxyReq.result = capturedDb;
            proxyReq.onsuccess?.();
          };
        };
        return proxyReq;
      }

      // Subsequent open() calls succeed normally and track closeCalls on their db handle.
      const proxyReq = {
        result: undefined,
        error: null,
        onsuccess: null,
        onerror: null,
        onupgradeneeded: null,
        onblocked: null,
      };
      underlyingReq.onupgradeneeded = () => {
        proxyReq.result = underlyingReq.result;
        proxyReq.onupgradeneeded?.();
      };
      underlyingReq.onsuccess = () => {
        const db = underlyingReq.result;
        const origClose = db.close.bind(db);
        db.closeCalls = 0;
        db.close = () => {
          db.closeCalls += 1;
          origClose();
        };
        openedDbs.push(db);
        proxyReq.result = db;
        proxyReq.onsuccess?.();
      };
      underlyingReq.onerror = () => {
        proxyReq.error = underlyingReq.error;
        proxyReq.onerror?.();
      };
      return proxyReq;
    },
  };

  const store = new IndexedDbOpStore({ indexedDB: blockingIdbFactory });
  t.after(async () => {
    await store.close();
  });

  // 1. First open fails via onblocked.
  await assert.rejects(
    () => store.getPendingCount('blocked-room'),
    (err) => err instanceof OfflineStoreError && err.code === 'INDEXEDDB_ERROR' && /blocked/i.test(err.message),
  );
  assert.equal(typeof releaseBlockedRequest, 'function');

  // 2. Second open succeeds while first IDBOpenDBRequest is still pending release.
  await store.appendPendingDelta('blocked-room', new Uint8Array([4, 5, 6]));
  assert.equal(await store.getPendingCount('blocked-room'), 1);
  assert.equal(openedDbs.length, 2);
  const [orphanedDb, activeDb] = openedDbs;
  assert.equal(orphanedDb.closeCalls, 0);
  assert.equal(activeDb.closeCalls, 0);

  // 3. Blocking tab finally releases lock -> first request fires delayed onsuccess!
  //    Store MUST close the orphaned handle immediately without disturbing activeDb.
  releaseBlockedRequest();
  assert.equal(
    orphanedDb.closeCalls,
    1,
    'Orphaned IDBDatabase handle MUST be closed when onsuccess fires after onblocked',
  );
  assert.equal(activeDb.closeCalls, 0, 'Active second IDBDatabase handle must remain open and untouched');
  assert.equal(await store.getPendingCount('blocked-room'), 1);

  // 4. Closing store cleanly closes activeDb.
  await store.close();
  assert.equal(activeDb.closeCalls, 1);
});

test('Regression #30 #16: LanCollabClient immediately rejects connect() on FRAME_TOO_LARGE during handshake without reconnecting', async (t) => {
  const sockets = [];
  const wsFactory = (url) => {
    const ws = {
      url,
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      send() {},
      close() {
        if (this.readyState === 3) return;
        this.readyState = 3;
        this.onclose?.({ code: 1000, reason: '', wasClean: true });
      },
      emitOpen() {
        this.readyState = 1;
        this.onopen?.({ type: 'open' });
      },
      emitMessage(bytes) {
        this.onmessage?.({ data: bytes.slice().buffer });
      },
    };
    sockets.push(ws);
    return ws;
  };
  const errors = [];
  const states = [];
  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:7878/ws',
      roomId: 'room-oversized-welcome',
      displayName: 'Peer',
      auth: { kind: 'pin', token: '123456' },
      reconnect: { enabled: true, initialDelayMs: 10, maxDelayMs: 20, maxAttempts: 5 },
    },
    {
      webSocketFactory: wsFactory,
      maxFrameBytes: 64,
      handshakeTimeoutMs: 5_000,
    },
  );
  t.after(async () => {
    await client.dispose();
  });

  client.subscribe({
    onStateChange: (st) => states.push(st),
    onError: (err) => errors.push(err),
  });

  const connectPromise = client.connect(new Uint8Array(0));
  const ws = sockets[0];
  assert.ok(ws, 'first socket should open');
  ws.emitOpen();

  // Send a valid SERVER_WELCOME frame that is larger than the client's 64-byte maxFrameBytes.
  const bigWelcome = encodeRswsFrame({
    type: RswsFrameType.ServerWelcome,
    assignedPeerId: 1,
    colorSlot: 0,
    missingDelta: new Uint8Array(128).fill(7),
    activePeers: [],
  });
  ws.emitMessage(bigWelcome);

  await assert.rejects(
    () => connectPromise,
    (err) => err instanceof RswsProtocolError && err.code === 'FRAME_TOO_LARGE',
  );
  assert.equal(client.state, 'error');
  assert.equal(sockets.length, 1, 'must NOT open reconnect sockets after non-retryable handshake FRAME_TOO_LARGE');
  assert.ok(errors.some((e) => e.code === RswsErrorCode.FrameTooLarge && e.retryable === false));
  assert.ok(!states.includes('reconnecting'), `unexpected reconnecting state: ${states.join(',')}`);
});

test('Regression #48 #6: non-binary text frame or CLIENT_HELLO before SERVER_WELCOME aborts handshake immediately without reconnect loop', async (t) => {
  const createRawSocketFactory = (sockets) => (url) => {
    const ws = {
      url,
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      send() {},
      close() {
        if (this.readyState === 3) return;
        this.readyState = 3;
        this.onclose?.({ code: 1000, reason: '', wasClean: true });
      },
      emitOpen() {
        this.readyState = 1;
        this.onopen?.({ type: 'open' });
      },
      emitRaw(data) {
        this.onmessage?.({ data });
      },
    };
    sockets.push(ws);
    return ws;
  };

  // Case A: proxy / server sends a non-binary text message before SERVER_WELCOME
  const textSockets = [];
  const textErrors = [];
  const textStates = [];
  const textClient = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:7878/ws',
      roomId: 'room-text-frame',
      displayName: 'Peer',
      auth: { kind: 'pin', token: '123456' },
      reconnect: { enabled: true, initialDelayMs: 10, maxDelayMs: 20, maxAttempts: 3 },
    },
    {
      webSocketFactory: createRawSocketFactory(textSockets),
      handshakeTimeoutMs: 5_000,
    },
  );
  t.after(async () => {
    await textClient.dispose();
  });
  textClient.subscribe({
    onStateChange: (st) => textStates.push(st),
    onError: (err) => textErrors.push(err),
  });

  const t0 = performance.now();
  const textConnect = textClient.connect(new Uint8Array(0));
  textSockets[0].emitOpen();
  textSockets[0].emitRaw('HTTP 403 proxy text error');

  await assert.rejects(() => textConnect, /binary|string/i);
  const textElapsed = performance.now() - t0;
  assert.ok(textElapsed < 1_000, `Expected immediate rejection, took ${textElapsed.toFixed(1)}ms`);
  assert.equal(textClient.state, 'error');
  await waitMs(60);
  assert.equal(textSockets.length, 1, 'Must NOT reconnect after non-binary handshake message');
  assert.equal(textErrors.length, 1);
  assert.equal(textErrors[0].code, RswsErrorCode.MalformedFrame);
  assert.equal(textErrors[0].retryable, false);
  assert.ok(!textStates.includes('reconnecting'));

  // Case B: server echoes CLIENT_HELLO before SERVER_WELCOME
  const helloSockets = [];
  const helloErrors = [];
  const helloStates = [];
  const helloClient = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:7878/ws',
      roomId: 'room-client-hello-echo',
      displayName: 'Peer',
      auth: { kind: 'pin', token: '123456' },
      reconnect: { enabled: true, initialDelayMs: 10, maxDelayMs: 20, maxAttempts: 3 },
    },
    {
      webSocketFactory: createRawSocketFactory(helloSockets),
      handshakeTimeoutMs: 5_000,
    },
  );
  t.after(async () => {
    await helloClient.dispose();
  });
  helloClient.subscribe({
    onStateChange: (st) => helloStates.push(st),
    onError: (err) => helloErrors.push(err),
  });

  const helloConnect = helloClient.connect(new Uint8Array(0));
  helloSockets[0].emitOpen();
  const bogusHello = encodeRswsFrame({
    type: RswsFrameType.ClientHello,
    protocolVersion: RSWS_PROTOCOL_VERSION,
    roomId: 'room-client-hello-echo',
    authTokenOrPin: '',
    stateVector: new Uint8Array(0),
    displayName: 'Rogue',
  });
  helloSockets[0].emitRaw(bogusHello.slice().buffer);

  await assert.rejects(
    () => helloConnect,
    (err) => err instanceof RswsProtocolError && /CLIENT_HELLO/.test(err.message),
  );
  assert.equal(helloClient.state, 'error');
  await waitMs(60);
  assert.equal(helloSockets.length, 1, 'Must NOT reconnect after unexpected CLIENT_HELLO before SERVER_WELCOME');
  assert.equal(helloErrors.length, 1);
  assert.equal(helloErrors[0].code, RswsErrorCode.MalformedFrame);
  assert.equal(helloErrors[0].retryable, false);
  assert.ok(!helloStates.includes('reconnecting'));
});

test('Bug 3: RswsErrorCode.SaveFailed (4001) surfaces non-retryable room error without disconnecting', async (t) => {
  assert.equal(RswsErrorCode.SaveFailed, 4001);
  assert.equal(isRetryableRswsErrorCode(RswsErrorCode.SaveFailed), false);

  const wire = encodeRswsFrame({
    type: RswsFrameType.ErrorFrame,
    errorCode: RswsErrorCode.SaveFailed,
    reason: 'Failed to save workbook .xlsx for room "budget": disk full',
  });
  const decoded = decodeRswsFrame(wire);
  assert.equal(decoded.type, RswsFrameType.ErrorFrame);
  assert.equal(decoded.errorCode, RswsErrorCode.SaveFailed);

  const sockets = [];
  const client = new LanCollabClient(
    {
      endpointUrl: 'ws://127.0.0.1:8787/ws/budget',
      roomId: 'budget',
      displayName: 'Analyst',
      reconnect: { enabled: false },
    },
    {
      webSocketFactory: (url) => {
        const sock = {
          url,
          readyState: 0,
          binaryType: 'arraybuffer',
          onopen: null,
          onmessage: null,
          onerror: null,
          onclose: null,
          sent: [],
          send(data) {
            this.sent.push(data);
          },
          close() {
            this.readyState = 3;
            this.onclose?.({ code: 1000, reason: '', wasClean: true });
          },
        };
        sockets.push(sock);
        return sock;
      },
    },
  );
  t.after(async () => {
    await client.dispose();
  });

  const errors = [];
  client.subscribe({
    onError: (err) => errors.push(err),
  });

  const connectPromise = client.connect(new Uint8Array(0));
  const sock = sockets[0];
  sock.readyState = 1;
  sock.onopen?.({ type: 'open' });
  sock.onmessage?.({
    data: encodeRswsFrame({
      type: RswsFrameType.ServerWelcome,
      assignedPeerId: 7,
      colorSlot: 1,
      missingDelta: new Uint8Array(0),
      activePeers: [],
    }),
  });
  await connectPromise;
  assert.equal(client.state, 'connected');

  const sentBefore = sock.sent.length;
  sock.onmessage?.({ data: wire });
  await waitMs(30);

  assert.equal(client.state, 'connected', 'SaveFailed must keep the room session connected');
  assert.equal(sock.sent.length, sentBefore, 'SaveFailed must not trigger spurious OP_DELTA resend');
  assert.equal(errors.length, 1);
  assert.equal(errors[0].code, RswsErrorCode.SaveFailed);
  assert.equal(errors[0].retryable, false);
  assert.match(errors[0].message, /disk full/);
});

test('L2-8: non-retryable rejected OP_DELTA is evicted from OfflineOpStore and same-tick ERROR_FRAME + Close(1009) reconnects cleanly', async (t) => {
  // 1. FORBIDDEN_WRITE evicts the rejected delta so pendingCount drops to 0 and reconnect does NOT replay it.
  {
    const broker = new MockLanBroker({ expectedAuth: 'Bearer ro-token' });
    broker.forbidWrites = true;
    const store = new MemoryOpStore();
    const client = new LanCollabClient(
      {
        endpointUrl: 'ws://127.0.0.1:8787/ws/ro',
        roomId: 'ro-room',
        displayName: 'Viewer',
        auth: { kind: 'bearer', token: 'ro-token' },
      },
      { store, webSocketFactory: broker.createWebSocketFactory() },
    );
    t.after(async () => {
      await client.dispose();
      await store.close();
    });

    const errors = [];
    client.subscribe({ onError: (e) => errors.push(e) });

    await client.connect(new Uint8Array(0));
    await client.sendDelta(utf8Enc.encode('forbidden-edit'));
    await waitUntil(() => errors.length === 1);
    assert.equal(errors[0].code, RswsErrorCode.ForbiddenWrite);
    assert.equal(
      await client.getPendingDeltaCount(),
      0,
      'FORBIDDEN_WRITE must evict the rejected delta from OfflineOpStore',
    );

    // Disconnect and reconnect -> forbidden delta must NOT be replayed.
    await client.disconnect();
    await client.connect(new Uint8Array(0));
    await waitMs(40);
    assert.equal(errors.length, 1, 'Reconnect must NOT replay evicted FORBIDDEN_WRITE delta');
    assert.equal(await client.getPendingDeltaCount(), 0);

    // Subsequent allowed write works cleanly.
    broker.forbidWrites = false;
    await client.sendDelta(utf8Enc.encode('allowed-edit'));
    await waitUntil(async () => (await client.getPendingDeltaCount()) === 0);
    assert.equal(errors.length, 1);
  }

  // Helper for 2a (2-packet 15ms gap) & 2b (same-tick coalesced) FRAME_TOO_LARGE + Close(1009) tests.
  const runOversizedDeltaScenario = async (sameTick) => {
    const SERVER_MAX_FRAME_BYTES = 64;
    const sockets = [];
    let welcomes = 0;
    let oversizedRejections = 0;
    const acceptedPayloads = [];

    const wsFactory = (url) => {
      const ws = {
        url,
        readyState: 0,
        binaryType: 'arraybuffer',
        onopen: null,
        onmessage: null,
        onerror: null,
        onclose: null,
        closed: false,
        send(data) {
          if (this.closed) return;
          const raw = data instanceof Uint8Array ? data : new Uint8Array(data);
          if (raw.byteLength > SERVER_MAX_FRAME_BYTES) {
            oversizedRejections += 1;
            const errBytes = encodeRswsFrame({
              type: RswsFrameType.ErrorFrame,
              errorCode: RswsErrorCode.FrameTooLarge,
              reason: `Frame ${raw.byteLength} B exceeds server limit ${SERVER_MAX_FRAME_BYTES} B`,
            });
            const closeNow = () => {
              if (this.closed) return;
              this.closed = true;
              this.readyState = 3;
              this.onclose?.({ code: 1009, reason: 'Message too big', wasClean: false });
            };
            if (sameTick) {
              // Coalesced same-tick arrival: onmessage queues microtask, onclose fires synchronously before it!
              this.onmessage?.({ data: errBytes.slice().buffer });
              closeNow();
            } else {
              // 2-packet arrival: ERROR_FRAME first, Close(1009) 15ms later.
              this.onmessage?.({ data: errBytes.slice().buffer });
              setTimeout(closeNow, 15);
            }
            return;
          }

          const frame = decodeRswsFrame(raw);
          if (frame.type === RswsFrameType.ClientHello) {
            welcomes += 1;
            const welcomeBytes = encodeRswsFrame({
              type: RswsFrameType.ServerWelcome,
              assignedPeerId: 42,
              colorSlot: 0,
              missingDelta: new Uint8Array(0),
              activePeers: [],
            });
            queueMicrotask(() => {
              if (!this.closed) this.onmessage?.({ data: welcomeBytes.slice().buffer });
            });
          } else if (frame.type === RswsFrameType.OpDelta) {
            acceptedPayloads.push(utf8Dec.decode(frame.delta));
            const ackBytes = encodeRswsFrame({
              type: RswsFrameType.AckCheckpoint,
              stateVector: utf8Enc.encode(`sv-${frame.clientSeq ?? 0}`),
              ackedClientSeq: frame.clientSeq,
            });
            queueMicrotask(() => {
              if (!this.closed) this.onmessage?.({ data: ackBytes.slice().buffer });
            });
          }
        },
        close(code = 1000, reason = '') {
          if (this.closed) return;
          this.closed = true;
          this.readyState = 3;
          this.onclose?.({ code, reason, wasClean: code === 1000 });
        },
      };
      sockets.push(ws);
      queueMicrotask(() => {
        if (!ws.closed) {
          ws.readyState = 1;
          ws.onopen?.({ type: 'open' });
        }
      });
      return ws;
    };

    const store = new MemoryOpStore();
    const client = new LanCollabClient(
      {
        endpointUrl: 'ws://127.0.0.1:8787/ws/big',
        roomId: 'big-room',
        displayName: 'Editor',
        reconnect: { enabled: true, initialDelayMs: 15, maxDelayMs: 30, maxAttempts: 10 },
      },
      { store, webSocketFactory: wsFactory, maxFrameBytes: 4096 },
    );
    t.after(async () => {
      await client.dispose();
      await store.close();
    });

    const errors = [];
    const acks = [];
    client.subscribe({
      onError: (e) => errors.push(e),
      onAck: (a) => acks.push(a),
    });

    await client.connect(new Uint8Array(0));
    // Queue oversized delta (seq 1) and a valid small delta (seq 2) together.
    await store.appendPendingDelta('big-room', new Uint8Array(128).fill(0x41));
    await client.sendDelta(utf8Enc.encode('valid-op-2'));

    await waitUntil(() => acks.length === 1 && client.state === 'connected', 2_000);
    // Let any spurious reconnect-kick loop manifest if broken.
    await waitMs(120);

    assert.equal(client.state, 'connected', `sameTick=${sameTick}: session must reconnect cleanly instead of dying or looping`);
    assert.equal(welcomes, 2, `sameTick=${sameTick}: expected exactly 2 welcomes (initial + 1 reconnect)`);
    assert.equal(oversizedRejections, 1, `sameTick=${sameTick}: oversized delta must NOT loop on reconnect`);
    assert.equal(await client.getPendingDeltaCount(), 0, `sameTick=${sameTick}: pending queue must drain cleanly`);
    assert.deepEqual(acceptedPayloads, ['valid-op-2'], `sameTick=${sameTick}: valid delta must NOT be lost`);
    assert.equal(
      errors.filter((e) => e.code === RswsErrorCode.FrameTooLarge).length,
      1,
      `sameTick=${sameTick}: must surface FrameTooLarge exactly once`,
    );
  };

  // 2a. 2-packet arrival (15ms gap)
  await runOversizedDeltaScenario(false);
  // 2b. Coalesced same-tick arrival (ws.onclose runs synchronously before incomingChain microtask)
  await runOversizedDeltaScenario(true);

  // 2c. Same-tick ACK(1) + ERROR_FRAME(1003) + Close(1009): only seq=2 evicted, seq=1 acked, seq=3 delivered after reconnect!
  {
    const sockets = [];
    const accepted = [];
    const wsFactory = (url) => {
      let handledBatch = false;
      const ws = {
        url,
        readyState: 0,
        binaryType: 'arraybuffer',
        onopen: null,
        onmessage: null,
        onerror: null,
        onclose: null,
        closed: false,
        pendingOps: [],
        send(data) {
          if (this.closed) return;
          const frame = decodeRswsFrame(data instanceof Uint8Array ? data : new Uint8Array(data));
          if (frame.type === RswsFrameType.ClientHello) {
            queueMicrotask(() => {
              if (!this.closed) {
                this.onmessage?.({
                  data: encodeRswsFrame({
                    type: RswsFrameType.ServerWelcome,
                    assignedPeerId: 9,
                    colorSlot: 2,
                    missingDelta: new Uint8Array(0),
                    activePeers: [],
                  }).slice().buffer,
                });
              }
            });
          } else if (frame.type === RswsFrameType.OpDelta) {
            if (sockets.length === 1) {
              this.pendingOps.push(frame);
              if (!handledBatch && this.pendingOps.length === 3) {
                handledBatch = true;
                // Same-tick: ACK(seq=1), then ERROR_FRAME(1003) for seq=2, then Close(1009) before seq=3 is processed.
                accepted.push(utf8Dec.decode(this.pendingOps[0].delta));
                this.onmessage?.({
                  data: encodeRswsFrame({
                    type: RswsFrameType.AckCheckpoint,
                    stateVector: utf8Enc.encode('sv-1'),
                    ackedClientSeq: this.pendingOps[0].clientSeq,
                  }).slice().buffer,
                });
                this.onmessage?.({
                  data: encodeRswsFrame({
                    type: RswsFrameType.ErrorFrame,
                    errorCode: RswsErrorCode.FrameTooLarge,
                    reason: 'op2 too large',
                  }).slice().buffer,
                });
                this.closed = true;
                this.readyState = 3;
                this.onclose?.({ code: 1009, reason: 'Message too big', wasClean: false });
              }
            } else {
              accepted.push(utf8Dec.decode(frame.delta));
              queueMicrotask(() => {
                if (!this.closed) {
                  this.onmessage?.({
                    data: encodeRswsFrame({
                      type: RswsFrameType.AckCheckpoint,
                      stateVector: utf8Enc.encode(`sv-${frame.clientSeq}`),
                      ackedClientSeq: frame.clientSeq,
                    }).slice().buffer,
                  });
                }
              });
            }
          }
        },
        close() {
          if (this.closed) return;
          this.closed = true;
          this.readyState = 3;
        },
      };
      sockets.push(ws);
      queueMicrotask(() => {
        if (!ws.closed) {
          ws.readyState = 1;
          ws.onopen?.({ type: 'open' });
        }
      });
      return ws;
    };

    const store = new MemoryOpStore();
    const client = new LanCollabClient(
      {
        endpointUrl: 'ws://127.0.0.1:8787/ws/batch',
        roomId: 'batch-room',
        displayName: 'Batcher',
        reconnect: { enabled: true, initialDelayMs: 15, maxDelayMs: 30, maxAttempts: 5 },
      },
      { store, webSocketFactory: wsFactory },
    );
    t.after(async () => {
      await client.dispose();
      await store.close();
    });

    await client.connect(new Uint8Array(0));
    await store.appendPendingDelta('batch-room', utf8Enc.encode('op1-ok'));
    await store.appendPendingDelta('batch-room', utf8Enc.encode('op2-oversized'));
    await client.sendDelta(utf8Enc.encode('op3-ok'));

    await waitUntil(async () => (await client.getPendingDeltaCount()) === 0 && accepted.length === 2, 2_000);
    assert.deepEqual(accepted, ['op1-ok', 'op3-ok']);
    assert.equal(client.state, 'connected');
  }

  // 2d. RATE_LIMITED (retryable, keeps op1) interleaved with MALFORMED_FRAME (non-retryable, evicts ONLY op2).
  {
    const sockets = [];
    const wsFactory = (url) => {
      const ws = {
        url,
        readyState: 0,
        binaryType: 'arraybuffer',
        onopen: null,
        onmessage: null,
        onerror: null,
        onclose: null,
        sent: [],
        send(data) {
          this.sent.push(decodeRswsFrame(data instanceof Uint8Array ? data : new Uint8Array(data)));
        },
        close() {
          this.readyState = 3;
        },
        deliver(frame) {
          this.onmessage?.({ data: encodeRswsFrame(frame).slice().buffer });
        },
      };
      sockets.push(ws);
      queueMicrotask(() => {
        ws.readyState = 1;
        ws.onopen?.({ type: 'open' });
        ws.deliver({
          type: RswsFrameType.ServerWelcome,
          assignedPeerId: 12,
          colorSlot: 3,
          missingDelta: new Uint8Array(0),
          activePeers: [],
        });
      });
      return ws;
    };

    const store = new MemoryOpStore();
    const client = new LanCollabClient(
      { endpointUrl: 'ws://127.0.0.1:8787/ws/mix', roomId: 'mix-room', displayName: 'Mix' },
      { store, webSocketFactory: wsFactory },
    );
    t.after(async () => {
      await client.dispose();
      await store.close();
    });

    const errors = [];
    client.subscribe({ onError: (e) => errors.push(e) });

    await client.connect(new Uint8Array(0));
    await client.sendDelta(utf8Enc.encode('op1-rate-limited'));
    await client.sendDelta(utf8Enc.encode('op2-malformed'));

    const ws = sockets[0];
    ws.deliver({
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.RateLimited,
      reason: 'Slow down',
    });
    ws.deliver({
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.MalformedFrame,
      reason: 'Invalid RSOP op',
    });

    await waitUntil(() => errors.length === 2);
    const remaining = await store.listPendingDeltas('mix-room');
    assert.equal(remaining.length, 1, 'op1 must stay for retry while malformed op2 is evicted');
    assert.equal(utf8Dec.decode(remaining[0].delta), 'op1-rate-limited');
    assert.equal(client.state, 'connected');
  }
});

test('protocol version mismatch reports structured upgradeTarget for outdated client and outdated server', async (t) => {
  assert.equal(RSWS_PROTOCOL_VERSION, 2);

  for (const scenario of [
    {
      name: 'outdated server v1 rejects v2 client',
      serverReason: 'Unsupported RSWS protocol version 2; expected 1.',
      expectedTarget: 'server',
      expectedClientVer: 2,
      expectedServerVer: 1,
    },
    {
      name: 'newer server v3 rejects v2 client',
      serverReason: 'Unsupported RSWS protocol version 2; expected 3 (client update required).',
      expectedTarget: 'client',
      expectedClientVer: 2,
      expectedServerVer: 3,
    },
  ]) {
    const store = new MemoryOpStore();
    const wsFactory = () => {
      const ws = {
        readyState: 0,
        binaryType: 'arraybuffer',
        onopen: null,
        onmessage: null,
        onerror: null,
        onclose: null,
        send(raw) {
          const decoded = decodeRswsFrame(raw);
          assert.equal(decoded.type, RswsFrameType.ClientHello);
          assert.equal(decoded.protocolVersion, RSWS_PROTOCOL_VERSION);
          queueMicrotask(() => {
            const errBytes = encodeRswsFrame({
              type: RswsFrameType.ErrorFrame,
              errorCode: RswsErrorCode.InvalidProtocol,
              reason: scenario.serverReason,
            });
            ws.onmessage?.({ data: errBytes });
          });
        },
        close() {
          ws.readyState = 3;
        },
      };
      queueMicrotask(() => {
        ws.readyState = 1;
        ws.onopen?.({ type: 'open' });
      });
      return ws;
    };

    const client = new LanCollabClient(
      { endpointUrl: 'ws://127.0.0.1:8787/ws/ver', roomId: 'ver-room', displayName: 'Ver' },
      { store, webSocketFactory: wsFactory },
    );
    t.after(async () => {
      await client.dispose();
      await store.close();
    });

    const errors = [];
    client.subscribe({ onError: (e) => errors.push(e) });

    let caught = null;
    try {
      await client.connect(new Uint8Array(0));
    } catch (err) {
      caught = err;
    }

    assert.ok(caught, `${scenario.name}: connect must reject`);
    assert.equal(caught.code, RswsErrorCode.InvalidProtocol);
    assert.equal(caught.upgradeTarget, scenario.expectedTarget);
    assert.equal(caught.clientProtocolVersion, scenario.expectedClientVer);
    assert.equal(caught.serverProtocolVersion, scenario.expectedServerVer);

    assert.equal(errors.length, 1);
    assert.equal(errors[0].code, RswsErrorCode.InvalidProtocol);
    assert.equal(errors[0].upgradeTarget, scenario.expectedTarget);
    assert.equal(errors[0].clientProtocolVersion, scenario.expectedClientVer);
    assert.equal(errors[0].serverProtocolVersion, scenario.expectedServerVer);
    assert.equal(client.state, 'error');
  }
});

test('rejected deltas are quarantined (not deleted) for ForbiddenWrite, FrameTooLarge, and MalformedFrame with exact seq matching', async (t) => {
  // 1. Round-trip optional rejectedClientSeq on ERROR_FRAME while keeping base ERROR_FRAME unchanged.
  const withSeq = encodeRswsFrame({
    type: RswsFrameType.ErrorFrame,
    errorCode: RswsErrorCode.MalformedFrame,
    reason: 'Bad op',
    rejectedClientSeq: 42,
  });
  const decodedWithSeq = decodeRswsFrame(withSeq);
  assert.equal(decodedWithSeq.type, RswsFrameType.ErrorFrame);
  assert.equal(decodedWithSeq.rejectedClientSeq, 42);

  // 2. Test quarantine across BOTH MemoryOpStore and IndexedDbOpStore for all 3 non-retryable rejection codes.
  for (const [storeLabel, store] of [
    ['MemoryOpStore', new MemoryOpStore()],
    ['IndexedDbOpStore', new IndexedDbOpStore({ indexedDB: createMockIndexedDbFactory() })],
  ]) {
    const sockets = [];
    const receivedFrames = [];
    const wsFactory = () => {
      const ws = {
        readyState: 0,
        binaryType: 'arraybuffer',
        onopen: null,
        onmessage: null,
        onerror: null,
        onclose: null,
        send(raw) {
          const decoded = decodeRswsFrame(raw);
          receivedFrames.push(decoded);
          if (decoded.type === RswsFrameType.ClientHello) {
            queueMicrotask(() => {
              ws.onmessage?.({
                data: encodeRswsFrame({
                  type: RswsFrameType.ServerWelcome,
                  assignedPeerId: 7,
                  colorSlot: 1,
                  missingDelta: new Uint8Array(0),
                  activePeers: [],
                }),
              });
            });
          }
        },
        close() {
          ws.readyState = 3;
        },
        deliver(frame) {
          ws.onmessage?.({ data: encodeRswsFrame(frame) });
        },
      };
      sockets.push(ws);
      queueMicrotask(() => {
        ws.readyState = 1;
        ws.onopen?.({ type: 'open' });
      });
      return ws;
    };

    const client = new LanCollabClient(
      { endpointUrl: 'ws://127.0.0.1:8787/ws/q', roomId: 'q-room', displayName: 'Quarantine' },
      { store, webSocketFactory: wsFactory },
    );
    t.after(async () => {
      await client.dispose();
      await store.close();
    });

    const errors = [];
    client.subscribe({ onError: (e) => errors.push(e) });
    await client.connect(new Uint8Array(0));
    const ws = sockets[0];

    // Send 3 ops concurrently: op1 (valid), op2 (malformed), op3 (valid)
    await client.sendDelta(utf8Enc.encode('op1-valid'));
    await client.sendDelta(utf8Enc.encode('op2-malformed'));
    await client.sendDelta(utf8Enc.encode('op3-valid'));

    const sentOpSeqs = receivedFrames
      .filter((f) => f.type === RswsFrameType.OpDelta)
      .map((f) => f.clientSeq);
    assert.deepEqual(sentOpSeqs, [1, 2, 3]);

    // Server rejects seq=2 out-of-order BEFORE ACKing seq=1 and seq=3!
    // Must quarantine ONLY seq=2 (NOT blind shift seq=1!).
    ws.deliver({
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.MalformedFrame,
      reason: 'Op 2 malformed',
      rejectedClientSeq: 2,
    });
    await waitUntil(() => errors.length === 1);
    assert.equal(errors[0].code, RswsErrorCode.MalformedFrame);
    assert.equal(errors[0].rejectedSeq, 2);
    assert.equal(errors[0].rejectedCount, 1);
    assert.equal(errors[0].localChangeUnsynced, true);

    // Server ACKs seq=1 and seq=3 -> pending drops to 0, quarantined holds EXACTLY op2!
    ws.deliver({
      type: RswsFrameType.AckCheckpoint,
      stateVector: new Uint8Array([1]),
      ackedClientSeq: 1,
    });
    ws.deliver({
      type: RswsFrameType.AckCheckpoint,
      stateVector: new Uint8Array([1, 3]),
      ackedClientSeq: 3,
    });
    await waitUntil(async () => (await client.getPendingDeltaCount()) === 0);

    // Reject seq=4 with ForbiddenWrite and seq=5 with FrameTooLarge
    await client.sendDelta(utf8Enc.encode('op4-forbidden'));
    ws.deliver({
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.ForbiddenWrite,
      reason: 'Read only',
      rejectedClientSeq: 4,
    });
    await waitUntil(() => errors.length === 2);

    await client.sendDelta(utf8Enc.encode('op5-oversized'));
    ws.deliver({
      type: RswsFrameType.ErrorFrame,
      errorCode: RswsErrorCode.FrameTooLarge,
      reason: 'Exceeds 16 MiB',
      rejectedClientSeq: 5,
    });
    await waitUntil(() => errors.length === 3);

    // Subsequent valid edit still flows cleanly
    await client.sendDelta(utf8Enc.encode('op6-after-reject'));
    ws.deliver({
      type: RswsFrameType.AckCheckpoint,
      stateVector: new Uint8Array([1, 3, 6]),
      ackedClientSeq: 6,
    });
    await waitUntil(async () => (await client.getPendingDeltaCount()) === 0);

    // Verify all 3 rejected deltas are preserved intact in quarantined store (0 bytes lost)
    assert.equal(await client.getRejectedCount(), 3, `${storeLabel}: all 3 rejected ops must be preserved`);
    const rejected = await client.listRejectedDeltas();
    assert.deepEqual(
      rejected.map((r) => ({
        seq: r.seq,
        text: utf8Dec.decode(r.delta),
        code: r.errorCode,
      })),
      [
        { seq: 2, text: 'op2-malformed', code: RswsErrorCode.MalformedFrame },
        { seq: 4, text: 'op4-forbidden', code: RswsErrorCode.ForbiddenWrite },
        { seq: 5, text: 'op5-oversized', code: RswsErrorCode.FrameTooLarge },
      ],
    );

    // Reconnect does NOT auto-replay quarantined ops
    const beforeReconnectOps = receivedFrames.filter((f) => f.type === RswsFrameType.OpDelta).length;
    await client.disconnect();
    await client.connect(new Uint8Array(0));
    await waitMs(30);
    const afterReconnectOps = receivedFrames.filter((f) => f.type === RswsFrameType.OpDelta).length;
    assert.equal(afterReconnectOps, beforeReconnectOps, `${storeLabel}: quarantined ops must never auto-resend`);

    // Explicit discard works
    const discarded = await client.discardRejectedDeltas([2]);
    assert.equal(discarded, 1);
    assert.equal(await client.getRejectedCount(), 2);
  }
});

test('SERVER_WELCOME round-trips non-UTC roomTimezoneOffsetMinutes and delivers it to onWelcome', async (t) => {
  for (const offset of [420, -300, 330, 840, -720]) {
    const encoded = encodeRswsFrame({
      type: RswsFrameType.ServerWelcome,
      assignedPeerId: 9,
      colorSlot: 2,
      missingDelta: new Uint8Array([1, 2]),
      activePeers: [],
      roomTimezoneOffsetMinutes: offset,
    });
    const decoded = decodeRswsFrame(encoded);
    assert.equal(decoded.type, RswsFrameType.ServerWelcome);
    assert.equal(decoded.roomTimezoneOffsetMinutes, offset);
  }

  // Out-of-range offset must be rejected
  assert.throws(
    () =>
      encodeRswsFrame({
        type: RswsFrameType.ServerWelcome,
        assignedPeerId: 1,
        colorSlot: 0,
        missingDelta: new Uint8Array(0),
        activePeers: [],
        roomTimezoneOffsetMinutes: 900,
      }),
    (err) => err instanceof RswsProtocolError && err.code === 'INVALID_FIELD',
  );

  // LanCollabClient forwards roomTimezoneOffsetMinutes in onWelcome
  const store = new MemoryOpStore();
  const wsFactory = () => {
    const ws = {
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      send(raw) {
        const frame = decodeRswsFrame(raw);
        if (frame.type === RswsFrameType.ClientHello) {
          queueMicrotask(() => {
            ws.onmessage?.({
              data: encodeRswsFrame({
                type: RswsFrameType.ServerWelcome,
                assignedPeerId: 3,
                colorSlot: 1,
                missingDelta: new Uint8Array(0),
                activePeers: [],
                roomTimezoneOffsetMinutes: 420,
              }),
            });
          });
        }
      },
      close() {
        ws.readyState = 3;
      },
    };
    queueMicrotask(() => {
      ws.readyState = 1;
      ws.onopen?.({ type: 'open' });
    });
    return ws;
  };

  const client = new LanCollabClient(
    { endpointUrl: 'ws://127.0.0.1:8787/ws/tz', roomId: 'tz-room', displayName: 'TZ' },
    { store, webSocketFactory: wsFactory },
  );
  t.after(async () => {
    await client.dispose();
    await store.close();
  });

  let welcomeTz = null;
  client.subscribe({
    onWelcome: (info) => {
      welcomeTz = info.roomTimezoneOffsetMinutes;
    },
  });
  await client.connect(new Uint8Array(0));
  assert.equal(welcomeTz, 420);
});


