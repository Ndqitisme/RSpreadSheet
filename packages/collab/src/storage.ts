/**
 * @rspreadsheet/collab — Offline-First Op & Snapshot Storage
 *
 * Provides `OfflineOpStore` with two implementations:
 * - `IndexedDbOpStore`: Persistent storage for browsers & WebView2.
 * - `MemoryOpStore`: In-memory store for tests, headless Node, and fallback
 *   when IndexedDB is unavailable or restricted (e.g. private browsing).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { MAX_RSWS_FRAME_BYTES } from './protocol.js';

export type OfflineStoreErrorCode =
  | 'INVALID_ROOM_ID'
  | 'PAYLOAD_TOO_LARGE'
  | 'STORE_CLOSED'
  | 'INDEXEDDB_UNAVAILABLE'
  | 'INDEXEDDB_ERROR';

export class OfflineStoreError extends Error {
  readonly code: OfflineStoreErrorCode;

  constructor(code: OfflineStoreErrorCode, message: string, cause?: unknown) {
    super(message, cause !== undefined ? { cause } : undefined);
    this.name = 'OfflineStoreError';
    this.code = code;
  }
}

export interface StoredSnapshotRecord {
  readonly roomId: string;
  readonly snapshot: Uint8Array;
  readonly stateVector: Uint8Array;
  readonly updatedAtMs: number;
}

export interface PendingDeltaRecord {
  /** Monotonically increasing sequence ID assigned by the local store. */
  readonly seq: number;
  readonly roomId: string;
  readonly delta: Uint8Array;
  readonly createdAtMs: number;
}

export interface RejectedDeltaRecord {
  /** Original sequence ID assigned when the edit was queued. */
  readonly seq: number;
  readonly roomId: string;
  readonly delta: Uint8Array;
  readonly errorCode: number | string;
  readonly reason: string;
  readonly createdAtMs: number;
  readonly rejectedAtMs: number;
}

export interface OfflineOpStore {
  saveSnapshot(roomId: string, snapshot: Uint8Array, stateVector: Uint8Array): Promise<void>;
  loadSnapshot(roomId: string): Promise<StoredSnapshotRecord | null>;
  appendPendingDelta(roomId: string, delta: Uint8Array): Promise<PendingDeltaRecord>;
  listPendingDeltas(roomId: string): Promise<readonly PendingDeltaRecord[]>;
  ackPendingDeltasUpTo(roomId: string, maxSeqInclusive: number): Promise<number>;
  removePendingDeltas(roomId: string, seqs: readonly number[]): Promise<number>;
  getPendingCount(roomId: string): Promise<number>;
  /** Moves a server-rejected pending delta to quarantine instead of deleting user work. */
  movePendingDeltaToRejected?(
    roomId: string,
    seq: number,
    errorCode: number | string,
    reason: string,
  ): Promise<RejectedDeltaRecord | null>;
  listRejectedDeltas?(roomId: string): Promise<readonly RejectedDeltaRecord[]>;
  getRejectedCount?(roomId: string): Promise<number>;
  discardRejectedDeltas?(roomId: string, seqs?: readonly number[]): Promise<number>;
  requeueRejectedDeltas?(
    roomId: string,
    seqs?: readonly number[],
  ): Promise<readonly PendingDeltaRecord[]>;
  clearRoom(roomId: string): Promise<void>;
  close(): Promise<void>;
}

export interface MemoryOpStoreOptions {
  readonly now?: () => number;
  readonly maxDeltaBytes?: number;
}

/**
 * Pure in-memory `OfflineOpStore` for unit tests, headless Node environments,
 * and fallback when IndexedDB is unavailable or locked down.
 */
export class MemoryOpStore implements OfflineOpStore {
  private readonly now: () => number;
  private readonly maxDeltaBytes: number;
  private readonly snapshots = new Map<string, StoredSnapshotRecord>();
  private readonly pendingByRoom = new Map<string, PendingDeltaRecord[]>();
  private readonly rejectedByRoom = new Map<string, RejectedDeltaRecord[]>();
  private nextSeq = 1;
  private closed = false;

  constructor(options: MemoryOpStoreOptions = {}) {
    this.now = options.now ?? (() => Date.now());
    this.maxDeltaBytes = options.maxDeltaBytes ?? MAX_RSWS_FRAME_BYTES;
  }

  async saveSnapshot(roomId: string, snapshot: Uint8Array, stateVector: Uint8Array): Promise<void> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    assertUint8ArrayBytes(snapshot, 'snapshot');
    assertUint8ArrayBytes(stateVector, 'stateVector');
    const record: StoredSnapshotRecord = {
      roomId: key,
      snapshot: cloneBytes(snapshot),
      stateVector: cloneBytes(stateVector),
      updatedAtMs: this.now(),
    };
    this.snapshots.set(key, record);
  }

  async loadSnapshot(roomId: string): Promise<StoredSnapshotRecord | null> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    const found = this.snapshots.get(key);
    if (!found) {
      return null;
    }
    return {
      roomId: found.roomId,
      snapshot: cloneBytes(found.snapshot),
      stateVector: cloneBytes(found.stateVector),
      updatedAtMs: found.updatedAtMs,
    };
  }

  async appendPendingDelta(roomId: string, delta: Uint8Array): Promise<PendingDeltaRecord> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    assertDeltaWithinLimit(delta, this.maxDeltaBytes);

    const record: PendingDeltaRecord = {
      seq: this.nextSeq,
      roomId: key,
      delta: cloneBytes(delta),
      createdAtMs: this.now(),
    };
    this.nextSeq += 1;

    let list = this.pendingByRoom.get(key);
    if (!list) {
      list = [];
      this.pendingByRoom.set(key, list);
    }
    list.push(record);

    return {
      seq: record.seq,
      roomId: record.roomId,
      delta: cloneBytes(record.delta),
      createdAtMs: record.createdAtMs,
    };
  }

  async listPendingDeltas(roomId: string): Promise<readonly PendingDeltaRecord[]> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    const list = this.pendingByRoom.get(key);
    if (!list || list.length === 0) {
      return [];
    }
    return list.map((rec) => ({
      seq: rec.seq,
      roomId: rec.roomId,
      delta: cloneBytes(rec.delta),
      createdAtMs: rec.createdAtMs,
    }));
  }

  async ackPendingDeltasUpTo(roomId: string, maxSeqInclusive: number): Promise<number> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    if (!Number.isFinite(maxSeqInclusive) || maxSeqInclusive < 1) {
      return 0;
    }
    const list = this.pendingByRoom.get(key);
    if (!list || list.length === 0) {
      return 0;
    }
    const remaining: PendingDeltaRecord[] = [];
    let removed = 0;
    for (const rec of list) {
      if (rec.seq <= maxSeqInclusive) {
        removed += 1;
      } else {
        remaining.push(rec);
      }
    }
    if (remaining.length === 0) {
      this.pendingByRoom.delete(key);
    } else {
      this.pendingByRoom.set(key, remaining);
    }
    return removed;
  }

  async removePendingDeltas(roomId: string, seqs: readonly number[]): Promise<number> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    if (seqs.length === 0) {
      return 0;
    }
    const list = this.pendingByRoom.get(key);
    if (!list || list.length === 0) {
      return 0;
    }
    const toRemove = new Set(seqs);
    const remaining: PendingDeltaRecord[] = [];
    let removed = 0;
    for (const rec of list) {
      if (toRemove.has(rec.seq)) {
        removed += 1;
      } else {
        remaining.push(rec);
      }
    }
    if (remaining.length === 0) {
      this.pendingByRoom.delete(key);
    } else {
      this.pendingByRoom.set(key, remaining);
    }
    return removed;
  }

  async getPendingCount(roomId: string): Promise<number> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    return this.pendingByRoom.get(key)?.length ?? 0;
  }

  async movePendingDeltaToRejected(
    roomId: string,
    seq: number,
    errorCode: number | string,
    reason: string,
  ): Promise<RejectedDeltaRecord | null> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    const list = this.pendingByRoom.get(key);
    if (!list || list.length === 0) {
      return null;
    }
    const idx = list.findIndex((rec) => rec.seq === seq);
    if (idx === -1) {
      return null;
    }
    const [pending] = list.splice(idx, 1);
    if (!pending) {
      return null;
    }
    if (list.length === 0) {
      this.pendingByRoom.delete(key);
    }
    const rejected: RejectedDeltaRecord = {
      seq: pending.seq,
      roomId: key,
      delta: cloneBytes(pending.delta),
      errorCode,
      reason,
      createdAtMs: pending.createdAtMs,
      rejectedAtMs: this.now(),
    };
    let rejectedList = this.rejectedByRoom.get(key);
    if (!rejectedList) {
      rejectedList = [];
      this.rejectedByRoom.set(key, rejectedList);
    }
    rejectedList.push(rejected);
    return { ...rejected, delta: cloneBytes(rejected.delta) };
  }

  async listRejectedDeltas(roomId: string): Promise<readonly RejectedDeltaRecord[]> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    const list = this.rejectedByRoom.get(key);
    if (!list || list.length === 0) {
      return [];
    }
    return list.map((rec) => ({ ...rec, delta: cloneBytes(rec.delta) }));
  }

  async getRejectedCount(roomId: string): Promise<number> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    return this.rejectedByRoom.get(key)?.length ?? 0;
  }

  async discardRejectedDeltas(roomId: string, seqs?: readonly number[]): Promise<number> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    const list = this.rejectedByRoom.get(key);
    if (!list || list.length === 0) {
      return 0;
    }
    if (seqs === undefined) {
      const removed = list.length;
      this.rejectedByRoom.delete(key);
      return removed;
    }
    if (seqs.length === 0) {
      return 0;
    }
    const toRemove = new Set(seqs);
    const remaining: RejectedDeltaRecord[] = [];
    let removed = 0;
    for (const rec of list) {
      if (toRemove.has(rec.seq)) {
        removed += 1;
      } else {
        remaining.push(rec);
      }
    }
    if (remaining.length === 0) {
      this.rejectedByRoom.delete(key);
    } else {
      this.rejectedByRoom.set(key, remaining);
    }
    return removed;
  }

  async requeueRejectedDeltas(
    roomId: string,
    seqs?: readonly number[],
  ): Promise<readonly PendingDeltaRecord[]> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    const list = this.rejectedByRoom.get(key);
    if (!list || list.length === 0) {
      return [];
    }
    const selectedSet = seqs === undefined ? null : new Set(seqs);
    const toRequeue: RejectedDeltaRecord[] = [];
    const remaining: RejectedDeltaRecord[] = [];
    for (const rec of list) {
      if (selectedSet === null || selectedSet.has(rec.seq)) {
        toRequeue.push(rec);
      } else {
        remaining.push(rec);
      }
    }
    if (remaining.length === 0) {
      this.rejectedByRoom.delete(key);
    } else {
      this.rejectedByRoom.set(key, remaining);
    }
    const requeued: PendingDeltaRecord[] = [];
    for (const rec of toRequeue) {
      requeued.push(await this.appendPendingDelta(key, rec.delta));
    }
    return requeued;
  }

  async clearRoom(roomId: string): Promise<void> {
    this.assertOpen();
    const key = normalizeRoomId(roomId);
    this.snapshots.delete(key);
    this.pendingByRoom.delete(key);
    this.rejectedByRoom.delete(key);
  }

  async close(): Promise<void> {
    this.closed = true;
  }

  private assertOpen(): void {
    if (this.closed) {
      throw new OfflineStoreError('STORE_CLOSED', 'MemoryOpStore has already been closed.');
    }
  }
}

/* ============================================================================
 * IndexedDbOpStore (Browser & WebView2 Persistent Offline Queue)
 * ============================================================================ */

const DEFAULT_IDB_NAME = 'rspreadsheet-collab-v1';
const IDB_SCHEMA_VERSION = 2;
const STORE_SNAPSHOTS = 'snapshots';
const STORE_PENDING_DELTAS = 'pending_deltas';
const STORE_REJECTED_DELTAS = 'rejected_deltas';
const INDEX_BY_ROOM = 'by_room';

interface IdbSnapshotRow {
  readonly roomId: string;
  readonly snapshot: Uint8Array;
  readonly stateVector: Uint8Array;
  readonly updatedAtMs: number;
}

interface IdbPendingDeltaRow {
  readonly seq?: number;
  readonly roomId: string;
  readonly delta: Uint8Array;
  readonly createdAtMs: number;
}

interface IdbRejectedDeltaRow {
  readonly seq: number;
  readonly roomId: string;
  readonly delta: Uint8Array;
  readonly errorCode: number | string;
  readonly reason: string;
  readonly createdAtMs: number;
  readonly rejectedAtMs: number;
}

export interface IndexedDbOpStoreOptions {
  readonly dbName?: string;
  readonly indexedDB?: IDBFactory;
  readonly now?: () => number;
  readonly maxDeltaBytes?: number;
}

/**
 * Persistent IndexedDB implementation of `OfflineOpStore` for browsers and
 * WebView2 desktop shells. Stores room snapshots and unacknowledged CRDT delta
 * queues across page reloads and offline sessions.
 */
export class IndexedDbOpStore implements OfflineOpStore {
  private readonly dbName: string;
  private readonly idbFactory: IDBFactory | undefined;
  private readonly now: () => number;
  private readonly maxDeltaBytes: number;
  private dbPromise: Promise<IDBDatabase> | null = null;
  private closed = false;

  constructor(options: IndexedDbOpStoreOptions = {}) {
    this.dbName = options.dbName?.trim() || DEFAULT_IDB_NAME;
    this.idbFactory = options.indexedDB ?? getGlobalIndexedDb();
    this.now = options.now ?? (() => Date.now());
    this.maxDeltaBytes = options.maxDeltaBytes ?? MAX_RSWS_FRAME_BYTES;
  }

  async saveSnapshot(roomId: string, snapshot: Uint8Array, stateVector: Uint8Array): Promise<void> {
    const key = normalizeRoomId(roomId);
    assertUint8ArrayBytes(snapshot, 'snapshot');
    assertUint8ArrayBytes(stateVector, 'stateVector');
    const db = await this.openDb();
    const row: IdbSnapshotRow = {
      roomId: key,
      snapshot: cloneBytes(snapshot),
      stateVector: cloneBytes(stateVector),
      updatedAtMs: this.now(),
    };

    await runTransaction(db, [STORE_SNAPSHOTS], 'readwrite', (tx) => {
      tx.objectStore(STORE_SNAPSHOTS).put(row);
    });
  }

  async loadSnapshot(roomId: string): Promise<StoredSnapshotRecord | null> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();

    return runTransaction(db, [STORE_SNAPSHOTS], 'readonly', (tx) => {
      const req = tx.objectStore(STORE_SNAPSHOTS).get(key);
      return wrapRequest<IdbSnapshotRow | undefined>(req).then((row) => {
        if (!row) {
          return null;
        }
        return {
          roomId: row.roomId,
          snapshot: toClonedUint8Array(row.snapshot),
          stateVector: toClonedUint8Array(row.stateVector),
          updatedAtMs: row.updatedAtMs,
        };
      });
    });
  }

  async appendPendingDelta(roomId: string, delta: Uint8Array): Promise<PendingDeltaRecord> {
    const key = normalizeRoomId(roomId);
    assertDeltaWithinLimit(delta, this.maxDeltaBytes);

    const db = await this.openDb();
    const clonedDelta = cloneBytes(delta);
    const createdAtMs = this.now();
    const row: IdbPendingDeltaRow = {
      roomId: key,
      delta: clonedDelta,
      createdAtMs,
    };

    const seq = await runTransaction(db, [STORE_PENDING_DELTAS], 'readwrite', (tx) => {
      const req = tx.objectStore(STORE_PENDING_DELTAS).add(row);
      return wrapRequest<IDBValidKey>(req).then((assignedKey) => Number(assignedKey));
    });

    return {
      seq,
      roomId: key,
      delta: cloneBytes(clonedDelta),
      createdAtMs,
    };
  }

  async listPendingDeltas(roomId: string): Promise<readonly PendingDeltaRecord[]> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();

    return runTransaction(db, [STORE_PENDING_DELTAS], 'readonly', (tx) => {
      const index = tx.objectStore(STORE_PENDING_DELTAS).index(INDEX_BY_ROOM);
      const req = index.getAll(key);
      return wrapRequest<IdbPendingDeltaRow[]>(req).then((rows) => {
        const mapped = rows.map((row) => ({
          seq: Number(row.seq),
          roomId: row.roomId,
          delta: toClonedUint8Array(row.delta),
          createdAtMs: row.createdAtMs,
        }));
        mapped.sort((a, b) => a.seq - b.seq);
        return mapped;
      });
    });
  }

  async ackPendingDeltasUpTo(roomId: string, maxSeqInclusive: number): Promise<number> {
    const key = normalizeRoomId(roomId);
    if (!Number.isFinite(maxSeqInclusive) || maxSeqInclusive < 1) {
      return 0;
    }
    const db = await this.openDb();

    return runTransaction(db, [STORE_PENDING_DELTAS], 'readwrite', (tx) => {
      const store = tx.objectStore(STORE_PENDING_DELTAS);
      const index = store.index(INDEX_BY_ROOM);
      const req = index.getAllKeys(key);
      return new Promise<number>((resolve, reject) => {
        req.onsuccess = () => {
          let removed = 0;
          try {
            for (const k of req.result) {
              const seq = Number(k);
              if (seq <= maxSeqInclusive) {
                store.delete(k);
                removed += 1;
              }
            }
            resolve(removed);
          } catch (err) {
            reject(err);
          }
        };
        req.onerror = () =>
          reject(
            new OfflineStoreError(
              'INDEXEDDB_ERROR',
              req.error?.message ?? 'IndexedDB getAllKeys failed.',
              req.error,
            ),
          );
      });
    });
  }

  async removePendingDeltas(roomId: string, seqs: readonly number[]): Promise<number> {
    const key = normalizeRoomId(roomId);
    if (seqs.length === 0) {
      return 0;
    }
    const toRemove = new Set(seqs);
    const db = await this.openDb();

    return runTransaction(db, [STORE_PENDING_DELTAS], 'readwrite', (tx) => {
      const store = tx.objectStore(STORE_PENDING_DELTAS);
      const index = store.index(INDEX_BY_ROOM);
      const req = index.getAllKeys(key);
      return new Promise<number>((resolve, reject) => {
        req.onsuccess = () => {
          let removed = 0;
          try {
            for (const k of req.result) {
              const seq = Number(k);
              if (toRemove.has(seq)) {
                store.delete(k);
                removed += 1;
              }
            }
            resolve(removed);
          } catch (err) {
            reject(err);
          }
        };
        req.onerror = () =>
          reject(
            new OfflineStoreError(
              'INDEXEDDB_ERROR',
              req.error?.message ?? 'IndexedDB getAllKeys failed.',
              req.error,
            ),
          );
      });
    });
  }

  async getPendingCount(roomId: string): Promise<number> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();

    return runTransaction(db, [STORE_PENDING_DELTAS], 'readonly', (tx) => {
      const index = tx.objectStore(STORE_PENDING_DELTAS).index(INDEX_BY_ROOM);
      const req = index.count(key);
      return wrapRequest<number>(req);
    });
  }

  async movePendingDeltaToRejected(
    roomId: string,
    seq: number,
    errorCode: number | string,
    reason: string,
  ): Promise<RejectedDeltaRecord | null> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();
    const rejectedAtMs = this.now();

    return runTransaction(
      db,
      [STORE_PENDING_DELTAS, STORE_REJECTED_DELTAS],
      'readwrite',
      (tx) => {
        const pendingStore = tx.objectStore(STORE_PENDING_DELTAS);
        const rejectedStore = tx.objectStore(STORE_REJECTED_DELTAS);
        const getReq = pendingStore.get(seq);
        return new Promise<RejectedDeltaRecord | null>((resolve, reject) => {
          getReq.onsuccess = () => {
            try {
              const row = getReq.result as IdbPendingDeltaRow | undefined;
              if (!row || row.roomId !== key) {
                resolve(null);
                return;
              }
              const deltaBytes = toClonedUint8Array(row.delta);
              const rejectedRow: IdbRejectedDeltaRow = {
                seq,
                roomId: key,
                delta: deltaBytes,
                errorCode,
                reason,
                createdAtMs: row.createdAtMs,
                rejectedAtMs,
              };
              // Issue put/delete synchronously inside onsuccess so IndexedDB never auto-commits early.
              rejectedStore.put(rejectedRow);
              pendingStore.delete(seq);
              resolve({
                seq,
                roomId: key,
                delta: cloneBytes(deltaBytes),
                errorCode,
                reason,
                createdAtMs: row.createdAtMs,
                rejectedAtMs,
              });
            } catch (err) {
              reject(err);
            }
          };
          getReq.onerror = () =>
            reject(
              new OfflineStoreError(
                'INDEXEDDB_ERROR',
                getReq.error?.message ?? 'IndexedDB get failed.',
                getReq.error,
              ),
            );
        });
      },
    );
  }

  async listRejectedDeltas(roomId: string): Promise<readonly RejectedDeltaRecord[]> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();

    return runTransaction(db, [STORE_REJECTED_DELTAS], 'readonly', (tx) => {
      const index = tx.objectStore(STORE_REJECTED_DELTAS).index(INDEX_BY_ROOM);
      const req = index.getAll(key);
      return wrapRequest<IdbRejectedDeltaRow[]>(req).then((rows) => {
        const mapped = rows.map((row) => ({
          seq: Number(row.seq),
          roomId: row.roomId,
          delta: toClonedUint8Array(row.delta),
          errorCode: row.errorCode,
          reason: row.reason,
          createdAtMs: row.createdAtMs,
          rejectedAtMs: row.rejectedAtMs,
        }));
        mapped.sort((a, b) => a.seq - b.seq);
        return mapped;
      });
    });
  }

  async getRejectedCount(roomId: string): Promise<number> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();

    return runTransaction(db, [STORE_REJECTED_DELTAS], 'readonly', (tx) => {
      const index = tx.objectStore(STORE_REJECTED_DELTAS).index(INDEX_BY_ROOM);
      const req = index.count(key);
      return wrapRequest<number>(req);
    });
  }

  async discardRejectedDeltas(roomId: string, seqs?: readonly number[]): Promise<number> {
    const key = normalizeRoomId(roomId);
    if (seqs !== undefined && seqs.length === 0) {
      return 0;
    }
    const toRemove = seqs === undefined ? null : new Set(seqs);
    const db = await this.openDb();

    return runTransaction(db, [STORE_REJECTED_DELTAS], 'readwrite', (tx) => {
      const store = tx.objectStore(STORE_REJECTED_DELTAS);
      const index = store.index(INDEX_BY_ROOM);
      const req = index.getAllKeys(key);
      return new Promise<number>((resolve, reject) => {
        req.onsuccess = () => {
          let removed = 0;
          try {
            for (const k of req.result) {
              const seq = Number(k);
              if (toRemove === null || toRemove.has(seq)) {
                store.delete(k);
                removed += 1;
              }
            }
            resolve(removed);
          } catch (err) {
            reject(err);
          }
        };
        req.onerror = () =>
          reject(
            new OfflineStoreError(
              'INDEXEDDB_ERROR',
              req.error?.message ?? 'IndexedDB getAllKeys failed.',
              req.error,
            ),
          );
      });
    });
  }

  async requeueRejectedDeltas(
    roomId: string,
    seqs?: readonly number[],
  ): Promise<readonly PendingDeltaRecord[]> {
    const key = normalizeRoomId(roomId);
    if (seqs !== undefined && seqs.length === 0) {
      return [];
    }
    const selectedSet = seqs === undefined ? null : new Set(seqs);
    const db = await this.openDb();
    const nowMs = this.now();

    return runTransaction(
      db,
      [STORE_PENDING_DELTAS, STORE_REJECTED_DELTAS],
      'readwrite',
      (tx) => {
        const pendingStore = tx.objectStore(STORE_PENDING_DELTAS);
        const rejectedStore = tx.objectStore(STORE_REJECTED_DELTAS);
        const req = rejectedStore.index(INDEX_BY_ROOM).getAll(key);
        return new Promise<PendingDeltaRecord[]>((resolve, reject) => {
          req.onsuccess = () => {
            try {
              const rows = req.result as IdbRejectedDeltaRow[];
              const chosen = rows
                .filter((r) => selectedSet === null || selectedSet.has(Number(r.seq)))
                .sort((a, b) => Number(a.seq) - Number(b.seq));
              if (chosen.length === 0) {
                resolve([]);
                return;
              }
              const requeued: PendingDeltaRecord[] = new Array(chosen.length);
              let remaining = chosen.length;
              let failed = false;
              for (let i = 0; i < chosen.length; i += 1) {
                const row = chosen[i]!;
                const deltaBytes = toClonedUint8Array(row.delta);
                // Issue all add/delete calls synchronously inside onsuccess while tx is active.
                const addReq = pendingStore.add({
                  roomId: key,
                  delta: deltaBytes,
                  createdAtMs: nowMs,
                });
                rejectedStore.delete(row.seq);
                addReq.onsuccess = () => {
                  if (failed) return;
                  requeued[i] = {
                    seq: Number(addReq.result),
                    roomId: key,
                    delta: cloneBytes(deltaBytes),
                    createdAtMs: nowMs,
                  };
                  remaining -= 1;
                  if (remaining === 0) {
                    resolve(requeued);
                  }
                };
                addReq.onerror = () => {
                  if (failed) return;
                  failed = true;
                  reject(
                    new OfflineStoreError(
                      'INDEXEDDB_ERROR',
                      addReq.error?.message ?? 'IndexedDB add failed.',
                      addReq.error,
                    ),
                  );
                };
              }
            } catch (err) {
              reject(err);
            }
          };
          req.onerror = () =>
            reject(
              new OfflineStoreError(
                'INDEXEDDB_ERROR',
                req.error?.message ?? 'IndexedDB getAll failed.',
                req.error,
              ),
            );
        });
      },
    );
  }

  async clearRoom(roomId: string): Promise<void> {
    const key = normalizeRoomId(roomId);
    const db = await this.openDb();

    await runTransaction(
      db,
      [STORE_SNAPSHOTS, STORE_PENDING_DELTAS, STORE_REJECTED_DELTAS],
      'readwrite',
      (tx) => {
        tx.objectStore(STORE_SNAPSHOTS).delete(key);
        const clearByRoomIndex = (storeName: string) => {
          const store = tx.objectStore(storeName);
          const req = store.index(INDEX_BY_ROOM).getAllKeys(key);
          return new Promise<void>((resolve, reject) => {
            req.onsuccess = () => {
              try {
                for (const k of req.result) {
                  store.delete(k);
                }
                resolve();
              } catch (err) {
                reject(err);
              }
            };
            req.onerror = () =>
              reject(
                new OfflineStoreError(
                  'INDEXEDDB_ERROR',
                  req.error?.message ?? 'IndexedDB getAllKeys failed.',
                  req.error,
                ),
              );
          });
        };
        return Promise.all([
          clearByRoomIndex(STORE_PENDING_DELTAS),
          clearByRoomIndex(STORE_REJECTED_DELTAS),
        ]).then(() => undefined);
      },
    );
  }

  async close(): Promise<void> {
    if (this.closed) {
      return;
    }
    this.closed = true;
    const pending = this.dbPromise;
    this.dbPromise = null;
    if (!pending) {
      return;
    }
    try {
      const db = await pending;
      db.close();
    } catch {
      // Ignore open failures during close.
    }
  }

  private openDb(): Promise<IDBDatabase> {
    if (this.closed) {
      return Promise.reject(
        new OfflineStoreError('STORE_CLOSED', 'IndexedDbOpStore has already been closed.'),
      );
    }
    if (this.dbPromise) {
      return this.dbPromise;
    }
    const factory = this.idbFactory;
    if (!factory || typeof factory.open !== 'function') {
      return Promise.reject(
        new OfflineStoreError(
          'INDEXEDDB_UNAVAILABLE',
          'IndexedDB is not available in this runtime environment.',
        ),
      );
    }

    let failed = false;
    let promise: Promise<IDBDatabase>;
    promise = new Promise<IDBDatabase>((resolve, reject) => {
      const failOpen = (err: OfflineStoreError) => {
        if (failed) {
          return;
        }
        failed = true;
        if (this.dbPromise === promise) {
          this.dbPromise = null;
        }
        reject(err);
      };

      let request: IDBOpenDBRequest;
      try {
        request = factory.open(this.dbName, IDB_SCHEMA_VERSION);
      } catch (err) {
        failOpen(
          new OfflineStoreError(
            'INDEXEDDB_UNAVAILABLE',
            `Failed to open IndexedDB database "${this.dbName}".`,
            err,
          ),
        );
        return;
      }

      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(STORE_SNAPSHOTS)) {
          db.createObjectStore(STORE_SNAPSHOTS, { keyPath: 'roomId' });
        }
        if (!db.objectStoreNames.contains(STORE_PENDING_DELTAS)) {
          const store = db.createObjectStore(STORE_PENDING_DELTAS, {
            keyPath: 'seq',
            autoIncrement: true,
          });
          store.createIndex(INDEX_BY_ROOM, 'roomId', { unique: false });
        }
        if (!db.objectStoreNames.contains(STORE_REJECTED_DELTAS)) {
          const store = db.createObjectStore(STORE_REJECTED_DELTAS, {
            keyPath: 'seq',
          });
          store.createIndex(INDEX_BY_ROOM, 'roomId', { unique: false });
        }
      };

      request.onsuccess = () => {
        const db = request.result;
        if (this.closed || failed) {
          try {
            db.close();
          } catch {
            // Best-effort close on stale/aborted open handle.
          }
          if (!failed) {
            failOpen(new OfflineStoreError('STORE_CLOSED', 'IndexedDbOpStore closed during open.'));
          }
          return;
        }
        db.onversionchange = () => {
          db.close();
          if (this.dbPromise === promise) {
            this.dbPromise = null;
          }
        };
        db.onclose = () => {
          if (this.dbPromise === promise) {
            this.dbPromise = null;
          }
        };
        resolve(db);
      };

      request.onerror = () => {
        failOpen(
          new OfflineStoreError(
            'INDEXEDDB_ERROR',
            `IndexedDB open failed for "${this.dbName}": ${request.error?.message ?? 'unknown error'}.`,
            request.error,
          ),
        );
      };

      request.onblocked = () => {
        failOpen(
          new OfflineStoreError(
            'INDEXEDDB_ERROR',
            `IndexedDB open blocked for "${this.dbName}" by another open connection.`,
          ),
        );
      };
    });

    if (!failed) {
      this.dbPromise = promise;
    }
    return promise;
  }
}

export interface CreateOfflineOpStoreOptions extends IndexedDbOpStoreOptions {
  /** Called if IndexedDB cannot be opened and fallback to `MemoryOpStore` occurs. */
  readonly onFallbackToMemory?: (reason: unknown) => void;
}

/**
 * Probes IndexedDB availability and returns a ready `IndexedDbOpStore`, falling
 * back cleanly to `MemoryOpStore` when IndexedDB is unavailable or locked down.
 */
export async function createOfflineOpStore(
  options: CreateOfflineOpStoreOptions = {},
): Promise<OfflineOpStore> {
  const factory = options.indexedDB ?? getGlobalIndexedDb();
  if (!factory || typeof factory.open !== 'function') {
    options.onFallbackToMemory?.(
      new OfflineStoreError('INDEXEDDB_UNAVAILABLE', 'IndexedDB is not present in globalThis.'),
    );
    return new MemoryOpStore({
      ...(options.now ? { now: options.now } : {}),
      ...(options.maxDeltaBytes !== undefined ? { maxDeltaBytes: options.maxDeltaBytes } : {}),
    });
  }

  const PROBE_ROOM = '__rspreadsheet_idb_probe__';
  const idbStore = new IndexedDbOpStore(options);
  try {
    // Probe readwrite + readonly + delete to catch ReadOnlyError / QuotaExceededError early.
    await idbStore.saveSnapshot(PROBE_ROOM, new Uint8Array([1]), new Uint8Array(0));
    const probeSnap = await idbStore.loadSnapshot(PROBE_ROOM);
    if (!probeSnap || probeSnap.snapshot.byteLength !== 1 || probeSnap.snapshot[0] !== 1) {
      throw new OfflineStoreError(
        'INDEXEDDB_ERROR',
        'IndexedDB read/write probe verification failed.',
      );
    }
    await idbStore.clearRoom(PROBE_ROOM);
    return idbStore;
  } catch (err) {
    await idbStore.close().catch(() => {});
    options.onFallbackToMemory?.(err);
    return new MemoryOpStore({
      ...(options.now ? { now: options.now } : {}),
      ...(options.maxDeltaBytes !== undefined ? { maxDeltaBytes: options.maxDeltaBytes } : {}),
    });
  }
}

/* ============================================================================
 * Internal Helpers
 * ============================================================================ */

function getGlobalIndexedDb(): IDBFactory | undefined {
  const g = globalThis as { indexedDB?: IDBFactory };
  return g.indexedDB;
}

function normalizeRoomId(roomId: string): string {
  if (typeof roomId !== 'string') {
    throw new OfflineStoreError('INVALID_ROOM_ID', 'roomId must be a non-empty string.');
  }
  const trimmed = roomId.trim();
  if (trimmed.length === 0) {
    throw new OfflineStoreError('INVALID_ROOM_ID', 'roomId cannot be empty or whitespace.');
  }
  return trimmed;
}

function assertUint8ArrayBytes(bytes: unknown, fieldName: string): asserts bytes is Uint8Array {
  if (!(bytes instanceof Uint8Array)) {
    throw new TypeError(`${fieldName} must be a Uint8Array.`);
  }
}

function assertDeltaWithinLimit(delta: Uint8Array, maxDeltaBytes: number): void {
  if (!(delta instanceof Uint8Array)) {
    throw new TypeError('delta must be a Uint8Array.');
  }
  if (delta.byteLength > maxDeltaBytes) {
    throw new OfflineStoreError(
      'PAYLOAD_TOO_LARGE',
      `Delta payload of ${delta.byteLength} bytes exceeds limit of ${maxDeltaBytes} bytes; rejected without truncation.`,
    );
  }
}

function cloneBytes(bytes: Uint8Array): Uint8Array {
  return bytes.slice();
}

function toClonedUint8Array(value: unknown): Uint8Array {
  if (value instanceof Uint8Array) {
    return value.slice();
  }
  if (value instanceof ArrayBuffer) {
    return new Uint8Array(value).slice();
  }
  if (ArrayBuffer.isView(value)) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength).slice();
  }
  throw new OfflineStoreError('INDEXEDDB_ERROR', 'Corrupted binary field in IndexedDB record.');
}

function wrapRequest<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () =>
      reject(
        new OfflineStoreError(
          'INDEXEDDB_ERROR',
          request.error?.message ?? 'IndexedDB request failed.',
          request.error,
        ),
      );
  });
}

function runTransaction<T>(
  db: IDBDatabase,
  storeNames: string[],
  mode: IDBTransactionMode,
  executor: (tx: IDBTransaction) => Promise<T> | T,
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    let tx: IDBTransaction;
    try {
      tx = db.transaction(storeNames, mode);
    } catch (err) {
      reject(new OfflineStoreError('INDEXEDDB_ERROR', 'Failed to start IndexedDB transaction.', err));
      return;
    }

    let resultValue!: T;
    let txCompleted = false;
    let executorDone = false;
    let settled = false;

    const tryResolve = () => {
      if (settled || !txCompleted || !executorDone) return;
      settled = true;
      resolve(resultValue);
    };

    const fail = (err: unknown) => {
      if (settled) return;
      settled = true;
      reject(
        err instanceof OfflineStoreError
          ? err
          : new OfflineStoreError(
              'INDEXEDDB_ERROR',
              err instanceof Error ? err.message : String(err),
              err,
            ),
      );
    };

    tx.oncomplete = () => {
      txCompleted = true;
      tryResolve();
    };
    tx.onerror = () => fail(tx.error ?? new Error('IndexedDB transaction failed.'));
    tx.onabort = () => fail(tx.error ?? new Error('IndexedDB transaction aborted.'));

    // Invoke executor synchronously so the first IDBRequest is issued before
    // the event loop can auto-commit the transaction.
    let maybePromise: Promise<T> | T;
    try {
      maybePromise = executor(tx);
    } catch (err) {
      try {
        tx.abort();
      } catch {
        // Transaction may already be finished.
      }
      fail(err);
      return;
    }

    Promise.resolve(maybePromise)
      .then((val) => {
        resultValue = val;
        executorDone = true;
        tryResolve();
      })
      .catch((err) => {
        try {
          tx.abort();
        } catch {
          // Transaction may already be finished.
        }
        fail(err);
      });
  });
}
