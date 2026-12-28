/**
 * @rspreadsheet/react — Internal SSR-Safe Reactive Store & Transparent Backend Observer
 * Licensed under MIT OR Apache-2.0.
 */

import {
  formatCellAddress,
  formatRangeAddress,
  type SelectionRenderState,
  type SheetBackend,
} from '@rspreadsheet/core';
import type {
  CellCoord,
  CellRange,
  SyncAdapterPlugin,
  SyncConnectionState,
  SyncPeerPresence,
} from '@rspreadsheet/plugin-sdk';
import type {
  LanCollabOptions,
  RSpreadsheetErrorEvent,
  RSpreadsheetHandle,
  SheetChangeEvent,
  SheetCollabStatus,
  SheetSelectionState,
} from './types.js';

export const EMPTY_SELECTION_STATE: SheetSelectionState = Object.freeze({
  activeCell: null,
  primaryRange: null,
  extraRanges: Object.freeze([]),
  addressLabel: '',
  sheetIndex: 0,
  sheetName: '',
});

export const EMPTY_COLLAB_STATUS: SheetCollabStatus = Object.freeze({
  state: 'disconnected',
  peers: Object.freeze([]),
  isConnected: false,
  error: null,
});

type Listener<T> = (value: T) => void;

/**
 * Lightweight per-instance reactive store powering `useSheetSelection(ref)` and
 * `useSheetCollabStatus(ref)` with zero polling and exact deduplication.
 */
export class InternalSpreadsheetStore {
  private selection: SheetSelectionState = EMPTY_SELECTION_STATE;
  private collabStatus: SheetCollabStatus = EMPTY_COLLAB_STATUS;
  private readonly selectionListeners = new Set<Listener<SheetSelectionState>>();
  private readonly collabListeners = new Set<Listener<SheetCollabStatus>>();

  getSelection(): SheetSelectionState {
    return this.selection;
  }

  getCollabStatus(): SheetCollabStatus {
    return this.collabStatus;
  }

  subscribeSelection(listener: Listener<SheetSelectionState>): () => void {
    this.selectionListeners.add(listener);
    return () => {
      this.selectionListeners.delete(listener);
    };
  }

  subscribeCollabStatus(listener: Listener<SheetCollabStatus>): () => void {
    this.collabListeners.add(listener);
    return () => {
      this.collabListeners.delete(listener);
    };
  }

  /** Returns `true` if the selection actually changed and listeners were notified. */
  setSelection(next: SheetSelectionState): boolean {
    if (areSelectionsEqual(this.selection, next)) {
      return false;
    }
    this.selection = next;
    for (const listener of [...this.selectionListeners]) {
      listener(next);
    }
    return true;
  }

  /** Returns `true` if the connection state changed. */
  setCollabState(state: SyncConnectionState): boolean {
    if (this.collabStatus.state === state) {
      return false;
    }
    const next: SheetCollabStatus = {
      state,
      peers: state === 'disconnected' ? [] : this.collabStatus.peers,
      isConnected: state === 'connected',
      error: state === 'connected' ? null : this.collabStatus.error,
    };
    this.collabStatus = next;
    this.notifyCollab(next);
    return true;
  }

  /** Returns `true` if the peer list actually changed. */
  setCollabPeers(peers: readonly SyncPeerPresence[]): boolean {
    if (arePeerListsEqual(this.collabStatus.peers, peers)) {
      return false;
    }
    const next: SheetCollabStatus = {
      ...this.collabStatus,
      peers: peers.slice(),
    };
    this.collabStatus = next;
    this.notifyCollab(next);
    return true;
  }

  setCollabError(error: RSpreadsheetErrorEvent | null): void {
    if (this.collabStatus.error === error) {
      return;
    }
    const next: SheetCollabStatus = {
      ...this.collabStatus,
      error,
    };
    this.collabStatus = next;
    this.notifyCollab(next);
  }

  resetCollab(): void {
    if (
      this.collabStatus.state === 'disconnected' &&
      this.collabStatus.peers.length === 0 &&
      this.collabStatus.error === null
    ) {
      return;
    }
    this.collabStatus = EMPTY_COLLAB_STATUS;
    this.notifyCollab(this.collabStatus);
  }

  private notifyCollab(next: SheetCollabStatus): void {
    for (const listener of [...this.collabListeners]) {
      listener(next);
    }
  }
}

/* ============================================================================
 * WeakMap Registries linking Handles & Refs to Internal Reactive Stores
 * ============================================================================ */

const HANDLE_STORES = new WeakMap<RSpreadsheetHandle, InternalSpreadsheetStore>();
const API_PROXY_REFS = new WeakMap<
  RSpreadsheetHandle,
  { readonly current: RSpreadsheetHandle | null }
>();

export function registerHandleStore(
  handle: RSpreadsheetHandle,
  store: InternalSpreadsheetStore,
): void {
  HANDLE_STORES.set(handle, store);
}

export function registerHandleProxyRef(
  proxyHandle: RSpreadsheetHandle,
  refObj: { readonly current: RSpreadsheetHandle | null },
): void {
  API_PROXY_REFS.set(proxyHandle, refObj);
}

export function getHandleProxyRef(
  handle: RSpreadsheetHandle | null | undefined,
): { readonly current: RSpreadsheetHandle | null } | null {
  if (!handle) return null;
  return API_PROXY_REFS.get(handle) ?? null;
}

export function getHandleStore(
  handle: RSpreadsheetHandle | null | undefined,
): InternalSpreadsheetStore | null {
  if (!handle) return null;
  const direct = HANDLE_STORES.get(handle);
  if (direct) return direct;
  const linkedRef = API_PROXY_REFS.get(handle);
  return linkedRef?.current ? (HANDLE_STORES.get(linkedRef.current) ?? null) : null;
}

export interface RefMountHub {
  subscribe(listener: (handle: RSpreadsheetHandle | null) => void): () => void;
}

const REF_MOUNT_HUBS = new WeakMap<object, RefMountHub>();

export function registerRefMountHub(refObj: object, hub: RefMountHub): void {
  REF_MOUNT_HUBS.set(refObj, hub);
}

export function getRefMountHub(refObj: object | null | undefined): RefMountHub | null {
  if (!refObj) return null;
  return REF_MOUNT_HUBS.get(refObj) ?? null;
}

/* ============================================================================
 * Transparent SheetBackend Observer Proxy (Never Double-Wraps, Restores Cleanly)
 * ============================================================================ */

const RAW_BACKEND_SYM = Symbol('rspreadsheet.react.rawBackend');

interface ObservedBackendCarrier {
  readonly [RAW_BACKEND_SYM]?: SheetBackend;
}

export function unwrapObservedBackend(backend: SheetBackend): SheetBackend {
  let current: SheetBackend = backend;
  for (let depth = 0; depth < 8; depth++) {
    const raw = (current as unknown as ObservedBackendCarrier)[RAW_BACKEND_SYM];
    if (!raw || raw === current) {
      break;
    }
    current = raw;
  }
  return current;
}

export interface BackendObserverCallbacks {
  onSelectionChange(selection: SheetSelectionState): void;
  onSheetChange(event: SheetChangeEvent): void;
  onPresenceChange(peers: readonly SyncPeerPresence[]): void;
  getNativeSheetEventSeq?(kind: SheetChangeEvent['kind']): number;
}

function resolveAddressLabel(
  activeCell: CellCoord | null,
  primaryRange: CellRange | null,
): string {
  if (primaryRange) {
    return formatRangeAddress(primaryRange);
  }
  if (activeCell) {
    return formatCellAddress(activeCell.row, activeCell.col);
  }
  return '';
}

function getActiveSheetMeta(backend: SheetBackend): {
  readonly sheetIndex: number;
  readonly sheetName: string;
} {
  const sheetIndex = backend.getActiveSheetIndex();
  const sheets = backend.listSheets();
  const sheetName = sheets[sheetIndex]?.name ?? '';
  return { sheetIndex, sheetName };
}

/**
 * Creates a transparent ES6 `Proxy` around `rawBackend` that observes cell edits,
 * selection updates, sheet tab mutations, and peer presences while preserving exact
 * `this` binding on the underlying `SheetBackend` instance.
 */
export function createObservedBackendProxy(
  rawBackend: SheetBackend,
  observer: BackendObserverCallbacks,
): SheetBackend {
  const unwrapped = unwrapObservedBackend(rawBackend);
  let deleteSheetDepth = 0;

  // Cache bound methods & intercepted wrappers per Proxy so hot canvas/layout calls
  // (`getRowHeightPx`, `getColWidthPx`, etc.) never allocate a new `.bind(target)` closure per access.
  const boundMethods = new Map<
    PropertyKey,
    { readonly raw: unknown; readonly bound: (...args: unknown[]) => unknown }
  >();

  const loadBytesWrapped = async (bytes: Uint8Array, recalculate?: boolean): Promise<void> => {
    const seqBefore = observer.getNativeSheetEventSeq?.('load') ?? 0;
    await unwrapped.loadBytes(bytes, recalculate);
    const seqAfter = observer.getNativeSheetEventSeq?.('load') ?? 0;
    const activeSheetIndex = unwrapped.getActiveSheetIndex();
    if (seqAfter === seqBefore) {
      observer.onSheetChange({
        kind: 'load',
        activeSheetIndex,
        sheets: unwrapped.listSheets(),
      });
    }
  };

  const setSelectionStateWrapped = (state: SelectionRenderState): void => {
    unwrapped.setSelectionState(state);
    const meta = getActiveSheetMeta(unwrapped);
    observer.onSelectionChange({
      activeCell: state.activeCell ? { ...state.activeCell } : null,
      primaryRange: state.primaryRange ? { ...state.primaryRange } : null,
      extraRanges: state.extraRanges.map((r) => ({ ...r })),
      addressLabel: resolveAddressLabel(state.activeCell, state.primaryRange),
      sheetIndex: meta.sheetIndex,
      sheetName: meta.sheetName,
    });
  };

  const setActiveSheetIndexWrapped = (index: number): void => {
    const prevIndex = unwrapped.getActiveSheetIndex();
    const seqBefore = observer.getNativeSheetEventSeq?.('switch') ?? 0;
    unwrapped.setActiveSheetIndex(index);
    const nextIndex = unwrapped.getActiveSheetIndex();
    const seqAfter = observer.getNativeSheetEventSeq?.('switch') ?? 0;
    if (nextIndex !== prevIndex && seqAfter === seqBefore) {
      observer.onSheetChange({
        kind: 'switch',
        activeSheetIndex: nextIndex,
        sheets: unwrapped.listSheets(),
      });
    }
  };

  const addSheetWrapped = (name?: string): number => {
    const seqBefore = observer.getNativeSheetEventSeq?.('add') ?? 0;
    const idx = unwrapped.addSheet(name);
    const seqAfter = observer.getNativeSheetEventSeq?.('add') ?? 0;
    if (seqAfter === seqBefore) {
      observer.onSheetChange({
        kind: 'add',
        activeSheetIndex: unwrapped.getActiveSheetIndex(),
        sheets: unwrapped.listSheets(),
      });
    }
    return idx;
  };

  const renameSheetWrapped = (sheet: number, newName: string): void => {
    const prevName = unwrapped.listSheets()[sheet]?.name;
    const seqBefore = observer.getNativeSheetEventSeq?.('rename') ?? 0;
    unwrapped.renameSheet(sheet, newName);
    const nextName = unwrapped.listSheets()[sheet]?.name;
    const seqAfter = observer.getNativeSheetEventSeq?.('rename') ?? 0;
    if (nextName !== prevName && seqAfter === seqBefore) {
      observer.onSheetChange({
        kind: 'rename',
        activeSheetIndex: unwrapped.getActiveSheetIndex(),
        sheets: unwrapped.listSheets(),
      });
    }
  };

  const deleteSheetWrapped = (sheet: number): boolean => {
    const seqBefore = observer.getNativeSheetEventSeq?.('delete') ?? 0;
    deleteSheetDepth += 1;
    let deleted = false;
    try {
      deleted = unwrapped.deleteSheet(sheet);
    } finally {
      deleteSheetDepth -= 1;
    }
    const seqAfter = observer.getNativeSheetEventSeq?.('delete') ?? 0;
    if (deleted && deleteSheetDepth === 0 && seqAfter === seqBefore) {
      observer.onSheetChange({
        kind: 'delete',
        activeSheetIndex: unwrapped.getActiveSheetIndex(),
        sheets: unwrapped.listSheets(),
      });
    }
    return deleted;
  };

  const removeSheetWrapped = (sheet: number): boolean => {
    const seqBefore = observer.getNativeSheetEventSeq?.('delete') ?? 0;
    deleteSheetDepth += 1;
    let deleted = false;
    try {
      deleted = unwrapped.removeSheet ? unwrapped.removeSheet(sheet) : unwrapped.deleteSheet(sheet);
    } finally {
      deleteSheetDepth -= 1;
    }
    const seqAfter = observer.getNativeSheetEventSeq?.('delete') ?? 0;
    if (deleted && deleteSheetDepth === 0 && seqAfter === seqBefore) {
      observer.onSheetChange({
        kind: 'delete',
        activeSheetIndex: unwrapped.getActiveSheetIndex(),
        sheets: unwrapped.listSheets(),
      });
    }
    return deleted;
  };

  const setPeerPresencesWrapped = (peers: readonly SyncPeerPresence[]): void => {
    unwrapped.setPeerPresences(peers);
    observer.onPresenceChange(peers);
  };

  return new Proxy(unwrapped, {
    get(target, prop, _receiver) {
      if (prop === RAW_BACKEND_SYM) {
        return target;
      }

      const value: unknown = Reflect.get(target, prop, target);
      if (typeof value !== 'function') {
        return value;
      }

      switch (prop) {
        case 'loadBytes':
          return loadBytesWrapped;
        case 'setSelectionState':
          return setSelectionStateWrapped;
        case 'setActiveSheetIndex':
          return setActiveSheetIndexWrapped;
        case 'addSheet':
          return addSheetWrapped;
        case 'renameSheet':
          return renameSheetWrapped;
        case 'deleteSheet':
          return deleteSheetWrapped;
        case 'removeSheet':
          return removeSheetWrapped;
        case 'setPeerPresences':
          return setPeerPresencesWrapped;
        default: {
          const cached = boundMethods.get(prop);
          if (cached && cached.raw === value) {
            return cached.bound;
          }
          const bound = (value as (...args: unknown[]) => unknown).bind(target);
          boundMethods.set(prop, { raw: value, bound });
          return bound;
        }
      }
    },
  });
}

/* ============================================================================
 * Helpers & Structural Comparators
 * ============================================================================ */

export function isSyncAdapterPlugin(
  value: LanCollabOptions | SyncAdapterPlugin | undefined,
): value is SyncAdapterPlugin {
  return (
    typeof value === 'object' &&
    value !== null &&
    'kind' in value &&
    value.kind === 'sync-adapter' &&
    typeof value.createSession === 'function'
  );
}

export function toUint8ArrayBytes(data: Uint8Array | ArrayBuffer): Uint8Array {
  return data instanceof Uint8Array ? data : new Uint8Array(data);
}

const VALID_ERROR_SOURCES = new Set<RSpreadsheetErrorEvent['source']>([
  'data',
  'plugin',
  'collab',
  'element',
  'unknown',
]);

function isValidErrorSource(value: unknown): value is RSpreadsheetErrorEvent['source'] {
  return (
    typeof value === 'string' &&
    VALID_ERROR_SOURCES.has(value as RSpreadsheetErrorEvent['source'])
  );
}

export function normalizeError(
  source: RSpreadsheetErrorEvent['source'],
  err: unknown,
  code?: string | number,
  retryable?: boolean,
): RSpreadsheetErrorEvent {
  if (err && typeof err === 'object' && 'message' in err) {
    const rec = err as { message?: unknown; code?: unknown; retryable?: unknown };
    const resolvedCode =
      code ??
      (typeof rec.code === 'string' || typeof rec.code === 'number' ? rec.code : undefined);
    const resolvedRetryable =
      retryable ?? (typeof rec.retryable === 'boolean' ? rec.retryable : undefined);
    return {
      source,
      message: typeof rec.message === 'string' ? rec.message : String(err),
      cause: err,
      ...(resolvedCode !== undefined ? { code: resolvedCode } : {}),
      ...(resolvedRetryable !== undefined ? { retryable: resolvedRetryable } : {}),
    };
  }
  return {
    source,
    message: String(err),
    cause: err,
    ...(code !== undefined ? { code } : {}),
    ...(retryable !== undefined ? { retryable } : {}),
  };
}

export function normalizeErrorEventDetail(
  detail: unknown,
  fallbackEvent: Event,
): RSpreadsheetErrorEvent {
  if (detail && typeof detail === 'object' && !(detail instanceof Error)) {
    const rec = detail as {
      source?: unknown;
      code?: unknown;
      message?: unknown;
      cause?: unknown;
      retryable?: unknown;
      rejectedCount?: unknown;
      localChangeUnsynced?: unknown;
    };
    const resolvedSource: RSpreadsheetErrorEvent['source'] = isValidErrorSource(rec.source)
      ? rec.source
      : 'element';
    const resolvedCode =
      typeof rec.code === 'string' || typeof rec.code === 'number' ? rec.code : undefined;
    const resolvedRetryable =
      typeof rec.retryable === 'boolean' ? rec.retryable : undefined;
    const resolvedRejectedCount =
      typeof rec.rejectedCount === 'number' ? rec.rejectedCount : undefined;
    const resolvedLocalUnsynced =
      typeof rec.localChangeUnsynced === 'boolean' ? rec.localChangeUnsynced : undefined;
    const hasExplicitCause = 'cause' in rec && rec.cause !== undefined;
    const resolvedCause = hasExplicitCause ? rec.cause : detail;
    const resolvedMessage =
      typeof rec.message === 'string'
        ? rec.message
        : rec.cause instanceof Error
          ? rec.cause.message
          : String(detail);
    return {
      source: resolvedSource,
      message: resolvedMessage,
      cause: resolvedCause,
      ...(resolvedCode !== undefined ? { code: resolvedCode } : {}),
      ...(resolvedRetryable !== undefined ? { retryable: resolvedRetryable } : {}),
      ...(resolvedRejectedCount !== undefined ? { rejectedCount: resolvedRejectedCount } : {}),
      ...(resolvedLocalUnsynced !== undefined
        ? { localChangeUnsynced: resolvedLocalUnsynced }
        : {}),
    };
  }
  return normalizeError('element', detail ?? fallbackEvent);
}

function areCoordsEqual(a: CellCoord | null | undefined, b: CellCoord | null | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return a.row === b.row && a.col === b.col;
}

function areRangesEqual(a: CellRange | null | undefined, b: CellRange | null | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.startRow === b.startRow &&
    a.startCol === b.startCol &&
    a.endRow === b.endRow &&
    a.endCol === b.endCol
  );
}

export function areSelectionsEqual(a: SheetSelectionState, b: SheetSelectionState): boolean {
  if (a === b) return true;
  if (
    a.sheetIndex !== b.sheetIndex ||
    a.sheetName !== b.sheetName ||
    a.addressLabel !== b.addressLabel ||
    a.extraRanges.length !== b.extraRanges.length ||
    !areCoordsEqual(a.activeCell, b.activeCell) ||
    !areRangesEqual(a.primaryRange, b.primaryRange)
  ) {
    return false;
  }
  for (let i = 0; i < a.extraRanges.length; i++) {
    if (!areRangesEqual(a.extraRanges[i], b.extraRanges[i])) {
      return false;
    }
  }
  return true;
}

export function arePeerListsEqual(
  a: readonly SyncPeerPresence[],
  b: readonly SyncPeerPresence[],
): boolean {
  if (a === b) return true;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) {
    const pa = a[i]!;
    const pb = b[i]!;
    if (
      pa.peerId !== pb.peerId ||
      pa.displayName !== pb.displayName ||
      pa.colorSlot !== pb.colorSlot ||
      pa.activeSheetId !== pb.activeSheetId ||
      !areCoordsEqual(pa.cursor, pb.cursor) ||
      !areRangesEqual(pa.selection, pb.selection)
    ) {
      return false;
    }
  }
  return true;
}
