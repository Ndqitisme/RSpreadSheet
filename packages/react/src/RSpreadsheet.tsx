/**
 * @rspreadsheet/react — `<RSpreadsheet />` React 18/19 SSR-Safe Wrapper Component
 *
 * Wraps `<r-spreadsheet>` from `@rspreadsheet/core` with `forwardRef`, strict SSR safety
 * (zero top-level `window`/`document`/`HTMLElement` access), React StrictMode double-mount
 * cleanup safety, incremental plugin reconciliation, optional `@rspreadsheet/collab` wiring,
 * and typed imperative handle + callback forwarding.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  type ElementType,
  type ForwardedRef,
} from 'react';
import {
  RSpreadsheetElement,
  defineSpreadsheetElement,
  type SheetBackend,
  type ThemePreference,
} from '@rspreadsheet/core';
import type {
  PluginRegistry,
  RSpreadsheetPlugin,
  SyncAdapterPlugin,
  SyncAdapterSession,
  SyncConnectionState,
  SyncPeerPresence,
  SyncSessionConfig,
} from '@rspreadsheet/plugin-sdk';
import {
  InternalSpreadsheetStore,
  createObservedBackendProxy,
  isSyncAdapterPlugin,
  normalizeError,
  normalizeErrorEventDetail,
  registerHandleStore,
  toUint8ArrayBytes,
  unwrapObservedBackend,
} from './bridge.js';
import type {
  CellChangeEvent,
  LanCollabOptions,
  RSpreadsheetErrorEvent,
  RSpreadsheetHandle,
  RSpreadsheetProps,
  SelectionChangeEvent,
  SheetChangeEvent,
} from './types.js';

const RSpreadsheetTag = 'r-spreadsheet' as unknown as ElementType;

const DEFAULT_LAN_PROTOCOL_ID = 'rsws-lan';

/** Serializes async `loadBytes` calls per raw `SheetBackend` so stale slow resolves never overwrite newer loads (GD5). */
const BACKEND_LOAD_QUEUES = new WeakMap<SheetBackend, Promise<unknown>>();

/** Tracks in-flight async `disconnect()` promises per `SyncAdapterSession` so StrictMode remount waits cleanly before reconnecting. */
const PENDING_SESSION_DISCONNECTS = new WeakMap<SyncAdapterSession, Promise<void>>();

interface RepaintableSpreadsheetElement {
  setCellInput?: (sheet: number, row: number, col: number, input: string, nowMs?: number) => void;
  undo?: (nowMs?: number) => boolean;
  redo?: (nowMs?: number) => boolean;
  refresh?: () => void;
  invalidate?: () => void;
  renderNow?: () => void;
  syncDomChrome?: () => void;
  renderer?: { invalidate?: () => void; renderNow?: () => void } | null;
  inputController?: { notifyRemoteDeltaApplied?: () => void } | null;
}

function enqueueBackendLoad<T>(
  rawBackend: SheetBackend | null,
  task: () => Promise<T>,
): Promise<T> {
  if (!rawBackend) {
    return task();
  }
  const prev = BACKEND_LOAD_QUEUES.get(rawBackend);
  const next: Promise<T> = prev ? prev.then(task, task) : task();
  BACKEND_LOAD_QUEUES.set(rawBackend, next);
  const clearIfTail = (): void => {
    if (BACKEND_LOAD_QUEUES.get(rawBackend) === next) {
      BACKEND_LOAD_QUEUES.delete(rawBackend);
    }
  };
  next.then(clearIfTail, clearIfTail);
  return next;
}

function canonicalizeForKey(value: unknown, seen = new WeakSet<object>()): unknown {
  if (value === null || typeof value !== 'object') {
    return value;
  }
  if (Array.isArray(value)) {
    if (seen.has(value)) return '[Circular]';
    seen.add(value);
    const out = value.map((item) => canonicalizeForKey(item, seen));
    seen.delete(value);
    return out;
  }
  if (seen.has(value)) return '[Circular]';
  seen.add(value);
  const record = value as Record<string, unknown>;
  const sorted: Record<string, unknown> = {};
  for (const key of Object.keys(record).sort()) {
    const val = record[key];
    if (val !== undefined) {
      sorted[key] = canonicalizeForKey(val, seen);
    }
  }
  seen.delete(value);
  return sorted;
}

interface DynamicCollabModule {
  readonly LanCollabClient?: new (
    config: SyncSessionConfig,
    options?: Record<string, unknown>,
  ) => SyncAdapterSession;
}

function serializeCollabPrimitiveKey(collab: LanCollabOptions | SyncAdapterPlugin | undefined): string {
  if (!collab) return 'none';
  if (isSyncAdapterPlugin(collab)) {
    return `plugin:${collab.id}:${collab.protocolId}`;
  }
  return JSON.stringify(
    canonicalizeForKey({
      endpointUrl: collab.endpointUrl,
      roomId: collab.roomId,
      displayName: collab.displayName,
      authKind: collab.auth?.kind ?? 'none',
      authToken: collab.auth?.token ?? '',
      authHeaders: collab.auth?.headers,
      protocolId: collab.protocolId ?? DEFAULT_LAN_PROTOCOL_ID,
      autoConnect: collab.autoConnect !== false,
      presenceIntervalMs: collab.presenceIntervalMs,
      presenceStaleTimeoutMs: collab.presenceStaleTimeoutMs,
      handshakeTimeoutMs: collab.handshakeTimeoutMs,
      maxFrameBytes: collab.maxFrameBytes,
      reconnect: collab.reconnect,
    }),
  );
}

function getCollabObjectDeps(collab: LanCollabOptions | SyncAdapterPlugin | undefined): {
  readonly pluginRef: SyncAdapterPlugin | null;
  readonly sessionRef: SyncAdapterSession | null;
  readonly adapterRef: SyncAdapterPlugin | null;
  readonly wsCtorRef: unknown;
  readonly wsFactoryRef: unknown;
} {
  if (!collab) {
    return {
      pluginRef: null,
      sessionRef: null,
      adapterRef: null,
      wsCtorRef: null,
      wsFactoryRef: null,
    };
  }
  if (isSyncAdapterPlugin(collab)) {
    return {
      pluginRef: collab,
      sessionRef: null,
      adapterRef: null,
      wsCtorRef: null,
      wsFactoryRef: null,
    };
  }
  return {
    pluginRef: null,
    sessionRef: collab.session ?? null,
    adapterRef: collab.adapter ?? null,
    wsCtorRef: collab.WebSocket ?? null,
    wsFactoryRef: collab.webSocketFactory ?? null,
  };
}

function syncBooleanAttribute(el: HTMLElement, name: string, enabled: boolean | undefined): void {
  if (enabled) {
    if (!el.hasAttribute(name)) {
      el.setAttribute(name, '');
    }
  } else if (el.hasAttribute(name)) {
    el.removeAttribute(name);
  }
}

function syncStringAttribute(el: HTMLElement, name: string, value: string | undefined): void {
  if (value !== undefined) {
    if (el.getAttribute(name) !== value) {
      el.setAttribute(name, value);
    }
  } else if (el.hasAttribute(name)) {
    el.removeAttribute(name);
  }
}

/**
 * React 18/19 SSR-safe wrapper around the `<r-spreadsheet>` Web Component.
 */
export const RSpreadsheet = forwardRef<RSpreadsheetHandle, RSpreadsheetProps>(
  function RSpreadsheet(props: RSpreadsheetProps, forwardedRef: ForwardedRef<RSpreadsheetHandle>) {
    const {
      data,
      backend,
      locale,
      theme,
      mode,
      compactToolbar,
      readOnly,
      plugins,
      collab,
      className,
      style,
      onCellChange,
      onSelectionChange,
      onSheetChange,
      onCollabStateChange,
      onPresenceChange,
      onError,
      onReady,
    } = props;

    const elementRef = useRef<RSpreadsheetElement | null>(null);
    const storeRef = useRef<InternalSpreadsheetStore | null>(null);
    if (storeRef.current === null) {
      storeRef.current = new InternalSpreadsheetStore();
    }
    const store = storeRef.current;

    // Latest callbacks stored in a ref so inline handler re-renders never churn listeners/sessions.
    const callbacksRef = useRef({
      onCellChange,
      onSelectionChange,
      onSheetChange,
      onCollabStateChange,
      onPresenceChange,
      onError,
      onReady,
    });
    callbacksRef.current = {
      onCellChange,
      onSelectionChange,
      onSheetChange,
      onCollabStateChange,
      onPresenceChange,
      onError,
      onReady,
    };

    // Data loading deduplication + GD5 async race guard.
    const lastLoadedDataRef = useRef<Uint8Array | ArrayBuffer | null>(null);
    const lastLoadedBackendRef = useRef<SheetBackend | null>(null);
    const loadGenerationRef = useRef(0);

    // Tracks native `rs-sheet-change` events per kind so proxy never double-fires alongside `@rspreadsheet/core`.
    const nativeSheetEventSeqByKindRef = useRef<Record<string, number>>({});
    // Prevents internal UI sync (Formula Bar / Canvas repaint) from emitting spurious `onSelectionChange`.
    const suppressSelectionCallbackRef = useRef(false);

    // Tracks only plugins registered by this component's `plugins` prop.
    const managedPluginsRef = useRef<Map<string, RSpreadsheetPlugin>>(new Map());
    // Deduplicates `PluginErrorEvent`s already reported via `registry.on('error')`.
    const seenPluginErrorsRef = useRef<WeakSet<object>>(new WeakSet());
    // Tracks broken plugin object references already reported in the current mount so inline arrays don't spam `onError`.
    const failedPluginsRef = useRef<WeakSet<object>>(new WeakSet());
    // Tracks last synced declarative attributes so unrelated prop updates never clobber imperative `setTheme`.
    const prevAttrsRef = useRef<{
      theme: ThemePreference | undefined;
      mode: RSpreadsheetProps['mode'];
      locale: RSpreadsheetProps['locale'];
      compactToolbar: boolean | undefined;
      readOnly: boolean | undefined;
    } | null>(null);
    // Tracks latest collab prop object for use inside the key-stabilized collab effect.
    const latestCollabRef = useRef(collab);
    latestCollabRef.current = collab;

    const emitError = (error: RSpreadsheetErrorEvent): void => {
      if (error.source === 'collab') {
        store.setCollabError(error);
      }
      callbacksRef.current.onError?.(error);
    };

    const syncElementUiAfterMutation = (el: RSpreadsheetElement): void => {
      const repaintable = el as unknown as RepaintableSpreadsheetElement;
      if (typeof repaintable.refresh === 'function') {
        repaintable.refresh();
        return;
      }

      if (typeof repaintable.inputController?.notifyRemoteDeltaApplied === 'function') {
        suppressSelectionCallbackRef.current = true;
        try {
          repaintable.inputController.notifyRemoteDeltaApplied();
        } finally {
          suppressSelectionCallbackRef.current = false;
        }
      }

      if (typeof repaintable.syncDomChrome === 'function') {
        repaintable.syncDomChrome();
      }

      if (typeof repaintable.invalidate === 'function') {
        repaintable.invalidate();
      } else if (typeof repaintable.renderer?.invalidate === 'function') {
        repaintable.renderer.invalidate();
      } else if (typeof repaintable.renderNow === 'function') {
        repaintable.renderNow();
      } else if (typeof repaintable.renderer?.renderNow === 'function') {
        repaintable.renderer.renderNow();
      }
    };

    const handle = useMemo<RSpreadsheetHandle>(() => {
      const api: RSpreadsheetHandle = {
        async loadBytes(bytes: Uint8Array | ArrayBuffer, recalculate = false): Promise<void> {
          const el = elementRef.current;
          if (!el) {
            throw new Error('RSpreadsheet element is not mounted.');
          }
          loadGenerationRef.current += 1;
          lastLoadedDataRef.current = null;
          lastLoadedBackendRef.current = null;
          const rawBackend = el.backend ? unwrapObservedBackend(el.backend) : null;
          const rawBytes = toUint8ArrayBytes(bytes);
          await enqueueBackendLoad(rawBackend, () => el.loadBytes(rawBytes, recalculate));
        },

        async saveXlsx(): Promise<Uint8Array> {
          const el = elementRef.current;
          if (!el) {
            throw new Error('RSpreadsheet element is not mounted.');
          }
          return el.saveXlsx();
        },

        async saveCsv(sheetIdx?: number, delimiter?: number, utf8Bom?: boolean): Promise<Uint8Array> {
          const el = elementRef.current;
          if (!el) {
            throw new Error('RSpreadsheet element is not mounted.');
          }
          return el.saveCsv(sheetIdx, delimiter, utf8Bom);
        },

        setCellInput(sheet: number, row: number, col: number, input: string, nowMs?: number): void {
          const el = elementRef.current;
          if (!el) return;
          const ts = nowMs ?? Date.now();
          const direct = el as unknown as RepaintableSpreadsheetElement;
          if (typeof direct.setCellInput === 'function') {
            direct.setCellInput(sheet, row, col, input, ts);
            return;
          }
          if (!el.backend) return;
          el.backend.setCellInput(sheet, row, col, input, ts);
          syncElementUiAfterMutation(el);
          void el.controller?.broadcastLocalChanges?.();
        },

        undo(nowMs?: number): boolean {
          const el = elementRef.current;
          if (!el) return false;
          const ts = nowMs ?? Date.now();
          const direct = el as unknown as RepaintableSpreadsheetElement;
          if (typeof direct.undo === 'function') {
            return direct.undo(ts);
          }
          if (!el.backend) return false;
          const changed = el.backend.undo(ts);
          if (changed) {
            syncElementUiAfterMutation(el);
            void el.controller?.broadcastLocalChanges?.();
          }
          return changed;
        },

        redo(nowMs?: number): boolean {
          const el = elementRef.current;
          if (!el) return false;
          const ts = nowMs ?? Date.now();
          const direct = el as unknown as RepaintableSpreadsheetElement;
          if (typeof direct.redo === 'function') {
            return direct.redo(ts);
          }
          if (!el.backend) return false;
          const changed = el.backend.redo(ts);
          if (changed) {
            syncElementUiAfterMutation(el);
            void el.controller?.broadcastLocalChanges?.();
          }
          return changed;
        },

        openPrintPreview(): void {
          elementRef.current?.openPrintPreview?.();
        },

        setTheme(nextTheme: ThemePreference): void {
          const el = elementRef.current;
          if (!el) return;
          if (typeof el.setTheme === 'function') {
            el.setTheme(nextTheme);
          } else {
            el.setAttribute('theme', nextTheme);
          }
        },

        getElement(): RSpreadsheetElement | null {
          return elementRef.current;
        },

        getRegistry(): PluginRegistry | null {
          return elementRef.current?.plugins ?? null;
        },
      };

      registerHandleStore(api, store);
      return api;
    }, [store]);

    useImperativeHandle(forwardedRef, () => handle, [handle]);

    // 1. Custom element registration, DOM custom event forwarding, plugin error boundary & onReady.
    useEffect(() => {
      if (typeof customElements !== 'undefined') {
        defineSpreadsheetElement('r-spreadsheet');
      }

      const el = elementRef.current;
      if (!el) return;

      if (
        typeof customElements !== 'undefined' &&
        typeof customElements.upgrade === 'function' &&
        !(el instanceof RSpreadsheetElement)
      ) {
        try {
          customElements.upgrade(el);
        } catch {
          // Ignore upgrade errors in mock/custom DOM shims where element is already instantiated.
        }
      }

      const handleCellEvent = (ev: Event): void => {
        const detail = (ev as CustomEvent<CellChangeEvent | undefined>).detail;
        if (detail) {
          callbacksRef.current.onCellChange?.(detail);
        }
      };

      const handleSelectionEvent = (ev: Event): void => {
        const detail = (ev as CustomEvent<SelectionChangeEvent | undefined>).detail;
        if (detail && store.setSelection(detail)) {
          callbacksRef.current.onSelectionChange?.(detail);
        }
      };

      const handleSheetEvent = (ev: Event): void => {
        const detail = (ev as CustomEvent<SheetChangeEvent | undefined>).detail;
        if (detail) {
          const counts = nativeSheetEventSeqByKindRef.current;
          counts[detail.kind] = (counts[detail.kind] ?? 0) + 1;
          const prev = store.getSelection();
          const sheetName = detail.sheets[detail.activeSheetIndex]?.name ?? prev.sheetName;
          store.setSelection({
            ...prev,
            sheetIndex: detail.activeSheetIndex,
            sheetName,
          });
          callbacksRef.current.onSheetChange?.(detail);
        }
      };

      const handleCollabStateEvent = (ev: Event): void => {
        const detail = (ev as CustomEvent<{ state?: SyncConnectionState } | SyncConnectionState>)
          .detail;
        const nextState =
          typeof detail === 'string' ? detail : detail?.state;
        if (nextState && store.setCollabState(nextState)) {
          callbacksRef.current.onCollabStateChange?.(nextState);
        }
      };

      const handlePresenceEvent = (ev: Event): void => {
        const detail = (
          ev as CustomEvent<{ peers?: readonly SyncPeerPresence[] } | readonly SyncPeerPresence[]>
        ).detail;
        const peers = Array.isArray(detail)
          ? detail
          : (detail as { peers?: readonly SyncPeerPresence[] } | undefined)?.peers;
        if (peers && store.setCollabPeers(peers)) {
          callbacksRef.current.onPresenceChange?.(peers);
        }
      };

      const handleErrorEvent = (ev: Event): void => {
        const detail = (ev as CustomEvent<unknown>).detail;
        emitError(normalizeErrorEventDetail(detail, ev));
      };

      el.addEventListener('rs-cell-change', handleCellEvent);
      el.addEventListener('rs-selection-change', handleSelectionEvent);
      el.addEventListener('rs-sheet-change', handleSheetEvent);
      el.addEventListener('rs-collab-state-change', handleCollabStateEvent);
      el.addEventListener('rs-presence-change', handlePresenceEvent);
      el.addEventListener('rs-error', handleErrorEvent);

      const seenPluginErrors = new WeakSet<object>();
      const unsubPluginErrors = el.plugins?.on('error', (pluginErr) => {
        seenPluginErrors.add(pluginErr);
        emitError({
          source: 'plugin',
          code: pluginErr.code,
          message: pluginErr.message,
          cause: pluginErr.error,
        });
      });
      seenPluginErrorsRef.current = seenPluginErrors;

      return () => {
        el.removeEventListener('rs-cell-change', handleCellEvent);
        el.removeEventListener('rs-selection-change', handleSelectionEvent);
        el.removeEventListener('rs-sheet-change', handleSheetEvent);
        el.removeEventListener('rs-collab-state-change', handleCollabStateEvent);
        el.removeEventListener('rs-presence-change', handlePresenceEvent);
        el.removeEventListener('rs-error', handleErrorEvent);
        unsubPluginErrors?.();
      };
    }, [store]);

    // 2. Backend synchronization & transparent observation proxy (restores raw backend on cleanup).
    useEffect(() => {
      const el = elementRef.current;
      if (!el || !el.backend) return;

      const targetRawBackend = unwrapObservedBackend(backend ?? el.backend);

      const observedProxy = createObservedBackendProxy(targetRawBackend, {
        onCellChange: (ev) => {
          callbacksRef.current.onCellChange?.(ev);
        },
        onSelectionChange: (sel) => {
          if (store.setSelection(sel) && !suppressSelectionCallbackRef.current) {
            callbacksRef.current.onSelectionChange?.(sel);
          }
        },
        onSheetChange: (ev) => {
          const prev = store.getSelection();
          const sheetName = ev.sheets[ev.activeSheetIndex]?.name ?? '';
          store.setSelection({
            ...prev,
            sheetIndex: ev.activeSheetIndex,
            sheetName,
          });
          callbacksRef.current.onSheetChange?.(ev);
        },
        onPresenceChange: (peers) => {
          if (store.setCollabPeers(peers)) {
            callbacksRef.current.onPresenceChange?.(peers);
          }
        },
        getNativeSheetEventSeq: (kind) => nativeSheetEventSeqByKindRef.current[kind] ?? 0,
      });

      el.backend = observedProxy;

      // Seed initial sheet metadata into selection store without spurious callbacks.
      const sheetIdx = targetRawBackend.getActiveSheetIndex();
      const sheetName = targetRawBackend.listSheets()[sheetIdx]?.name ?? '';
      const prevSel = store.getSelection();
      if (prevSel.sheetIndex !== sheetIdx || prevSel.sheetName !== sheetName) {
        store.setSelection({
          ...prevSel,
          sheetIndex: sheetIdx,
          sheetName,
        });
      }

      return () => {
        if (el.backend === observedProxy) {
          el.backend = targetRawBackend;
        }
      };
    }, [backend, store]);

    // 3. Synchronize declarative attributes cleanly on prop changes (preserving imperative setTheme calls).
    useEffect(() => {
      const el = elementRef.current;
      if (!el) return;
      const prev = prevAttrsRef.current;
      if (prev === null || prev.theme !== theme) {
        syncStringAttribute(el, 'theme', theme);
      }
      if (prev === null || prev.mode !== mode) {
        syncStringAttribute(el, 'mode', mode);
      }
      if (prev === null || prev.locale !== locale) {
        syncStringAttribute(el, 'locale', locale);
      }
      if (prev === null || prev.compactToolbar !== compactToolbar) {
        syncBooleanAttribute(el, 'compact-toolbar', compactToolbar);
      }
      if (prev === null || prev.readOnly !== readOnly) {
        syncBooleanAttribute(el, 'readonly', readOnly);
      }
      prevAttrsRef.current = { theme, mode, locale, compactToolbar, readOnly };
    }, [theme, mode, locale, compactToolbar, readOnly]);

    useEffect(() => {
      return () => {
        prevAttrsRef.current = null;
      };
    }, []);

    // 4. Data loading effect: skips redundant loads when `data` + `backend` references are unchanged,
    //    and guards against async race conditions (GD5) and StrictMode double-mount cancellation.
    useEffect(() => {
      const el = elementRef.current;
      if (!el) return;

      if (!data) {
        lastLoadedDataRef.current = null;
        lastLoadedBackendRef.current = null;
        return;
      }

      const rawBackend = el.backend ? unwrapObservedBackend(el.backend) : null;
      if (lastLoadedDataRef.current === data && lastLoadedBackendRef.current === rawBackend) {
        return;
      }

      // Invalidate the completed-load cache immediately before queuing/starting the new load so
      // flipping back to an earlier `data` reference while this load is in-flight (or after it
      // fails) never hits a stale early-return (GD5 flip-back race).
      lastLoadedDataRef.current = null;
      lastLoadedBackendRef.current = null;

      const gen = ++loadGenerationRef.current;
      let cancelled = false;
      const bytes = toUint8ArrayBytes(data);

      void enqueueBackendLoad(rawBackend, () => {
        if (cancelled || gen !== loadGenerationRef.current) {
          return Promise.resolve();
        }
        lastLoadedDataRef.current = null;
        lastLoadedBackendRef.current = null;
        return el.loadBytes(bytes, false).then(() => {
          if (!cancelled && gen === loadGenerationRef.current) {
            lastLoadedDataRef.current = data;
            lastLoadedBackendRef.current = rawBackend;
          }
        });
      }).catch((err: unknown) => {
        if (!cancelled && gen === loadGenerationRef.current) {
          emitError(normalizeError('data', err));
        }
      });

      return () => {
        cancelled = true;
        loadGenerationRef.current += 1;
      };
    }, [data, backend]);

    // 5. Incremental plugin reconciliation (no churn on unchanged plugins; deduplicates broken plugin references).
    useEffect(() => {
      const el = elementRef.current;
      const registry = el?.plugins;
      if (!registry) return;

      const managed = managedPluginsRef.current;
      const failedPlugins = failedPluginsRef.current;
      const desired = new Map<string, RSpreadsheetPlugin>();
      for (const plugin of plugins ?? []) {
        if (!plugin || typeof plugin !== 'object' || typeof plugin.id !== 'string') {
          if (plugin && typeof plugin === 'object') {
            if (failedPlugins.has(plugin)) {
              continue;
            }
            failedPlugins.add(plugin);
          }
          emitError({
            source: 'plugin',
            code: 'INVALID_MANIFEST',
            message: 'Plugin entry must be an object with a string id.',
            cause: plugin,
          });
          continue;
        }
        desired.set(plugin.id, plugin);
      }

      // Unregister removed or replaced plugins first.
      for (const [id, prevPlugin] of [...managed.entries()]) {
        if (desired.get(id) !== prevPlugin) {
          registry.unregister(id);
          managed.delete(id);
        }
      }

      // Register newly added or updated plugins.
      for (const [id, nextPlugin] of desired.entries()) {
        if (managed.get(id) !== nextPlugin) {
          if (failedPlugins.has(nextPlugin)) {
            continue;
          }
          try {
            const result = registry.register(nextPlugin);
            if (result.ok) {
              managed.set(id, nextPlugin);
            } else {
              failedPlugins.add(nextPlugin);
              if (result.error && !seenPluginErrorsRef.current.has(result.error)) {
                seenPluginErrorsRef.current.add(result.error);
                emitError({
                  source: 'plugin',
                  code: result.error.code,
                  message: result.error.message,
                  cause: result.error.error,
                });
              }
            }
          } catch (err) {
            failedPlugins.add(nextPlugin);
            emitError(normalizeError('plugin', err));
          }
        }
      }
    }, [plugins]);

    // Unmount cleanup for managed plugins (captures registry during mount because React nulls refs before effect cleanup).
    useEffect(() => {
      const registry = elementRef.current?.plugins ?? null;
      return () => {
        const managed = managedPluginsRef.current;
        if (registry) {
          for (const id of [...managed.keys()].reverse()) {
            registry.unregister(id);
          }
        }
        managed.clear();
        failedPluginsRef.current = new WeakSet();
      };
    }, []);

    // 6. Optional LAN / SyncAdapterPlugin collaboration lifecycle.
    const collabKey = serializeCollabPrimitiveKey(collab);
    const {
      pluginRef: collabPluginRef,
      sessionRef: collabSessionRef,
      adapterRef: collabAdapterRef,
      wsCtorRef: collabWsCtorRef,
      wsFactoryRef: collabWsFactoryRef,
    } = getCollabObjectDeps(collab);

    useEffect(() => {
      const el = elementRef.current;
      const activeCollab = latestCollabRef.current;
      if (!el || !activeCollab) {
        store.resetCollab();
        return;
      }

      // Case A: Caller passed a `SyncAdapterPlugin` directly -> register & manage lifecycle.
      if (isSyncAdapterPlugin(activeCollab)) {
        const registry = el.plugins;
        if (!registry) return;

        let registeredByUs = false;
        try {
          if (!registry.has(activeCollab.id)) {
            const res = registry.register(activeCollab);
            if (res.ok) {
              registeredByUs = true;
            } else if (res.error && !seenPluginErrorsRef.current.has(res.error)) {
              seenPluginErrorsRef.current.add(res.error);
              emitError({
                source: 'collab',
                code: res.error.code,
                message: res.error.message,
                cause: res.error.error,
              });
            }
          }
        } catch (err) {
          emitError(normalizeError('collab', err));
        }

        return () => {
          if (registeredByUs) {
            registry.unregister(activeCollab.id);
          }
        };
      }

      // Case B: Caller passed `LanCollabOptions` -> attach session & connect with clean teardown.
      let cancelled = false;
      let detachFromElement: (() => void) | null = null;
      let unsubSession: (() => void) | null = null;
      let activeSession: SyncAdapterSession | null = null;
      let ownsSession = false;
      let initiatedConnect = false;

      const sessionConfig: SyncSessionConfig = {
        endpointUrl: activeCollab.endpointUrl,
        roomId: activeCollab.roomId,
        displayName: activeCollab.displayName,
        ...(activeCollab.auth ? { auth: activeCollab.auth } : {}),
        ...(activeCollab.reconnect ? { reconnect: activeCollab.reconnect } : {}),
      };

      const startCollab = async (): Promise<void> => {
        let session: SyncAdapterSession | null = null;

        if (activeCollab.session) {
          session = activeCollab.session;
          ownsSession = false;
        } else if (activeCollab.adapter) {
          session = activeCollab.adapter.createSession(sessionConfig);
          ownsSession = true;
        } else {
          const protocolId = activeCollab.protocolId ?? DEFAULT_LAN_PROTOCOL_ID;
          const fromRegistry = el.plugins?.createSyncSession(protocolId, sessionConfig) ?? null;
          if (fromRegistry) {
            session = fromRegistry;
            ownsSession = true;
          } else {
            let mod: DynamicCollabModule;
            try {
              const pkgName = '@rspreadsheet/collab';
              mod = (await import(pkgName)) as DynamicCollabModule;
            } catch (err) {
              if (!cancelled) {
                const normalized = normalizeError(
                  'collab',
                  new Error(
                    `Optional package "@rspreadsheet/collab" is required for LAN collaboration: ${err instanceof Error ? err.message : String(err)}`,
                  ),
                  'COLLAB_MODULE_UNAVAILABLE',
                  false,
                );
                if (store.setCollabState('error')) {
                  callbacksRef.current.onCollabStateChange?.('error');
                }
                emitError(normalized);
              }
              return;
            }
            if (cancelled) return;
            if (typeof mod.LanCollabClient !== 'function') {
              emitError(
                normalizeError(
                  'collab',
                  new Error('"@rspreadsheet/collab" does not export LanCollabClient.'),
                  'COLLAB_MODULE_INVALID',
                  false,
                ),
              );
              return;
            }

            const clientOptions: Record<string, unknown> = {};
            if (activeCollab.presenceIntervalMs !== undefined) {
              clientOptions['presenceIntervalMs'] = activeCollab.presenceIntervalMs;
            }
            if (activeCollab.presenceStaleTimeoutMs !== undefined) {
              clientOptions['presenceStaleTimeoutMs'] = activeCollab.presenceStaleTimeoutMs;
            }
            if (activeCollab.handshakeTimeoutMs !== undefined) {
              clientOptions['handshakeTimeoutMs'] = activeCollab.handshakeTimeoutMs;
            }
            if (activeCollab.maxFrameBytes !== undefined) {
              clientOptions['maxFrameBytes'] = activeCollab.maxFrameBytes;
            }
            if (activeCollab.WebSocket !== undefined) {
              clientOptions['WebSocket'] = activeCollab.WebSocket;
            }
            if (activeCollab.webSocketFactory !== undefined) {
              clientOptions['webSocketFactory'] = activeCollab.webSocketFactory;
            }

            session = new mod.LanCollabClient(sessionConfig, clientOptions);
            ownsSession = true;
          }
        }

        if (cancelled) {
          if (ownsSession && session) {
            const disposable = session as SyncAdapterSession & { dispose?: () => Promise<void> | void };
            void Promise.resolve(
              disposable.dispose ? disposable.dispose() : session.disconnect(),
            ).catch(() => {});
          }
          return;
        }

        // Wait for any in-flight async `disconnect()` from a previous cleanup (e.g. React StrictMode)
        // before subscribing, attaching, or calling `connect()`.
        while (session && PENDING_SESSION_DISCONNECTS.has(session)) {
          await PENDING_SESSION_DISCONNECTS.get(session);
          if (cancelled) {
            if (ownsSession) {
              const disposable = session as SyncAdapterSession & {
                dispose?: () => Promise<void> | void;
              };
              void Promise.resolve(
                disposable.dispose ? disposable.dispose() : session.disconnect(),
              ).catch(() => {});
            }
            return;
          }
        }

        activeSession = session;

        unsubSession = session.subscribe({
          onStateChange: (nextState: SyncConnectionState) => {
            if (cancelled) return;
            if (store.setCollabState(nextState)) {
              callbacksRef.current.onCollabStateChange?.(nextState);
            }
          },
          onWelcome: (info) => {
            if (cancelled) return;
            if (store.setCollabPeers(info.activePeers)) {
              callbacksRef.current.onPresenceChange?.(info.activePeers);
            }
          },
          onPresence: (peers) => {
            if (cancelled) return;
            if (store.setCollabPeers(peers)) {
              callbacksRef.current.onPresenceChange?.(peers);
            }
          },
          onError: (syncErr) => {
            if (cancelled) return;
            emitError({
              source: 'collab',
              code: syncErr.code,
              message: syncErr.message,
              retryable: syncErr.retryable,
              cause: syncErr,
            });
          },
        });

        detachFromElement = el.attachCollabSession(session, activeCollab.displayName);

        if (store.setCollabState(session.state)) {
          callbacksRef.current.onCollabStateChange?.(session.state);
        }

        if (activeCollab.autoConnect !== false && session.state === 'disconnected') {
          initiatedConnect = true;
          const sv = el.backend ? el.backend.collabStateVector() : new Uint8Array(0);
          try {
            await session.connect(sv);
          } catch (err) {
            if (!cancelled) {
              emitError(normalizeError('collab', err));
            }
          }
        }
      };

      void startCollab().catch((err: unknown) => {
        if (!cancelled) {
          emitError(normalizeError('collab', err));
        }
      });

      return () => {
        cancelled = true;
        unsubSession?.();
        unsubSession = null;
        detachFromElement?.();
        detachFromElement = null;
        if (activeSession) {
          const sessionToDisconnect = activeSession;
          activeSession = null;
          const disposable = sessionToDisconnect as SyncAdapterSession & {
            dispose?: () => Promise<void> | void;
          };
          if (ownsSession || initiatedConnect) {
            const disconnectTask = Promise.resolve(
              ownsSession && disposable.dispose
                ? disposable.dispose()
                : sessionToDisconnect.disconnect(),
            )
              .catch(() => {})
              .finally(() => {
                if (PENDING_SESSION_DISCONNECTS.get(sessionToDisconnect) === disconnectTask) {
                  PENDING_SESSION_DISCONNECTS.delete(sessionToDisconnect);
                }
              });
            PENDING_SESSION_DISCONNECTS.set(sessionToDisconnect, disconnectTask);
          }
        }
        const hadNonDefaultState = store.getCollabStatus().state !== 'disconnected';
        store.resetCollab();
        if (hadNonDefaultState) {
          callbacksRef.current.onCollabStateChange?.('disconnected');
        }
      };
    }, [
      backend,
      collabKey,
      collabPluginRef,
      collabSessionRef,
      collabAdapterRef,
      collabWsCtorRef,
      collabWsFactoryRef,
      store,
    ]);

    // 7. Fire `onReady` after backend, attributes, plugins, and listeners are initialized.
    useEffect(() => {
      if (!elementRef.current) return;
      callbacksRef.current.onReady?.(handle);
    }, [handle]);

    const hostProps: Record<string, unknown> = {
      ref: elementRef,
    };
    if (className !== undefined) hostProps['class'] = className;
    if (style !== undefined) hostProps['style'] = style;
    if (theme !== undefined) hostProps['theme'] = theme;
    if (mode !== undefined) hostProps['mode'] = mode;
    if (locale !== undefined) hostProps['locale'] = locale;
    if (compactToolbar) hostProps['compact-toolbar'] = '';
    if (readOnly) hostProps['readonly'] = '';

    return <RSpreadsheetTag {...hostProps} />;
  },
);

RSpreadsheet.displayName = 'RSpreadsheet';
