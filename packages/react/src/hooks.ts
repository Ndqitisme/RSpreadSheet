/**
 * @rspreadsheet/react — Convenience Hooks (`useRSpreadsheet`, `useSheetSelection`, `useSheetCollabStatus`)
 * Licensed under MIT OR Apache-2.0.
 */

import { useEffect, useMemo, useRef, useState, type RefObject } from 'react';
import {
  EMPTY_UNSUPPORTED_CONTENT_REPORT,
  type ThemePreference,
  type UnsupportedContentReport,
} from '@rspreadsheet/core';
import {
  EMPTY_COLLAB_STATUS,
  EMPTY_SELECTION_STATE,
  getHandleProxyRef,
  getHandleStore,
  getRefMountHub,
  registerHandleProxyRef,
  registerRefMountHub,
  type RefMountHub,
} from './bridge.js';
import type {
  RSpreadsheetHandle,
  SheetCollabStatus,
  SheetSelectionState,
  UseRSpreadsheetResult,
} from './types.js';

function createNotifyingHandleRef(): RefObject<RSpreadsheetHandle | null> {
  let currentHandle: RSpreadsheetHandle | null = null;
  const listeners = new Set<(handle: RSpreadsheetHandle | null) => void>();

  const refObj = {
    get current(): RSpreadsheetHandle | null {
      return currentHandle;
    },
    set current(next: RSpreadsheetHandle | null) {
      if (currentHandle === next) return;
      currentHandle = next;
      for (const listener of [...listeners]) {
        listener(next);
      }
    },
  };

  registerRefMountHub(refObj, {
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  });

  return refObj;
}

/**
 * Returns a stable `{ ref, api }` pair to pass to `<RSpreadsheet ref={ref} />`
 * and call imperative methods without null-checking `ref.current` at every call site.
 */
export function useRSpreadsheet(): UseRSpreadsheetResult {
  const notifyingRefHolder = useRef<RefObject<RSpreadsheetHandle | null> | null>(null);
  if (notifyingRefHolder.current === null) {
    notifyingRefHolder.current = createNotifyingHandleRef();
  }
  const ref = notifyingRefHolder.current;

  const api = useMemo<RSpreadsheetHandle>(() => {
    const wrapper: RSpreadsheetHandle = {
      async loadBytes(bytes: Uint8Array | ArrayBuffer, recalculate?: boolean): Promise<void> {
        const target = ref.current;
        if (!target) {
          throw new Error('RSpreadsheet is not mounted yet.');
        }
        return target.loadBytes(bytes, recalculate);
      },
      async saveXlsx(): Promise<Uint8Array> {
        const target = ref.current;
        if (!target) {
          throw new Error('RSpreadsheet is not mounted yet.');
        }
        const hostEl = target.getElement() as
          | (ReturnType<RSpreadsheetHandle['getElement']> & {
              commitActiveEdit?: (options?: { keepEditing?: boolean }) => boolean;
            })
          | null;
        if (hostEl?.commitActiveEdit?.({ keepEditing: true }) === false) {
          throw new Error(
            'Cannot save while the active cell edit contains an invalid formula or fails data validation.',
          );
        }
        return target.saveXlsx();
      },
      async saveCsv(sheetIdx?: number, delimiter?: number, utf8Bom?: boolean): Promise<Uint8Array> {
        const target = ref.current;
        if (!target) {
          throw new Error('RSpreadsheet is not mounted yet.');
        }
        const hostEl = target.getElement() as
          | (ReturnType<RSpreadsheetHandle['getElement']> & {
              commitActiveEdit?: (options?: { keepEditing?: boolean }) => boolean;
            })
          | null;
        if (hostEl?.commitActiveEdit?.({ keepEditing: true }) === false) {
          throw new Error(
            'Cannot save while the active cell edit contains an invalid formula or fails data validation.',
          );
        }
        return target.saveCsv(sheetIdx, delimiter, utf8Bom);
      },
      getUnsupportedContent(): UnsupportedContentReport {
        return ref.current?.getUnsupportedContent() ?? EMPTY_UNSUPPORTED_CONTENT_REPORT;
      },
      setCellInput(sheet: number, row: number, col: number, input: string, nowMs?: number): void {
        ref.current?.setCellInput(sheet, row, col, input, nowMs);
      },
      undo(nowMs?: number): boolean {
        return ref.current?.undo(nowMs) ?? false;
      },
      redo(nowMs?: number): boolean {
        return ref.current?.redo(nowMs) ?? false;
      },
      openPrintPreview(): void {
        ref.current?.openPrintPreview();
      },
      setTheme(theme: ThemePreference): void {
        ref.current?.setTheme(theme);
      },
      setAnimationsPaused(paused: boolean): void {
        ref.current?.setAnimationsPaused(paused);
      },
      getElement() {
        return ref.current?.getElement() ?? null;
      },
      getRegistry() {
        return ref.current?.getRegistry() ?? null;
      },
    };
    registerHandleProxyRef(wrapper, ref);
    return wrapper;
  }, [ref]);

  return useMemo<UseRSpreadsheetResult>(() => ({ ref, api }), [ref, api]);
}

type HandleRefInput = RefObject<RSpreadsheetHandle | null> | RSpreadsheetHandle | null | undefined;

function resolveHandleAndHub(input: HandleRefInput): {
  readonly handle: RSpreadsheetHandle | null;
  readonly hub: RefMountHub | null;
} {
  if (!input) {
    return { handle: null, hub: null };
  }
  if ('current' in input) {
    return { handle: input.current, hub: getRefMountHub(input) };
  }
  const linkedRef = getHandleProxyRef(input);
  if (linkedRef) {
    return { handle: linkedRef.current, hub: getRefMountHub(linkedRef) };
  }
  return { handle: input, hub: null };
}

/**
 * Subscribes reactively to active cell, selection ranges, and sheet metadata
 * for the `<RSpreadsheet ref={ref} />` instance. Accepts `ref`, `api` from
 * `useRSpreadsheet()`, or a direct `RSpreadsheetHandle`. SSR-safe.
 */
export function useSheetSelection(ref: HandleRefInput): SheetSelectionState {
  const [selection, setSelection] = useState<SheetSelectionState>(() => {
    const store = getHandleStore(resolveHandleAndHub(ref).handle);
    return store ? store.getSelection() : EMPTY_SELECTION_STATE;
  });

  const boundHandleRef = useRef<RSpreadsheetHandle | null>(null);
  const unsubStoreRef = useRef<(() => void) | null>(null);

  const bindHandle = (handle: RSpreadsheetHandle | null): void => {
    if (boundHandleRef.current === handle) return;
    boundHandleRef.current = handle;
    unsubStoreRef.current?.();
    unsubStoreRef.current = null;

    const store = getHandleStore(handle);
    if (!store) {
      setSelection(EMPTY_SELECTION_STATE);
      return;
    }

    setSelection(store.getSelection());
    unsubStoreRef.current = store.subscribeSelection((next) => {
      setSelection(next);
    });
  };

  // Sync handle changes on every commit (supports conditional mount with plain `React.useRef`).
  useEffect(() => {
    bindHandle(resolveHandleAndHub(ref).handle);
  });

  // Subscribe to `useRSpreadsheet()` mount hub and clean up on unmount or ref identity change.
  useEffect(() => {
    const resolved = resolveHandleAndHub(ref);
    bindHandle(resolved.handle);
    const unsubMount = resolved.hub?.subscribe((nextHandle) => {
      bindHandle(nextHandle);
    });

    return () => {
      unsubMount?.();
      unsubStoreRef.current?.();
      unsubStoreRef.current = null;
      boundHandleRef.current = null;
    };
  }, [ref]);

  return selection;
}

/**
 * Subscribes reactively to LAN/SyncAdapter collaboration state, active peers,
 * and last collaboration error for `<RSpreadsheet ref={ref} />`. Accepts `ref`,
 * `api` from `useRSpreadsheet()`, or a direct `RSpreadsheetHandle`. SSR-safe.
 */
export function useSheetCollabStatus(ref: HandleRefInput): SheetCollabStatus {
  const [status, setStatus] = useState<SheetCollabStatus>(() => {
    const store = getHandleStore(resolveHandleAndHub(ref).handle);
    return store ? store.getCollabStatus() : EMPTY_COLLAB_STATUS;
  });

  const boundHandleRef = useRef<RSpreadsheetHandle | null>(null);
  const unsubStoreRef = useRef<(() => void) | null>(null);

  const bindHandle = (handle: RSpreadsheetHandle | null): void => {
    if (boundHandleRef.current === handle) return;
    boundHandleRef.current = handle;
    unsubStoreRef.current?.();
    unsubStoreRef.current = null;

    const store = getHandleStore(handle);
    if (!store) {
      setStatus(EMPTY_COLLAB_STATUS);
      return;
    }

    setStatus(store.getCollabStatus());
    unsubStoreRef.current = store.subscribeCollabStatus((next) => {
      setStatus(next);
    });
  };

  // Sync handle changes on every commit (supports conditional mount with plain `React.useRef`).
  useEffect(() => {
    bindHandle(resolveHandleAndHub(ref).handle);
  });

  // Subscribe to `useRSpreadsheet()` mount hub and clean up on unmount or ref identity change.
  useEffect(() => {
    const resolved = resolveHandleAndHub(ref);
    bindHandle(resolved.handle);
    const unsubMount = resolved.hub?.subscribe((nextHandle) => {
      bindHandle(nextHandle);
    });

    return () => {
      unsubMount?.();
      unsubStoreRef.current?.();
      unsubStoreRef.current = null;
      boundHandleRef.current = null;
    };
  }, [ref]);

  return status;
}
