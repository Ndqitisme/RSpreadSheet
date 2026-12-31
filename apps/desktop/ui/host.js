/** Calls to the native host, and the WebAssembly engine every tab runs on. */

import {
  EmptyPlaceholderBackend,
  WORKBOOK_TEMPLATES,
  WasmBackendAdapter,
  pickLocalizedTemplateText,
} from '@rspreadsheet/core';
import { base64ToUint8, uint8ToBase64 } from './util.js';

const nativeIpc = window.ipc ?? null;
export const webview = window.chrome?.webview ?? null;
export const isNativeDesktopHost = Boolean(nativeIpc && typeof nativeIpc.postMessage === 'function');

let rpcSeq = 0;
export const pendingRequests = new Map();

/**
 * Calls a JSON-RPC method on the Rust `IpcRouter`.
 * IMPORTANT: `wry` on Windows reads `TryGetWebMessageAsString`, so we MUST always pass a JSON string!
 */
export function callHostRpc(method, params = {}, timeoutMs = 30000) {
  if (!isNativeDesktopHost) {
    const err = new Error('Native Desktop IPC channel is unavailable.');
    err.code = 'IPC_OFFLINE';
    return Promise.reject(err);
  }
  rpcSeq += 1;
  const requestId = `req-${rpcSeq}`;
  const payload = JSON.stringify({ requestId, method, params });

  return new Promise((resolve, reject) => {
    const timer =
      timeoutMs > 0
        ? setTimeout(() => {
            if (pendingRequests.delete(requestId)) {
              const err = new Error(`IPC timeout for ${method}`);
              err.code = 'IPC_TIMEOUT';
              err.details = { method };
              reject(err);
            }
          }, timeoutMs)
        : null;

    pendingRequests.set(requestId, { resolve, reject, timer });
    nativeIpc.postMessage(payload);
  });
}

let cachedDesktopWasmBinding = null;
let desktopWasmBindingPromise = null;
let desktopPerTabWasmReady = false;

function createDesktopXlsLazyLoader() {
  // Legacy `.xls` BIFF8/BIFF5 conversion runs in native Rust (`rspreadsheet-io-xls`) on Desktop
  // and falls back to the lazy `@rspreadsheet/wasm-xls` WASM chunk for browser LAN colleagues.
  return async (ole2Bytes) => {
    if (isNativeDesktopHost) {
      const res = await callHostRpc('file.convertXlsBase64', {
        base64: uint8ToBase64(ole2Bytes),
      });
      return {
        kind: 'xlsx-bytes',
        bytes: base64ToUint8(res.xlsxBase64),
      };
    }
    const xlsMod = await import('@rspreadsheet/wasm-xls');
    if (typeof xlsMod.default === 'function') {
      await xlsMod.default();
    }
    if (typeof xlsMod.convertXlsToXlsx === 'function') {
      const bytes = await xlsMod.convertXlsToXlsx(ole2Bytes);
      return { kind: 'xlsx-bytes', bytes };
    }
    if (typeof xlsMod.decodeXlsSheetsTsv === 'function') {
      const sheets = await xlsMod.decodeXlsSheetsTsv(ole2Bytes);
      return { kind: 'sheets-tsv', sheets };
    }
    const xlsErr = new Error('Legacy .xls decoder unavailable');
    xlsErr.code = 'XLS_LOADER_FAILED';
    throw xlsErr;
  };
}

let cachedDesktopWasmPkg = null;

async function ensureDesktopWasmPkg() {
  if (!cachedDesktopWasmPkg) {
    cachedDesktopWasmPkg = await import('@rspreadsheet/wasm');
  }
  return cachedDesktopWasmPkg;
}

async function ensureDesktopWasmBinding() {
  if (cachedDesktopWasmBinding && !cachedDesktopWasmBinding.isStale?.()) {
    return cachedDesktopWasmBinding;
  }
  if (!desktopWasmBindingPromise) {
    desktopWasmBindingPromise = (async () => {
      const wasmMod = await ensureDesktopWasmPkg();
      const initOut = typeof wasmMod?.default === 'function' ? await wasmMod.default() : null;
      const memory = wasmMod?.memory ?? initOut?.memory ?? null;
      if (!wasmMod?.WorkbookEngine || !memory) {
        return null;
      }
      cachedDesktopWasmBinding = {
        WorkbookEngine: wasmMod.WorkbookEngine,
        WorkbookLoadSession: wasmMod.WorkbookLoadSession,
        memory,
        ...(typeof wasmMod.isStale === 'function' ? { isStale: wasmMod.isStale } : {}),
      };
      return cachedDesktopWasmBinding;
    })()
      .catch(() => null)
      .finally(() => {
        desktopWasmBindingPromise = null;
      });
  }
  return desktopWasmBindingPromise;
}

/** Whether every tab can have an engine of its own. */
export function canManagePerTabWasmSessions() {
  return (
    desktopPerTabWasmReady ||
    Boolean(cachedDesktopWasmBinding && !cachedDesktopWasmBinding.isStale?.())
  );
}

export async function ensurePerTabWasmSupport() {
  if (canManagePerTabWasmSessions()) return true;
  const binding = await ensureDesktopWasmBinding();
  if (!binding) return false;
  desktopPerTabWasmReady = true;
  return true;
}

export function isDesktopWasmLoaded() {
  return Boolean(desktopPerTabWasmReady || cachedDesktopWasmPkg || cachedDesktopWasmBinding);
}

export function createPlaceholderBackend(localeId) {
  return typeof EmptyPlaceholderBackend === 'function'
    ? new EmptyPlaceholderBackend({ localeId, mode: 'sheet' })
    : null;
}

export function listWorkbookTemplates() {
  return typeof WORKBOOK_TEMPLATES !== 'undefined' && Array.isArray(WORKBOOK_TEMPLATES)
    ? WORKBOOK_TEMPLATES
    : [];
}

export function resolveLocalizedTemplateCopy(copy, localeId) {
  if (typeof pickLocalizedTemplateText === 'function') {
    return pickLocalizedTemplateText(copy, localeId);
  }
  if (typeof copy === 'string') return copy;
  if (!copy || typeof copy !== 'object') return '';
  if (localeId === 'zh-CN') return copy.zh || copy.en || copy.vi || '';
  if (localeId === 'en-US') return copy.en || copy.vi || '';
  return copy.vi || copy.en || '';
}

export async function createDesktopWasmBackend(localeId) {
  try {
    const wasmMod = await ensureDesktopWasmPkg();
    const binding =
      typeof wasmMod?.createIsolatedWasmModule === 'function'
        ? await wasmMod.createIsolatedWasmModule()
        : await ensureDesktopWasmBinding();
    if (!binding) {
      return null;
    }
    desktopPerTabWasmReady = true;
    const adapter = new WasmBackendAdapter({
      localeId,
      wasmModule: binding,
      xlsLazyLoader: createDesktopXlsLazyLoader(),
    });
    await adapter.init();
    return adapter;
  } catch {
    return null;
  }
}
