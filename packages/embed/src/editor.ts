/**
 * `@rspreadsheet/embed` — Single-`<script>` Embeddable Spreadsheet Editor (`RSpreadsheetEditor.init`).
 *
 * Wraps `<r-spreadsheet>` (`@rspreadsheet/core`) + full `@rspreadsheet/wasm` (506 Excel 365
 * formulas, lossless `.xlsx` export, Shadow DOM CSS isolation, plain-HTTP Ctrl+C/Ctrl+V) behind
 * a simple imperative API designed for legacy jQuery / Bootstrap 3 / Vue 2 host pages.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  EMPTY_UNSUPPORTED_CONTENT_REPORT,
  RSpreadsheetElement,
  WasmBackendAdapter,
  defineSpreadsheetElement,
  formatUnsupportedContentItems,
  getChromeMessages,
  isOle2MagicBytes,
  isZipMagicBytes,
  loadLocalePack,
  normalizeSupportedLocale,
  normalizeUnsupportedContentReport,
  resolveInitialLocale,
  type SupportedLocaleId,
  type UnsupportedContentReport,
} from '@rspreadsheet/core';
import { resolveContainerElement } from '@rspreadsheet/viewer/wasm-utils';
import {
  CodedEditorError,
  MAX_EDITOR_INPUT_BYTES,
  initEditorWasm,
  isWasmTrapError,
  lazyConvertXlsToXlsx,
  resetEditorWasmRuntime,
} from './editor-wasm-loader.js';
import {
  editorErrorMessage,
  editorReasonMessage,
  type EditorErrorReason,
} from './error-messages.js';
import type {
  EditorError,
  EditorErrorCode,
  EditorEventMap,
  EditorInstance,
  EditorLocale,
  EditorOptions,
  EditorSaveOptions,
  EditorSaveWarningDecision,
  EditorSaveWarningEvent,
  EditorSource,
  EditorTheme,
} from './types.js';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/**
 * Thrown by `saveBlob()` / `saveBytes()` when the user (or host `saveWarning` handler) cancels
 * an overwrite save after being warned about unsupported `.xlsx` content.
 * Hosts should distinguish this from save errors via `RSpreadsheetEditor.isSaveCancelled(err)`.
 */
export class SaveCancelledError extends CodedEditorError {
  readonly cancelled = true as const;
  readonly report: UnsupportedContentReport;
  readonly reason: 'cancel' | 'save-as';

  constructor(
    message: string,
    report: UnsupportedContentReport = EMPTY_UNSUPPORTED_CONTENT_REPORT,
    reason: 'cancel' | 'save-as' = 'cancel',
  ) {
    super('SAVE_CANCELLED', message);
    this.name = 'SaveCancelledError';
    this.report = report;
    this.reason = reason;
  }
}

/** Returns `true` when `err` represents a user-cancelled save warning (not an operational error). */
export function isSaveCancelled(err: unknown): err is SaveCancelledError {
  if (err instanceof SaveCancelledError) return true;
  if (!err || typeof err !== 'object') return false;
  const rec = err as { code?: unknown; cancelled?: unknown };
  return rec.code === 'SAVE_CANCELLED' || rec.cancelled === true;
}

function normalizeLocaleId(raw?: EditorLocale): SupportedLocaleId {
  return resolveInitialLocale(raw);
}

function normalizeTheme(raw?: EditorTheme): EditorTheme {
  if (raw === 'dark' || raw === 'auto') return raw;
  return 'light';
}

function indexOfBytes(haystack: Uint8Array, needle: readonly number[]): number {
  const limit = haystack.byteLength - needle.length;
  if (limit < 0 || needle.length === 0) return -1;
  const first = needle[0]!;
  outer: for (let i = 0; i <= limit; i++) {
    if (haystack[i] !== first) continue;
    for (let j = 1; j < needle.length; j++) {
      if (haystack[i + j] !== needle[j]) continue outer;
    }
    return i;
  }
  return -1;
}

function hasEncryptedOle2Marker(bytes: Uint8Array): boolean {
  if (!isOle2MagicBytes(bytes)) return false;
  // UTF-16LE "EncryptedPackage" and "EncryptionInfo"
  const encPkg = [
    0x45, 0x00, 0x6e, 0x00, 0x63, 0x00, 0x72, 0x00, 0x79, 0x00, 0x70, 0x00, 0x74, 0x00, 0x65, 0x00,
    0x64, 0x00, 0x50, 0x00, 0x61, 0x00, 0x63, 0x00, 0x6b, 0x00, 0x61, 0x00, 0x67, 0x00, 0x65, 0x00,
  ];
  const encInfo = [
    0x45, 0x00, 0x6e, 0x00, 0x63, 0x00, 0x72, 0x00, 0x79, 0x00, 0x70, 0x00, 0x74, 0x00, 0x69, 0x00,
    0x6f, 0x00, 0x6e, 0x00, 0x49, 0x00, 0x6e, 0x00, 0x66, 0x00, 0x6f, 0x00,
  ];
  const scanLen = Math.min(bytes.byteLength, 4 * 1024 * 1024);
  const head = scanLen === bytes.byteLength ? bytes : bytes.subarray(0, scanLen);
  if (indexOfBytes(head, encPkg) >= 0 || indexOfBytes(head, encInfo) >= 0) {
    return true;
  }
  if (bytes.byteLength > scanLen) {
    const tail = bytes.subarray(bytes.byteLength - 65536);
    if (indexOfBytes(tail, encPkg) >= 0 || indexOfBytes(tail, encInfo) >= 0) {
      return true;
    }
  }
  return false;
}

/** Rejects clearly non-spreadsheet binary files (PDF, PNG, JPEG, GIF, NUL-bearing binaries) before CSV fallback. */
function isUnsupportedBinaryFormat(bytes: Uint8Array): boolean {
  if (isZipMagicBytes(bytes) || isOle2MagicBytes(bytes)) return false;
  // %PDF-
  if (
    bytes.byteLength >= 5 &&
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  ) {
    return true;
  }
  // PNG (\x89PNG), JPEG (\xff\xd8\xff), GIF (GIF8), GZIP (\x1f\x8b), ELF (\x7fELF)
  if (
    bytes.byteLength >= 4 &&
    ((bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) ||
      (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) ||
      (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) ||
      (bytes[0] === 0x1f && bytes[1] === 0x8b) ||
      (bytes[0] === 0x7f && bytes[1] === 0x45 && bytes[2] === 0x4c && bytes[3] === 0x46))
  ) {
    return true;
  }
  // Any NUL byte in the first 4 KiB signals a non-UTF-8 binary payload (not CSV/TSV text).
  const checkLen = Math.min(bytes.byteLength, 4096);
  for (let i = 0; i < checkLen; i++) {
    if (bytes[i] === 0x00) return true;
  }
  return false;
}

function classifyError(err: unknown, locale: SupportedLocaleId): EditorError {
  if (isWasmTrapError(err)) {
    return {
      code: 'WASM_TRAPPED',
      message: editorErrorMessage('WASM_TRAPPED', locale),
      cause: err instanceof CodedEditorError ? (err.cause ?? err) : err,
    };
  }
  if (err instanceof CodedEditorError) {
    return {
      code: err.code,
      message: editorErrorMessage(err.code, locale, err.message),
      cause: err.cause ?? err,
    };
  }
  const rawCode =
    err && typeof err === 'object' && 'code' in err ? String((err as { code?: unknown }).code) : '';
  const rawMsg = err instanceof Error ? err.message : String(err ?? '');

  let code: EditorErrorCode = 'EDITOR_ERROR';
  if (rawCode === 'WASM_INPUT_TOO_LARGE' || rawCode === 'FILE_TOO_LARGE') {
    code = 'FILE_TOO_LARGE';
  } else if (
    rawCode === 'WASM_DECOMPRESSION_LIMIT' ||
    /ZIP decompression limit/i.test(rawMsg)
  ) {
    code = 'BUDGET_EXCEEDED';
  } else if (rawCode === 'WASM_LOAD_FAILED') {
    code = 'WASM_LOAD_FAILED';
  } else if (/encrypted|password/i.test(rawMsg)) {
    code = 'ENCRYPTED_FILE';
  } else if (/invalid zip|corrupt|end of central directory|missing required part/i.test(rawMsg)) {
    code = 'CORRUPT_ZIP';
  } else if (/non-utf-8|text encoding error/i.test(rawMsg)) {
    code = 'UNSUPPORTED_FORMAT';
  }

  return {
    code,
    message: editorErrorMessage(code, locale, rawMsg),
    cause: err,
  };
}

async function normalizeEditorSource(
  source: EditorSource,
  fetchImpl?: typeof fetch,
): Promise<Uint8Array> {
  if (source instanceof Uint8Array) {
    return source;
  }
  if (source instanceof ArrayBuffer) {
    return new Uint8Array(source);
  }
  if (ArrayBuffer.isView(source)) {
    return new Uint8Array(source.buffer, source.byteOffset, source.byteLength);
  }
  if (typeof Blob !== 'undefined' && source instanceof Blob) {
    return new Uint8Array(await source.arrayBuffer());
  }
  if (typeof source === 'string' && source.trim().length > 0) {
    const fetcher = fetchImpl ?? globalThis.fetch;
    if (typeof fetcher !== 'function') {
      throw new CodedEditorError('FETCH_FAILED', 'Fetch API is unavailable.');
    }
    let resp: Response;
    try {
      resp = await fetcher(source);
    } catch (err) {
      throw new CodedEditorError('FETCH_FAILED', `Network error fetching ${source}`, err);
    }
    if (!resp.ok) {
      throw new CodedEditorError('FETCH_FAILED', `HTTP ${resp.status} fetching ${source}`);
    }
    return new Uint8Array(await resp.arrayBuffer());
  }
  throw new CodedEditorError('INVALID_SOURCE', 'Unsupported workbook source type.');
}

/**
 * Mounts an independent, full-featured `<r-spreadsheet>` editor inside `container`, with CSS
 * isolated via Shadow DOM, host-app toolbar actions hidden (`hide-app-actions` + `flat`),
 * plain-HTTP Ctrl+C/Ctrl+V support, and clean WASM memory teardown on `destroy()`.
 */
export function init(
  container: string | HTMLElement,
  options: EditorOptions = {},
): EditorInstance {
  const hostContainer = resolveContainerElement(container, 'RSpreadsheetEditor');
  defineSpreadsheetElement('r-spreadsheet');

  let locale: SupportedLocaleId = normalizeLocaleId(options.locale);
  let theme: EditorTheme = normalizeTheme(options.theme);
  let undoCursor = 0;
  let cleanCursor: number | null = 0;
  let pendingSheetMutation = false;
  let savedViewFlagsSnapshot = '';
  let lastKnownViewFlagsSnapshot = '';
  let hasLoadedWorkbook = false;
  let activeLoadGen: number | null = null;
  let destroyed = false;
  let loadGeneration = 0;
  let internalSavePromptActive = false;
  const destroyWaiters = new Set<() => void>();

  const snapshotViewFlags = (): string => {
    if (destroyed) return savedViewFlagsSnapshot;
    try {
      const sheets = backend.listSheets();
      return sheets
        .map((s) => {
          const flags = backend.getSheetViewFlags(s.index);
          return `${s.id}:${flags.showGridlines ? 1 : 0}:${flags.showFormulas ? 1 : 0}`;
        })
        .join('|');
    } catch {
      return savedViewFlagsSnapshot;
    }
  };

  const hasUncommittedEditDraft = (): boolean => {
    if (destroyed) return false;
    return el.hasUncommittedEditChanges();
  };

  const isDirtyNow = (): boolean =>
    pendingSheetMutation ||
    cleanCursor === null ||
    undoCursor !== cleanCursor ||
    hasUncommittedEditDraft() ||
    (hasLoadedWorkbook && snapshotViewFlags() !== savedViewFlagsSnapshot);

  const listeners: { [K in keyof EditorEventMap]: Set<(payload: EditorEventMap[K]) => void> } = {
    change: new Set(),
    error: new Set(),
    saveWarning: new Set(),
  };

  if (options.onChange) listeners.change.add(options.onChange);
  if (options.onError) listeners.error.add(options.onError);
  if (options.onSaveWarning) listeners.saveWarning.add(options.onSaveWarning);

  const invokeHostListener = <T>(fn: (payload: T) => void, payload: T): boolean => {
    try {
      fn(payload);
      return true;
    } catch {
      return false;
    }
  };

  const emit = <K extends keyof EditorEventMap>(event: K, payload: EditorEventMap[K]): void => {
    for (const fn of [...listeners[event]]) {
      invokeHostListener(fn, payload);
    }
  };

  const doc = hostContainer.ownerDocument ?? document;
  const el = doc.createElement('r-spreadsheet') as RSpreadsheetElement;
  el.setAttribute('locale', locale);
  el.setAttribute('theme', theme);
  el.setAttribute('mode', 'sheet');
  el.setAttribute('hide-app-actions', '');
  if (options.isShareLan === true) el.setAttribute('is-share-lan', '');
  el.setAttribute('flat', '');
  el.ribbonCollapsed = options.ribbonCollapsed !== false;
  if (options.ribbonBar) el.ribbonBar = options.ribbonBar;
  // Explicit inline resets prevent inherited Bootstrap 3 / legacy page body styles from bleeding into Shadow DOM.
  el.style.display = 'block';
  el.style.width = '100%';
  el.style.height = '100%';
  el.style.textAlign = 'left';
  el.style.letterSpacing = 'normal';
  el.style.wordSpacing = 'normal';
  el.style.lineHeight = 'normal';
  el.style.fontSize = '13px';

  const wasmOptions = {
    baseUrl: options.baseUrl,
    wasmUrl: options.wasmUrl,
    fetch: options.fetch,
  };

  const xlsLazyLoader = async (ole2Bytes: Uint8Array) => {
    const xlsxBytes = await lazyConvertXlsToXlsx(ole2Bytes, {
      baseUrl: options.baseUrl,
      xlsLoaderUrl: options.xlsLoaderUrl,
      xlsConverter: options.xlsConverter,
    });
    return { kind: 'xlsx-bytes' as const, bytes: xlsxBytes };
  };

  const backend = new WasmBackendAdapter({
    localeId: locale,
    wasmModule: () => initEditorWasm(wasmOptions),
    xlsLazyLoader,
  });

  el.backend = backend;

  const onLocaleChange = (ev: Event): void => {
    if (destroyed) return;
    const detail = (ev as CustomEvent<{ locale?: string } | undefined>).detail;
    if (detail?.locale) {
      locale = normalizeSupportedLocale(detail.locale);
    }
  };
  el.addEventListener('rs-locale-change', onLocaleChange);

  const onCellChange = (ev: Event): void => {
    if (destroyed) return;
    const detail = (
      ev as CustomEvent<{ kind?: string; sheetIndex?: number; undoStep?: boolean } | undefined>
    ).detail;
    if (!detail || detail.kind === 'load') return;
    pendingSheetMutation = false;
    const kind = detail.kind ?? 'cell-input';
    if (kind === 'undo') {
      undoCursor = Math.max(0, undoCursor - 1);
    } else if (kind === 'redo') {
      undoCursor += 1;
    } else if (kind === 'remote-delta') {
      // Non-undoable remote mutations cannot be undone back to the previous clean cursor.
      cleanCursor = null;
    } else if (detail.undoStep !== false) {
      if (cleanCursor !== null && undoCursor < cleanCursor) {
        cleanCursor = null;
      }
      undoCursor += 1;
    }
    if (kind === 'sheet' || kind === 'undo' || kind === 'redo' || kind === 'remote-delta') {
      lastKnownViewFlagsSnapshot = snapshotViewFlags();
    }
    const dirtyNow = isDirtyNow();
    emit('change', {
      kind,
      sheetIndex: typeof detail.sheetIndex === 'number' ? detail.sheetIndex : backend.getActiveSheetIndex(),
      dirty: dirtyNow,
      detail,
    });
  };

  const onSheetChange = (ev: Event): void => {
    if (destroyed) return;
    const detail = (ev as CustomEvent<{ kind?: string; activeSheetIndex?: number } | undefined>).detail;
    if (!detail || detail.kind === 'load' || detail.kind === 'switch') return;
    // Sheet structural mutations also fire `rs-cell-change` (`kind: 'sheet'`) right after this event,
    // which advances `undoCursor` once per Undo step. Mark `pendingSheetMutation` so `dirty` is already
    // accurate during this callback without double-counting `undoCursor`.
    pendingSheetMutation = true;
    lastKnownViewFlagsSnapshot = snapshotViewFlags();
    emit('change', {
      kind: `sheet:${detail.kind ?? 'change'}`,
      sheetIndex: typeof detail.activeSheetIndex === 'number' ? detail.activeSheetIndex : backend.getActiveSheetIndex(),
      dirty: isDirtyNow(),
      detail,
    });
  };

  const onViewChange = (ev: Event): void => {
    if (destroyed || !hasLoadedWorkbook) return;
    const nextSnapshot = snapshotViewFlags();
    if (nextSnapshot === lastKnownViewFlagsSnapshot) return;
    lastKnownViewFlagsSnapshot = nextSnapshot;
    const detail = (ev as CustomEvent<{ sheetIndex?: number } | undefined>).detail;
    emit('change', {
      kind: 'view',
      sheetIndex: typeof detail?.sheetIndex === 'number' ? detail.sheetIndex : backend.getActiveSheetIndex(),
      dirty: isDirtyNow(),
      detail,
    });
  };

  const onError = (ev: Event): void => {
    if (destroyed) return;
    const detail = (
      ev as CustomEvent<
        | {
            source?: string;
            code?: string | number;
            message?: string;
            cause?: unknown;
            rejectedCount?: number;
            localChangeUnsynced?: boolean;
          }
        | undefined
      >
    ).detail;
    // Recoverable user validation rejections (duplicate sheet name, sort across merged cells,
    // invalid external link) are already shown in `<r-spreadsheet>`'s dismissible `.rs-error-banner`
    // and must NOT emit fatal editor teardown errors on `editor.on('error')`.
    if (detail?.source === 'data' && !isWasmTrapError(detail.cause)) {
      return;
    }
    const classified = classifyError(detail?.cause ?? detail ?? new Error('Editor error'), locale);
    if (detail?.source === 'collab' && typeof detail.message === 'string' && detail.message.trim().length > 0) {
      emit('error', {
        ...classified,
        message: detail.message,
        ...(typeof detail.rejectedCount === 'number' ? { rejectedCount: detail.rejectedCount } : {}),
        ...(typeof detail.localChangeUnsynced === 'boolean'
          ? { localChangeUnsynced: detail.localChangeUnsynced }
          : {}),
      });
      return;
    }
    emit('error', classified);
  };

  const onSaveRequest = (ev: Event): void => {
    if (!options.onSave) return;
    ev.preventDefault();
    options.onSave();
  };

  const onSaveWarning = (ev: Event): void => {
    if (destroyed || internalSavePromptActive) return;
    const detail = (
      ev as CustomEvent<{ report?: UnsupportedContentReport; format?: 'xlsx' } | undefined>
    ).detail;
    const report = normalizeUnsupportedContentReport(detail?.report);
    const items = formatUnsupportedContentItems(report, getChromeMessages(locale));
    emit('saveWarning', {
      report,
      format: detail?.format ?? 'xlsx',
      items,
      preventDefault: () => ev.preventDefault(),
      cancel: () => ev.preventDefault(),
      proceed: () => {},
      respondWith: () => ev.preventDefault(),
    });
  };

  el.addEventListener('rs-cell-change', onCellChange);
  el.addEventListener('rs-sheet-change', onSheetChange);
  el.addEventListener('rs-view-change', onViewChange);
  el.addEventListener('rs-error', onError);
  el.addEventListener('rs-save-warning', onSaveWarning);
  el.addEventListener('rs-save-request', onSaveRequest);

  hostContainer.appendChild(el);

  const resize = (): void => {
    if (destroyed) return;
    el.resizeViewport?.();
  };

  const refusal = (code: EditorErrorCode, reason: EditorErrorReason): CodedEditorError =>
    new CodedEditorError(code, editorReasonMessage(reason, locale));

  const load = async (source: EditorSource): Promise<void> => {
    if (destroyed) {
      throw refusal('EDITOR_ERROR', 'DESTROYED');
    }
    const gen = ++loadGeneration;
    activeLoadGen = gen;
    hasLoadedWorkbook = false;
    try {
      const bytes = await normalizeEditorSource(source, options.fetch);
      if (destroyed || gen !== loadGeneration) return;
      if (bytes.byteLength === 0) {
        throw new CodedEditorError('EMPTY_FILE', 'Empty workbook file.');
      }
      if (bytes.byteLength > MAX_EDITOR_INPUT_BYTES) {
        throw new CodedEditorError('FILE_TOO_LARGE', 'File exceeds 512 MiB limit.');
      }
      if (hasEncryptedOle2Marker(bytes)) {
        throw new CodedEditorError('ENCRYPTED_FILE', 'Workbook is password-protected.');
      }
      if (isUnsupportedBinaryFormat(bytes)) {
        throw new CodedEditorError('UNSUPPORTED_FORMAT', 'Unsupported binary file format.');
      }
      await el.loadBytes(bytes, false);
      if (destroyed || gen !== loadGeneration) return;
      hasLoadedWorkbook = true;
      undoCursor = 0;
      cleanCursor = 0;
      pendingSheetMutation = false;
      savedViewFlagsSnapshot = snapshotViewFlags();
      lastKnownViewFlagsSnapshot = savedViewFlagsSnapshot;
      el.clearErrorMessage?.();
      resize();
    } catch (err) {
      if (isWasmTrapError(err)) {
        resetEditorWasmRuntime();
      }
      await loadLocalePack(locale);
      const editorErr = classifyError(err, locale);
      if (!destroyed && gen === loadGeneration) {
        el.showErrorMessage?.(editorErr.message);
        emit('error', editorErr);
      }
      throw new CodedEditorError(editorErr.code, editorErr.message, editorErr.cause);
    } finally {
      if (activeLoadGen === gen) {
        activeLoadGen = null;
      }
    }
  };

  const normalizeWarningDecision = (
    raw: EditorSaveWarningDecision,
  ): 'continue' | 'save-as' | 'cancel' => {
    if (raw === true || raw === 'continue') return 'continue';
    if (raw === 'save-as') return 'save-as';
    return 'cancel';
  };

  const confirmSaveWithWarning = async (
    report: UnsupportedContentReport,
  ): Promise<'continue' | 'save-as' | 'cancel'> => {
    const items = formatUnsupportedContentItems(report, getChromeMessages(locale));
    let handled = false;
    let syncChoice: 'continue' | 'save-as' | 'cancel' | null = null;
    let asyncDecision: PromiseLike<EditorSaveWarningDecision> | null = null;

    const warningEvent: EditorSaveWarningEvent = {
      report,
      format: 'xlsx',
      items,
      preventDefault: () => {
        handled = true;
      },
      cancel: () => {
        handled = true;
        syncChoice = 'cancel';
        asyncDecision = null;
      },
      proceed: () => {
        handled = true;
        syncChoice = 'continue';
        asyncDecision = null;
      },
      respondWith: (decision) => {
        handled = true;
        asyncDecision = decision;
      },
    };

    if (listeners.saveWarning.size > 0) {
      for (const fn of [...listeners.saveWarning]) {
        invokeHostListener(fn, warningEvent);
      }
    }

    if (handled) {
      if (asyncDecision) {
        let onDestroy: (() => void) | null = null;
        const destroyPromise = new Promise<'cancel'>((resolve) => {
          if (destroyed) {
            resolve('cancel');
            return;
          }
          onDestroy = () => resolve('cancel');
          destroyWaiters.add(onDestroy);
        });
        try {
          const resolved = await Promise.race([
            Promise.resolve(asyncDecision).then((val) => normalizeWarningDecision(val)),
            destroyPromise,
          ]);
          return destroyed ? 'cancel' : resolved;
        } finally {
          if (onDestroy) destroyWaiters.delete(onDestroy);
        }
      }
      return syncChoice ?? 'cancel';
    }

    if (typeof el.confirmOverwriteSave === 'function') {
      internalSavePromptActive = true;
      try {
        return await el.confirmOverwriteSave({
          format: 'xlsx',
          showSaveAs: typeof options.onSaveAs === 'function',
        });
      } finally {
        internalSavePromptActive = false;
      }
    }

    return 'cancel';
  };

  const exportXlsxBytesRaw = async (): Promise<Uint8Array> => {
    try {
      return await el.saveXlsx();
    } catch (err) {
      if (isWasmTrapError(err)) {
        resetEditorWasmRuntime();
      }
      await loadLocalePack(locale);
      const editorErr = classifyError(err, locale);
      emit('error', editorErr);
      throw new CodedEditorError('SAVE_FAILED', editorErr.message, err);
    }
  };

  const toXlsxBlob = (bytes: Uint8Array): Blob => {
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    return new Blob([copy], { type: XLSX_MIME });
  };

  const commitActiveEditOrThrow = (): void => {
    if (!el.commitActiveEdit({ keepEditing: true })) {
      throw refusal('SAVE_FAILED', 'INVALID_ACTIVE_CELL');
    }
  };

  const saveBytes = async (saveOptions?: EditorSaveOptions): Promise<Uint8Array> => {
    if (destroyed) {
      throw refusal('SAVE_FAILED', 'DESTROYED');
    }
    if (activeLoadGen !== null) {
      throw refusal('SAVE_FAILED', 'LOAD_IN_PROGRESS');
    }
    if (!hasLoadedWorkbook) {
      throw refusal('SAVE_FAILED', 'NO_WORKBOOK');
    }
    commitActiveEditOrThrow();
    const saveLoadGen = loadGeneration;
    if (!saveOptions?.skipWarning) {
      const report = el.getUnsupportedContent?.() ?? EMPTY_UNSUPPORTED_CONTENT_REPORT;
      if (report.hasUnsupported) {
        const choice = await confirmSaveWithWarning(report);
        if (destroyed) {
          throw refusal('SAVE_FAILED', 'DESTROYED');
        }
        if (saveLoadGen !== loadGeneration || activeLoadGen !== null || !hasLoadedWorkbook) {
          throw refusal('SAVE_FAILED', 'CHANGED_DURING_CONFIRMATION');
        }
        if (choice === 'save-as') {
          if (typeof options.onSaveAs === 'function') {
            commitActiveEditOrThrow();
            const bytes = await exportXlsxBytesRaw();
            if (destroyed) {
              throw refusal('SAVE_FAILED', 'DESTROYED');
            }
            await options.onSaveAs(toXlsxBlob(bytes), report);
          }
          throw new SaveCancelledError(
            editorErrorMessage('SAVE_CANCELLED', locale),
            report,
            'save-as',
          );
        }
        if (choice !== 'continue') {
          throw new SaveCancelledError(
            editorErrorMessage('SAVE_CANCELLED', locale),
            report,
            'cancel',
          );
        }
      }
    }
    if (destroyed) {
      throw refusal('SAVE_FAILED', 'DESTROYED');
    }
    commitActiveEditOrThrow();
    return exportXlsxBytesRaw();
  };

  const saveBlob = async (saveOptions?: EditorSaveOptions): Promise<Blob> => {
    const bytes = await saveBytes(saveOptions);
    return toXlsxBlob(bytes);
  };

  return {
    load,
    saveBlob,
    saveBytes,
    isDirty: () => isDirtyNow(),
    markSaved: () => {
      pendingSheetMutation = false;
      cleanCursor = undoCursor;
      savedViewFlagsSnapshot = snapshotViewFlags();
      lastKnownViewFlagsSnapshot = savedViewFlagsSnapshot;
      if (!destroyed) {
        el.clearUnsupportedContent?.();
      }
    },
    getUnsupportedContent: () =>
      destroyed
        ? EMPTY_UNSUPPORTED_CONTENT_REPORT
        : (el.getUnsupportedContent?.() ?? EMPTY_UNSUPPORTED_CONTENT_REPORT),
    setLocale: (next: EditorLocale) => {
      locale = normalizeSupportedLocale(next);
      if (!destroyed) {
        el.setAttribute('locale', locale);
      }
    },
    setTheme: (next: EditorTheme) => {
      theme = normalizeTheme(next);
      if (!destroyed) {
        el.setAttribute('theme', theme);
      }
    },
    resize,
    on<K extends keyof EditorEventMap>(
      event: K,
      listener: (payload: EditorEventMap[K]) => void,
    ): () => void {
      listeners[event].add(listener);
      return () => {
        listeners[event].delete(listener);
      };
    },
    off<K extends keyof EditorEventMap>(
      event: K,
      listener: (payload: EditorEventMap[K]) => void,
    ): void {
      listeners[event].delete(listener);
    },
    getElement: () => (destroyed ? null : el),
    destroy: () => {
      if (destroyed) return;
      destroyed = true;
      loadGeneration += 1;
      activeLoadGen = null;
      hasLoadedWorkbook = false;
      for (const resolveDestroy of [...destroyWaiters]) {
        resolveDestroy();
      }
      destroyWaiters.clear();
      el.removeEventListener('rs-locale-change', onLocaleChange);
      el.removeEventListener('rs-cell-change', onCellChange);
      el.removeEventListener('rs-sheet-change', onSheetChange);
      el.removeEventListener('rs-view-change', onViewChange);
      el.removeEventListener('rs-error', onError);
      el.removeEventListener('rs-save-warning', onSaveWarning);
      el.removeEventListener('rs-save-request', onSaveRequest);
      listeners.change.clear();
      listeners.error.clear();
      listeners.saveWarning.clear();
      invokeHostListener(() => backend.dispose(), undefined);
      el.remove();
    },
  };
}
