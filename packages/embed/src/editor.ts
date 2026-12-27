/**
 * `@rspreadsheet/embed` — Single-`<script>` Embeddable Spreadsheet Editor (`RSpreadsheetEditor.init`).
 *
 * Wraps `<r-spreadsheet>` (`@rspreadsheet/core`) + full `@rspreadsheet/wasm` (313 Excel 365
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
  normalizeUnsupportedContentReport,
  type SupportedLocaleId,
  type UnsupportedContentReport,
} from '@rspreadsheet/core';
import {
  CodedEditorError,
  MAX_EDITOR_INPUT_BYTES,
  initEditorWasm,
  isWasmTrapError,
  lazyConvertXlsToXlsx,
  resetEditorWasmRuntime,
} from './editor-wasm-loader.js';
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
const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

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
  const s = String(raw || 'vi-VN').trim().toLowerCase();
  if (s.startsWith('zh')) return 'zh-CN';
  if (s.startsWith('en')) return 'en-US';
  return 'vi-VN';
}

function normalizeTheme(raw?: EditorTheme): EditorTheme {
  if (raw === 'dark' || raw === 'auto') return raw;
  return 'light';
}

function resolveContainer(container: string | HTMLElement): HTMLElement {
  if (typeof container === 'string') {
    const el = document.querySelector<HTMLElement>(container);
    if (!el) {
      throw new Error(`RSpreadsheetEditor: container "${container}" not found.`);
    }
    return el;
  }
  if (!container || typeof container.appendChild !== 'function') {
    throw new Error('RSpreadsheetEditor: invalid container element.');
  }
  return container;
}

function isZipMagic(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4) return false;
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return false;
  const b2 = bytes[2];
  const b3 = bytes[3];
  return (b2 === 0x03 && b3 === 0x04) || (b2 === 0x05 && b3 === 0x06) || (b2 === 0x07 && b3 === 0x08);
}

function isOle2Bytes(bytes: Uint8Array): boolean {
  if (bytes.byteLength < OLE2_MAGIC.length) return false;
  for (let i = 0; i < OLE2_MAGIC.length; i++) {
    if (bytes[i] !== OLE2_MAGIC[i]) return false;
  }
  return true;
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
  if (!isOle2Bytes(bytes)) return false;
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
  if (isZipMagic(bytes) || isOle2Bytes(bytes)) return false;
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

function localizedErrorMessage(code: EditorErrorCode, locale: SupportedLocaleId, rawMsg?: string): string {
  const isVi = locale === 'vi-VN';
  const isZh = locale === 'zh-CN';
  switch (code) {
    case 'EMPTY_FILE':
      return isZh
        ? '文件为空，无法打开。'
        : isVi
          ? 'Tệp trống, không thể mở.'
          : 'The file is empty and cannot be opened.';
    case 'ENCRYPTED_FILE':
      return isZh
        ? '文件受密码保护或已加密，请先取消密码保护后再打开。'
        : isVi
          ? 'Tệp có mật khẩu bảo vệ hoặc đã mã hóa. Gỡ mật khẩu trước khi mở lại.'
          : 'This file is password-protected or encrypted. Remove password protection and reopen.';
    case 'FILE_TOO_LARGE':
      return isZh
        ? '文件过大，超出最大限制 128 MiB。请将工作簿拆分为较小的文件，或删除未使用的工作表/行后重新打开。'
        : isVi
          ? 'Tệp quá lớn, vượt giới hạn tối đa 128 MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng không dùng, sau đó mở lại.'
          : 'File is too large, exceeding the 128 MiB maximum limit. Split the workbook into smaller files or remove unused sheets/rows and reopen.';
    case 'BUDGET_EXCEEDED':
      return isZh
        ? '文件解压后的数据超出安全上限，请拆分工作簿或删除未使用的工作表/空行后重新打开。'
        : isVi
          ? 'Dữ liệu giải nén của tệp vượt giới hạn an toàn. Tách bảng tính hoặc xóa bớt trang tính/dòng trống, sau đó mở lại.'
          : 'Unpacked workbook data exceeds the safe limit. Split the workbook or remove unused sheets/rows and reopen.';
    case 'CORRUPT_ZIP':
      return isZh
        ? '文件已损坏或不是有效的 Excel 工作簿。'
        : isVi
          ? 'Tệp bị hỏng hoặc không phải tệp Excel hợp lệ.'
          : 'The file is corrupted or not a valid Excel workbook.';
    case 'UNSUPPORTED_FORMAT':
      return isZh
        ? '不支持的文件格式，请使用 .xlsx、.xls 或 .csv 文件。'
        : isVi
          ? 'Định dạng tệp không được hỗ trợ. Sử dụng tệp .xlsx, .xls hoặc .csv.'
          : 'Unsupported file format. Please use an .xlsx, .xls, or .csv file.';
    case 'WASM_TRAPPED':
      return isZh
        ? '计算引擎发生异常并已自动重置，请重试打开文件。'
        : isVi
          ? 'Lõi tính toán gặp sự cố và đã tự động đặt lại. Thử mở lại tệp.'
          : 'The spreadsheet engine encountered an internal error and was reset. Please try opening the file again.';
    case 'WASM_LOAD_FAILED':
      return isZh
        ? '无法加载表格计算引擎（.wasm），请检查静态资源路径与服务器 MIME 配置。'
        : isVi
          ? 'Không tải được lõi tính toán bảng tính (.wasm). Kiểm tra đường dẫn tệp tĩnh và cấu hình MIME máy chủ.'
          : 'Failed to load the spreadsheet engine (.wasm). Check static asset paths and server MIME configuration.';
    case 'FETCH_FAILED':
      return isZh
        ? '无法下载工作簿文件，请检查网络连接或文件地址。'
        : isVi
          ? 'Không tải được tệp bảng tính. Kiểm tra kết nối mạng hoặc đường dẫn tệp.'
          : 'Failed to download the workbook file. Check network connectivity or URL.';
    case 'SAVE_CANCELLED':
      return isZh ? '已取消保存。' : isVi ? 'Đã hủy lưu tệp.' : 'Save cancelled.';
    default:
      return rawMsg && rawMsg.trim().length > 0
        ? rawMsg
        : isZh
          ? '表格操作失败。'
          : isVi
            ? 'Không thực hiện được thao tác bảng tính.'
            : 'Spreadsheet operation failed.';
  }
}

function classifyError(err: unknown, locale: SupportedLocaleId): EditorError {
  if (isWasmTrapError(err)) {
    return {
      code: 'WASM_TRAPPED',
      message: localizedErrorMessage('WASM_TRAPPED', locale),
      cause: err instanceof CodedEditorError ? (err.cause ?? err) : err,
    };
  }
  if (err instanceof CodedEditorError) {
    return {
      code: err.code,
      message: localizedErrorMessage(err.code, locale, err.message),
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
    message: localizedErrorMessage(code, locale, rawMsg),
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
  const hostContainer = resolveContainer(container);
  defineSpreadsheetElement('r-spreadsheet');

  let locale: SupportedLocaleId = normalizeLocaleId(options.locale);
  let theme: EditorTheme = normalizeTheme(options.theme);
  let dirty = false;
  let destroyed = false;
  let loadGeneration = 0;
  let internalSavePromptActive = false;

  const listeners: { [K in keyof EditorEventMap]: Set<(payload: EditorEventMap[K]) => void> } = {
    change: new Set(),
    error: new Set(),
    saveWarning: new Set(),
  };

  if (options.onChange) listeners.change.add(options.onChange);
  if (options.onError) listeners.error.add(options.onError);
  if (options.onSaveWarning) listeners.saveWarning.add(options.onSaveWarning);

  const emit = <K extends keyof EditorEventMap>(event: K, payload: EditorEventMap[K]): void => {
    for (const fn of [...listeners[event]]) {
      try {
        fn(payload);
      } catch {
        // Isolate host listener exceptions from editor runtime
      }
    }
  };

  const doc = hostContainer.ownerDocument ?? document;
  const el = doc.createElement('r-spreadsheet') as RSpreadsheetElement;
  el.setAttribute('locale', locale);
  el.setAttribute('theme', theme);
  el.setAttribute('mode', 'sheet');
  el.setAttribute('hide-app-actions', '');
  el.setAttribute('flat', '');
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

  const onCellChange = (ev: Event): void => {
    if (destroyed) return;
    const detail = (ev as CustomEvent<{ kind?: string; sheetIndex?: number } | undefined>).detail;
    if (!detail || detail.kind === 'load') return;
    dirty = true;
    emit('change', {
      kind: detail.kind ?? 'cell-input',
      sheetIndex: typeof detail.sheetIndex === 'number' ? detail.sheetIndex : backend.getActiveSheetIndex(),
      dirty: true,
      detail,
    });
  };

  const onSheetChange = (ev: Event): void => {
    if (destroyed) return;
    const detail = (ev as CustomEvent<{ kind?: string; activeSheetIndex?: number } | undefined>).detail;
    if (!detail || detail.kind === 'load' || detail.kind === 'switch') return;
    dirty = true;
    emit('change', {
      kind: `sheet:${detail.kind ?? 'change'}`,
      sheetIndex: typeof detail.activeSheetIndex === 'number' ? detail.activeSheetIndex : backend.getActiveSheetIndex(),
      dirty: true,
      detail,
    });
  };

  const onError = (ev: Event): void => {
    if (destroyed) return;
    const detail = (ev as CustomEvent<{ code?: string; message?: string; cause?: unknown } | undefined>).detail;
    emit('error', classifyError(detail?.cause ?? detail ?? new Error('Editor error'), locale));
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
  el.addEventListener('rs-error', onError);
  el.addEventListener('rs-save-warning', onSaveWarning);

  hostContainer.appendChild(el);

  const resize = (): void => {
    if (destroyed) return;
    const stage = el.shadowRoot?.querySelector?.('.rs-canvas-stage') as HTMLElement | null;
    const rect = (stage ?? el).getBoundingClientRect?.();
    if (!rect || rect.width <= 0 || rect.height <= 0) return;
    const w = Math.max(100, Math.round(rect.width));
    const h = Math.max(100, Math.round(rect.height));
    const dpr = (typeof window !== 'undefined' && window.devicePixelRatio) || 1;
    const renderer = (el as unknown as {
      renderer?: { setViewport(v: Record<string, number>, render?: boolean): void; renderNow(): void };
    }).renderer;
    renderer?.setViewport({ viewportWidth: w, viewportHeight: h, dpr }, true);
    renderer?.renderNow();
  };

  const load = async (source: EditorSource): Promise<void> => {
    if (destroyed) {
      throw new CodedEditorError('EDITOR_ERROR', 'Editor instance has been destroyed.');
    }
    const gen = ++loadGeneration;
    try {
      const bytes = await normalizeEditorSource(source, options.fetch);
      if (destroyed || gen !== loadGeneration) return;
      if (bytes.byteLength === 0) {
        throw new CodedEditorError('EMPTY_FILE', 'Empty workbook file.');
      }
      if (bytes.byteLength > MAX_EDITOR_INPUT_BYTES) {
        throw new CodedEditorError('FILE_TOO_LARGE', 'File exceeds 128 MiB limit.');
      }
      if (hasEncryptedOle2Marker(bytes)) {
        throw new CodedEditorError('ENCRYPTED_FILE', 'Workbook is password-protected.');
      }
      if (isUnsupportedBinaryFormat(bytes)) {
        throw new CodedEditorError('UNSUPPORTED_FORMAT', 'Unsupported binary file format.');
      }
      await el.loadBytes(bytes, false);
      if (destroyed || gen !== loadGeneration) return;
      dirty = false;
      el.clearErrorMessage?.();
      resize();
    } catch (err) {
      if (isWasmTrapError(err)) {
        resetEditorWasmRuntime();
      }
      const editorErr = classifyError(err, locale);
      if (!destroyed && gen === loadGeneration) {
        el.showErrorMessage?.(editorErr.message);
        emit('error', editorErr);
      }
      throw new CodedEditorError(editorErr.code, editorErr.message, editorErr.cause);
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
        try {
          fn(warningEvent);
        } catch {
          // Isolate host listener exceptions from editor runtime
        }
      }
    }

    if (handled) {
      if (asyncDecision) {
        const resolved = await asyncDecision;
        return normalizeWarningDecision(resolved);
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

  const saveBytes = async (saveOptions?: EditorSaveOptions): Promise<Uint8Array> => {
    if (destroyed) {
      throw new CodedEditorError('SAVE_FAILED', 'Editor instance has been destroyed.');
    }
    if (!saveOptions?.skipWarning) {
      const report = el.getUnsupportedContent?.() ?? EMPTY_UNSUPPORTED_CONTENT_REPORT;
      if (report.hasUnsupported) {
        const choice = await confirmSaveWithWarning(report);
        if (choice === 'save-as') {
          if (typeof options.onSaveAs === 'function') {
            const bytes = await exportXlsxBytesRaw();
            await options.onSaveAs(toXlsxBlob(bytes), report);
          }
          throw new SaveCancelledError(
            localizedErrorMessage('SAVE_CANCELLED', locale),
            report,
            'save-as',
          );
        }
        if (choice !== 'continue') {
          throw new SaveCancelledError(
            localizedErrorMessage('SAVE_CANCELLED', locale),
            report,
            'cancel',
          );
        }
      }
    }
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
    isDirty: () => dirty,
    markSaved: () => {
      dirty = false;
      if (!destroyed) {
        el.clearUnsupportedContent?.();
      }
    },
    getUnsupportedContent: () =>
      destroyed
        ? EMPTY_UNSUPPORTED_CONTENT_REPORT
        : (el.getUnsupportedContent?.() ?? EMPTY_UNSUPPORTED_CONTENT_REPORT),
    setLocale: (next: EditorLocale) => {
      locale = normalizeLocaleId(next);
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
      el.removeEventListener('rs-cell-change', onCellChange);
      el.removeEventListener('rs-sheet-change', onSheetChange);
      el.removeEventListener('rs-error', onError);
      el.removeEventListener('rs-save-warning', onSaveWarning);
      listeners.change.clear();
      listeners.error.clear();
      listeners.saveWarning.clear();
      try {
        backend.dispose();
      } catch {
        // Ignore teardown error on trapped engine
      }
      el.remove();
    },
  };
}
