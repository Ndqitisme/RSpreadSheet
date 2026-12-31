/** Text of an error of the host or the engine; `persistent` ones stay in the banner of the sheet. */
export function formatDesktopError(payloadOrErr, fallback, m) {
  const code = payloadOrErr?.code || '';
  const details = payloadOrErr?.details || null;
  const rawMsg = typeof payloadOrErr?.message === 'string' ? payloadOrErr.message : '';
  if (code === 'FILE_TOO_LARGE' || code === 'WASM_INPUT_TOO_LARGE') {
    const actualBytes =
      typeof details?.actualBytes === 'number' ? details.actualBytes : NaN;
    const maxBytes =
      typeof details?.maxBytes === 'number' ? details.maxBytes : 512 * 1024 * 1024;
    const maxMib = String(Math.round(maxBytes / (1024 * 1024)));
    const actualMib = Number.isFinite(actualBytes)
      ? (actualBytes / (1024 * 1024)).toFixed(1)
      : `>${maxMib}`;
    return { text: m.errFileTooLarge(actualMib, maxMib), persistent: true };
  }
  if (
    code === 'DECOMPRESSION_LIMIT_EXCEEDED' ||
    code === 'WASM_DECOMPRESSION_LIMIT' ||
    /ZIP decompression limit/i.test(rawMsg)
  ) {
    const maxBytes =
      typeof details?.maxBytes === 'number' ? details.maxBytes : 8192 * 1024 * 1024;
    const maxMib = String(Math.max(1, Math.round(maxBytes / (1024 * 1024))));
    return { text: m.errDecompressionLimit(maxMib), persistent: true };
  }
  if (code === 'SPREADSHEET_FORMAT_ERROR' || code === 'WASM_ENCRYPTED' || code === 'WASM_EMPTY_INPUT') {
    const reason = typeof details?.reason === 'string' ? details.reason.toLowerCase() : '';
    if (code === 'WASM_ENCRYPTED' || reason === 'encrypted' || /password|encrypt/i.test(rawMsg)) {
      return { text: m.errEncryptedFile, persistent: true };
    }
    if (code === 'WASM_EMPTY_INPUT' || reason === 'empty' || /empty input|\b0 bytes?\b/i.test(rawMsg)) {
      return { text: m.errEmptyFile, persistent: true };
    }
    if (reason === 'unsupported_format' || /unsupported.*format|format mismatch/i.test(rawMsg)) {
      return { text: m.errUnsupportedFormat, persistent: true };
    }
    if (
      reason === 'corrupt' ||
      /invalid zip|corrupt|end of central directory|missing required part|xml/i.test(rawMsg)
    ) {
      return { text: m.errCorruptFile, persistent: true };
    }
    return { text: m.errFormatGeneric, persistent: true };
  }
  if (code === 'FILE_IO_ERROR') {
    const fileName = typeof details?.fileName === 'string' ? details.fileName : '';
    return { text: m.errFileIo(fileName), persistent: false };
  }
  if (code === 'SAVE_AS_REQUIRED') {
    const fmt = typeof details?.format === 'string' ? details.format.toLowerCase() : '';
    return { text: m.errSaveAsRequired(fmt), persistent: false };
  }
  if (code === 'FORBIDDEN_TEMP_DIR') {
    return { text: m.errForbiddenTempDir, persistent: false };
  }
  if (code === 'MISSING_APPDATA_ENV') {
    return { text: m.errMissingAppDataEnv, persistent: false };
  }
  if (code === 'TAB_NOT_FOUND') {
    const tabId = typeof details?.tabId === 'number' ? details.tabId : null;
    return { text: m.errTabNotFound(tabId), persistent: false };
  }
  if (code === 'CORRUPT_RECOVERY') {
    const tabId = typeof details?.tabId === 'number' ? details.tabId : null;
    return { text: m.errCorruptRecovery(tabId), persistent: false };
  }
  if (code === 'CORRUPT_LAN_RECOVERY') {
    return { text: m.errCorruptLanRecovery, persistent: false };
  }
  if (code === 'INVALID_LAN_SESSION') {
    return { text: m.errInvalidLanSession, persistent: false };
  }
  if (code === 'OPEN_FILE_FAILED') {
    return { text: m.errOpenFile, persistent: false };
  }
  if (code === 'RECENT_FILE_MISSING') {
    const missingPath = typeof details?.path === 'string' ? details.path : '';
    return { text: m.errRecentFileMissing(missingPath), persistent: false };
  }
  if (code === 'SAVE_FAILED') {
    return { text: m.errSaveFile, persistent: false };
  }
  if (code === 'EXPORT_BUSY') {
    return { text: m.errPrintBusy, persistent: false };
  }
  if (code === 'PDF_EXPORT_FAILED') {
    return { text: m.errExportPdf, persistent: false };
  }
  if (code === 'PRINT_UI_FAILED') {
    return { text: m.errSystemPrint, persistent: false };
  }
  if (code === 'LAN_START_FAILED') {
    return { text: m.errLanStart, persistent: false };
  }
  if (code === 'LAN_STOP_FAILED') {
    return { text: m.errLanStop, persistent: false };
  }
  if (code === 'DIALOG_SPAWN_FAILED') {
    return { text: m.errDialogSpawn, persistent: false };
  }
  if (code === 'IPC_OFFLINE') {
    return { text: m.errIpcOffline, persistent: false };
  }
  if (code === 'IPC_TIMEOUT') {
    return { text: m.errIpcTimeout(details?.method || ''), persistent: false };
  }
  if (code === 'XLS_LOADER_FAILED') {
    return { text: m.errXlsLoader, persistent: false };
  }
  return { text: fallback || m.errGenericApp, persistent: false };
}
