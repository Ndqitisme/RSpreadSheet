/**
 * `@rspreadsheet/viewer` — Magic-byte container sniffer & source normalizer.
 * Detects `.xls` (OLE2), encrypted `.xlsx` (OLE2 EncryptedPackage), `.xlsx` (ZIP),
 * empty files, and unsupported formats purely by content bytes (never trusting extensions).
 * Licensed under MIT OR Apache-2.0.
 */

import type { ViewerErrorCode, ViewerSource } from './types.js';

/** 8-byte OLE2 Compound File Binary magic (`D0 CF 11 E0 A1 B1 1A E1`). */
export const OLE2_MAGIC = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

/** UTF-16LE markers written inside OLE2 containers of password-encrypted `.xlsx` files. */
const ENC_PKG_UTF16LE = new Uint8Array([
  0x45, 0, 0x6e, 0, 0x63, 0, 0x72, 0, 0x79, 0, 0x70, 0, 0x74, 0, 0x65, 0, 0x64, 0, 0x50, 0, 0x61,
  0, 0x63, 0, 0x6b, 0, 0x61, 0, 0x67, 0, 0x65, 0,
]);
const ENC_INFO_UTF16LE = new Uint8Array([
  0x45, 0, 0x6e, 0, 0x63, 0, 0x72, 0, 0x79, 0, 0x70, 0, 0x74, 0, 0x69, 0, 0x6f, 0, 0x6e, 0, 0x49,
  0, 0x6e, 0, 0x66, 0, 0x6f, 0,
]);

export type SniffedContainer = 'empty' | 'xlsx' | 'xls' | 'encrypted_ole2' | 'unsupported';

export function isOle2Magic(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 8) return false;
  for (let i = 0; i < 8; i++) {
    if (bytes[i] !== OLE2_MAGIC[i]) return false;
  }
  return true;
}

export function isZipMagic(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4) return false;
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return false;
  const b2 = bytes[2];
  const b3 = bytes[3];
  return (b2 === 0x03 && b3 === 0x04) || (b2 === 0x05 && b3 === 0x06) || (b2 === 0x07 && b3 === 0x08);
}

function indexOfSubarray(haystack: Uint8Array, needle: Uint8Array): number {
  const nLen = needle.byteLength;
  const limit = haystack.byteLength - nLen;
  if (limit < 0 || nLen === 0) return -1;
  const first = needle[0]!;
  outer: for (let i = 0; i <= limit; i++) {
    if (haystack[i] !== first) continue;
    for (let j = 1; j < nLen; j++) {
      if (haystack[i + j] !== needle[j]) continue outer;
    }
    return i;
  }
  return -1;
}

export function hasOle2EncryptedMarker(bytes: Uint8Array): boolean {
  // OLE2 directory sectors for EncryptedPackage/EncryptionInfo live near the start/end of small files;
  // scanning up to the full buffer (capped at 4 MiB for instant response) catches standard & large headers.
  const scanLen = Math.min(bytes.byteLength, 4 * 1024 * 1024);
  const head = scanLen === bytes.byteLength ? bytes : bytes.subarray(0, scanLen);
  if (indexOfSubarray(head, ENC_PKG_UTF16LE) >= 0 || indexOfSubarray(head, ENC_INFO_UTF16LE) >= 0) {
    return true;
  }
  if (bytes.byteLength > scanLen) {
    const tail = bytes.subarray(bytes.byteLength - 65536);
    if (indexOfSubarray(tail, ENC_PKG_UTF16LE) >= 0 || indexOfSubarray(tail, ENC_INFO_UTF16LE) >= 0) {
      return true;
    }
  }
  return false;
}

/** Classifies raw workbook bytes strictly by content magic bytes (never file extension). */
export function sniffSpreadsheetBytes(bytes: Uint8Array): SniffedContainer {
  if (bytes.byteLength === 0) return 'empty';
  if (isZipMagic(bytes)) return 'xlsx';
  if (isOle2Magic(bytes)) {
    return hasOle2EncryptedMarker(bytes) ? 'encrypted_ole2' : 'xls';
  }
  return 'unsupported';
}

export class CodedViewerError extends Error {
  readonly code: ViewerErrorCode;
  readonly originalCause?: unknown;

  constructor(code: ViewerErrorCode, message: string, cause?: unknown) {
    super(message);
    this.name = 'CodedViewerError';
    this.code = code;
    this.originalCause = cause;
  }
}

/** Normalizes `ArrayBuffer`, `Uint8Array`/`ArrayBufferView`, `Blob`, `File`, or URL `string` into `Uint8Array`. */
export async function normalizeViewerSource(
  source: ViewerSource,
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
    const ab = await source.arrayBuffer();
    return new Uint8Array(ab);
  }
  if (typeof source === 'string') {
    const url = source.trim();
    if (!url) {
      throw new CodedViewerError('INVALID_SOURCE', 'Empty URL provided.');
    }
    const fetcher = fetchImpl ?? globalThis.fetch;
    if (typeof fetcher !== 'function') {
      throw new CodedViewerError('FETCH_FAILED', 'Global fetch API is unavailable.');
    }
    let resp: Response;
    try {
      resp = await fetcher(url);
    } catch (err) {
      throw new CodedViewerError('FETCH_FAILED', `Network error fetching ${url}`, err);
    }
    if (!resp.ok) {
      throw new CodedViewerError('FETCH_FAILED', `HTTP ${resp.status} fetching ${url}`);
    }
    const ab = await resp.arrayBuffer();
    return new Uint8Array(ab);
  }
  throw new CodedViewerError('INVALID_SOURCE', 'Unsupported workbook source type.');
}
