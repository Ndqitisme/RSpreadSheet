/** @rspreadsheet/core — Hands a file to the browser's downloads. Licensed under MIT OR Apache-2.0. */

const MIME_TYPES = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  csv: 'text/csv;charset=utf-8',
} as const;

export type ExportFormat = keyof typeof MIME_TYPES;

export function downloadFile(doc: Document, bytes: Uint8Array, format: ExportFormat, fileName: string): void {
  const url = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: MIME_TYPES[format] }));
  const link = doc.createElement('a');
  link.href = url;
  link.download = fileName;
  link.click();
  // The browser reads the address after the click returns.
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}
