/**
 * Shared HTML entity escaper for `@rspreadsheet/core` (clipboard serializer and vector print HTML).
 * Licensed under MIT OR Apache-2.0.
 */

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
