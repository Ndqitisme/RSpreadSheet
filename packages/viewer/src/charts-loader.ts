/**
 * `@rspreadsheet/viewer` — Lazy-loaded chart painter, the one of the editor.
 * Fetched ONLY when a chart comes into view (0 bytes for files without charts).
 * Licensed under MIT OR Apache-2.0.
 */

// From the source: `packages/core` may be built after this package.
export { drawChart } from '../../core/src/charts/index.js';
