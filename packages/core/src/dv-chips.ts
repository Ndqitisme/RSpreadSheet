/**
 * @rspreadsheet/core — Deterministic WCAG-AA Colored Chips & Vietnamese NFD Search for Data Validation Lists
 *
 * - 10 refined warm-stone / Mac-grade pill palettes for Light and Dark themes (every pair >= 4.5:1 contrast).
 * - Diacritic-insensitive Vietnamese NFD matching (`đ`/`Đ` -> `d`, combining marks stripped) with exact
 *   UTF-16 highlight span mapping back into the original label string.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { ThemeMode } from '@rspreadsheet/theme';

export interface DvChipColors {
  readonly bg: string;
  readonly text: string;
  readonly border: string;
}

interface DvChipSlot {
  readonly light: DvChipColors;
  readonly dark: DvChipColors;
}

/**
 * 10 deterministic pill palettes tuned to `@rspreadsheet/theme`'s Warm Stone surfaces.
 * Every text/bg pair exceeds WCAG 2.1 AA 4.5:1 contrast in both Light and Dark themes.
 */
export const DV_CHIP_PALETTE: readonly DvChipSlot[] = Object.freeze([
  // 0: Slate Blue
  {
    light: { bg: '#E4EFFC', text: '#15498A', border: '#BCD7F7' },
    dark: { bg: '#1E324A', text: '#A8CEFA', border: '#345680' },
  },
  // 1: Sage Green
  {
    light: { bg: '#E2F3E9', text: '#155B34', border: '#B6DFC7' },
    dark: { bg: '#1B3829', text: '#9BE0B8', border: '#2E5E45' },
  },
  // 2: Warm Amber
  {
    light: { bg: '#FBF0D9', text: '#7A4B06', border: '#EDD39C' },
    dark: { bg: '#3E2E14', text: '#F6CE7B', border: '#664B20' },
  },
  // 3: Rose Clay
  {
    light: { bg: '#FCE7EA', text: '#8F2233', border: '#F3BFC7' },
    dark: { bg: '#431F25', text: '#F8B0BA', border: '#6E333D' },
  },
  // 4: Indigo Mist
  {
    light: { bg: '#EAEAFD', text: '#34378F', border: '#C7C7F7' },
    dark: { bg: '#25274D', text: '#BCC0FC', border: '#3F4280' },
  },
  // 5: Teal Stone
  {
    light: { bg: '#E0F2F1', text: '#0F5954', border: '#B2DCD9' },
    dark: { bg: '#173836', text: '#94DFDA', border: '#275E5A' },
  },
  // 6: Plum Wash
  {
    light: { bg: '#F3E8FA', text: '#632387', border: '#DEC1F0' },
    dark: { bg: '#372047', text: '#DEB2FA', border: '#5A3474' },
  },
  // 7: Terracotta
  {
    light: { bg: '#FCECE3', text: '#8A3912', border: '#F2C9B2' },
    dark: { bg: '#422518', text: '#F8BC9E', border: '#6B3D28' },
  },
  // 8: Olive Leaf
  {
    light: { bg: '#EDF3DF', text: '#435B14', border: '#D0DFB0' },
    dark: { bg: '#2B3618', text: '#C5DF8E', border: '#465927' },
  },
  // 9: Warm Stone
  {
    light: { bg: '#EFECE6', text: '#3F3B36', border: '#D4CEC4' },
    dark: { bg: '#3A352F', text: '#E4DFD8', border: '#5C544B' },
  },
]);

/** Deterministic FNV-1a 32-bit hash of normalized option text. */
export function hashDvChipSlot(value: string): number {
  const key = value.trim().toLowerCase();
  let hash = 0x811c9dc5;
  for (let i = 0; i < key.length; i++) {
    hash ^= key.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0) % DV_CHIP_PALETTE.length;
}

/** Resolves deterministic Light or Dark chip colors for a Data Validation list value. */
export function resolveDvChipColors(value: string, mode: ThemeMode): DvChipColors {
  const slot = DV_CHIP_PALETTE[hashDvChipSlot(value)]!;
  return mode === 'dark' ? slot.dark : slot.light;
}

/**
 * Normalizes Vietnamese and Latin text for diacritic-insensitive search:
 * NFD decomposition, strip combining marks (`U+0300..U+036F`), map `đ`/`Đ` -> `d`, lowercase.
 */
export function normalizeDiacritics(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .toLowerCase();
}

export interface SearchMatchSpan {
  readonly start: number;
  readonly end: number;
}

/**
 * Finds the first diacritic-insensitive match of `query` inside `label`, returning the exact
 * `[start, end)` UTF-16 code-unit range in the original `label` string so highlighted `<mark>`
 * segments preserve all Vietnamese diacritics accurately.
 */
export function findDiacriticInsensitiveMatch(
  label: string,
  query: string,
): SearchMatchSpan | null {
  const trimmed = query.trim();
  if (trimmed.length === 0) return null;
  const normQuery = normalizeDiacritics(trimmed);
  if (normQuery.length === 0) return null;

  // Build normalized string alongside a map from each normalized index back to its UTF-16 span in `label`.
  let normLabel = '';
  const origStart: number[] = [];
  const origEnd: number[] = [];

  for (let i = 0; i < label.length; ) {
    const cp = label.codePointAt(i)!;
    const chLen = cp > 0xffff ? 2 : 1;
    // Collect any trailing combining marks attached to this base character in `label`.
    let endIdx = i + chLen;
    while (endIdx < label.length) {
      const nextCp = label.codePointAt(endIdx)!;
      if (nextCp >= 0x0300 && nextCp <= 0x036f) {
        endIdx += 1;
      } else {
        break;
      }
    }
    const cluster = label.slice(i, endIdx);
    const normCluster = normalizeDiacritics(cluster);
    for (let k = 0; k < normCluster.length; k++) {
      normLabel += normCluster[k]!;
      origStart.push(i);
      origEnd.push(endIdx);
    }
    i = endIdx;
  }

  const pos = normLabel.indexOf(normQuery);
  if (pos < 0) return null;
  const lastNormIdx = pos + normQuery.length - 1;
  return {
    start: origStart[pos]!,
    end: origEnd[lastNormIdx]!,
  };
}
