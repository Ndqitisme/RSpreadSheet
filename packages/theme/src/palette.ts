/**
 * @rspreadsheet/theme — Warm Stone Palette, Peer Presence, ARGB u32 & WCAG 2.1 Utilities
 * Licensed under MIT OR Apache-2.0.
 */

export type ThemeMode = 'light' | 'dark';

/** Dedicated Google Sheets docked scrollbar gutter width/height in CSS pixels (`14px`). */
export const SCROLLBAR_GUTTER_PX = 14;
/** Minimum vertical pill thumb length in CSS pixels (`40px`, clamped to track length). */
export const SCROLLBAR_MIN_THUMB_V_PX = 40;
/** Minimum horizontal pill thumb length in CSS pixels (`48px`, clamped to track length). */
export const SCROLLBAR_MIN_THUMB_H_PX = 48;
/** Idle pill thumb thickness in CSS pixels (`8px`, `3px` inset inside `14px` gutter). */
export const SCROLLBAR_THUMB_IDLE_PX = 8;
/** Hover / active-drag pill thumb thickness in CSS pixels (`10px`, `2px` inset inside `14px` gutter). */
export const SCROLLBAR_THUMB_ACTIVE_PX = 10;

export interface CanvasThemeTokens {
  readonly mode: ThemeMode;
  readonly pageBg: string;
  readonly cellBg: string;
  readonly headerBg: string;
  readonly footerBg: string;
  readonly hoverBg: string;
  readonly pressedBg: string;
  readonly cellText: string;
  readonly labelText: string;
  readonly secondaryText: string;
  readonly headerText: string;
  readonly disabledText: string;
  readonly gridLine: string;
  readonly headBorder: string;
  readonly borderStrong: string;
  readonly controlBorder: string;
  readonly separator: string;
  readonly accent: string;
  readonly accentStrong: string;
  readonly accentStrongHover: string;
  readonly accentText: string;
  readonly accentIndicator: string;
  readonly selectedHeaderBg: string;
  readonly onAccent: string;
  readonly success: string;
  readonly successSoft: string;
  readonly warning: string;
  readonly warningSoft: string;
  readonly error: string;
  readonly errorSoft: string;
  readonly highlightBg: string;
  readonly highlightText: string;
  readonly selectionFill: string;
  readonly fillHandleBorder: string;
  readonly leadTriangle: string;
  readonly marchingAnts: string;
  readonly marchingAntsGap: string;
  readonly frozenShadow: string;
  readonly scrollTrack: string;
  readonly scrollTrackBorder: string;
  readonly scrollThumb: string;
  readonly scrollThumbHover: string;
  readonly scrollThumbActive: string;
  readonly inkOnLightFill: string;
  readonly inkOnDarkFill: string;
  readonly findMatchWash: string;
  readonly findMatchActiveWash: string;
  readonly findMatchBorder: string;
}

export type CanvasThemeOverrides = Partial<Omit<CanvasThemeTokens, 'mode'>>;

export interface PeerPresenceColor {
  readonly slot: number;
  readonly name: string;
  /** Original canonical color stored in data/protocol. */
  readonly base: string;
  /** 2px selection border on Light surface (#FFFFFF), >= 3.0:1 WCAG. */
  readonly borderLight: string;
  /** 2px selection border on Dark surface (#2B2724), >= 3.5:1 WCAG. */
  readonly borderDark: string;
  /** Name tag background paired with #FFFFFF text, >= 4.5:1 WCAG. */
  readonly tagFill: string;
  /** Name tag foreground text color (#FFFFFF). */
  readonly tagText: string;
  /** Translucent multi-cell selection wash. */
  readonly selectionFill: string;
}

export interface ArgbComponents {
  readonly a: number;
  readonly r: number;
  readonly g: number;
  readonly b: number;
}

export interface RustThemeArgs {
  readonly darkMode: boolean;
  readonly cellBack: number;
  readonly cellText: number;
  readonly darkInk: number;
  readonly lightInk: number;
  readonly gridLine: number;
}

export type WcagLevel = 'normal-text' | 'large-text' | 'ui-component';

/** Crisp Neutral Studio Light palette (Google Sheets / Excel high-contrast clarity — exact mirror of docs/DESIGN.md). */
export const LIGHT_CANVAS_TOKENS: Readonly<CanvasThemeTokens> = Object.freeze({
  mode: 'light',
  pageBg: '#F1F4F7',
  cellBg: '#FFFFFF',
  headerBg: '#F4F7F9',
  footerBg: '#F7F9FA',
  hoverBg: '#E8F0F5',
  pressedBg: '#DAE5EE',
  cellText: '#1A2026',
  labelText: '#313941',
  secondaryText: '#454E58',
  headerText: '#3E4751',
  disabledText: '#868D95',
  gridLine: '#DCE0E4',
  headBorder: '#C9D0D6',
  borderStrong: '#B2BCC4',
  controlBorder: '#6D7982',
  separator: '#E1E5E9',
  accent: '#107EB7',
  accentStrong: '#026392',
  accentStrongHover: '#00547E',
  accentText: '#005D8C',
  accentIndicator: '#107EB7',
  selectedHeaderBg: '#C7E9FD',
  onAccent: '#FFFFFF',
  success: '#1F6B41',
  successSoft: '#E0F7E9',
  warning: '#84550F',
  warningSoft: '#FEF2D9',
  error: '#B32E2F',
  errorSoft: '#FFEBEA',
  highlightBg: '#FDF1C3',
  highlightText: '#804810',
  selectionFill: 'rgba(16, 126, 183, 0.10)',
  fillHandleBorder: '#FFFFFF',
  leadTriangle: '#B2BCC4',
  marchingAnts: '#1A2026',
  marchingAntsGap: '#FFFFFF',
  frozenShadow: 'rgba(26, 32, 38, 0.14)',
  scrollTrack: '#F7F9FA',
  scrollTrackBorder: '#E1E5E9',
  scrollThumb: '#BAC2C8',
  scrollThumbHover: '#929DA6',
  scrollThumbActive: '#737F88',
  inkOnLightFill: '#1A2026',
  inkOnDarkFill: '#EEF0F3',
  findMatchWash: 'rgba(232, 164, 40, 0.20)',
  findMatchActiveWash: 'rgba(232, 164, 40, 0.38)',
  findMatchBorder: '#B7791F',
});

/** Crisp Neutral Charcoal Dark palette (designed independently — exact mirror of docs/DESIGN.md). */
export const DARK_CANVAS_TOKENS: Readonly<CanvasThemeTokens> = Object.freeze({
  mode: 'dark',
  pageBg: '#13171A',
  cellBg: '#1A1F23',
  headerBg: '#22282D',
  footerBg: '#161A1F',
  hoverBg: '#283038',
  pressedBg: '#303A44',
  cellText: '#EEF0F3',
  labelText: '#D1D7DC',
  secondaryText: '#B4BCC3',
  headerText: '#BCC3CB',
  disabledText: '#6A737B',
  gridLine: '#2D3339',
  headBorder: '#373E45',
  borderStrong: '#454E58',
  controlBorder: '#808B95',
  separator: '#2C3238',
  accent: '#44A2D9',
  accentStrong: '#0C6797',
  accentStrongHover: '#025884',
  accentText: '#7EC8F2',
  accentIndicator: '#55AFE3',
  selectedHeaderBg: '#1C3A4E',
  onAccent: '#FFFFFF',
  success: '#67CC95',
  successSoft: '#1E3328',
  warning: '#E4BB5F',
  warningSoft: '#3A2E1B',
  error: '#F1938C',
  errorSoft: '#422626',
  highlightBg: '#443416',
  highlightText: '#F3D173',
  selectionFill: 'rgba(68, 162, 217, 0.17)',
  fillHandleBorder: '#1A1F23',
  leadTriangle: '#454E58',
  marchingAnts: '#EEF0F3',
  marchingAntsGap: '#1A1F23',
  frozenShadow: 'rgba(0, 0, 0, 0.44)',
  scrollTrack: '#161A1F',
  scrollTrackBorder: '#2C3238',
  scrollThumb: '#535C65',
  scrollThumbHover: '#77828C',
  scrollThumbActive: '#A9B2BB',
  inkOnLightFill: '#1A2026',
  inkOnDarkFill: '#EEF0F3',
  findMatchWash: 'rgba(243, 209, 115, 0.22)',
  findMatchActiveWash: 'rgba(243, 209, 115, 0.38)',
  findMatchBorder: '#F3D173',
});

/** 12 Peer Presence colors (slots 0..11, exact mirror of docs/DESIGN.md Section 3.5). */
export const PEER_PRESENCE_PALETTE: readonly PeerPresenceColor[] = Object.freeze([
  Object.freeze({
    slot: 0,
    name: 'Red',
    base: '#E53935',
    borderLight: '#E53935',
    borderDark: '#E53935',
    tagFill: '#DB3733',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(229, 57, 53, 0.14)',
  }),
  Object.freeze({
    slot: 1,
    name: 'Blue',
    base: '#1E88E5',
    borderLight: '#1E88E5',
    borderDark: '#1E88E5',
    tagFill: '#1B78CB',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(30, 136, 229, 0.14)',
  }),
  Object.freeze({
    slot: 2,
    name: 'Green',
    base: '#43A047',
    borderLight: '#43A047',
    borderDark: '#43A047',
    tagFill: '#38853B',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(67, 160, 71, 0.14)',
  }),
  Object.freeze({
    slot: 3,
    name: 'Amber',
    base: '#FB8C00',
    borderLight: '#DC7B00',
    borderDark: '#FB8C00',
    tagFill: '#B06200',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(251, 140, 0, 0.14)',
  }),
  Object.freeze({
    slot: 4,
    name: 'Purple',
    base: '#8E24AA',
    borderLight: '#8E24AA',
    borderDark: '#AA5BBF',
    tagFill: '#8E24AA',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(142, 36, 170, 0.14)',
  }),
  Object.freeze({
    slot: 5,
    name: 'Cyan',
    base: '#00ACC1',
    borderLight: '#00A2B6',
    borderDark: '#00ACC1',
    tagFill: '#008292',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(0, 172, 193, 0.14)',
  }),
  Object.freeze({
    slot: 6,
    name: 'Indigo',
    base: '#3949AB',
    borderLight: '#3949AB',
    borderDark: '#6A76C0',
    tagFill: '#3949AB',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(57, 73, 171, 0.14)',
  }),
  Object.freeze({
    slot: 7,
    name: 'DeepOrange',
    base: '#F4511E',
    borderLight: '#F4511E',
    borderDark: '#F4511E',
    tagFill: '#D1451A',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(244, 81, 30, 0.14)',
  }),
  Object.freeze({
    slot: 8,
    name: 'Brown',
    base: '#6D4C41',
    borderLight: '#6D4C41',
    borderDark: '#8F766D',
    tagFill: '#6D4C41',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(109, 76, 65, 0.14)',
  }),
  Object.freeze({
    slot: 9,
    name: 'Teal',
    base: '#00897B',
    borderLight: '#00897B',
    borderDark: '#038B7D',
    tagFill: '#008477',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(0, 137, 123, 0.14)',
  }),
  Object.freeze({
    slot: 10,
    name: 'Olive',
    base: '#7CB342',
    borderLight: '#70A13C',
    borderDark: '#7CB342',
    tagFill: '#5A8130',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(124, 179, 66, 0.14)',
  }),
  Object.freeze({
    slot: 11,
    name: 'Magenta',
    base: '#D81B60',
    borderLight: '#D81B60',
    borderDark: '#DD3B76',
    tagFill: '#D81B60',
    tagText: '#FFFFFF',
    selectionFill: 'rgba(216, 27, 96, 0.14)',
  }),
]);

/**
 * Resolves a complete CanvasThemeTokens object for the requested mode,
 * merging any defined override fields without mutating the base presets.
 */
export function resolveThemeTokens(
  mode: ThemeMode,
  overrides?: CanvasThemeOverrides,
): CanvasThemeTokens {
  const base = mode === 'dark' ? DARK_CANVAS_TOKENS : LIGHT_CANVAS_TOKENS;
  if (!overrides) {
    return { ...base };
  }
  const merged: { -readonly [K in keyof CanvasThemeTokens]: CanvasThemeTokens[K] } = { ...base };
  const overrideMap: Partial<Record<keyof CanvasThemeTokens, string>> = overrides;
  for (const key of Object.keys(base) as Array<keyof CanvasThemeTokens>) {
    if (key === 'mode') continue;
    const value = overrideMap[key];
    if (typeof value === 'string' && value.length > 0) {
      merged[key] = value;
    }
  }
  return merged;
}

/**
 * Deterministic peer color lookup by numeric slot (0..11, wrapped via modulo)
 * or by identity key string (e.g. `${userId}:${sessionId}` via FNV-1a 32-bit hash).
 */
export function getPeerPresenceColor(slotOrKey: number | string): PeerPresenceColor {
  const count = PEER_PRESENCE_PALETTE.length;
  let idx: number;
  if (typeof slotOrKey === 'number') {
    const intSlot = Number.isFinite(slotOrKey) ? Math.trunc(slotOrKey) : 0;
    idx = ((intSlot % count) + count) % count;
  } else {
    let hash = 0x811c9dc5;
    for (let i = 0; i < slotOrKey.length; i++) {
      hash ^= slotOrKey.charCodeAt(i);
      hash = Math.imul(hash, 0x01000193) >>> 0;
    }
    idx = hash % count;
  }
  return PEER_PRESENCE_PALETTE[idx]!;
}

/** Packs 8-bit A, R, G, B channels into an unsigned 32-bit 0xAARRGGBB integer for Rust FFI/WASM. */
export function packArgb(a: number, r: number, g: number, b: number): number {
  const aa = clampByte(a);
  const rr = clampByte(r);
  const gg = clampByte(g);
  const bb = clampByte(b);
  return (((aa << 24) | (rr << 16) | (gg << 8) | bb) >>> 0);
}

/** Unpacks an unsigned 32-bit 0xAARRGGBB integer into 8-bit A, R, G, B channels. */
export function unpackArgb(argb: number): ArgbComponents {
  const u32 = argb >>> 0;
  return {
    a: (u32 >>> 24) & 0xff,
    r: (u32 >>> 16) & 0xff,
    g: (u32 >>> 8) & 0xff,
    b: u32 & 0xff,
  };
}

/**
 * Converts a CSS hex color (`#RGB`, `#RGBA`, `#RRGGBB`, `#RRGGBBAA`) into an
 * unsigned 32-bit `0xAARRGGBB` integer compatible with Rust `CellInkMap` & `FrameEncoder`.
 */
export function hexToArgb(hex: string): number {
  const trimmed = hex.trim();
  const raw = trimmed.startsWith('#') ? trimmed.slice(1) : trimmed;

  if (!/^[0-9a-fA-F]+$/.test(raw)) {
    throw new RangeError(`Invalid hex color: "${hex}"`);
  }

  let r: number;
  let g: number;
  let b: number;
  let a = 0xff;

  if (raw.length === 3 || raw.length === 4) {
    r = parseInt(raw[0]! + raw[0]!, 16);
    g = parseInt(raw[1]! + raw[1]!, 16);
    b = parseInt(raw[2]! + raw[2]!, 16);
    if (raw.length === 4) {
      a = parseInt(raw[3]! + raw[3]!, 16);
    }
  } else if (raw.length === 6 || raw.length === 8) {
    r = parseInt(raw.slice(0, 2), 16);
    g = parseInt(raw.slice(2, 4), 16);
    b = parseInt(raw.slice(4, 6), 16);
    if (raw.length === 8) {
      a = parseInt(raw.slice(6, 8), 16);
    }
  } else {
    throw new RangeError(`Invalid hex color length (${raw.length}): "${hex}"`);
  }

  return packArgb(a, r, g, b);
}

const CSS_RGB_COMMA_RE =
  /^rgba?\(\s*([+-]?(?:\d+\.?\d*|\.\d+))\s*,\s*([+-]?(?:\d+\.?\d*|\.\d+))\s*,\s*([+-]?(?:\d+\.?\d*|\.\d+))(?:\s*,\s*([+-]?(?:\d+\.?\d*|\.\d+)(%)?))?\s*\)$/i;

const CSS_RGB_SPACE_RE =
  /^rgba?\(\s*([+-]?(?:\d+\.?\d*|\.\d+))\s+([+-]?(?:\d+\.?\d*|\.\d+))\s+([+-]?(?:\d+\.?\d*|\.\d+))(?:\s*\/\s*([+-]?(?:\d+\.?\d*|\.\d+)(%)?))?\s*\)$/i;

/**
 * Converts a CSS color (`#RGB`, `#RGBA`, `#RRGGBB`, `#RRGGBBAA`, `'transparent'`,
 * `rgb(r, g, b)`, `rgba(r, g, b, a)`, or CSS Color 4 `rgb(r g b / a)`) into unsigned
 * 32-bit `0xAARRGGBB`. Rejects bare hex strings without `#` and out-of-range channels.
 */
export function cssColorToArgb(color: string): number {
  const trimmed = color.trim();
  if (trimmed.toLowerCase() === 'transparent') {
    return 0x00000000;
  }
  if (trimmed.startsWith('#')) {
    return hexToArgb(trimmed);
  }
  const match = CSS_RGB_COMMA_RE.exec(trimmed) ?? CSS_RGB_SPACE_RE.exec(trimmed);
  if (!match) {
    throw new RangeError(`Unsupported CSS color format: "${color}"`);
  }
  const r = Number(match[1]);
  const g = Number(match[2]);
  const b = Number(match[3]);
  if (
    !Number.isFinite(r) ||
    !Number.isFinite(g) ||
    !Number.isFinite(b) ||
    r < 0 ||
    r > 255 ||
    g < 0 ||
    g > 255 ||
    b < 0 ||
    b > 255
  ) {
    throw new RangeError(`RGB channel out of [0, 255] range in color: "${color}"`);
  }

  let alphaFloat = 1;
  if (match[4] !== undefined) {
    const isPercent = match[5] === '%';
    const rawAlpha = isPercent ? Number(match[4].slice(0, -1)) : Number(match[4]);
    const maxAlpha = isPercent ? 100 : 1;
    if (!Number.isFinite(rawAlpha) || rawAlpha < 0 || rawAlpha > maxAlpha) {
      throw new RangeError(`Alpha channel out of range in color: "${color}"`);
    }
    alphaFloat = isPercent ? rawAlpha / 100 : rawAlpha;
  }

  const a = Math.round(alphaFloat * 255);
  return packArgb(a, Math.round(r), Math.round(g), Math.round(b));
}

/**
 * Converts an unsigned 32-bit `0xAARRGGBB` integer back to a CSS uppercase hex string.
 * Emits `#RRGGBB` when opaque (unless `includeAlpha === true`), otherwise `#RRGGBBAA`.
 */
export function argbToHex(argb: number, includeAlpha = false): string {
  const { a, r, g, b } = unpackArgb(argb);
  const rgb = `#${toHex2(r)}${toHex2(g)}${toHex2(b)}`;
  if (!includeAlpha && a === 0xff) {
    return rgb;
  }
  return `${rgb}${toHex2(a)}`;
}

/** Converts an unsigned 32-bit `0xAARRGGBB` integer into a CSS `rgba(r, g, b, a)` string. */
export function argbToRgba(argb: number): string {
  const { a, r, g, b } = unpackArgb(argb);
  const alpha = Number((a / 255).toFixed(4));
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

/**
 * Extracts unsigned `0xAARRGGBB` parameters ready to pass directly into
 * Rust `WorkbookEngine.set_theme_tokens` and `CellInkMap::new`.
 */
export function toRustThemeArgs(tokens: CanvasThemeTokens): RustThemeArgs {
  return {
    darkMode: tokens.mode === 'dark',
    cellBack: cssColorToArgb(tokens.cellBg),
    cellText: cssColorToArgb(tokens.cellText),
    darkInk: cssColorToArgb(tokens.inkOnLightFill),
    lightInk: cssColorToArgb(tokens.inkOnDarkFill),
    gridLine: cssColorToArgb(tokens.gridLine),
  };
}

/**
 * Computes W3C WCAG 2.1 relative luminance in `[0, 1]` for an opaque color.
 */
export function relativeLuminance(color: string | number): number {
  const argb = typeof color === 'number' ? color >>> 0 : cssColorToArgb(color);
  const { r, g, b } = unpackArgb(argb);
  return 0.2126 * srgbToLinear(r) + 0.7152 * srgbToLinear(g) + 0.0722 * srgbToLinear(b);
}

/**
 * Computes the WCAG 2.1 contrast ratio in `[1, 21]` between `foreground` and `background`.
 * If `foreground` has alpha < 255, it is alpha-composited over `background` first.
 */
export function wcagContrastRatio(
  foreground: string | number,
  background: string | number,
): number {
  const fgArgb = typeof foreground === 'number' ? foreground >>> 0 : cssColorToArgb(foreground);
  const bgArgb = typeof background === 'number' ? background >>> 0 : cssColorToArgb(background);

  const fg = unpackArgb(fgArgb);
  const bg = unpackArgb(bgArgb);

  let effectiveFg = fgArgb;
  if (fg.a < 0xff) {
    const alpha = fg.a / 255;
    const inv = 1 - alpha;
    effectiveFg = packArgb(
      0xff,
      Math.round(fg.r * alpha + bg.r * inv),
      Math.round(fg.g * alpha + bg.g * inv),
      Math.round(fg.b * alpha + bg.b * inv),
    );
  }

  const l1 = relativeLuminance(effectiveFg);
  const l2 = relativeLuminance(bgArgb);
  const lighter = Math.max(l1, l2);
  const darker = Math.min(l1, l2);
  return (lighter + 0.05) / (darker + 0.05);
}

/** Checks whether a color pair passes WCAG 2.1 AA (`>= 4.5` normal text, `>= 3.0` large text / UI). */
export function meetsWcagAA(
  foreground: string | number,
  background: string | number,
  level: WcagLevel = 'normal-text',
): boolean {
  const threshold = level === 'normal-text' ? 4.5 : 3.0;
  return wcagContrastRatio(foreground, background) >= threshold;
}

export const UI_FONT_STACK =
  "'Segoe UI', 'Inter', 'Be Vietnam Pro', system-ui, -apple-system, 'Arial', 'Microsoft YaHei UI', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans SC', sans-serif";

export const CJK_FONT_STACK =
  "'Microsoft YaHei UI', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans SC', 'Hiragino Sans GB', 'Microsoft JhengHei', sans-serif";

export const MONO_FONT_STACK =
  "'JetBrains Mono', 'Cascadia Mono', 'Consolas', ui-monospace, monospace";

export const LEGACY_CJK_BITMAP_FONT_RE =
  /^(?:宋体|simsun(?:[-_]?(?:ext[bg]|18030))?|新宋体|nsimsun(?:[-_]?18030)?|細明體|细明体|新細明體|新细明体|pmingliu(?:-extb)?|mingliu(?:[-_]?(?:extb|hkscs(?:-extb)?))?|fangsong(?:_gb2312)?|仿宋(?:_gb2312)?|kaiti(?:_gb2312)?|楷体(?:_gb2312)?|dfkai-sb|標楷體)$/i;

export const CJK_NAMED_FONT_RE =
  /[\u2E80-\u9FFF\uF900-\uFAFF]|^(?:microsoft\s+yahei|microsoft\s+jhenghei|pingfang|noto\s+sans\s+(?:cjk|sc|tc|jp|kr)|hiragino|heiti|simhei|黑体|微软雅黑)/i;

/**
 * Normalizes spreadsheet cell font names strictly at display time while keeping the persisted
 * `CellStyle.font_name` (such as `"宋体"`) untouched in the workbook model and `.xlsx` export:
 * legacy 1990s bitmap/serif CJK fonts fall back to ClearType vector sans-serif, and CJK-specific
 * primary families are stripped on Latin/Vietnamese runs so stacked diacritics render in `Segoe UI`.
 */
export function normalizeDisplayFontFamily(
  rawFamily: string | null | undefined,
  forCjkRun = false,
): string {
  if (!rawFamily) return '';
  const trimmed = rawFamily.replace(/["'\\]/g, '').trim();
  if (!trimmed || LEGACY_CJK_BITMAP_FONT_RE.test(trimmed)) {
    return '';
  }
  if (!forCjkRun && CJK_NAMED_FONT_RE.test(trimmed)) {
    return '';
  }
  return trimmed;
}

/**
 * Snaps a logical text anchor coordinate to a physical device pixel boundary (`Math.round(px * dpr) / dpr`)
 * so DirectWrite/Skia ClearType glyphs never straddle fractional physical pixel rows across DPIs.
 */
export function snapTextCoord(coordPx: number, dpr: number): number {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  return Math.round(coordPx * safeDpr) / safeDpr;
}

/**
 * Snaps a logical CSS coordinate to the center of a physical device pixel (`(Math.round(px * dpr) + 0.5) / dpr`)
 * so 1px hairline grid strokes render without multi-pixel anti-aliasing blur across fractional DPIs.
 */
export function crispLine(coordPx: number, dpr: number): number {
  const safeDpr = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
  return (Math.round(coordPx * safeDpr) + 0.5) / safeDpr;
}

function clampByte(n: number): number {
  if (!Number.isFinite(n)) {
    return 0;
  }
  return Math.min(255, Math.max(0, Math.round(n)));
}

function toHex2(byte: number): string {
  return byte.toString(16).toUpperCase().padStart(2, '0');
}

function srgbToLinear(channel8: number): number {
  const s = channel8 / 255;
  return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
}
