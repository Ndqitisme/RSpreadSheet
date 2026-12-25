/**
 * @rspreadsheet/theme — Public entry point
 * Licensed under MIT OR Apache-2.0.
 */

export {
  DARK_CANVAS_TOKENS,
  LIGHT_CANVAS_TOKENS,
  PEER_PRESENCE_PALETTE,
  argbToHex,
  argbToRgba,
  cssColorToArgb,
  getPeerPresenceColor,
  hexToArgb,
  meetsWcagAA,
  packArgb,
  relativeLuminance,
  resolveThemeTokens,
  toRustThemeArgs,
  unpackArgb,
  wcagContrastRatio,
  type ArgbComponents,
  type CanvasThemeOverrides,
  type CanvasThemeTokens,
  type PeerPresenceColor,
  type RustThemeArgs,
  type ThemeMode,
  type WcagLevel,
} from './palette.js';

export {
  DEFAULT_ICON_SIZE,
  DEFAULT_ICON_STROKE_WIDTH,
  ICONS,
  ICON_NAMES,
  getIconPath,
  hasIcon,
  renderIconSvg,
  type IconName,
  type RenderIconSvgOptions,
} from './icons.js';
