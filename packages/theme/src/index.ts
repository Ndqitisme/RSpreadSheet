/**
 * @rspreadsheet/theme — Public entry point
 * Licensed under MIT OR Apache-2.0.
 */

export {
  CJK_FONT_STACK,
  CJK_NAMED_FONT_RE,
  DARK_CANVAS_TOKENS,
  LEGACY_CJK_BITMAP_FONT_RE,
  LIGHT_CANVAS_TOKENS,
  MONO_FONT_STACK,
  PEER_PRESENCE_PALETTE,
  SCROLLBAR_GUTTER_PX,
  SCROLLBAR_MIN_THUMB_H_PX,
  SCROLLBAR_MIN_THUMB_V_PX,
  SCROLLBAR_THUMB_ACTIVE_PX,
  SCROLLBAR_THUMB_IDLE_PX,
  UI_FONT_STACK,
  argbToHex,
  argbToRgba,
  crispLine,
  cssColorToArgb,
  getPeerPresenceColor,
  hexToArgb,
  meetsWcagAA,
  normalizeDisplayFontFamily,
  packArgb,
  relativeLuminance,
  resolveThemeTokens,
  snapTextCoord,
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
  BRAND_LOGO_SMALL_SVG,
  BRAND_LOGO_SVG,
  DEFAULT_ICON_SIZE,
  DEFAULT_ICON_STROKE_WIDTH,
  ICONS,
  ICON_NAMES,
  getIconPath,
  hasIcon,
  renderBrandLogoSvg,
  renderIconSvg,
  type IconName,
  type RenderBrandLogoOptions,
  type RenderIconSvgOptions,
} from './icons.js';

export { bindTouchGestures, type TouchDrag, type TouchGrid, type TouchPoint } from './touch-gestures.js';
