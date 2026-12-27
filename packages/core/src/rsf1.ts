/**
 * @rspreadsheet/core — Zero-Copy RSF1 Binary Render Command Buffer Codec (Little-Endian)
 *
 * Exact wire layout:
 * - Header (32 bytes):
 *   [0..4]   u32 magic           = 0x31465352 ("RSF1")
 *   [4..6]   u16 viewport_flags  = bit0: show_frozen_row_shadow, bit1: show_frozen_col_shadow,
 *                                  bit2: dark_mode, bit3: table_mode, bit4: hide_gridlines
 *   [6..8]   u16 pane_count      = 1..=4
 *   [8..12]  f32 frozen_x_px
 *   [12..16] f32 frozen_y_px
 *   [16..20] u32 cell_count
 *   [20..24] u32 border_count
 *   [24..28] u32 overlay_count
 *   [28..32] u32 string_pool_off
 * - CellDrawCmd (32 bytes stride):
 *   [0..16]  f32 x_px, y_px, w_px, h_px
 *   [16..20] u32 bg_argb (0xAARRGGBB)
 *   [20..24] u32 fg_argb (0xAARRGGBB)
 *   [24..28] u32 str_offset
 *   [28..30] u16 str_byte_len
 *   [30..32] u16 style_flags (0..1 h_align, 2..3 v_align, 4 bold, 5 italic, 6 underline,
 *                             7 strike, 8 wrap, 9 spill_ghost, 10 has_filter_btn, 11 has_comment_dot, 12..15 indent)
 * - BorderSegCmd (24 bytes stride):
 *   [0..16]  f32 x1_px, y1_px, x2_px, y2_px
 *   [16..20] u32 color_argb
 *   [20]     u8  line_style (1=Thin..7=Hair)
 *   [21]     u8  pane (0=TopLeft..3=BottomRight, 0xFF=Global)
 *   [22..24] u16 width_q8 (px * 256)
 * - OverlayCmd (32 bytes stride):
 *   [0]      u8  kind (1=Selection..15=CellIcon)
 *   [1]      u8  pane (0..3, 0xFF=Global)
 *   [2..4]   u16 flags
 *   [4..20]  f32 x_px, y_px, w_px, h_px
 *   [20..24] u32 color_argb (or startCellIndex / row)
 *   [24..28] u32 str_offset (or cellCount / col)
 *   [28..30] u16 str_byte_len
 *   [30..32] u16 aux
 * - UTF-8 String Pool at [string_pool_off .. byteLength]
 *
 * Licensed under MIT OR Apache-2.0.
 */

export const RSF1_MAGIC = 0x31465352; // "RSF1" in ASCII little-endian
export const RSF1_HEADER_BYTES = 32;
export const RSF1_CELL_STRIDE = 32;
export const RSF1_BORDER_STRIDE = 24;
export const RSF1_OVERLAY_STRIDE = 32;

/** Maximum frame buffer accepted by decoder (128 MiB guard against corrupted length fields). */
export const MAX_RSF1_BUFFER_BYTES = 128 * 1024 * 1024;

export const Rsf1ViewportFlags = Object.freeze({
  None: 0,
  /** Bit 0: draw 6px soft shadow below frozen rows (scrollY > 0). */
  ShowFrozenRowShadow: 1 << 0,
  /** Bit 1: draw 6px soft shadow right of frozen columns (scrollX > 0). */
  ShowFrozenColShadow: 1 << 1,
  /** Bit 2: frame colors were resolved against Dark Mode CellInkMap. */
  DarkMode: 1 << 2,
  /** Bit 3: render in Table mode (32px header, 40px row header, 10px pad) instead of Sheet mode. */
  TableMode: 1 << 3,
  /** Bit 4: suppress default cell gridlines. */
  HideGridlines: 1 << 4,
} as const);

export const RSF1_KNOWN_VIEWPORT_FLAGS_MASK =
  Rsf1ViewportFlags.ShowFrozenRowShadow |
  Rsf1ViewportFlags.ShowFrozenColShadow |
  Rsf1ViewportFlags.DarkMode |
  Rsf1ViewportFlags.TableMode |
  Rsf1ViewportFlags.HideGridlines;

export const Rsf1PaneId = Object.freeze({
  TopLeft: 0,
  TopRight: 1,
  BottomLeft: 2,
  BottomRight: 3,
  Global: 0xff,
} as const);

export type Rsf1PaneIdValue = (typeof Rsf1PaneId)[keyof typeof Rsf1PaneId];

export const Rsf1HAlign = Object.freeze({
  Left: 0,
  Center: 1,
  Right: 2,
  Justify: 3,
} as const);

export type Rsf1HAlignValue = (typeof Rsf1HAlign)[keyof typeof Rsf1HAlign];

export const Rsf1VAlign = Object.freeze({
  Top: 0,
  Middle: 1,
  Bottom: 2,
  Distributed: 3,
} as const);

export type Rsf1VAlignValue = (typeof Rsf1VAlign)[keyof typeof Rsf1VAlign];

export const Rsf1StyleFlags = Object.freeze({
  HAlignMask: 0x0003,
  VAlignShift: 2,
  VAlignMask: 0x000c,
  Bold: 1 << 4,
  Italic: 1 << 5,
  Underline: 1 << 6,
  Strike: 1 << 7,
  Wrap: 1 << 8,
  SpillGhost: 1 << 9,
  HasFilterBtn: 1 << 10,
  HasCommentDot: 1 << 11,
  IndentShift: 12,
  IndentMask: 0xf000,
} as const);

export const Rsf1BorderLineStyle = Object.freeze({
  None: 0,
  Thin: 1,
  Medium: 2,
  Thick: 3,
  Dashed: 4,
  Dotted: 5,
  Double: 6,
  Hair: 7,
} as const);

export type Rsf1BorderLineStyleValue =
  (typeof Rsf1BorderLineStyle)[keyof typeof Rsf1BorderLineStyle];

export const Rsf1OverlayKind = Object.freeze({
  Selection: 1,
  ActiveCell: 2,
  MarchingAnts: 3,
  PeerPresence: 4,
  SpillBorder: 5,
  /** Dashed error outline indicating an obstructed #SPILL! target range. */
  SpillBlocked: 6,
  Checkbox: 7,
  FilterButton: 8,
  FindMatch: 9,
  PageBreak: 10,
  /** Maps a contiguous slice of CellDrawCmd / BorderSegCmd records to a specific viewport pane (0..3). */
  PaneSlice: 11,
  /** Optional metadata associating a rendered cell index with logical (row, col) for CellDecoratorPlugin hooks. */
  CellCoordTag: 12,
  /** Native conditional-formatting in-cell Data Bar (`aux` = permille `0..1000`, `colorArgb` = fill ARGB). */
  DataBar: 13,
  /** Font of one cell: `colorArgb` = size in 1/100 pt, `label` = family (`''` = UI font), `aux` = cell index. */
  CellFont: 14,
  /** Icon of a conditional format: `aux` = icon set (high byte) and level from the lowest (low byte). */
  CellIcon: 15,
} as const);

export type Rsf1OverlayKindValue = (typeof Rsf1OverlayKind)[keyof typeof Rsf1OverlayKind];

export const Rsf1SelectionOverlayFlags = Object.freeze({
  HasFillHandle: 1 << 0,
  SuppressFill: 1 << 1,
} as const);

export const Rsf1MarchingAntsOverlayFlags = Object.freeze({
  IsCut: 1 << 0,
  DarkGap: 1 << 1,
} as const);

export const Rsf1CheckboxOverlayFlags = Object.freeze({
  Checked: 1 << 0,
  Disabled: 1 << 1,
} as const);

export const Rsf1FilterOverlayFlags = Object.freeze({
  ActiveFilter: 1 << 0,
  SortAsc: 1 << 1,
  SortDesc: 1 << 2,
} as const);

export const Rsf1FindOverlayFlags = Object.freeze({
  IsCurrentMatch: 1 << 0,
} as const);

export const Rsf1PeerOverlayFlags = Object.freeze({
  ColorSlotMask: 0x000f,
  ShowNameTag: 1 << 4,
  HasMultiCellFill: 1 << 5,
} as const);

export const Rsf1DataBarOverlayFlags = Object.freeze({
  IsNegative: 1 << 0,
  HasBorder: 1 << 1,
} as const);

export type Rsf1ErrorCode =
  | 'BUFFER_TOO_SHORT'
  | 'BUFFER_TOO_LARGE'
  | 'INVALID_MAGIC'
  | 'RESERVED_FLAGS'
  | 'INVALID_PANE_COUNT'
  | 'INVALID_FROZEN_BOUNDS'
  | 'INVALID_GEOMETRY'
  | 'OUT_OF_BOUNDS'
  | 'STRING_OUT_OF_BOUNDS'
  | 'INVALID_UTF8'
  | 'INVALID_OVERLAY';

export class Rsf1DecodeError extends Error {
  readonly code: Rsf1ErrorCode;

  constructor(code: Rsf1ErrorCode, message: string) {
    super(message);
    this.name = 'Rsf1DecodeError';
    this.code = code;
  }
}

export interface Rsf1DecodeOptions {
  /** Reject unknown viewport_flags bits when true (default: false for forward compatibility). */
  readonly strictFlags?: boolean;
  /** Eagerly validate every cell, border, overlay, and UTF-8 string on construction (default: false for O(1) header init). */
  readonly eagerValidate?: boolean;
}

export interface Rsf1Header {
  readonly magic: number;
  readonly viewportFlags: number;
  readonly showFrozenRowShadow: boolean;
  readonly showFrozenColShadow: boolean;
  readonly darkMode: boolean;
  readonly tableMode: boolean;
  readonly hideGridlines: boolean;
  readonly paneCount: number;
  readonly frozenXPx: number;
  readonly frozenYPx: number;
  readonly cellCount: number;
  readonly borderCount: number;
  readonly overlayCount: number;
  readonly stringPoolOff: number;
  readonly byteLength: number;
}

export interface CellStyleFlagFields {
  readonly hAlign: Rsf1HAlignValue;
  readonly vAlign: Rsf1VAlignValue;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strike: boolean;
  readonly wrap: boolean;
  readonly spillGhost: boolean;
  readonly hasFilterBtn: boolean;
  readonly hasCommentDot: boolean;
  readonly indentLevel: number;
}

export interface Rsf1CellGeom {
  xPx: number;
  yPx: number;
  wPx: number;
  hPx: number;
}

export interface Rsf1CellCmd extends Rsf1CellGeom, CellStyleFlagFields {
  bgArgb: number;
  fgArgb: number;
  strOffset: number;
  strByteLen: number;
  styleFlags: number;
  text: string;
}

export interface Rsf1BorderSegCmd {
  x1Px: number;
  y1Px: number;
  x2Px: number;
  y2Px: number;
  colorArgb: number;
  lineStyle: Rsf1BorderLineStyleValue;
  pane: number;
  widthPx: number;
}

export interface Rsf1OverlayCmd {
  kind: Rsf1OverlayKindValue;
  pane: number;
  flags: number;
  xPx: number;
  yPx: number;
  wPx: number;
  hPx: number;
  colorArgb: number;
  strOffset: number;
  strByteLen: number;
  aux: number;
  label: string;
}

const sharedFatalUtf8Decoder = new TextDecoder('utf-8', { fatal: true });
const sharedUtf8Encoder = new TextEncoder();

function isSharedBuffer(buf: ArrayBufferLike): boolean {
  return typeof SharedArrayBuffer !== 'undefined' && buf instanceof SharedArrayBuffer;
}

export function packCellStyleFlags(fields: Partial<CellStyleFlagFields>): number {
  const hAlign = (fields.hAlign ?? Rsf1HAlign.Left) & 0x03;
  const vAlign = ((fields.vAlign ?? Rsf1VAlign.Middle) & 0x03) << Rsf1StyleFlags.VAlignShift;
  const indent =
    Math.min(15, Math.max(0, Math.trunc(fields.indentLevel ?? 0))) << Rsf1StyleFlags.IndentShift;

  let flags = hAlign | vAlign | indent;
  if (fields.bold) flags |= Rsf1StyleFlags.Bold;
  if (fields.italic) flags |= Rsf1StyleFlags.Italic;
  if (fields.underline) flags |= Rsf1StyleFlags.Underline;
  if (fields.strike) flags |= Rsf1StyleFlags.Strike;
  if (fields.wrap) flags |= Rsf1StyleFlags.Wrap;
  if (fields.spillGhost) flags |= Rsf1StyleFlags.SpillGhost;
  if (fields.hasFilterBtn) flags |= Rsf1StyleFlags.HasFilterBtn;
  if (fields.hasCommentDot) flags |= Rsf1StyleFlags.HasCommentDot;
  return flags >>> 0;
}

export function unpackCellStyleFlags(styleFlags: number): CellStyleFlagFields {
  const f = styleFlags & 0xffff;
  return {
    hAlign: (f & Rsf1StyleFlags.HAlignMask) as Rsf1HAlignValue,
    vAlign: ((f & Rsf1StyleFlags.VAlignMask) >>> Rsf1StyleFlags.VAlignShift) as Rsf1VAlignValue,
    bold: (f & Rsf1StyleFlags.Bold) !== 0,
    italic: (f & Rsf1StyleFlags.Italic) !== 0,
    underline: (f & Rsf1StyleFlags.Underline) !== 0,
    strike: (f & Rsf1StyleFlags.Strike) !== 0,
    wrap: (f & Rsf1StyleFlags.Wrap) !== 0,
    spillGhost: (f & Rsf1StyleFlags.SpillGhost) !== 0,
    hasFilterBtn: (f & Rsf1StyleFlags.HasFilterBtn) !== 0,
    hasCommentDot: (f & Rsf1StyleFlags.HasCommentDot) !== 0,
    indentLevel: (f & Rsf1StyleFlags.IndentMask) >>> Rsf1StyleFlags.IndentShift,
  };
}

function toUint8View(source: Uint8Array | ArrayBufferView | ArrayBufferLike): Uint8Array {
  if (source instanceof Uint8Array) {
    return source;
  }
  if (ArrayBuffer.isView(source)) {
    return new Uint8Array(source.buffer, source.byteOffset, source.byteLength);
  }
  if (
    source instanceof ArrayBuffer ||
    (typeof SharedArrayBuffer !== 'undefined' && source instanceof SharedArrayBuffer)
  ) {
    return new Uint8Array(source);
  }
  throw new Rsf1DecodeError('BUFFER_TOO_SHORT', 'RSF1 input must be a Uint8Array or ArrayBuffer.');
}

/**
 * Zero-copy view over a flat `RSF1` binary render command buffer.
 * Reads directly from WASM linear memory or WebView2 SharedBuffer without copying the frame.
 */
export class Rsf1FrameView {
  readonly bytes: Uint8Array;
  readonly header: Rsf1Header;

  private readonly view: DataView;
  private readonly cellsOffset: number;
  private readonly bordersOffset: number;
  private readonly overlaysOffset: number;
  private readonly stringPoolOffset: number;
  private readonly stringPoolLength: number;
  private readonly backedBySharedBuffer: boolean;

  constructor(
    source: Uint8Array | ArrayBufferView | ArrayBufferLike,
    options: Rsf1DecodeOptions = {},
  ) {
    const bytes = toUint8View(source);
    const totalLen = bytes.byteLength;

    if (totalLen < RSF1_HEADER_BYTES) {
      throw new Rsf1DecodeError(
        'BUFFER_TOO_SHORT',
        `RSF1 buffer byteLength (${totalLen}) is smaller than the 32-byte header.`,
      );
    }
    if (totalLen > MAX_RSF1_BUFFER_BYTES) {
      throw new Rsf1DecodeError(
        'BUFFER_TOO_LARGE',
        `RSF1 buffer byteLength (${totalLen}) exceeds safety limit (${MAX_RSF1_BUFFER_BYTES}).`,
      );
    }

    const view = new DataView(bytes.buffer, bytes.byteOffset, totalLen);
    const magic = view.getUint32(0, true);
    if (magic !== RSF1_MAGIC) {
      throw new Rsf1DecodeError(
        'INVALID_MAGIC',
        `Invalid RSF1 magic 0x${magic.toString(16).padStart(8, '0')} (expected 0x31465352).`,
      );
    }

    const viewportFlags = view.getUint16(4, true);
    if (options.strictFlags && (viewportFlags & ~RSF1_KNOWN_VIEWPORT_FLAGS_MASK) !== 0) {
      throw new Rsf1DecodeError(
        'RESERVED_FLAGS',
        `Unknown RSF1 viewport_flags bits: 0x${viewportFlags.toString(16)}.`,
      );
    }

    const paneCount = view.getUint16(6, true);
    if (paneCount < 1 || paneCount > 4) {
      throw new Rsf1DecodeError(
        'INVALID_PANE_COUNT',
        `Invalid RSF1 pane_count ${paneCount} (must be in 1..=4).`,
      );
    }

    const frozenXPx = view.getFloat32(8, true);
    const frozenYPx = view.getFloat32(12, true);
    if (!Number.isFinite(frozenXPx) || frozenXPx < 0 || !Number.isFinite(frozenYPx) || frozenYPx < 0) {
      throw new Rsf1DecodeError(
        'INVALID_FROZEN_BOUNDS',
        `Invalid RSF1 frozen boundaries (${frozenXPx}, ${frozenYPx}); must be finite and >= 0.`,
      );
    }

    const cellCount = view.getUint32(16, true);
    const borderCount = view.getUint32(20, true);
    const overlayCount = view.getUint32(24, true);
    const stringPoolOff = view.getUint32(28, true);

    // Overflow-safe section boundary verification via BigInt.
    const cellsBytesBig = BigInt(cellCount) * BigInt(RSF1_CELL_STRIDE);
    const bordersBytesBig = BigInt(borderCount) * BigInt(RSF1_BORDER_STRIDE);
    const overlaysBytesBig = BigInt(overlayCount) * BigInt(RSF1_OVERLAY_STRIDE);
    const minPoolOffBig =
      BigInt(RSF1_HEADER_BYTES) + cellsBytesBig + bordersBytesBig + overlaysBytesBig;

    if (
      minPoolOffBig > BigInt(totalLen) ||
      BigInt(stringPoolOff) < minPoolOffBig ||
      stringPoolOff > totalLen
    ) {
      throw new Rsf1DecodeError(
        'OUT_OF_BOUNDS',
        `RSF1 section table out of bounds: minStringPoolOff=${minPoolOffBig.toString()}, stringPoolOff=${stringPoolOff}, byteLength=${totalLen}.`,
      );
    }

    this.bytes = bytes;
    this.view = view;
    this.cellsOffset = RSF1_HEADER_BYTES;
    this.bordersOffset = this.cellsOffset + cellCount * RSF1_CELL_STRIDE;
    this.overlaysOffset = this.bordersOffset + borderCount * RSF1_BORDER_STRIDE;
    this.stringPoolOffset = stringPoolOff;
    this.stringPoolLength = totalLen - stringPoolOff;
    this.backedBySharedBuffer = isSharedBuffer(bytes.buffer);

    this.header = Object.freeze({
      magic,
      viewportFlags,
      showFrozenRowShadow: (viewportFlags & Rsf1ViewportFlags.ShowFrozenRowShadow) !== 0,
      showFrozenColShadow: (viewportFlags & Rsf1ViewportFlags.ShowFrozenColShadow) !== 0,
      darkMode: (viewportFlags & Rsf1ViewportFlags.DarkMode) !== 0,
      tableMode: (viewportFlags & Rsf1ViewportFlags.TableMode) !== 0,
      hideGridlines: (viewportFlags & Rsf1ViewportFlags.HideGridlines) !== 0,
      paneCount,
      frozenXPx,
      frozenYPx,
      cellCount,
      borderCount,
      overlayCount,
      stringPoolOff,
      byteLength: totalLen,
    });

    if (options.eagerValidate) {
      this.validateAll();
    }
  }

  /** Decodes a UTF-8 slice from the frame's string pool with strict bounds and UTF-8 checking. */
  decodeString(strOffset: number, strByteLen: number): string {
    if (
      !Number.isInteger(strOffset) ||
      !Number.isInteger(strByteLen) ||
      strOffset < 0 ||
      strByteLen < 0 ||
      strOffset > this.stringPoolLength ||
      strOffset + strByteLen > this.stringPoolLength
    ) {
      throw new Rsf1DecodeError(
        'STRING_OUT_OF_BOUNDS',
        `String slice (offset=${strOffset}, len=${strByteLen}) exceeds string pool length (${this.stringPoolLength}).`,
      );
    }
    if (strByteLen === 0) {
      return '';
    }
    const absStart = this.stringPoolOffset + strOffset;
    const sub = this.bytes.subarray(absStart, absStart + strByteLen);
    // TextDecoder.decode rejects SharedArrayBuffer-backed views in V8/Chromium; copy only the tiny string slice if shared.
    const decodeTarget = this.backedBySharedBuffer ? new Uint8Array(sub) : sub;
    try {
      return sharedFatalUtf8Decoder.decode(decodeTarget);
    } catch (err) {
      throw new Rsf1DecodeError(
        'INVALID_UTF8',
        `Invalid UTF-8 sequence in RSF1 string pool at offset ${strOffset}: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
  }

  /**
   * Reads only the 16-byte geometry `(xPx, yPx, wPx, hPx)` of `CellDrawCmd[index]` without
   * unpacking style flags or decoding UTF-8 text (zero-allocation fast path for Pass C gridlines).
   */
  readCellGeomInto(index: number, target: Rsf1CellGeom): Rsf1CellGeom {
    if (!Number.isInteger(index) || index < 0 || index >= this.header.cellCount) {
      throw new Rsf1DecodeError(
        'OUT_OF_BOUNDS',
        `Cell index ${index} out of range [0, ${this.header.cellCount}).`,
      );
    }
    const base = this.cellsOffset + index * RSF1_CELL_STRIDE;
    const xPx = this.view.getFloat32(base, true);
    const yPx = this.view.getFloat32(base + 4, true);
    const wPx = this.view.getFloat32(base + 8, true);
    const hPx = this.view.getFloat32(base + 12, true);

    if (
      !Number.isFinite(xPx) ||
      !Number.isFinite(yPx) ||
      !Number.isFinite(wPx) ||
      !Number.isFinite(hPx) ||
      wPx < 0 ||
      hPx < 0
    ) {
      throw new Rsf1DecodeError(
        'INVALID_GEOMETRY',
        `Invalid geometry in CellDrawCmd[${index}]: (${xPx}, ${yPx}, ${wPx}, ${hPx}).`,
      );
    }

    target.xPx = xPx;
    target.yPx = yPx;
    target.wPx = wPx;
    target.hPx = hPx;
    return target;
  }

  /**
   * Reads geometry, colors, string pool slice coordinates, and style flags of `CellDrawCmd[index]`
   * WITHOUT decoding the UTF-8 string (`target.text` is reset to `''`). Callers that need text
   * can lazily call `decodeString(target.strOffset, target.strByteLen)` only when `strByteLen > 0`.
   */
  readCellStyleInto(index: number, target: Rsf1CellCmd): Rsf1CellCmd {
    if (!Number.isInteger(index) || index < 0 || index >= this.header.cellCount) {
      throw new Rsf1DecodeError(
        'OUT_OF_BOUNDS',
        `Cell index ${index} out of range [0, ${this.header.cellCount}).`,
      );
    }
    const base = this.cellsOffset + index * RSF1_CELL_STRIDE;
    const xPx = this.view.getFloat32(base, true);
    const yPx = this.view.getFloat32(base + 4, true);
    const wPx = this.view.getFloat32(base + 8, true);
    const hPx = this.view.getFloat32(base + 12, true);

    if (
      !Number.isFinite(xPx) ||
      !Number.isFinite(yPx) ||
      !Number.isFinite(wPx) ||
      !Number.isFinite(hPx) ||
      wPx < 0 ||
      hPx < 0
    ) {
      throw new Rsf1DecodeError(
        'INVALID_GEOMETRY',
        `Invalid geometry in CellDrawCmd[${index}]: (${xPx}, ${yPx}, ${wPx}, ${hPx}).`,
      );
    }

    const bgArgb = this.view.getUint32(base + 16, true);
    const fgArgb = this.view.getUint32(base + 20, true);
    const strOffset = this.view.getUint32(base + 24, true);
    const strByteLen = this.view.getUint16(base + 28, true);
    const styleFlags = this.view.getUint16(base + 30, true);

    target.xPx = xPx;
    target.yPx = yPx;
    target.wPx = wPx;
    target.hPx = hPx;
    target.bgArgb = bgArgb;
    target.fgArgb = fgArgb;
    target.strOffset = strOffset;
    target.strByteLen = strByteLen;
    target.styleFlags = styleFlags;
    target.text = '';

    const mutableFlags = target as {
      -readonly [K in keyof CellStyleFlagFields]: CellStyleFlagFields[K];
    };
    mutableFlags.hAlign = (styleFlags & Rsf1StyleFlags.HAlignMask) as Rsf1HAlignValue;
    mutableFlags.vAlign = ((styleFlags & Rsf1StyleFlags.VAlignMask) >>>
      Rsf1StyleFlags.VAlignShift) as Rsf1VAlignValue;
    mutableFlags.bold = (styleFlags & Rsf1StyleFlags.Bold) !== 0;
    mutableFlags.italic = (styleFlags & Rsf1StyleFlags.Italic) !== 0;
    mutableFlags.underline = (styleFlags & Rsf1StyleFlags.Underline) !== 0;
    mutableFlags.strike = (styleFlags & Rsf1StyleFlags.Strike) !== 0;
    mutableFlags.wrap = (styleFlags & Rsf1StyleFlags.Wrap) !== 0;
    mutableFlags.spillGhost = (styleFlags & Rsf1StyleFlags.SpillGhost) !== 0;
    mutableFlags.hasFilterBtn = (styleFlags & Rsf1StyleFlags.HasFilterBtn) !== 0;
    mutableFlags.hasCommentDot = (styleFlags & Rsf1StyleFlags.HasCommentDot) !== 0;
    mutableFlags.indentLevel =
      (styleFlags & Rsf1StyleFlags.IndentMask) >>> Rsf1StyleFlags.IndentShift;

    return target;
  }

  /** Reads `CellDrawCmd` at `index` into a caller-supplied mutable target (0 object allocation in 60 FPS render loops). */
  readCellInto(index: number, target: Rsf1CellCmd): Rsf1CellCmd {
    this.readCellStyleInto(index, target);
    target.text = this.decodeString(target.strOffset, target.strByteLen);
    return target;
  }

  getCell(index: number): Rsf1CellCmd {
    const scratch = createEmptyCellCmd();
    return this.readCellInto(index, scratch);
  }

  readBorderInto(index: number, target: Rsf1BorderSegCmd): Rsf1BorderSegCmd {
    if (!Number.isInteger(index) || index < 0 || index >= this.header.borderCount) {
      throw new Rsf1DecodeError(
        'OUT_OF_BOUNDS',
        `Border index ${index} out of range [0, ${this.header.borderCount}).`,
      );
    }
    const base = this.bordersOffset + index * RSF1_BORDER_STRIDE;
    const x1Px = this.view.getFloat32(base, true);
    const y1Px = this.view.getFloat32(base + 4, true);
    const x2Px = this.view.getFloat32(base + 8, true);
    const y2Px = this.view.getFloat32(base + 12, true);
    if (
      !Number.isFinite(x1Px) ||
      !Number.isFinite(y1Px) ||
      !Number.isFinite(x2Px) ||
      !Number.isFinite(y2Px)
    ) {
      throw new Rsf1DecodeError(
        'INVALID_GEOMETRY',
        `Invalid geometry in BorderSegCmd[${index}]: (${x1Px}, ${y1Px}) -> (${x2Px}, ${y2Px}).`,
      );
    }
    const colorArgb = this.view.getUint32(base + 16, true);
    const rawLineStyle = this.view.getUint8(base + 20);
    if (rawLineStyle > Rsf1BorderLineStyle.Hair) {
      throw new Rsf1DecodeError(
        'INVALID_GEOMETRY',
        `Unknown BorderSegCmd lineStyle ${rawLineStyle} at index ${index}.`,
      );
    }
    const lineStyle = rawLineStyle as Rsf1BorderLineStyleValue;
    const pane = this.view.getUint8(base + 21);
    if (pane > Rsf1PaneId.BottomRight && pane !== Rsf1PaneId.Global) {
      throw new Rsf1DecodeError(
        'INVALID_PANE_COUNT',
        `Invalid BorderSegCmd pane ${pane} at index ${index}.`,
      );
    }
    const widthQ8 = this.view.getUint16(base + 22, true);

    target.x1Px = x1Px;
    target.y1Px = y1Px;
    target.x2Px = x2Px;
    target.y2Px = y2Px;
    target.colorArgb = colorArgb;
    target.lineStyle = lineStyle;
    target.pane = pane;
    target.widthPx = widthQ8 / 256;
    return target;
  }

  getBorder(index: number): Rsf1BorderSegCmd {
    const scratch: Rsf1BorderSegCmd = {
      x1Px: 0,
      y1Px: 0,
      x2Px: 0,
      y2Px: 0,
      colorArgb: 0,
      lineStyle: Rsf1BorderLineStyle.Thin,
      pane: Rsf1PaneId.BottomRight,
      widthPx: 1,
    };
    return this.readBorderInto(index, scratch);
  }

  readOverlayInto(index: number, target: Rsf1OverlayCmd): Rsf1OverlayCmd {
    if (!Number.isInteger(index) || index < 0 || index >= this.header.overlayCount) {
      throw new Rsf1DecodeError(
        'OUT_OF_BOUNDS',
        `Overlay index ${index} out of range [0, ${this.header.overlayCount}).`,
      );
    }
    const base = this.overlaysOffset + index * RSF1_OVERLAY_STRIDE;
    const rawKind = this.view.getUint8(base);
    if (rawKind < Rsf1OverlayKind.Selection || rawKind > Rsf1OverlayKind.CellIcon) {
      throw new Rsf1DecodeError(
        'INVALID_OVERLAY',
        `Unknown OverlayCmd kind ${rawKind} at index ${index}.`,
      );
    }
    const kind = rawKind as Rsf1OverlayKindValue;
    const pane = this.view.getUint8(base + 1);
    if (pane > Rsf1PaneId.BottomRight && pane !== Rsf1PaneId.Global) {
      throw new Rsf1DecodeError(
        'INVALID_PANE_COUNT',
        `Invalid OverlayCmd pane ${pane} at index ${index}.`,
      );
    }
    const flags = this.view.getUint16(base + 2, true);
    const xPx = this.view.getFloat32(base + 4, true);
    const yPx = this.view.getFloat32(base + 8, true);
    const wPx = this.view.getFloat32(base + 12, true);
    const hPx = this.view.getFloat32(base + 16, true);
    if (
      !Number.isFinite(xPx) ||
      !Number.isFinite(yPx) ||
      !Number.isFinite(wPx) ||
      !Number.isFinite(hPx) ||
      wPx < 0 ||
      hPx < 0
    ) {
      throw new Rsf1DecodeError(
        'INVALID_GEOMETRY',
        `Invalid geometry in OverlayCmd[${index}]: (${xPx}, ${yPx}, ${wPx}, ${hPx}).`,
      );
    }
    const colorArgb = this.view.getUint32(base + 20, true);
    const strOffset = this.view.getUint32(base + 24, true);
    const strByteLen = this.view.getUint16(base + 28, true);
    const aux = this.view.getUint16(base + 30, true);

    // PaneSlice & CellCoordTag repurpose strOffset/colorArgb for integer indices when strByteLen === 0.
    const usesStringPool =
      kind !== Rsf1OverlayKind.PaneSlice && kind !== Rsf1OverlayKind.CellCoordTag;
    const label = usesStringPool ? this.decodeString(strOffset, strByteLen) : '';

    if (kind === Rsf1OverlayKind.PaneSlice) {
      // colorArgb = startCellIndex, strOffset = cellCount
      if (colorArgb + strOffset > this.header.cellCount) {
        throw new Rsf1DecodeError(
          'OUT_OF_BOUNDS',
          `PaneSlice overlay[${index}] cell range (${colorArgb}..${colorArgb + strOffset}) exceeds cellCount (${this.header.cellCount}).`,
        );
      }
    } else if (kind === Rsf1OverlayKind.CellCoordTag) {
      if (strByteLen > 0 && aux >= this.header.cellCount) {
        throw new Rsf1DecodeError(
          'OUT_OF_BOUNDS',
          `CellCoordTag overlay[${index}] references invalid cell index ${aux} (cellCount=${this.header.cellCount}).`,
        );
      }
    }

    target.kind = kind;
    target.pane = pane;
    target.flags = flags;
    target.xPx = xPx;
    target.yPx = yPx;
    target.wPx = wPx;
    target.hPx = hPx;
    target.colorArgb = colorArgb;
    target.strOffset = strOffset;
    target.strByteLen = strByteLen;
    target.aux = aux;
    target.label = label;
    return target;
  }

  getOverlay(index: number): Rsf1OverlayCmd {
    const scratch = createEmptyOverlayCmd();
    return this.readOverlayInto(index, scratch);
  }

  /** Eagerly validates every record and UTF-8 string slice in the frame. */
  validateAll(): void {
    const cell = createEmptyCellCmd();
    for (let i = 0; i < this.header.cellCount; i++) {
      this.readCellInto(i, cell);
    }
    const border: Rsf1BorderSegCmd = {
      x1Px: 0,
      y1Px: 0,
      x2Px: 0,
      y2Px: 0,
      colorArgb: 0,
      lineStyle: Rsf1BorderLineStyle.Thin,
      pane: 0,
      widthPx: 1,
    };
    for (let i = 0; i < this.header.borderCount; i++) {
      this.readBorderInto(i, border);
    }
    const overlay = createEmptyOverlayCmd();
    for (let i = 0; i < this.header.overlayCount; i++) {
      this.readOverlayInto(i, overlay);
    }
  }
}

export function createEmptyCellGeom(): Rsf1CellGeom {
  return { xPx: 0, yPx: 0, wPx: 0, hPx: 0 };
}

export function createEmptyCellCmd(): Rsf1CellCmd {
  return {
    xPx: 0,
    yPx: 0,
    wPx: 0,
    hPx: 0,
    bgArgb: 0,
    fgArgb: 0,
    strOffset: 0,
    strByteLen: 0,
    styleFlags: 0,
    text: '',
    hAlign: Rsf1HAlign.Left,
    vAlign: Rsf1VAlign.Middle,
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    wrap: false,
    spillGhost: false,
    hasFilterBtn: false,
    hasCommentDot: false,
    indentLevel: 0,
  };
}

export function createEmptyOverlayCmd(): Rsf1OverlayCmd {
  return {
    kind: Rsf1OverlayKind.Selection,
    pane: Rsf1PaneId.BottomRight,
    flags: 0,
    xPx: 0,
    yPx: 0,
    wPx: 0,
    hPx: 0,
    colorArgb: 0,
    strOffset: 0,
    strByteLen: 0,
    aux: 0,
    label: '',
  };
}

export function decodeRsf1Frame(
  source: Uint8Array | ArrayBufferView | ArrayBufferLike,
  options?: Rsf1DecodeOptions,
): Rsf1FrameView {
  return new Rsf1FrameView(source, options);
}

/* ============================================================================
 * Rsf1Encoder — Compact Little-Endian Frame Builder (used by StandaloneLightBackend & tests)
 * ============================================================================ */

export interface Rsf1CellInput {
  readonly xPx: number;
  readonly yPx: number;
  readonly wPx: number;
  readonly hPx: number;
  readonly bgArgb: number;
  readonly fgArgb: number;
  readonly text?: string;
  readonly styleFlags?: number;
  readonly style?: Partial<CellStyleFlagFields>;
}

export interface Rsf1BorderInput {
  readonly x1Px: number;
  readonly y1Px: number;
  readonly x2Px: number;
  readonly y2Px: number;
  readonly colorArgb: number;
  readonly lineStyle?: Rsf1BorderLineStyleValue;
  readonly pane?: number;
  readonly widthPx?: number;
}

export interface Rsf1OverlayInput {
  readonly kind: Rsf1OverlayKindValue;
  readonly pane?: number;
  readonly flags?: number;
  readonly xPx: number;
  readonly yPx: number;
  readonly wPx: number;
  readonly hPx: number;
  readonly colorArgb?: number;
  readonly label?: string;
  /** Raw u32 slot when `kind` is `PaneSlice` (cellCount) or `CellCoordTag` (col). */
  readonly rawStrOffset?: number;
  readonly rawStrByteLen?: number;
  readonly aux?: number;
}

export interface Rsf1EncodeInput {
  readonly viewportFlags?: number;
  readonly paneCount?: number;
  readonly frozenXPx?: number;
  readonly frozenYPx?: number;
  readonly cells?: readonly Rsf1CellInput[];
  readonly borders?: readonly Rsf1BorderInput[];
  readonly overlays?: readonly Rsf1OverlayInput[];
}

interface InternedSlice {
  readonly offset: number;
  readonly byteLen: number;
}

export class Rsf1Encoder {
  encode(input: Rsf1EncodeInput): Uint8Array {
    const cells = input.cells ?? [];
    const borders = input.borders ?? [];
    const overlays = input.overlays ?? [];
    const paneCount = input.paneCount ?? 1;
    if (paneCount < 1 || paneCount > 4) {
      throw new RangeError(`Rsf1Encoder paneCount (${paneCount}) must be in 1..=4.`);
    }
    const frozenXPx = input.frozenXPx ?? 0;
    const frozenYPx = input.frozenYPx ?? 0;
    if (!Number.isFinite(frozenXPx) || frozenXPx < 0 || !Number.isFinite(frozenYPx) || frozenYPx < 0) {
      throw new RangeError(`Rsf1Encoder frozen bounds (${frozenXPx}, ${frozenYPx}) must be >= 0.`);
    }

    const stringChunks: Uint8Array[] = [];
    const interned = new Map<string, InternedSlice>();
    let poolByteLen = 0;

    const internString = (str: string | undefined): InternedSlice => {
      if (!str || str.length === 0) {
        return { offset: 0, byteLen: 0 };
      }
      const existing = interned.get(str);
      if (existing) {
        return existing;
      }
      let encoded = sharedUtf8Encoder.encode(str);
      if (encoded.byteLength > 0xffff) {
        // Truncate safely on a valid UTF-8 codepoint boundary <= 65535 bytes.
        let cut = 0xffff;
        while (cut > 0 && (encoded[cut]! & 0xc0) === 0x80) {
          cut--;
        }
        encoded = encoded.subarray(0, cut);
      }
      const slice: InternedSlice = { offset: poolByteLen, byteLen: encoded.byteLength };
      stringChunks.push(encoded);
      poolByteLen += encoded.byteLength;
      interned.set(str, slice);
      return slice;
    };

    const cellSlices: InternedSlice[] = new Array(cells.length);
    for (let i = 0; i < cells.length; i++) {
      cellSlices[i] = internString(cells[i]!.text);
    }

    const overlaySlices: InternedSlice[] = new Array(overlays.length);
    for (let i = 0; i < overlays.length; i++) {
      const ov = overlays[i]!;
      if (ov.kind === Rsf1OverlayKind.PaneSlice || ov.kind === Rsf1OverlayKind.CellCoordTag) {
        overlaySlices[i] = {
          offset: (ov.rawStrOffset ?? 0) >>> 0,
          byteLen: (ov.rawStrByteLen ?? 0) & 0xffff,
        };
      } else {
        overlaySlices[i] = internString(ov.label);
      }
    }

    const cellsOff = RSF1_HEADER_BYTES;
    const bordersOff = cellsOff + cells.length * RSF1_CELL_STRIDE;
    const overlaysOff = bordersOff + borders.length * RSF1_BORDER_STRIDE;
    const stringPoolOff = overlaysOff + overlays.length * RSF1_OVERLAY_STRIDE;
    const totalBytes = stringPoolOff + poolByteLen;

    const out = new Uint8Array(totalBytes);
    const view = new DataView(out.buffer, out.byteOffset, out.byteLength);

    // Header (32 bytes)
    view.setUint32(0, RSF1_MAGIC, true);
    view.setUint16(4, (input.viewportFlags ?? 0) & 0xffff, true);
    view.setUint16(6, paneCount, true);
    view.setFloat32(8, frozenXPx, true);
    view.setFloat32(12, frozenYPx, true);
    view.setUint32(16, cells.length >>> 0, true);
    view.setUint32(20, borders.length >>> 0, true);
    view.setUint32(24, overlays.length >>> 0, true);
    view.setUint32(28, stringPoolOff >>> 0, true);

    // Cells (32 bytes each)
    for (let i = 0; i < cells.length; i++) {
      const c = cells[i]!;
      const s = cellSlices[i]!;
      const base = cellsOff + i * RSF1_CELL_STRIDE;
      const flags =
        c.styleFlags !== undefined
          ? c.styleFlags & 0xffff
          : c.style
            ? packCellStyleFlags(c.style)
            : packCellStyleFlags({});
      view.setFloat32(base, c.xPx, true);
      view.setFloat32(base + 4, c.yPx, true);
      view.setFloat32(base + 8, c.wPx, true);
      view.setFloat32(base + 12, c.hPx, true);
      view.setUint32(base + 16, c.bgArgb >>> 0, true);
      view.setUint32(base + 20, c.fgArgb >>> 0, true);
      view.setUint32(base + 24, s.offset >>> 0, true);
      view.setUint16(base + 28, s.byteLen & 0xffff, true);
      view.setUint16(base + 30, flags, true);
    }

    // Borders (24 bytes each)
    for (let i = 0; i < borders.length; i++) {
      const b = borders[i]!;
      const base = bordersOff + i * RSF1_BORDER_STRIDE;
      const widthQ8 = Math.min(0xffff, Math.max(1, Math.round((b.widthPx ?? 1) * 256)));
      view.setFloat32(base, b.x1Px, true);
      view.setFloat32(base + 4, b.y1Px, true);
      view.setFloat32(base + 8, b.x2Px, true);
      view.setFloat32(base + 12, b.y2Px, true);
      view.setUint32(base + 16, b.colorArgb >>> 0, true);
      view.setUint8(base + 20, b.lineStyle ?? Rsf1BorderLineStyle.Thin);
      view.setUint8(base + 21, b.pane ?? Rsf1PaneId.BottomRight);
      view.setUint16(base + 22, widthQ8, true);
    }

    // Overlays (32 bytes each)
    for (let i = 0; i < overlays.length; i++) {
      const ov = overlays[i]!;
      const s = overlaySlices[i]!;
      const base = overlaysOff + i * RSF1_OVERLAY_STRIDE;
      view.setUint8(base, ov.kind);
      view.setUint8(base + 1, ov.pane ?? Rsf1PaneId.BottomRight);
      view.setUint16(base + 2, (ov.flags ?? 0) & 0xffff, true);
      view.setFloat32(base + 4, ov.xPx, true);
      view.setFloat32(base + 8, ov.yPx, true);
      view.setFloat32(base + 12, ov.wPx, true);
      view.setFloat32(base + 16, ov.hPx, true);
      view.setUint32(base + 20, (ov.colorArgb ?? 0) >>> 0, true);
      view.setUint32(base + 24, s.offset >>> 0, true);
      view.setUint16(base + 28, s.byteLen & 0xffff, true);
      view.setUint16(base + 30, (ov.aux ?? 0) & 0xffff, true);
    }

    // UTF-8 String Pool
    let cursor = stringPoolOff;
    for (const chunk of stringChunks) {
      out.set(chunk, cursor);
      cursor += chunk.byteLength;
    }

    return out;
  }
}

export function encodeRsf1Frame(input: Rsf1EncodeInput): Uint8Array {
  return new Rsf1Encoder().encode(input);
}
