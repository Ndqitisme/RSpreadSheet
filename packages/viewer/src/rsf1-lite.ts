/**
 * `@rspreadsheet/viewer` — Ultra-compact zero-copy RSF1 binary render frame decoder.
 * Reads directly from WASM linear memory without copying cell/border/overlay tables.
 * Licensed under MIT OR Apache-2.0.
 */

export const RSF1_MAGIC = 0x31465352; // "RSF1"
export const RSF1_HEADER_BYTES = 32;
export const RSF1_CELL_STRIDE = 32;
export const RSF1_BORDER_STRIDE = 24;
export const RSF1_OVERLAY_STRIDE = 32;

export const Rsf1Pane = {
  TopLeft: 0,
  TopRight: 1,
  BottomLeft: 2,
  BottomRight: 3,
  Global: 0xff,
} as const;

export const Rsf1Overlay = {
  Selection: 1,
  ActiveCell: 2,
  MarchingAnts: 3,
  PeerPresence: 4,
  SpillBorder: 5,
  SpillBlocked: 6,
  Checkbox: 7,
  FilterButton: 8,
  FindMatch: 9,
  PageBreak: 10,
  PaneSlice: 11,
  CellCoordTag: 12,
  DataBar: 13,
  CellFont: 14,
  CellIcon: 15,
  /** Cells the text of cell `aux` may run over. */
  TextRoom: 16,
} as const;

export const Rsf1BorderStyle = {
  None: 0,
  Thin: 1,
  Medium: 2,
  Thick: 3,
  Dashed: 4,
  Dotted: 5,
  Double: 6,
  Hair: 7,
} as const;

export interface Rsf1Header {
  readonly viewportFlags: number;
  readonly showFrozenRowShadow: boolean;
  readonly showFrozenColShadow: boolean;
  readonly darkMode: boolean;
  readonly hideGridlines: boolean;
  readonly paneCount: number;
  readonly frozenXPx: number;
  readonly frozenYPx: number;
  readonly cellCount: number;
  readonly borderCount: number;
  readonly overlayCount: number;
  readonly stringPoolOff: number;
}

export interface Rsf1CellScratch {
  xPx: number;
  yPx: number;
  wPx: number;
  hPx: number;
  bgArgb: number;
  fgArgb: number;
  strOffset: number;
  strByteLen: number;
  styleFlags: number;
}

export interface Rsf1BorderScratch {
  x1Px: number;
  y1Px: number;
  x2Px: number;
  y2Px: number;
  colorArgb: number;
  lineStyle: number;
  pane: number;
  widthPx: number;
}

export interface Rsf1OverlayItem {
  readonly kind: number;
  readonly pane: number;
  readonly flags: number;
  readonly xPx: number;
  readonly yPx: number;
  readonly wPx: number;
  readonly hPx: number;
  readonly colorArgb: number;
  readonly strOffset: number;
  readonly strByteLen: number;
  readonly aux: number;
  readonly label: string;
}

const utf8Decoder = new TextDecoder('utf-8');

export class Rsf1LiteView {
  readonly bytes: Uint8Array;
  readonly header: Rsf1Header;
  private readonly view: DataView;
  private readonly cellsOff: number;
  private readonly bordersOff: number;
  private readonly overlaysOff: number;
  private readonly poolOff: number;
  private readonly poolLen: number;

  constructor(bytes: Uint8Array) {
    if (bytes.byteLength < RSF1_HEADER_BYTES) {
      throw new Error('RSF1 frame too short');
    }
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (view.getUint32(0, true) !== RSF1_MAGIC) {
      throw new Error('Invalid RSF1 magic');
    }
    const viewportFlags = view.getUint16(4, true);
    const paneCount = view.getUint16(6, true);
    const frozenXPx = view.getFloat32(8, true);
    const frozenYPx = view.getFloat32(12, true);
    const cellCount = view.getUint32(16, true);
    const borderCount = view.getUint32(20, true);
    const overlayCount = view.getUint32(24, true);
    const stringPoolOff = view.getUint32(28, true);

    const cellsOff = RSF1_HEADER_BYTES;
    const bordersOff = cellsOff + cellCount * RSF1_CELL_STRIDE;
    const overlaysOff = bordersOff + borderCount * RSF1_BORDER_STRIDE;
    const minPool = overlaysOff + overlayCount * RSF1_OVERLAY_STRIDE;
    if (stringPoolOff < minPool || stringPoolOff > bytes.byteLength) {
      throw new Error('RSF1 section bounds invalid');
    }

    this.bytes = bytes;
    this.view = view;
    this.cellsOff = cellsOff;
    this.bordersOff = bordersOff;
    this.overlaysOff = overlaysOff;
    this.poolOff = stringPoolOff;
    this.poolLen = bytes.byteLength - stringPoolOff;
    this.header = {
      viewportFlags,
      showFrozenRowShadow: (viewportFlags & 1) !== 0,
      showFrozenColShadow: (viewportFlags & 2) !== 0,
      darkMode: (viewportFlags & 4) !== 0,
      hideGridlines: (viewportFlags & 16) !== 0,
      paneCount,
      frozenXPx,
      frozenYPx,
      cellCount,
      borderCount,
      overlayCount,
      stringPoolOff,
    };
  }

  decodeString(off: number, len: number): string {
    if (len === 0 || off + len > this.poolLen) return '';
    return utf8Decoder.decode(this.bytes.subarray(this.poolOff + off, this.poolOff + off + len));
  }

  readCell(index: number, out: Rsf1CellScratch): Rsf1CellScratch {
    const base = this.cellsOff + index * RSF1_CELL_STRIDE;
    out.xPx = this.view.getFloat32(base, true);
    out.yPx = this.view.getFloat32(base + 4, true);
    out.wPx = this.view.getFloat32(base + 8, true);
    out.hPx = this.view.getFloat32(base + 12, true);
    out.bgArgb = this.view.getUint32(base + 16, true);
    out.fgArgb = this.view.getUint32(base + 20, true);
    out.strOffset = this.view.getUint32(base + 24, true);
    out.strByteLen = this.view.getUint16(base + 28, true);
    out.styleFlags = this.view.getUint16(base + 30, true);
    return out;
  }

  readBorder(index: number, out: Rsf1BorderScratch): Rsf1BorderScratch {
    const base = this.bordersOff + index * RSF1_BORDER_STRIDE;
    out.x1Px = this.view.getFloat32(base, true);
    out.y1Px = this.view.getFloat32(base + 4, true);
    out.x2Px = this.view.getFloat32(base + 8, true);
    out.y2Px = this.view.getFloat32(base + 12, true);
    out.colorArgb = this.view.getUint32(base + 16, true);
    out.lineStyle = this.view.getUint8(base + 20);
    out.pane = this.view.getUint8(base + 21);
    out.widthPx = this.view.getUint16(base + 22, true) / 256;
    return out;
  }

  readOverlay(index: number): Rsf1OverlayItem {
    const base = this.overlaysOff + index * RSF1_OVERLAY_STRIDE;
    const kind = this.view.getUint8(base);
    const pane = this.view.getUint8(base + 1);
    const flags = this.view.getUint16(base + 2, true);
    const xPx = this.view.getFloat32(base + 4, true);
    const yPx = this.view.getFloat32(base + 8, true);
    const wPx = this.view.getFloat32(base + 12, true);
    const hPx = this.view.getFloat32(base + 16, true);
    const colorArgb = this.view.getUint32(base + 20, true);
    const strOffset = this.view.getUint32(base + 24, true);
    const strByteLen = this.view.getUint16(base + 28, true);
    const aux = this.view.getUint16(base + 30, true);
    const usesPool = kind !== Rsf1Overlay.PaneSlice && kind !== Rsf1Overlay.CellCoordTag;
    const label = usesPool ? this.decodeString(strOffset, strByteLen) : '';
    return { kind, pane, flags, xPx, yPx, wPx, hPx, colorArgb, strOffset, strByteLen, aux, label };
  }
}
