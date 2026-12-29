/**
 * @rspreadsheet/core — Google Sheets Dedicated Docked Scrollbar Geometry & Hit-Testing
 *
 * Single source of truth for the `14 CSS px` docked vertical & horizontal scrollbar gutters,
 * rounded pill thumb geometry (`8px` idle -> `10px` hover/active, min `40px` vertical / `48px`
 * horizontal), linear drag mapping, and track page-scroll step calculation.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import {
  SCROLLBAR_GUTTER_PX,
  SCROLLBAR_MIN_THUMB_H_PX,
  SCROLLBAR_MIN_THUMB_V_PX,
  SCROLLBAR_THUMB_ACTIVE_PX,
  SCROLLBAR_THUMB_IDLE_PX,
} from '@rspreadsheet/theme';

export {
  SCROLLBAR_GUTTER_PX,
  SCROLLBAR_MIN_THUMB_H_PX,
  SCROLLBAR_MIN_THUMB_V_PX,
  SCROLLBAR_THUMB_ACTIVE_PX,
  SCROLLBAR_THUMB_IDLE_PX,
};

/** Padding in CSS pixels at both ends of each scrollbar track so rounded pill caps sit cleanly. */
export const SCROLLBAR_TRACK_END_PAD_PX = 2;

/** Page-scroll fraction of visible content span on empty track click (`±0.9 * visibleContentPx`). */
export const SCROLLBAR_PAGE_STEP_RATIO = 0.9;

/** Initial hold delay (`350ms`) before empty-track page-scroll begins auto-repeating. */
export const SCROLLBAR_REPEAT_DELAY_MS = 350;

/** Auto-repeat cadence (`60ms`) while holding primary mouse button on empty scrollbar track. */
export const SCROLLBAR_REPEAT_INTERVAL_MS = 60;

export type ScrollbarAxis = 'x' | 'y';

export interface ScrollbarAxisLayout {
  readonly axis: ScrollbarAxis;
  /** Gutter bounding box in CSS pixels relative to canvas top-left. */
  readonly gutterX: number;
  readonly gutterY: number;
  readonly gutterW: number;
  readonly gutterH: number;
  /** Thumb travel start coordinate along the axis in CSS pixels. */
  readonly trackStart: number;
  /** Total usable thumb travel track length in CSS pixels. */
  readonly trackLen: number;
  /** Visible scrollable pane span in unzoomed logical pixels. */
  readonly visibleContentPx: number;
  /** Total scrollable content span in unzoomed logical pixels. */
  readonly scrollableContentPx: number;
  /** Exact maximum scroll offset in unzoomed logical pixels (`>= 0`). */
  readonly maxScrollPx: number;
  /** Whether content exceeds visible span and a draggable pill thumb is shown. */
  readonly hasThumb: boolean;
  /** Pill thumb start coordinate along the axis in CSS pixels. */
  readonly thumbStart: number;
  /** Pill thumb length along the axis in CSS pixels (`>= 40` vertical / `>= 48` horizontal, clamped to `trackLen`). */
  readonly thumbLen: number;
  /** Pill thumb cross-axis thickness in CSS pixels (`8px` idle, `10px` hover/active). */
  readonly thumbThickness: number;
  /** Pill thumb cross-axis inset from gutter edge in CSS pixels (`3px` idle, `2px` hover/active). */
  readonly thumbInset: number;
  /** Pill thumb bounding box in CSS pixels relative to canvas top-left. */
  readonly thumbX: number;
  readonly thumbY: number;
  readonly thumbW: number;
  readonly thumbH: number;
  readonly thumbRadius: number;
}

export interface DockedScrollbarLayout {
  /** Total canvas viewport dimensions in CSS pixels. */
  readonly viewportWidthCss: number;
  readonly viewportHeightCss: number;
  readonly zoom: number;
  /** Gutter thickness in CSS pixels (`14`). */
  readonly gutterCss: number;
  /** Gutter thickness in unzoomed logical pixels (`14 / zoom`). */
  readonly gutterLogical: number;
  /** Header dimensions in CSS pixels (`rowHeaderWidthPx * zoom`, `colHeaderHeightPx * zoom`). */
  readonly headerWCss: number;
  readonly headerHCss: number;
  /** Usable grid viewport excluding the `14 CSS px` docked gutters, in CSS pixels. */
  readonly gridVwCss: number;
  readonly gridVhCss: number;
  /** Usable grid viewport excluding the `14 CSS px` docked gutters, in unzoomed logical pixels. */
  readonly gridLogicalW: number;
  readonly gridLogicalH: number;
  readonly vertical: ScrollbarAxisLayout;
  readonly horizontal: ScrollbarAxisLayout;
}

export interface DockedScrollbarMetricsInput {
  readonly rowHeaderWidthPx: number;
  readonly colHeaderHeightPx: number;
  readonly frozenWidthPx: number;
  readonly frozenHeightPx: number;
  readonly totalContentWidthPx: number;
  readonly totalContentHeightPx: number;
}

export interface ComputeDockedScrollbarInput {
  readonly viewportWidthCss: number;
  readonly viewportHeightCss: number;
  readonly zoom: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly metrics: DockedScrollbarMetricsInput;
  readonly hoverAxis?: ScrollbarAxis | null;
  readonly activeAxis?: ScrollbarAxis | null;
}

export type DockedScrollbarHit =
  | {
      readonly zone: 'thumb';
      readonly axis: ScrollbarAxis;
      readonly grabOffsetCss: number;
      readonly axisLayout: ScrollbarAxisLayout;
    }
  | {
      readonly zone: 'track';
      readonly axis: ScrollbarAxis;
      readonly direction: -1 | 1;
      readonly pointerPosCss: number;
      readonly axisLayout: ScrollbarAxisLayout;
    }
  | {
      readonly zone: 'track-disabled';
      readonly axis: ScrollbarAxis;
    }
  | {
      readonly zone: 'corner' | 'header-cap';
      readonly axis: null;
    };

export function computeDockedScrollbarLayout(
  input: ComputeDockedScrollbarInput,
): DockedScrollbarLayout {
  const zoom = Number.isFinite(input.zoom) && input.zoom > 0 ? input.zoom : 1;
  const vwCss = Math.max(1, input.viewportWidthCss);
  const vhCss = Math.max(1, input.viewportHeightCss);
  const gutterCss = SCROLLBAR_GUTTER_PX;
  const gutterLogical = gutterCss / zoom;

  const gridVwCss = Math.max(1, vwCss - gutterCss);
  const gridVhCss = Math.max(1, vhCss - gutterCss);
  const gridLogicalW = gridVwCss / zoom;
  const gridLogicalH = gridVhCss / zoom;

  const { metrics } = input;
  const headerW = metrics.rowHeaderWidthPx;
  const headerH = metrics.colHeaderHeightPx;
  const headerWCss = headerW * zoom;
  const headerHCss = headerH * zoom;

  const frozenX = Math.max(headerW, headerW + metrics.frozenWidthPx);
  const frozenY = Math.max(headerH, headerH + metrics.frozenHeightPx);

  // Vertical axis
  const visibleContentH = Math.max(1, gridLogicalH - frozenY);
  const scrollableContentH = Math.max(0, metrics.totalContentHeightPx - metrics.frozenHeightPx);
  const maxScrollY = Math.max(0, scrollableContentH - visibleContentH);

  const vGutterX = Math.max(0, vwCss - gutterCss);
  const vGutterY = headerHCss;
  const vGutterW = gutterCss;
  const vGutterH = Math.max(0, gridVhCss - headerHCss);
  const vPad = vGutterH > SCROLLBAR_TRACK_END_PAD_PX * 2 ? SCROLLBAR_TRACK_END_PAD_PX : 0;
  const vTrackStart = vGutterY + vPad;
  const vTrackLen = Math.max(0, vGutterH - vPad * 2);
  const vExpanded = input.activeAxis === 'y' || input.hoverAxis === 'y';
  const vThickness = vExpanded ? SCROLLBAR_THUMB_ACTIVE_PX : SCROLLBAR_THUMB_IDLE_PX;
  const vInset = (gutterCss - vThickness) / 2;
  const hasVThumb = maxScrollY > 0 && vTrackLen > 0;
  const vMinThumb = Math.min(vTrackLen, SCROLLBAR_MIN_THUMB_V_PX);
  const vThumbLen = hasVThumb
    ? Math.max(
        vMinThumb,
        Math.min(vTrackLen, (visibleContentH / Math.max(1, scrollableContentH)) * vTrackLen),
      )
    : 0;
  const vRatio = hasVThumb ? Math.min(1, Math.max(0, input.scrollY / maxScrollY)) : 0;
  const vThumbStart = vTrackStart + vRatio * Math.max(0, vTrackLen - vThumbLen);

  const vertical: ScrollbarAxisLayout = {
    axis: 'y',
    gutterX: vGutterX,
    gutterY: vGutterY,
    gutterW: vGutterW,
    gutterH: vGutterH,
    trackStart: vTrackStart,
    trackLen: vTrackLen,
    visibleContentPx: visibleContentH,
    scrollableContentPx: scrollableContentH,
    maxScrollPx: maxScrollY,
    hasThumb: hasVThumb,
    thumbStart: vThumbStart,
    thumbLen: vThumbLen,
    thumbThickness: vThickness,
    thumbInset: vInset,
    thumbX: vGutterX + vInset,
    thumbY: vThumbStart,
    thumbW: vThickness,
    thumbH: vThumbLen,
    thumbRadius: vThickness / 2,
  };

  // Horizontal axis
  const visibleContentW = Math.max(1, gridLogicalW - frozenX);
  const scrollableContentW = Math.max(0, metrics.totalContentWidthPx - metrics.frozenWidthPx);
  const maxScrollX = Math.max(0, scrollableContentW - visibleContentW);

  const hGutterX = headerWCss;
  const hGutterY = Math.max(0, vhCss - gutterCss);
  const hGutterW = Math.max(0, gridVwCss - headerWCss);
  const hGutterH = gutterCss;
  const hPad = hGutterW > SCROLLBAR_TRACK_END_PAD_PX * 2 ? SCROLLBAR_TRACK_END_PAD_PX : 0;
  const hTrackStart = hGutterX + hPad;
  const hTrackLen = Math.max(0, hGutterW - hPad * 2);
  const hExpanded = input.activeAxis === 'x' || input.hoverAxis === 'x';
  const hThickness = hExpanded ? SCROLLBAR_THUMB_ACTIVE_PX : SCROLLBAR_THUMB_IDLE_PX;
  const hInset = (gutterCss - hThickness) / 2;
  const hasHThumb = maxScrollX > 0 && hTrackLen > 0;
  const hMinThumb = Math.min(hTrackLen, SCROLLBAR_MIN_THUMB_H_PX);
  const hThumbLen = hasHThumb
    ? Math.max(
        hMinThumb,
        Math.min(hTrackLen, (visibleContentW / Math.max(1, scrollableContentW)) * hTrackLen),
      )
    : 0;
  const hRatio = hasHThumb ? Math.min(1, Math.max(0, input.scrollX / maxScrollX)) : 0;
  const hThumbStart = hTrackStart + hRatio * Math.max(0, hTrackLen - hThumbLen);

  const horizontal: ScrollbarAxisLayout = {
    axis: 'x',
    gutterX: hGutterX,
    gutterY: hGutterY,
    gutterW: hGutterW,
    gutterH: hGutterH,
    trackStart: hTrackStart,
    trackLen: hTrackLen,
    visibleContentPx: visibleContentW,
    scrollableContentPx: scrollableContentW,
    maxScrollPx: maxScrollX,
    hasThumb: hasHThumb,
    thumbStart: hThumbStart,
    thumbLen: hThumbLen,
    thumbThickness: hThickness,
    thumbInset: hInset,
    thumbX: hThumbStart,
    thumbY: hGutterY + hInset,
    thumbW: hThumbLen,
    thumbH: hThickness,
    thumbRadius: hThickness / 2,
  };

  return {
    viewportWidthCss: vwCss,
    viewportHeightCss: vhCss,
    zoom,
    gutterCss,
    gutterLogical,
    headerWCss,
    headerHCss,
    gridVwCss,
    gridVhCss,
    gridLogicalW,
    gridLogicalH,
    vertical,
    horizontal,
  };
}

/**
 * Hit-tests a pointer position `(xCss, yCss)` in canvas CSS pixels against the docked
 * `14px` vertical/horizontal scrollbar gutters, pill thumbs, header caps, and bottom-right corner.
 * Returns `null` when the pointer is inside the usable grid or row/column headers.
 */
export function hitTestDockedScrollbar(
  layout: DockedScrollbarLayout,
  xCss: number,
  yCss: number,
): DockedScrollbarHit | null {
  const inRightStrip = xCss >= layout.gridVwCss;
  const inBottomStrip = yCss >= layout.gridVhCss;
  if (!inRightStrip && !inBottomStrip) {
    return null;
  }
  if (inRightStrip && inBottomStrip) {
    return { zone: 'corner', axis: null };
  }
  if (inRightStrip) {
    if (yCss < layout.headerHCss) {
      return { zone: 'header-cap', axis: null };
    }
    const v = layout.vertical;
    if (!v.hasThumb) {
      return { zone: 'track-disabled', axis: 'y' };
    }
    // Generous full-14px cross-axis hit target on the pill thumb so users never miss the 8px pill!
    if (yCss >= v.thumbStart && yCss <= v.thumbStart + v.thumbLen) {
      return {
        zone: 'thumb',
        axis: 'y',
        grabOffsetCss: yCss - v.thumbStart,
        axisLayout: v,
      };
    }
    return {
      zone: 'track',
      axis: 'y',
      direction: yCss < v.thumbStart ? -1 : 1,
      pointerPosCss: yCss,
      axisLayout: v,
    };
  }

  // inBottomStrip && !inRightStrip
  if (xCss < layout.headerWCss) {
    return { zone: 'header-cap', axis: null };
  }
  const h = layout.horizontal;
  if (!h.hasThumb) {
    return { zone: 'track-disabled', axis: 'x' };
  }
  if (xCss >= h.thumbStart && xCss <= h.thumbStart + h.thumbLen) {
    return {
      zone: 'thumb',
      axis: 'x',
      grabOffsetCss: xCss - h.thumbStart,
      axisLayout: h,
    };
  }
  return {
    zone: 'track',
    axis: 'x',
    direction: xCss < h.thumbStart ? -1 : 1,
    pointerPosCss: xCss,
    axisLayout: h,
  };
}

/**
 * Maps a live pointer coordinate `posCss` during a captured thumb drag linearly to `[0, maxScrollPx]`.
 */
export function computeThumbDragScrollPx(
  posCss: number,
  grabOffsetCss: number,
  trackStartCss: number,
  trackLenCss: number,
  thumbLenCss: number,
  maxScrollPx: number,
): number {
  if (maxScrollPx <= 0) return 0;
  const travel = trackLenCss - thumbLenCss;
  if (travel <= 0) return 0;
  const ratio = Math.min(1, Math.max(0, (posCss - grabOffsetCss - trackStartCss) / travel));
  return ratio * maxScrollPx;
}
