//! `rspreadsheet-layout` — Pure-`std` Fenwick-tree pixel spatial index, 4-pane frozen viewport
//! layout, WCAG `CellInkMap` Dark Mode contrast lifter, render-only `CellLookProvider` conditional
//! formatting evaluator, whole-cell/merge-aware print pagination, and zero-copy Little-Endian
//! `RSF1` binary render command buffer codec.
//!
//! Zero external dependencies (`rspreadsheet-model` + `rspreadsheet-locale` + Rust `std` only),
//! `#![forbid(unsafe_code)]`, compatible with `wasm32-unknown-unknown` and `rust-version = "1.75"`.

#![forbid(unsafe_code)]

pub mod encoder;
pub mod ink_map;
pub mod look;
pub mod print;
pub mod spatial;

pub use encoder::{
    BorderSegCmd, CellDrawCmd, DecodedCellCmd, DecodedOverlayCmd, DecodedRsf1Frame, FindMatchInput,
    FrameEncoder, MAX_RSF1_BUFFER_BYTES, OVERLAY_CHECKBOX_CHECKED, OVERLAY_CHECKBOX_DISABLED,
    OVERLAY_DATABAR_HAS_BORDER, OVERLAY_DATABAR_IS_NEGATIVE, OVERLAY_FILTER_ACTIVE,
    OVERLAY_FILTER_SORT_ASC, OVERLAY_FILTER_SORT_DESC, OVERLAY_FIND_CURRENT_MATCH,
    OVERLAY_MARCHING_ANTS_DARK_GAP, OVERLAY_MARCHING_ANTS_IS_CUT, OVERLAY_PEER_COLOR_SLOT_MASK,
    OVERLAY_PEER_HAS_MULTI_CELL_FILL, OVERLAY_PEER_SHOW_NAME_TAG,
    OVERLAY_SELECTION_HAS_FILL_HANDLE, OVERLAY_SELECTION_SUPPRESS_FILL, OverlayCmd, OverlayKind,
    PeerOverlayInput, RSF1_BORDER_STRIDE, RSF1_CELL_STRIDE, RSF1_HEADER_BYTES,
    RSF1_KNOWN_VIEWPORT_FLAGS_MASK, RSF1_MAGIC, RSF1_OVERLAY_STRIDE, RenderFrameInput,
    Rsf1BorderLineStyle, Rsf1DecodeError, Rsf1HAlign, Rsf1Header, Rsf1VAlign, SpillOverlayInput,
    STYLE_FLAG_BOLD, STYLE_FLAG_H_ALIGN_MASK, STYLE_FLAG_HAS_COMMENT_DOT,
    STYLE_FLAG_HAS_FILTER_BTN, STYLE_FLAG_INDENT_MASK, STYLE_FLAG_INDENT_SHIFT, STYLE_FLAG_ITALIC,
    STYLE_FLAG_SPILL_GHOST, STYLE_FLAG_STRIKE, STYLE_FLAG_UNDERLINE, STYLE_FLAG_V_ALIGN_MASK,
    STYLE_FLAG_V_ALIGN_SHIFT, STYLE_FLAG_WRAP, VIEWPORT_FLAG_DARK_MODE,
    VIEWPORT_FLAG_HIDE_GRIDLINES, VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW,
    VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW, VIEWPORT_FLAG_TABLE_MODE, decode_rsf1_frame,
    pack_style_flags,
};
pub use ink_map::{
    CellInkMap, PEER_PRESENCE_PALETTE, PeerColorTokens, ThemePalette, from_hsl,
    hash_peer_color_slot, opaque_argb, pack_argb, peer_presence_color, to_hsl, unpack_argb,
};
pub use look::{
    AddedFontStyles, CellLook, CellLookProvider, DataBarLook, IconSetBadge,
    SheetConditionalLookEvaluator, lerp_argb,
};
pub use print::{
    PRINT_COL_HEADING_HEIGHT_PX, PRINT_ROW_HEADING_WIDTH_PX, PX_PER_INCH_96DPI, PX_PER_MM_96DPI,
    PageSlice, PrintCellLayout, paginate_for_print, paginate_for_print_with_culture,
};
pub use spatial::{
    AxisRange, CanvasHit, PaneHit, PaneId, PaneVisibleSlice, ViewportSpatialIndex,
    VisibleViewportLayout, default_col_header_height_px, default_row_header_width_px,
};
