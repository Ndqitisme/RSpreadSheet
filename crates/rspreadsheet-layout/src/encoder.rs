//! Zero-copy Little-Endian `RSF1` binary render command buffer encoder (`FrameEncoder`) and
//! strict reference decoder (`decode_rsf1_frame`).
//!
//! ## Wire Layout (`RSF1` v1 — Little-Endian, 100% compatible with `@rspreadsheet/core`)
//!
//! ```text
//! +-----------------------------------------------------------------------+
//! | 1. Header (32 bytes, offset 0..32)                                    |
//! |   0..4   u32  magic           = 0x31465352 ("RSF1")                   |
//! |   4..6   u16  viewport_flags  bit0: frozen_row_shadow (6px, sy > 0)   |
//! |                               bit1: frozen_col_shadow (6px, sx > 0)   |
//! |                               bit2: dark_mode                         |
//! |                               bit3: table_mode                        |
//! |                               bit4: hide_gridlines                    |
//! |   6..8   u16  pane_count      1..=4                                   |
//! |   8..12  f32  frozen_x_px     header_x_px + frozen_cols_width_px      |
//! |  12..16  f32  frozen_y_px     header_y_px + frozen_rows_height_px     |
//! |  16..20  u32  cell_count      number of 32-byte CellDrawCmd records   |
//! |  20..24  u32  border_count    number of 24-byte BorderSegCmd records  |
//! |  24..28  u32  overlay_count   number of 32-byte OverlayCmd records    |
//! |  28..32  u32  string_pool_off byte offset to UTF-8 string pool        |
//! +-----------------------------------------------------------------------+
//! | 2. CellDrawCmd[cell_count] (32 bytes fixed stride each)               |
//! |   0..4   f32  x_px                                                    |
//! |   4..8   f32  y_px                                                    |
//! |   8..12  f32  w_px                                                    |
//! |  12..16  f32  h_px                                                    |
//! |  16..20  u32  bg_argb         resolved fill / zebra / theme surface   |
//! |  20..24  u32  fg_argb         resolved through CellInkMap WCAG        |
//! |  24..28  u32  str_offset      0-based offset inside string pool       |
//! |  28..30  u16  str_byte_len    UTF-8 byte length                       |
//! |  30..32  u16  style_flags     bits 0..1: h_align, 2..3: v_align,      |
//! |                               4: bold, 5: italic, 6: underline,       |
//! |                               7: strike, 8: wrap, 9: spill_ghost,     |
//! |                               10: has_filter_btn, 11: has_comment_dot,|
//! |                               12..15: indent_level (0..=15)           |
//! +-----------------------------------------------------------------------+
//! | 3. BorderSegCmd[border_count] (24 bytes fixed stride each)            |
//! |   0..4   f32  x1_px                                                   |
//! |   4..8   f32  y1_px                                                   |
//! |   8..12  f32  x2_px                                                   |
//! |  12..16  f32  y2_px                                                   |
//! |  16..20  u32  color_argb      resolved via CellInkMap::resolve_border |
//! |  20..24  u32  style_and_pane  LE: [line_style: u8, pane: u8,          |
//! |                                    width_q8: u16 (px * 256)]          |
//! +-----------------------------------------------------------------------+
//! | 4. OverlayCmd[overlay_count] (32 bytes fixed stride each)             |
//! |   0      u8   kind            1..=14 (Selection, ActiveCell,          |
//! |                               MarchingAnts, PeerPresence, SpillBorder,|
//! |                               SpillBlocked, Checkbox, FilterButton,   |
//! |                               FindMatch, PageBreak, PaneSlice,        |
//! |                               CellCoordTag, DataBar, CellFont)        |
//! |   1      u8   pane            0..=3 or 0xFF (Global)                  |
//! |   2..4   u16  flags           kind-specific bitflags                  |
//! |   4..8   f32  x_px                                                    |
//! |   8..12  f32  y_px                                                    |
//! |  12..16  f32  w_px                                                    |
//! |  16..20  f32  h_px                                                    |
//! |  20..24  u32  color_argb      primary ARGB (or index for PaneSlice)   |
//! |  24..28  u32  str_offset      pool offset (or count/col for meta)     |
//! |  28..30  u16  str_byte_len    UTF-8 label length                      |
//! |  30..32  u16  aux             auxiliary payload (peer_id, ratio, idx) |
//! +-----------------------------------------------------------------------+
//! | 5. Deduplicated UTF-8 String Pool (string_pool_off .. total_len)      |
//! +-----------------------------------------------------------------------+
//! ```

use std::collections::HashSet;
use std::fmt;

use rspreadsheet_locale::{
    builtin_num_fmt_code, format_excel_text, format_excel_value, NumberCulture,
};
use rspreadsheet_model::{
    resolve_stable_range, BorderEdge, BorderStyle, CellBorders, CellStyle, CellValue, ColId,
    HorizontalAlign, SheetId, SheetStore, SortOrder, VerticalAlign, VisualRect, Workbook,
};

use crate::ink_map::{peer_presence_color, CellInkMap, ThemePalette};
use crate::look::{CellLook, CellLookProvider, RuleContext, SheetConditionalLookEvaluator};
use crate::print::{paginate_for_print, PageSlice};
use crate::spatial::{
    default_col_header_height_px, default_row_header_width_px, PaneId, ViewportSpatialIndex,
};

/// Little-Endian ASCII magic `"RSF1"` (`[0x52, 0x53, 0x46, 0x31]`).
pub const RSF1_MAGIC: u32 = 0x3146_5352;
/// Fixed byte size of the `RSF1` frame header (`32` bytes).
pub const RSF1_HEADER_BYTES: usize = 32;
/// Fixed byte stride of one [`CellDrawCmd`] (`32` bytes).
pub const RSF1_CELL_STRIDE: usize = 32;
/// Fixed byte stride of one [`BorderSegCmd`] (`24` bytes).
pub const RSF1_BORDER_STRIDE: usize = 24;
/// Fixed byte stride of one [`OverlayCmd`] (`32` bytes).
pub const RSF1_OVERLAY_STRIDE: usize = 32;
/// Font size of the UI, which cells without an explicit size use.
const DEFAULT_FONT_SIZE_PT: f32 = 11.0;
/// Farthest a text is followed past its own cell.
const MAX_TEXT_REACH_PX: f32 = 4096.0;

/// Column of a pane: visual index, id, width and left edge in pixels.
type LaneCol = (u32, ColId, f32, f32);

/// Width no one-line text of this size exceeds, up to [`MAX_TEXT_REACH_PX`].
fn text_reach_px(text: &str, font_size_pt: f32) -> f32 {
    (text.chars().count() as f32 * font_size_pt * 1.6).min(MAX_TEXT_REACH_PX)
}

/// Whether a cell shows its text on one line that could be wider than `w_px`.
pub(crate) fn text_may_spill(value: &CellValue, style: &CellStyle, text: &str, w_px: f32) -> bool {
    matches!(value, CellValue::Text(_))
        && !style.wrap_text
        && !matches!(
            style.h_align,
            HorizontalAlign::Fill | HorizontalAlign::Justify | HorizontalAlign::Distributed
        )
        && text.len() as f32 * style.font_size_pt * 0.25 > w_px - 24.0
}

/// First and last column, out of `len`, that the text of column `k` can use on its open sides.
pub(crate) fn free_run(
    k: usize,
    len: usize,
    h_align: Rsf1HAlign,
    is_free: impl Fn(usize) -> bool,
) -> (usize, usize) {
    let (mut lo, mut hi) = (k, k);
    while h_align != Rsf1HAlign::Left && lo > 0 && is_free(lo - 1) {
        lo -= 1;
    }
    while h_align != Rsf1HAlign::Right && hi + 1 < len && is_free(hi + 1) {
        hi += 1;
    }
    (lo, hi)
}

/// Safety upper bound accepted by [`decode_rsf1_frame`] (`128 MiB`).
pub const MAX_RSF1_BUFFER_BYTES: usize = 128 * 1024 * 1024;

/// `viewport_flags` bit 0: draw `6px` soft shadow below frozen rows (`frozen_rows > 0 && scroll_y > 0`).
pub const VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW: u16 = 1 << 0;
/// `viewport_flags` bit 1: draw `6px` soft shadow right of frozen columns (`frozen_cols > 0 && scroll_x > 0`).
pub const VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW: u16 = 1 << 1;
/// `viewport_flags` bit 2: frame colors were resolved against Dark Mode [`CellInkMap`].
pub const VIEWPORT_FLAG_DARK_MODE: u16 = 1 << 2;
/// `viewport_flags` bit 3: render in Table mode (`32px` col header, `40px` row header, `10px` cell pad).
pub const VIEWPORT_FLAG_TABLE_MODE: u16 = 1 << 3;
/// `viewport_flags` bit 4: suppress default ambient cell gridlines.
pub const VIEWPORT_FLAG_HIDE_GRIDLINES: u16 = 1 << 4;

/// Mask of all defined `RSF1` v1 `viewport_flags` bits.
pub const RSF1_KNOWN_VIEWPORT_FLAGS_MASK: u16 = VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW
    | VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW
    | VIEWPORT_FLAG_DARK_MODE
    | VIEWPORT_FLAG_TABLE_MODE
    | VIEWPORT_FLAG_HIDE_GRIDLINES;

/// Horizontal alignment encoded in `style_flags` bits `0..=1`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum Rsf1HAlign {
    #[default]
    Left = 0,
    Center = 1,
    Right = 2,
    Justify = 3,
}

impl Rsf1HAlign {
    #[inline]
    pub const fn from_bits(bits: u16) -> Self {
        match bits & 0x0003 {
            0 => Self::Left,
            1 => Self::Center,
            2 => Self::Right,
            _ => Self::Justify,
        }
    }
}

/// Vertical alignment encoded in `style_flags` bits `2..=3`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum Rsf1VAlign {
    Top = 0,
    #[default]
    Middle = 1,
    Bottom = 2,
    Distributed = 3,
}

impl Rsf1VAlign {
    #[inline]
    pub const fn from_bits(bits: u16) -> Self {
        match (bits >> 2) & 0x0003 {
            0 => Self::Top,
            1 => Self::Middle,
            2 => Self::Bottom,
            _ => Self::Distributed,
        }
    }
}

pub const STYLE_FLAG_H_ALIGN_MASK: u16 = 0x0003;
pub const STYLE_FLAG_V_ALIGN_SHIFT: u16 = 2;
pub const STYLE_FLAG_V_ALIGN_MASK: u16 = 0x000C;
pub const STYLE_FLAG_BOLD: u16 = 1 << 4;
pub const STYLE_FLAG_ITALIC: u16 = 1 << 5;
pub const STYLE_FLAG_UNDERLINE: u16 = 1 << 6;
pub const STYLE_FLAG_STRIKE: u16 = 1 << 7;
pub const STYLE_FLAG_WRAP: u16 = 1 << 8;
pub const STYLE_FLAG_SPILL_GHOST: u16 = 1 << 9;
pub const STYLE_FLAG_HAS_FILTER_BTN: u16 = 1 << 10;
pub const STYLE_FLAG_HAS_COMMENT_DOT: u16 = 1 << 11;
pub const STYLE_FLAG_INDENT_SHIFT: u16 = 12;
pub const STYLE_FLAG_INDENT_MASK: u16 = 0xF000;

/// Packs cell style attributes into the 16-bit `RSF1` `style_flags` field.
#[allow(clippy::too_many_arguments)]
#[inline]
pub const fn pack_style_flags(
    h_align: Rsf1HAlign,
    v_align: Rsf1VAlign,
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
    wrap: bool,
    spill_ghost: bool,
    has_filter_btn: bool,
    has_comment_dot: bool,
    indent_level: u8,
) -> u16 {
    let mut flags = (h_align as u16) | ((v_align as u16) << STYLE_FLAG_V_ALIGN_SHIFT);
    if bold {
        flags |= STYLE_FLAG_BOLD;
    }
    if italic {
        flags |= STYLE_FLAG_ITALIC;
    }
    if underline {
        flags |= STYLE_FLAG_UNDERLINE;
    }
    if strike {
        flags |= STYLE_FLAG_STRIKE;
    }
    if wrap {
        flags |= STYLE_FLAG_WRAP;
    }
    if spill_ghost {
        flags |= STYLE_FLAG_SPILL_GHOST;
    }
    if has_filter_btn {
        flags |= STYLE_FLAG_HAS_FILTER_BTN;
    }
    if has_comment_dot {
        flags |= STYLE_FLAG_HAS_COMMENT_DOT;
    }
    let clamped_indent = if indent_level > 15 { 15 } else { indent_level };
    flags |= (clamped_indent as u16) << STYLE_FLAG_INDENT_SHIFT;
    flags
}

/// Wire border line style (`0..=7`, matching `Rsf1BorderLineStyle` in `@rspreadsheet/core`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum Rsf1BorderLineStyle {
    #[default]
    None = 0,
    Thin = 1,
    Medium = 2,
    Thick = 3,
    Dashed = 4,
    Dotted = 5,
    Double = 6,
    Hair = 7,
}

impl Rsf1BorderLineStyle {
    #[inline]
    pub const fn from_u8(raw: u8) -> Option<Self> {
        match raw {
            0 => Some(Self::None),
            1 => Some(Self::Thin),
            2 => Some(Self::Medium),
            3 => Some(Self::Thick),
            4 => Some(Self::Dashed),
            5 => Some(Self::Dotted),
            6 => Some(Self::Double),
            7 => Some(Self::Hair),
            _ => None,
        }
    }

    /// Maps an OpenXML [`BorderStyle`] to `(Rsf1BorderLineStyle, width_q8)` where `width_q8 = round(px * 256)`.
    #[inline]
    pub const fn from_model_style(style: BorderStyle) -> (Self, u16) {
        match style {
            BorderStyle::None => (Self::None, 0),
            BorderStyle::Thin => (Self::Thin, 256),
            BorderStyle::Medium => (Self::Medium, 512),
            BorderStyle::Thick => (Self::Thick, 768),
            BorderStyle::Dashed
            | BorderStyle::DashDot
            | BorderStyle::DashDotDot
            | BorderStyle::SlantDashDot => (Self::Dashed, 256),
            BorderStyle::MediumDashed
            | BorderStyle::MediumDashDot
            | BorderStyle::MediumDashDotDot => (Self::Dashed, 512),
            BorderStyle::Dotted => (Self::Dotted, 256),
            BorderStyle::Double => (Self::Double, 768),
            BorderStyle::Hair => (Self::Hair, 192),
        }
    }
}

/// Overlay command discriminant (`1..=15`, synchronized 1:1 with `Rsf1OverlayKind` in `@rspreadsheet/core`).
///
/// For [`Self::DataBar`] (`13`), the 32-byte [`OverlayCmd`] layout is:
/// - `[0]` `kind = 13`
/// - `[1]` `pane = 0..=3` (or `0xFF` Global)
/// - `[2..4]` `flags`: [`OVERLAY_DATABAR_IS_NEGATIVE`] (`1 << 0`), [`OVERLAY_DATABAR_HAS_BORDER`] (`1 << 1`)
/// - `[4..20]` `x_px, y_px, w_px, h_px`: exact bar fill rectangle in canvas pixels anchored at the cell's zero-axis baseline
/// - `[20..24]` `color_argb`: bar fill color (`0xAARRGGBB`)
/// - `[24..28]` `str_offset = 0`
/// - `[28..30]` `str_byte_len = 0`
/// - `[30..32]` `aux`: normalized width ratio in permille (`0..=1000`)
///
/// [`Self::CellFont`] (`14`) is emitted for cells whose font differs from the UI font: `color_argb`
/// is the size in hundredths of a point, the string is the family name (empty for the UI font) and
/// `aux` is the index of the cell in the cell section.
///
/// [`Self::CellIcon`] (`15`) is an icon of a conditional format: the rectangle is the icon itself, the
/// high byte of `aux` is the place of its `IconSetKind` in the enum and the low byte the level,
/// 0 for the lowest values.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
#[repr(u8)]
pub enum OverlayKind {
    Selection = 1,
    ActiveCell = 2,
    MarchingAnts = 3,
    PeerPresence = 4,
    SpillBorder = 5,
    SpillBlocked = 6,
    Checkbox = 7,
    FilterButton = 8,
    FindMatch = 9,
    PageBreak = 10,
    PaneSlice = 11,
    CellCoordTag = 12,
    DataBar = 13,
    CellFont = 14,
    CellIcon = 15,
    /// Room the one-line text of cell `aux` has: the cell and the blank cells beside it (`x_px..+w_px`).
    TextRoom = 16,
}

impl OverlayKind {
    #[inline]
    pub const fn from_u8(raw: u8) -> Option<Self> {
        match raw {
            1 => Some(Self::Selection),
            2 => Some(Self::ActiveCell),
            3 => Some(Self::MarchingAnts),
            4 => Some(Self::PeerPresence),
            5 => Some(Self::SpillBorder),
            6 => Some(Self::SpillBlocked),
            7 => Some(Self::Checkbox),
            8 => Some(Self::FilterButton),
            9 => Some(Self::FindMatch),
            10 => Some(Self::PageBreak),
            11 => Some(Self::PaneSlice),
            12 => Some(Self::CellCoordTag),
            13 => Some(Self::DataBar),
            14 => Some(Self::CellFont),
            15 => Some(Self::CellIcon),
            16 => Some(Self::TextRoom),
            _ => None,
        }
    }

    #[inline]
    pub const fn uses_string_pool(self) -> bool {
        !matches!(self, Self::PaneSlice | Self::CellCoordTag)
    }
}

// Overlay bitflag constants synchronized 1:1 with `packages/core/src/rsf1.ts`
pub const OVERLAY_SELECTION_HAS_FILL_HANDLE: u16 = 1 << 0;
pub const OVERLAY_SELECTION_SUPPRESS_FILL: u16 = 1 << 1;

pub const OVERLAY_MARCHING_ANTS_IS_CUT: u16 = 1 << 0;
pub const OVERLAY_MARCHING_ANTS_DARK_GAP: u16 = 1 << 1;

pub const OVERLAY_PEER_COLOR_SLOT_MASK: u16 = 0x000F;
pub const OVERLAY_PEER_SHOW_NAME_TAG: u16 = 1 << 4;
pub const OVERLAY_PEER_HAS_MULTI_CELL_FILL: u16 = 1 << 5;

pub const OVERLAY_CHECKBOX_CHECKED: u16 = 1 << 0;
pub const OVERLAY_CHECKBOX_DISABLED: u16 = 1 << 1;

pub const OVERLAY_FILTER_ACTIVE: u16 = 1 << 0;
pub const OVERLAY_FILTER_SORT_ASC: u16 = 1 << 1;
pub const OVERLAY_FILTER_SORT_DESC: u16 = 1 << 2;

pub const OVERLAY_FIND_CURRENT_MATCH: u16 = 1 << 0;

pub const OVERLAY_DATABAR_IS_NEGATIVE: u16 = 1 << 0;
pub const OVERLAY_DATABAR_HAS_BORDER: u16 = 1 << 1;

/// Decoded 32-byte `RSF1` frame header.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct Rsf1Header {
    pub magic: u32,
    pub viewport_flags: u16,
    pub pane_count: u16,
    pub frozen_x_px: f32,
    pub frozen_y_px: f32,
    pub cell_count: u32,
    pub border_count: u32,
    pub overlay_count: u32,
    pub string_pool_off: u32,
}

impl Rsf1Header {
    #[inline]
    pub const fn show_frozen_row_shadow(&self) -> bool {
        (self.viewport_flags & VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW) != 0
    }

    #[inline]
    pub const fn show_frozen_col_shadow(&self) -> bool {
        (self.viewport_flags & VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW) != 0
    }

    #[inline]
    pub const fn dark_mode(&self) -> bool {
        (self.viewport_flags & VIEWPORT_FLAG_DARK_MODE) != 0
    }

    #[inline]
    pub const fn table_mode(&self) -> bool {
        (self.viewport_flags & VIEWPORT_FLAG_TABLE_MODE) != 0
    }

    #[inline]
    pub const fn hide_gridlines(&self) -> bool {
        (self.viewport_flags & VIEWPORT_FLAG_HIDE_GRIDLINES) != 0
    }
}

/// 32-byte cell draw record inside an `RSF1` frame.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct CellDrawCmd {
    pub x_px: f32,
    pub y_px: f32,
    pub w_px: f32,
    pub h_px: f32,
    pub bg_argb: u32,
    pub fg_argb: u32,
    pub str_offset: u32,
    pub str_byte_len: u16,
    pub style_flags: u16,
}

impl CellDrawCmd {
    #[inline]
    pub const fn h_align(&self) -> Rsf1HAlign {
        Rsf1HAlign::from_bits(self.style_flags)
    }

    #[inline]
    pub const fn v_align(&self) -> Rsf1VAlign {
        Rsf1VAlign::from_bits(self.style_flags)
    }

    #[inline]
    pub const fn bold(&self) -> bool {
        (self.style_flags & STYLE_FLAG_BOLD) != 0
    }

    #[inline]
    pub const fn italic(&self) -> bool {
        (self.style_flags & STYLE_FLAG_ITALIC) != 0
    }

    #[inline]
    pub const fn underline(&self) -> bool {
        (self.style_flags & STYLE_FLAG_UNDERLINE) != 0
    }

    #[inline]
    pub const fn strike(&self) -> bool {
        (self.style_flags & STYLE_FLAG_STRIKE) != 0
    }

    #[inline]
    pub const fn wrap(&self) -> bool {
        (self.style_flags & STYLE_FLAG_WRAP) != 0
    }

    #[inline]
    pub const fn spill_ghost(&self) -> bool {
        (self.style_flags & STYLE_FLAG_SPILL_GHOST) != 0
    }

    #[inline]
    pub const fn has_filter_btn(&self) -> bool {
        (self.style_flags & STYLE_FLAG_HAS_FILTER_BTN) != 0
    }

    #[inline]
    pub const fn has_comment_dot(&self) -> bool {
        (self.style_flags & STYLE_FLAG_HAS_COMMENT_DOT) != 0
    }

    #[inline]
    pub const fn indent_level(&self) -> u8 {
        ((self.style_flags & STYLE_FLAG_INDENT_MASK) >> STYLE_FLAG_INDENT_SHIFT) as u8
    }
}

/// 24-byte custom cell border segment record inside an `RSF1` frame.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct BorderSegCmd {
    pub x1_px: f32,
    pub y1_px: f32,
    pub x2_px: f32,
    pub y2_px: f32,
    pub color_argb: u32,
    /// Packed Little-Endian `(line_style as u32) | ((pane as u32) << 8) | ((width_q8 as u32) << 16)`.
    pub style_and_pane: u32,
}

impl BorderSegCmd {
    #[allow(clippy::too_many_arguments)]
    #[inline]
    pub const fn new(
        x1_px: f32,
        y1_px: f32,
        x2_px: f32,
        y2_px: f32,
        color_argb: u32,
        line_style: Rsf1BorderLineStyle,
        pane: u8,
        width_q8: u16,
    ) -> Self {
        let packed = (line_style as u32) | ((pane as u32) << 8) | ((width_q8 as u32) << 16);
        Self {
            x1_px,
            y1_px,
            x2_px,
            y2_px,
            color_argb,
            style_and_pane: packed,
        }
    }

    #[inline]
    pub const fn line_style_raw(&self) -> u8 {
        (self.style_and_pane & 0xFF) as u8
    }

    #[inline]
    pub const fn line_style(&self) -> Option<Rsf1BorderLineStyle> {
        Rsf1BorderLineStyle::from_u8(self.line_style_raw())
    }

    #[inline]
    pub const fn pane(&self) -> u8 {
        ((self.style_and_pane >> 8) & 0xFF) as u8
    }

    #[inline]
    pub const fn width_q8(&self) -> u16 {
        ((self.style_and_pane >> 16) & 0xFFFF) as u16
    }

    #[inline]
    pub fn width_px(&self) -> f32 {
        (self.width_q8() as f32) / 256.0
    }
}

const ICON_SIZE_PX: f32 = 16.0;

/// 32-byte overlay command record inside an `RSF1` frame.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct OverlayCmd {
    pub kind: OverlayKind,
    pub pane: u8,
    pub flags: u16,
    pub x_px: f32,
    pub y_px: f32,
    pub w_px: f32,
    pub h_px: f32,
    pub color_argb: u32,
    pub str_offset: u32,
    pub str_byte_len: u16,
    pub aux: u16,
}

impl OverlayCmd {
    /// For [`OverlayKind::MarchingAnts`], returns the `4px` underlay gap color (`#2B2724` in Dark Mode,
    /// `#FFFFFF` in Light Mode per `docs/DESIGN.md` §3.3).
    #[inline]
    pub const fn marching_ants_gap_argb(&self) -> u32 {
        if (self.flags & OVERLAY_MARCHING_ANTS_DARK_GAP) != 0 {
            ThemePalette::DARK.marching_ants_gap
        } else {
            ThemePalette::LIGHT.marching_ants_gap
        }
    }

    /// For [`OverlayKind::DataBar`], returns the normalized fill ratio in `[0.0, 1.0]`.
    #[inline]
    pub fn data_bar_ratio(&self) -> f32 {
        ((self.aux as f32) / 1000.0).clamp(0.0, 1.0)
    }
}

/// Collaborator cursor/selection descriptor passed into [`RenderFrameInput`].
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct PeerOverlayInput<'a> {
    pub peer_id: u32,
    /// Color slot `0..=11` in [`crate::ink_map::PEER_PRESENCE_PALETTE`].
    pub color_slot: u8,
    pub display_name: &'a str,
    pub range: VisualRect,
    pub show_name_tag: bool,
}

/// Dynamic array spill outline descriptor passed into [`RenderFrameInput`].
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct SpillOverlayInput {
    pub range: VisualRect,
    /// `true` when obstructed (`#SPILL!` dashed error outline), `false` for live dynamic array spill.
    pub blocked: bool,
}

/// Search match highlight descriptor passed into [`RenderFrameInput`].
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct FindMatchInput {
    pub row: u32,
    pub col: u32,
    pub is_current: bool,
}

/// Complete immutable input context for encoding one 60 FPS `RSF1` viewport frame.
pub struct RenderFrameInput<'a> {
    pub wb: &'a Workbook,
    pub sheet_id: SheetId,
    pub spatial: &'a ViewportSpatialIndex,
    pub culture: &'a NumberCulture,
    pub scroll_x: f64,
    pub scroll_y: f64,
    pub viewport_w: f32,
    pub viewport_h: f32,
    pub dpr: f32,
    /// Optional explicit canvas X offset of column 0 (`None` uses standard `44px`/`40px` row header width).
    pub header_x_override_px: Option<f32>,
    /// Optional explicit canvas Y offset of row 0 (`None` uses standard `28px`/`32px` col header height).
    pub header_y_override_px: Option<f32>,
    /// Optional per-frame Dark Mode override (`None` uses [`FrameEncoder`]'s configured theme).
    pub dark_mode_override: Option<bool>,
    pub table_mode: bool,
    pub hide_gridlines: bool,
    pub emit_cell_coord_tags: bool,
    pub emit_data_bar_overlays: bool,
    pub look_provider: Option<&'a dyn CellLookProvider>,
    /// Lets conditional formats use formulas; without it those rules are not drawn.
    pub rules: Option<RuleContext<'a>>,
    /// Optional formula text resolver used when `SheetStore::show_formulas` is `true`
    /// (overrides [`crate::RuleFormulas::formula_display`] when provided).
    pub formula_display: Option<&'a dyn Fn(rspreadsheet_model::FormulaId) -> Option<String>>,
    pub active_cell: Option<(u32, u32)>,
    pub primary_selection: Option<VisualRect>,
    pub extra_selections: &'a [VisualRect],
    pub show_fill_handle: bool,
    /// Optional `(range, is_cut)` copy/cut marching-ants outline.
    pub marching_ants: Option<(VisualRect, bool)>,
    pub peers: &'a [PeerOverlayInput<'a>],
    pub spills: &'a [SpillOverlayInput],
    pub find_matches: &'a [FindMatchInput],
    pub page_break_rows: &'a [u32],
    pub page_break_cols: &'a [u32],
}

impl<'a> RenderFrameInput<'a> {
    /// Creates a frame input with standard defaults (`vi-VN` pinned culture, `dpr = 1.0`, headers included).
    pub fn new(
        wb: &'a Workbook,
        sheet_id: SheetId,
        spatial: &'a ViewportSpatialIndex,
        scroll_x: f64,
        scroll_y: f64,
        viewport_w: f32,
        viewport_h: f32,
    ) -> Self {
        Self {
            wb,
            sheet_id,
            spatial,
            culture: &NumberCulture::VI_VN_PINNED,
            scroll_x,
            scroll_y,
            viewport_w,
            viewport_h,
            dpr: 1.0,
            header_x_override_px: None,
            header_y_override_px: None,
            dark_mode_override: None,
            table_mode: false,
            hide_gridlines: false,
            emit_cell_coord_tags: false,
            emit_data_bar_overlays: true,
            look_provider: None,
            rules: None,
            formula_display: None,
            active_cell: None,
            primary_selection: None,
            extra_selections: &[],
            show_fill_handle: true,
            marching_ants: None,
            peers: &[],
            spills: &[],
            find_matches: &[],
            page_break_rows: &[],
            page_break_cols: &[],
        }
    }

    /// Configures pure content-space coordinates (`header_x = 0.0`, `header_y = 0.0`).
    #[inline]
    pub fn without_headers(mut self) -> Self {
        self.header_x_override_px = Some(0.0);
        self.header_y_override_px = Some(0.0);
        self
    }

    /// Overrides the theme mode (`true` = Dark Mode, `false` = Light Mode) for this frame.
    #[inline]
    pub fn with_dark_mode(mut self, dark_mode: bool) -> Self {
        self.dark_mode_override = Some(dark_mode);
        self
    }

    /// Enables or disables native [`OverlayKind::DataBar`] (`kind = 13`) records for conditional-formatting Data Bars
    /// (`true` by default).
    #[inline]
    pub fn with_data_bar_overlays(mut self, enabled: bool) -> Self {
        self.emit_data_bar_overlays = enabled;
        self
    }
}

#[derive(Clone, Copy, Default)]
struct StringInternSlot {
    generation: u32,
    hash: u64,
    offset: u32,
    byte_len: u16,
}

/// Zero-allocation open-addressed string deduplicator backed directly by `pool: Vec<u8>`.
#[derive(Clone, Default)]
struct FrameStringPool {
    pool: Vec<u8>,
    slots: Vec<StringInternSlot>,
    generation: u32,
    count: usize,
}

impl FrameStringPool {
    fn with_capacity(pool_bytes: usize, slot_pow2: usize) -> Self {
        let cap = slot_pow2.next_power_of_two().max(64);
        Self {
            pool: Vec::with_capacity(pool_bytes),
            slots: vec![StringInternSlot::default(); cap],
            generation: 1,
            count: 0,
        }
    }

    fn reset(&mut self) {
        self.pool.clear();
        self.count = 0;
        self.generation = self.generation.wrapping_add(1);
        if self.generation == 0 {
            self.slots.fill(StringInternSlot::default());
            self.generation = 1;
        }
    }

    fn intern(&mut self, text: &str) -> (u32, u16) {
        if text.is_empty() {
            return (0, 0);
        }
        let clipped = truncate_utf8_to_u16_max(text);
        if clipped.is_empty() {
            return (0, 0);
        }

        if (self.count + 1) * 2 >= self.slots.len() {
            self.grow_slots();
        }

        let bytes = clipped.as_bytes();
        let hash = fnv1a_64(bytes);
        let mask = self.slots.len() - 1;
        let mut idx = (hash as usize) & mask;

        loop {
            let slot = self.slots[idx];
            if slot.generation != self.generation {
                let Ok(offset) = u32::try_from(self.pool.len()) else {
                    return (0, 0);
                };
                let byte_len = bytes.len() as u16;
                self.pool.extend_from_slice(bytes);
                self.slots[idx] = StringInternSlot {
                    generation: self.generation,
                    hash,
                    offset,
                    byte_len,
                };
                self.count += 1;
                return (offset, byte_len);
            }
            if slot.hash == hash && slot.byte_len as usize == bytes.len() {
                let start = slot.offset as usize;
                let end = start + (slot.byte_len as usize);
                if &self.pool[start..end] == bytes {
                    return (slot.offset, slot.byte_len);
                }
            }
            idx = (idx + 1) & mask;
        }
    }

    fn grow_slots(&mut self) {
        let new_cap = (self.slots.len() * 2).max(64);
        let old_gen = self.generation;
        let old_slots =
            std::mem::replace(&mut self.slots, vec![StringInternSlot::default(); new_cap]);
        let mask = new_cap - 1;
        for slot in old_slots {
            if slot.generation == old_gen {
                let mut idx = (slot.hash as usize) & mask;
                while self.slots[idx].generation == old_gen {
                    idx = (idx + 1) & mask;
                }
                self.slots[idx] = slot;
            }
        }
    }
}

#[inline]
fn truncate_utf8_to_u16_max(s: &str) -> &str {
    if s.len() <= u16::MAX as usize {
        return s;
    }
    let mut cut = u16::MAX as usize;
    while cut > 0 && !s.is_char_boundary(cut) {
        cut -= 1;
    }
    &s[..cut]
}

#[inline]
fn fnv1a_64(bytes: &[u8]) -> u64 {
    let mut h: u64 = 0xCBF2_9CE4_8422_2325;
    for &b in bytes {
        h ^= b as u64;
        h = h.wrapping_mul(0x0100_0000_01B3);
    }
    h
}

#[derive(Clone, Copy)]
struct ResolvedAutoFilter<'a> {
    rect: VisualRect,
    filtered_cols: &'a [rspreadsheet_model::ColumnFilter],
    sort_specs: &'a [rspreadsheet_model::SortSpec],
}

impl ResolvedAutoFilter<'_> {
    fn filter_flags_for(&self, col_id: ColId) -> u16 {
        let mut flags = 0u16;
        if self.filtered_cols.iter().any(|cf| cf.col == col_id) {
            flags |= OVERLAY_FILTER_ACTIVE;
        }
        if let Some(spec) = self.sort_specs.iter().find(|s| s.col == col_id) {
            match spec.order {
                SortOrder::Ascending => flags |= OVERLAY_FILTER_SORT_ASC,
                SortOrder::Descending => flags |= OVERLAY_FILTER_SORT_DESC,
            }
        }
        flags
    }
}

/// Reusable zero-copy `RSF1` binary command buffer encoder.
///
/// Reuses all internal buffers (`Vec<u8>`, command scratch vectors, and open-addressed string pool)
/// across frames so steady-state 60 FPS scrolling performs **zero buffer reallocations**.
pub struct FrameEncoder {
    buf: Vec<u8>,
    palette: ThemePalette,
    ink_map: CellInkMap,
    cells_scratch: Vec<CellDrawCmd>,
    borders_scratch: Vec<BorderSegCmd>,
    overlays_scratch: Vec<OverlayCmd>,
    string_pool: FrameStringPool,
    drawn_merges: HashSet<(u32, u32)>,
}

impl Default for FrameEncoder {
    fn default() -> Self {
        Self::new()
    }
}

impl fmt::Debug for FrameEncoder {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("FrameEncoder")
            .field("buffer_len", &self.buf.len())
            .field("buffer_capacity", &self.buf.capacity())
            .field("dark_mode", &self.palette.dark_mode)
            .finish()
    }
}

impl FrameEncoder {
    /// Creates a new `FrameEncoder` pre-configured with [`ThemePalette::LIGHT`].
    pub fn new() -> Self {
        let palette = ThemePalette::LIGHT;
        let ink_map = CellInkMap::from_palette(&palette);
        Self {
            buf: Vec::with_capacity(64 * 1024),
            palette,
            ink_map,
            cells_scratch: Vec::with_capacity(512),
            borders_scratch: Vec::with_capacity(256),
            overlays_scratch: Vec::with_capacity(64),
            string_pool: FrameStringPool::with_capacity(16 * 1024, 1024),
            drawn_merges: HashSet::with_capacity(64),
        }
    }

    /// Creates a `FrameEncoder` with the given [`ThemePalette`].
    pub fn with_palette(palette: ThemePalette) -> Self {
        let mut enc = Self::new();
        enc.set_theme_palette(palette);
        enc
    }

    /// Updates the active [`ThemePalette`] and rebuilds the internal [`CellInkMap`] only if colors changed.
    pub fn set_theme_palette(&mut self, palette: ThemePalette) {
        let colors_changed = self.ink_map.cell_back()
            != (0xFF00_0000 | (palette.cell_back & 0x00FF_FFFF))
            || self.ink_map.cell_text() != palette.cell_text
            || self.ink_map.dark_ink() != palette.ink_on_light_fill
            || self.ink_map.light_ink() != palette.ink_on_dark_fill
            || self.ink_map.grid_line() != palette.grid_line;
        self.palette = palette;
        if colors_changed {
            self.ink_map = CellInkMap::from_palette(&palette);
        }
    }

    /// Updates theme tokens directly (matching `WorkbookEngine::set_theme_tokens`).
    pub fn set_theme_tokens(
        &mut self,
        dark_mode: bool,
        cell_back: u32,
        cell_text: u32,
        grid_line: u32,
    ) {
        let mut next = ThemePalette::for_mode(dark_mode);
        next.cell_back = cell_back;
        next.cell_text = cell_text;
        next.grid_line = grid_line;
        self.set_theme_palette(next);
    }

    /// Immutable reference to the most recently encoded `RSF1` frame slice.
    #[inline]
    pub fn buffer(&self) -> &[u8] {
        &self.buf
    }

    /// Raw pointer to the start of the encoded `RSF1` buffer (for zero-copy WASM `Uint8Array` views).
    #[inline]
    pub fn buffer_ptr(&self) -> *const u8 {
        self.buf.as_ptr()
    }

    /// Byte length of the most recently encoded `RSF1` frame.
    #[inline]
    pub fn buffer_len(&self) -> usize {
        self.buf.len()
    }

    /// Allocated capacity of the reusable `RSF1` output buffer.
    #[inline]
    pub fn buffer_capacity(&self) -> usize {
        self.buf.capacity()
    }

    /// Active [`CellInkMap`] used by this encoder.
    #[inline]
    pub fn ink_map(&self) -> &CellInkMap {
        &self.ink_map
    }

    /// Paginates `sheet` for printing / PDF export (always Light Mode, bypassing Dark Mode `CellInkMap`).
    #[inline]
    pub fn paginate_for_print(&self, wb: &Workbook, sheet: SheetId) -> Vec<PageSlice> {
        paginate_for_print(wb, sheet)
    }

    /// Encodes a [`PageSlice`] produced by [`paginate_for_print`] into a Light-Mode `RSF1` buffer
    /// (guaranteeing `dark_mode == false` regardless of the encoder's ambient UI theme).
    pub fn encode_print_page_frame(&mut self, page: &PageSlice) -> &[u8] {
        self.cells_scratch.clear();
        self.borders_scratch.clear();
        self.overlays_scratch.clear();
        self.string_pool.reset();

        for item in &page.cells {
            let (str_offset, str_byte_len) = if item.checkbox.is_some() {
                (0, 0)
            } else {
                self.string_pool.intern(&item.text)
            };
            self.cells_scratch.push(CellDrawCmd {
                x_px: item.x_px,
                y_px: item.y_px,
                w_px: item.w_px,
                h_px: item.h_px,
                bg_argb: item.bg_argb,
                fg_argb: item.fg_argb,
                str_offset,
                str_byte_len,
                style_flags: item.style_flags,
            });
            if let Some(checked) = item.checkbox {
                self.overlays_scratch.push(OverlayCmd {
                    kind: OverlayKind::Checkbox,
                    pane: PaneId::Main.as_u8(),
                    flags: if checked { OVERLAY_CHECKBOX_CHECKED } else { 0 },
                    x_px: item.x_px,
                    y_px: item.y_px,
                    w_px: item.w_px,
                    h_px: item.h_px,
                    color_argb: item.visual_row,
                    str_offset: 0,
                    str_byte_len: 0,
                    aux: (item.visual_col & 0xFFFF) as u16,
                });
            }
            if !item.borders.is_empty() {
                Self::push_cell_borders_light(
                    &mut self.borders_scratch,
                    PaneId::Main.as_u8(),
                    item.x_px,
                    item.y_px,
                    item.w_px,
                    item.h_px,
                    &item.borders,
                );
            }
        }

        let mut flags = 0u16;
        if !page.print_gridlines {
            flags |= VIEWPORT_FLAG_HIDE_GRIDLINES;
        }
        self.serialize_scratch_to_buffer(flags, 1, 0.0, 0.0)
    }

    /// Encodes one 60 FPS viewport frame into the reusable Little-Endian `RSF1` buffer and returns `&[u8]`.
    pub fn encode_viewport_frame(&mut self, ctx: &RenderFrameInput<'_>) -> &[u8] {
        if let Some(dm) = ctx.dark_mode_override {
            if dm != self.palette.dark_mode {
                self.set_theme_palette(ThemePalette::for_mode(dm));
            }
        }

        self.cells_scratch.clear();
        self.borders_scratch.clear();
        self.overlays_scratch.clear();
        self.string_pool.reset();

        let Some(sheet) = ctx.wb.sheet(ctx.sheet_id) else {
            let mut empty_flags = 0u16;
            if self.ink_map.is_dark_background() {
                empty_flags |= VIEWPORT_FLAG_DARK_MODE;
            }
            if ctx.table_mode {
                empty_flags |= VIEWPORT_FLAG_TABLE_MODE;
            }
            if ctx.hide_gridlines {
                empty_flags |= VIEWPORT_FLAG_HIDE_GRIDLINES;
            }
            return self.serialize_scratch_to_buffer(empty_flags, 1, 0.0, 0.0);
        };

        let origin_x = ctx
            .header_x_override_px
            .filter(|v| v.is_finite() && *v <= 1.0e7)
            .unwrap_or_else(|| default_row_header_width_px(ctx.spatial.row_count(), ctx.table_mode))
            .max(0.0);
        let origin_y = ctx
            .header_y_override_px
            .filter(|v| v.is_finite() && *v <= 1.0e7)
            .unwrap_or_else(|| default_col_header_height_px(ctx.table_mode))
            .max(0.0);

        let layout = ctx.spatial.visible_panes(
            ctx.scroll_x,
            ctx.scroll_y,
            ctx.viewport_w,
            ctx.viewport_h,
            origin_x,
            origin_y,
        );

        let mut viewport_flags = 0u16;
        if layout.show_frozen_row_shadow {
            viewport_flags |= VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW;
        }
        if layout.show_frozen_col_shadow {
            viewport_flags |= VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW;
        }
        if self.ink_map.is_dark_background() {
            viewport_flags |= VIEWPORT_FLAG_DARK_MODE;
        }
        if ctx.table_mode {
            viewport_flags |= VIEWPORT_FLAG_TABLE_MODE;
        }
        if ctx.hide_gridlines || !sheet.show_gridlines {
            viewport_flags |= VIEWPORT_FLAG_HIDE_GRIDLINES;
        }

        let frozen_x_px = origin_x + layout.frozen_width_px;
        let frozen_y_px = origin_y + layout.frozen_height_px;

        let all_merges = sheet.active_merges_shared();
        let cf_eval = SheetConditionalLookEvaluator::new(ctx.wb, sheet, ctx.rules);
        let auto_filters = collect_auto_filters(sheet);

        // Precompute non-anchor spill ghost coordinates from `ctx.spills` (live spills only).
        let live_spills: Vec<VisualRect> = ctx
            .spills
            .iter()
            .filter(|s| !s.blocked)
            .map(|s| s.range)
            .collect();

        let default_bg_argb = self.ink_map.cell_back();
        let zebra_bg_argb = self.palette.footer_bg;
        let error_ink_argb = self.palette.error_ink;
        let is_dark = self.ink_map.is_dark_background();

        for pane_slice in &layout.panes {
            let pane_u8 = pane_slice.pane.as_u8();
            let start_cell_idx = self.cells_scratch.len() as u32;
            self.drawn_merges.clear();

            if let (Some((r_start, r_end)), Some((c_start, c_end))) =
                (pane_slice.rows, pane_slice.cols)
            {
                let pane_visual_rect = VisualRect {
                    top_row: r_start,
                    left_col: c_start,
                    bottom_row: r_end,
                    right_col: c_end,
                };
                let row_merges: Vec<VisualRect> = all_merges
                    .iter()
                    .map(|&(_, rect)| rect)
                    .filter(|rect| rect.top_row <= r_end && rect.bottom_row >= r_start)
                    .collect();
                let pane_merges: Vec<VisualRect> = row_merges
                    .iter()
                    .copied()
                    .filter(|rect| rect.intersects(pane_visual_rect))
                    .collect();

                // Precompute columns `(c, cid, col_w_px, col_x_px)` ONCE per pane instead of running
                // `O(log C)` Fenwick prefix queries on every `(r, c)` cell! Columns just outside the
                // pane are kept too: their text can reach into it.
                let column = |c: u32| {
                    let col_w = ctx.spatial.col_width_px(c);
                    let cid = (col_w > 0).then(|| sheet.cols.id_at(c)).flatten()?;
                    let cx = project_axis_px(
                        origin_x,
                        ctx.spatial.col_offset_px(c),
                        pane_slice.scroll_off_x,
                    );
                    Some((c, cid, col_w as f32, cx))
                };
                let near = |cols: &mut dyn Iterator<Item = u32>| {
                    let mut left = MAX_TEXT_REACH_PX;
                    let mut out: Vec<LaneCol> = Vec::new();
                    while left > 0.0 {
                        let Some(c) = cols.next() else { break };
                        let Some(col) = column(c) else { continue };
                        left -= col.2;
                        out.push(col);
                    }
                    out
                };
                let mut lane = near(&mut (0..c_start).rev());
                lane.reverse();
                let first = lane.len();
                lane.extend((c_start..=c_end).filter_map(column));
                let visible = first..lane.len();
                lane.extend(near(&mut (c_end + 1..ctx.spatial.col_count())));

                for r in r_start..=r_end {
                    let row_h = ctx.spatial.row_height_px(r);
                    if row_h == 0 {
                        continue;
                    }
                    let row_y = project_axis_px(
                        origin_y,
                        ctx.spatial.row_offset_px(r),
                        pane_slice.scroll_off_y,
                    );
                    if !row_y.is_finite() {
                        continue;
                    }
                    let Some(row_rid) = sheet.rows.id_at(r) else {
                        continue;
                    };
                    // Resolve `RowStorage` ONCE per row instead of hashing `row_slots` per column!
                    let row_view = sheet.row_view(row_rid);
                    let row_has_merge = !pane_merges.is_empty()
                        && pane_merges
                            .iter()
                            .any(|rect| r >= rect.top_row && r <= rect.bottom_row);
                    let row_h_f32 = row_h as f32;

                    // Blank cells give their room to the text beside them.
                    let is_free = |k: usize| {
                        let (c, cid, ..) = lane[k];
                        matches!(row_view.get_value(cid), CellValue::Empty)
                            && !row_merges.iter().any(|m| m.contains(r, c))
                    };
                    let reaches = |k: usize, edge: usize| {
                        let (c, cid, w, x) = lane[k];
                        let view = row_view.get_cell(cid);
                        let CellValue::Text(sid) = view.value else {
                            return false;
                        };
                        let gap = (lane[edge].3 - x - w).max(x - lane[edge].3 - lane[edge].2);
                        let pt = ctx.wb.styles.get(view.style).font_size_pt;
                        text_reach_px(ctx.wb.strings.get(sid), pt) > gap
                            && !row_merges.iter().any(|m| m.contains(r, c))
                    };
                    let (mut before, mut after) = (None, None);
                    if !visible.is_empty() {
                        let (start, end) = (visible.start, visible.end - 1);
                        if is_free(start) {
                            before = (0..start).rev().find(|&k| !is_free(k));
                        }
                        if is_free(end) {
                            after = (end + 1..lane.len()).find(|&k| !is_free(k));
                        }
                        before = before.filter(|&k| reaches(k, start));
                        after = after.filter(|&k| reaches(k, end));
                    }

                    for k in before.into_iter().chain(visible.clone()).chain(after) {
                        let (c, col_cid, col_w_f32, col_x) = lane[k];
                        let covering_merge = if row_has_merge {
                            pane_merges.iter().copied().find(|rect| rect.contains(r, c))
                        } else {
                            None
                        };

                        let (target_r, target_c, rid, cid, cell_view, x_px, y_px, w_px, h_px) =
                            if let Some(m_rect) = covering_merge {
                                let anchor_key = (m_rect.top_row, m_rect.left_col);
                                if !self.drawn_merges.insert(anchor_key) {
                                    continue;
                                }
                                let mx = project_axis_px(
                                    origin_x,
                                    ctx.spatial.col_offset_px(m_rect.left_col),
                                    pane_slice.scroll_off_x,
                                );
                                let my = project_axis_px(
                                    origin_y,
                                    ctx.spatial.row_offset_px(m_rect.top_row),
                                    pane_slice.scroll_off_y,
                                );
                                let mw = ctx
                                    .spatial
                                    .range_width_px(m_rect.left_col, m_rect.right_col)
                                    as f32;
                                let mh = ctx
                                    .spatial
                                    .range_height_px(m_rect.top_row, m_rect.bottom_row)
                                    as f32;
                                if !mx.is_finite()
                                    || !my.is_finite()
                                    || !mw.is_finite()
                                    || !mh.is_finite()
                                    || mw <= 0.0
                                    || mh <= 0.0
                                {
                                    continue;
                                }
                                let Some((m_rid, m_cid)) =
                                    sheet.cell_ids_at(m_rect.top_row, m_rect.left_col)
                                else {
                                    continue;
                                };
                                let cv = sheet.get_cell(m_rid, m_cid);
                                (
                                    m_rect.top_row,
                                    m_rect.left_col,
                                    m_rid,
                                    m_cid,
                                    cv,
                                    mx,
                                    my,
                                    mw,
                                    mh,
                                )
                            } else {
                                if !col_x.is_finite() {
                                    continue;
                                }
                                let cv = row_view.get_cell(col_cid);
                                (r, c, row_rid, col_cid, cv, col_x, row_y, col_w_f32, row_h_f32)
                            };

                        let style = ctx.wb.styles.get(cell_view.style);
                        let extra = if cell_view.has_extra {
                            sheet.get_extra(rid, cid)
                        } else {
                            None
                        };

                        // Evaluate render-only CellLook (external provider takes precedence over built-in CF).
                        let cf_look =
                            cf_eval.try_get_look_with_value(target_r, target_c, &cell_view.value);
                        let ext_look = ctx
                            .look_provider
                            .and_then(|p| p.try_get_look(target_r, target_c));
                        let combined_look: Option<CellLook> = match (ext_look, cf_look) {
                            (Some(mut ext), Some(cf)) => {
                                ext.merge_lower_priority(&cf);
                                Some(ext)
                            }
                            (Some(ext), None) => Some(ext),
                            (None, Some(cf)) => Some(cf),
                            (None, None) => None,
                        };

                        let is_checkbox = style.checkbox || extra.is_some_and(|ex| ex.checkbox);
                        let has_comment_dot = extra.is_some_and(|ex| ex.comment.is_some());

                        // Format cell display text and extract optional SSF section color (`[Red]`, etc.).
                        // When `sheet.show_formulas` is enabled and the cell has a formula, emit
                        // the raw formula text (`=...`) left-aligned like Excel.
                        let raw_formula_display = if sheet.show_formulas {
                            cell_view.formula.and_then(|fid| {
                                ctx.formula_display.and_then(|f| f(fid)).or_else(|| {
                                    ctx.rules
                                        .and_then(|rc| rc.formulas.formula_display(fid))
                                })
                            })
                        } else {
                            None
                        };
                        let showing_formula = raw_formula_display.is_some();
                        let (formatted_str, ssf_color_argb) =
                            if let Some(formula_text) = raw_formula_display {
                                let with_eq = if formula_text.starts_with('=') {
                                    formula_text
                                } else {
                                    format!("={formula_text}")
                                };
                                (std::borrow::Cow::Owned(with_eq), None)
                            } else {
                                format_cell_for_display(
                                    ctx.wb,
                                    &cell_view.value,
                                    style,
                                    extra,
                                    ctx.culture,
                                    is_checkbox
                                        || combined_look.as_ref().is_some_and(|l| l.hide_text),
                                )
                            };

                        // Resolve background fill: conditional look -> explicit CellStyle -> Table zebra -> default surface.
                        // Keep `raw_fill_argb` == 0 when there is no cell-specific fill so `CellInkMap`
                        // lifts dark explicit text properly on dark surfaces!
                        let raw_fill_argb: u32 = if let Some(look) = &combined_look {
                            if look.has_back_override() {
                                look.back_argb
                            } else {
                                style.bg_argb.unwrap_or(0)
                            }
                        } else {
                            style.bg_argb.unwrap_or(0)
                        };

                        let painted_bg_argb = if (raw_fill_argb >> 24) > 0 {
                            raw_fill_argb
                        } else if ctx.table_mode && (target_r % 2 == 1) {
                            zebra_bg_argb
                        } else {
                            default_bg_argb
                        };

                        // Resolve foreground ink through `CellInkMap` (WCAG >= 4.5:1 text lifting in Dark Mode).
                        let explicit_ink_opt: Option<u32> = combined_look
                            .as_ref()
                            .filter(|l| l.has_text_override())
                            .map(|l| l.text_argb)
                            .or(ssf_color_argb)
                            .or(style.fg_argb);

                        let fg_argb = match explicit_ink_opt {
                            Some(ink) => self.ink_map.resolve_text_argb(raw_fill_argb, true, ink),
                            None if !showing_formula
                                && matches!(cell_view.value, CellValue::Error(_)) =>
                            {
                                self.ink_map
                                    .resolve_error_ink_argb(raw_fill_argb, error_ink_argb)
                            }
                            None => self.ink_map.resolve_text_argb(raw_fill_argb, false, 0),
                        };

                        // Check AutoFilter header button on `(target_r, target_c)`.
                        let filter_match = auto_filters.iter().find(|af| {
                            target_r == af.rect.top_row
                                && target_c >= af.rect.left_col
                                && target_c <= af.rect.right_col
                        });
                        let has_filter_btn = filter_match.is_some();

                        let is_spill_ghost = live_spills.iter().any(|sr| {
                            sr.contains(target_r, target_c)
                                && !(target_r == sr.top_row && target_c == sr.left_col)
                        });

                        let h_align = if showing_formula {
                            Rsf1HAlign::Left
                        } else {
                            resolve_h_align(style.h_align, &cell_view.value, is_checkbox)
                        };
                        let v_align = resolve_v_align(style.v_align);

                        let add_styles = combined_look
                            .as_ref()
                            .map(|l| l.add_styles)
                            .unwrap_or_default();
                        let extra_indent = if showing_formula {
                            0
                        } else {
                            combined_look
                                .as_ref()
                                .map(|l| (l.text_indent_left_px / 10.0).round().max(0.0) as u8)
                                .unwrap_or(0)
                        };
                        let total_indent = style.indent.saturating_add(extra_indent).min(15);

                        let style_flags = pack_style_flags(
                            h_align,
                            v_align,
                            style.bold || add_styles.bold(),
                            style.italic || add_styles.italic(),
                            style.underline.is_underlined() || add_styles.underline(),
                            style.strike || add_styles.strike(),
                            style.wrap_text,
                            is_spill_ghost,
                            has_filter_btn,
                            has_comment_dot,
                            total_indent,
                        );

                        let (str_offset, str_byte_len) = self.string_pool.intern(&formatted_str);
                        let cell_index = self.cells_scratch.len();

                        self.cells_scratch.push(CellDrawCmd {
                            x_px,
                            y_px,
                            w_px,
                            h_px,
                            bg_argb: painted_bg_argb,
                            fg_argb,
                            str_offset,
                            str_byte_len,
                            style_flags,
                        });

                        let font_family = style.font_family.as_deref().unwrap_or("");
                        if str_byte_len > 0
                            && cell_index <= u16::MAX as usize
                            && (style.font_size_pt != DEFAULT_FONT_SIZE_PT
                                || !font_family.is_empty())
                        {
                            let (font_offset, font_len) = self.string_pool.intern(font_family);
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::CellFont,
                                pane: pane_u8,
                                flags: 0,
                                x_px,
                                y_px,
                                w_px,
                                h_px,
                                color_argb: (style.font_size_pt * 100.0).round() as u32,
                                str_offset: font_offset,
                                str_byte_len: font_len,
                                aux: cell_index as u16,
                            });
                        }

                        if cell_index <= u16::MAX as usize
                            && covering_merge.is_none()
                            && !(showing_formula || is_checkbox || has_filter_btn)
                            && text_may_spill(&cell_view.value, style, &formatted_str, w_px)
                        {
                            let reach = text_reach_px(&formatted_str, style.font_size_pt);
                            let (lo, hi) = free_run(k, lane.len(), h_align, |j| {
                                (lane[j].3 - x_px).abs() < reach && is_free(j)
                            });
                            if lo < hi {
                                self.overlays_scratch.push(OverlayCmd {
                                    kind: OverlayKind::TextRoom,
                                    pane: pane_u8,
                                    flags: 0,
                                    x_px: lane[lo].3,
                                    y_px,
                                    w_px: lane[hi].3 + lane[hi].2 - lane[lo].3,
                                    h_px,
                                    color_argb: 0,
                                    str_offset: 0,
                                    str_byte_len: 0,
                                    aux: cell_index as u16,
                                });
                            }
                        }

                        if ctx.emit_cell_coord_tags && cell_index <= u16::MAX as usize {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::CellCoordTag,
                                pane: pane_u8,
                                flags: 0,
                                x_px,
                                y_px,
                                w_px,
                                h_px,
                                color_argb: target_r,
                                str_offset: target_c,
                                str_byte_len: 1,
                                aux: cell_index as u16,
                            });
                        }

                        // Emit DataBar overlay when conditional formatting resolved a DataBarLook
                        // (suppressed in Show Formulas mode so bars never collide with `=...` text).
                        if ctx.emit_data_bar_overlays && !showing_formula {
                            if let Some(bar) = combined_look.as_ref().and_then(|l| l.data_bar) {
                                let safe_ratio = if bar.ratio.is_finite() {
                                    bar.ratio.clamp(0.0, 1.0)
                                } else {
                                    0.0
                                };
                                let safe_axis = if bar.axis_pos.is_finite() {
                                    bar.axis_pos.clamp(0.0, 1.0)
                                } else if bar.is_negative {
                                    1.0
                                } else {
                                    0.0
                                };
                                let inset = 2.0_f32;
                                let usable_w = (w_px - inset * 2.0).max(0.0);
                                let usable_h = (h_px - inset * 2.0).max(0.0);
                                let zero_x = x_px + inset + usable_w * safe_axis;
                                let (bar_x, bar_w) = if bar.is_negative {
                                    let max_neg_w = usable_w * safe_axis;
                                    let w = (usable_w * safe_ratio).min(max_neg_w).max(0.0);
                                    (zero_x - w, w)
                                } else {
                                    let max_pos_w = usable_w * (1.0 - safe_axis);
                                    let w = (usable_w * safe_ratio).min(max_pos_w).max(0.0);
                                    (zero_x, w)
                                };
                                let mut bar_flags = 0u16;
                                if bar.is_negative {
                                    bar_flags |= OVERLAY_DATABAR_IS_NEGATIVE;
                                }
                                if bar.border_argb.is_some() {
                                    bar_flags |= OVERLAY_DATABAR_HAS_BORDER;
                                }
                                let permille = (safe_ratio * 1000.0).round() as u16;
                                self.overlays_scratch.push(OverlayCmd {
                                    kind: OverlayKind::DataBar,
                                    pane: pane_u8,
                                    flags: bar_flags,
                                    x_px: bar_x,
                                    y_px: y_px + inset,
                                    w_px: bar_w,
                                    h_px: usable_h,
                                    color_argb: bar.fill_argb,
                                    str_offset: 0,
                                    str_byte_len: 0,
                                    aux: permille,
                                });
                            }
                        }

                        if !showing_formula {
                            if let Some((icon, size)) = combined_look
                                .as_ref()
                                .and_then(|look| look.icon)
                                .map(|icon| (icon, ICON_SIZE_PX.min(h_px - 2.0).min(w_px - 4.0)))
                                .filter(|&(_, size)| size > 0.0)
                            {
                                let free = w_px - size;
                                let inset = 3.0_f32.min(free / 2.0);
                                let left = match style.h_align {
                                    // An icon without its value takes the place of the value.
                                    HorizontalAlign::Center if formatted_str.is_empty() => {
                                        free / 2.0
                                    }
                                    HorizontalAlign::Right if formatted_str.is_empty() => {
                                        free - inset
                                    }
                                    _ => inset,
                                };
                                self.overlays_scratch.push(OverlayCmd {
                                    kind: OverlayKind::CellIcon,
                                    pane: pane_u8,
                                    flags: 0,
                                    x_px: x_px + left,
                                    y_px: y_px + (h_px - size) / 2.0,
                                    w_px: size,
                                    h_px: size,
                                    color_argb: 0,
                                    str_offset: 0,
                                    str_byte_len: 0,
                                    aux: ((icon.kind as u16) << 8) | u16::from(icon.icon_index),
                                });
                            }
                        }

                        if is_checkbox && !showing_formula {
                            let checked = matches!(cell_view.value, CellValue::Bool(true))
                                || matches!(cell_view.value, CellValue::Text(sid) if ctx.wb.strings.get(sid).eq_ignore_ascii_case("TRUE"));
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::Checkbox,
                                pane: pane_u8,
                                flags: if checked { OVERLAY_CHECKBOX_CHECKED } else { 0 },
                                x_px,
                                y_px,
                                w_px,
                                h_px,
                                color_argb: target_r,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: (target_c & 0xFFFF) as u16,
                            });
                        }

                        if let Some(af) = filter_match {
                            let f_flags = af.filter_flags_for(cid);
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::FilterButton,
                                pane: pane_u8,
                                flags: f_flags,
                                x_px: x_px + (w_px - 22.0).max(0.0),
                                y_px: y_px + ((h_px - 18.0) * 0.5).max(0.0),
                                w_px: 18.0,
                                h_px: 18.0,
                                color_argb: 0,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: (target_c & 0xFFFF) as u16,
                            });
                        }

                        // Custom cell borders (combining base style + perimeter of merged region + conditional borders).
                        let look_borders = combined_look.as_ref().and_then(|l| l.borders);
                        if !style.borders.is_empty()
                            || covering_merge.is_some()
                            || look_borders.is_some()
                        {
                            let effective_borders = resolve_cell_borders(
                                ctx.wb,
                                sheet,
                                style,
                                covering_merge,
                                look_borders,
                            );
                            if !effective_borders.is_empty() {
                                Self::push_cell_borders(
                                    &mut self.borders_scratch,
                                    &mut self.ink_map,
                                    pane_u8,
                                    x_px,
                                    y_px,
                                    w_px,
                                    h_px,
                                    &effective_borders,
                                );
                            }
                        }
                    }
                }
            }

            let pane_cell_count = (self.cells_scratch.len() as u32) - start_cell_idx;
            self.overlays_scratch.push(OverlayCmd {
                kind: OverlayKind::PaneSlice,
                pane: pane_u8,
                flags: 0,
                x_px: 0.0,
                y_px: 0.0,
                w_px: 0.0,
                h_px: 0.0,
                color_argb: start_cell_idx,
                str_offset: pane_cell_count,
                str_byte_len: 0,
                aux: 0,
            });

            let eff_frozen_rows = if layout.frozen_height_px > 0.0 {
                ctx.spatial.frozen_rows()
            } else {
                0
            };
            let eff_frozen_cols = if layout.frozen_width_px > 0.0 {
                ctx.spatial.frozen_cols()
            } else {
                0
            };
            let pane_domain = pane_logical_domain(
                pane_slice.pane,
                ctx.spatial.row_count(),
                ctx.spatial.col_count(),
                eff_frozen_rows,
                eff_frozen_cols,
            );

            if let Some(domain) = pane_domain {
                // Find matches inside this pane
                for fm in ctx.find_matches {
                    if domain.contains(fm.row, fm.col) {
                        let rect = VisualRect::normalized(fm.row, fm.col, fm.row, fm.col);
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            rect,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::FindMatch,
                                pane: pane_u8,
                                flags: if fm.is_current {
                                    OVERLAY_FIND_CURRENT_MATCH
                                } else {
                                    0
                                },
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: self.palette.find_match_border,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }

                // Dynamic Array Spill outlines (`SpillBorder` / `SpillBlocked`)
                for sp in ctx.spills {
                    if sp.range.intersects(domain) {
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            sp.range,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: if sp.blocked {
                                    OverlayKind::SpillBlocked
                                } else {
                                    OverlayKind::SpillBorder
                                },
                                pane: pane_u8,
                                flags: 0,
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: if sp.blocked {
                                    error_ink_argb
                                } else {
                                    self.palette.accent
                                },
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }

                // Multi-range extra selections (no fill handle)
                for &extra_sel in ctx.extra_selections {
                    if extra_sel.intersects(domain) {
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            extra_sel,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::Selection,
                                pane: pane_u8,
                                flags: 0,
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: self.palette.accent,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }

                // Primary selection (with Fill Handle in the quadrant containing its bottom-right cell)
                if let Some(primary) = ctx.primary_selection {
                    if primary.intersects(domain) {
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            primary,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            let mut sel_flags = 0u16;
                            if ctx.show_fill_handle
                                && domain.contains(primary.bottom_row, primary.right_col)
                            {
                                sel_flags |= OVERLAY_SELECTION_HAS_FILL_HANDLE;
                            }
                            let expanded_active = ctx.active_cell.map(|(ar, ac)| {
                                all_merges
                                    .iter()
                                    .map(|&(_, mr)| mr)
                                    .find(|mr| mr.contains(ar, ac))
                                    .unwrap_or_else(|| VisualRect::normalized(ar, ac, ar, ac))
                            });
                            if primary.is_single_cell() || expanded_active == Some(primary) {
                                sel_flags |= OVERLAY_SELECTION_SUPPRESS_FILL;
                            }
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::Selection,
                                pane: pane_u8,
                                flags: sel_flags,
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: self.palette.accent,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }

                // Active cell 2px inner ring (automatically expands to covering merge if merged)
                if let Some((ar, ac)) = ctx.active_cell {
                    let active_rect = all_merges
                        .iter()
                        .map(|&(_, mr)| mr)
                        .find(|mr| mr.contains(ar, ac))
                        .unwrap_or_else(|| VisualRect::normalized(ar, ac, ar, ac));
                    if active_rect.intersects(domain) {
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            active_rect,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::ActiveCell,
                                pane: pane_u8,
                                flags: 0,
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: self.palette.accent,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }

                // Copy / Cut MarchingAnts (with Light/Dark gap underlay flag)
                if let Some((ants_rect, is_cut)) = ctx.marching_ants {
                    if ants_rect.intersects(domain) {
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            ants_rect,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            let mut ants_flags = if is_cut {
                                OVERLAY_MARCHING_ANTS_IS_CUT
                            } else {
                                0
                            };
                            if is_dark {
                                ants_flags |= OVERLAY_MARCHING_ANTS_DARK_GAP;
                            }
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::MarchingAnts,
                                pane: pane_u8,
                                flags: ants_flags,
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: self.palette.marching_ants,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }

                // 12-Color Peer Presence overlays + deduplicated UTF-8 name tags
                for peer in ctx.peers {
                    if peer.range.intersects(domain) {
                        if let Some((rx, ry, rw, rh)) = rect_to_pane_px(
                            ctx.spatial,
                            peer.range,
                            origin_x,
                            origin_y,
                            pane_slice.scroll_off_x,
                            pane_slice.scroll_off_y,
                        ) {
                            let slot = peer.color_slot % 12;
                            let peer_tokens = peer_presence_color(slot);
                            let mut p_flags = (slot as u16) & OVERLAY_PEER_COLOR_SLOT_MASK;
                            let show_tag = peer.show_name_tag
                                && !peer.display_name.is_empty()
                                && domain.contains(peer.range.top_row, peer.range.left_col);
                            if show_tag {
                                p_flags |= OVERLAY_PEER_SHOW_NAME_TAG;
                            }
                            if !peer.range.is_single_cell() {
                                p_flags |= OVERLAY_PEER_HAS_MULTI_CELL_FILL;
                            }
                            let (lbl_off, lbl_len) = if show_tag {
                                self.string_pool.intern(peer.display_name)
                            } else {
                                (0, 0)
                            };
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::PeerPresence,
                                pane: pane_u8,
                                flags: p_flags,
                                x_px: rx,
                                y_px: ry,
                                w_px: rw,
                                h_px: rh,
                                color_argb: peer_tokens.border_for_mode(is_dark),
                                str_offset: lbl_off,
                                str_byte_len: lbl_len,
                                aux: (peer.peer_id & 0xFFFF) as u16,
                            });
                        }
                    }
                }

                // Optional PageBreak indicator lines
                for &br_row in ctx.page_break_rows {
                    if br_row >= domain.top_row && br_row <= domain.bottom_row {
                        let py = project_axis_px(
                            origin_y,
                            ctx.spatial.row_offset_px(br_row),
                            pane_slice.scroll_off_y,
                        );
                        if py.is_finite() {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::PageBreak,
                                pane: pane_u8,
                                flags: 0,
                                x_px: pane_slice.clip_rect.0,
                                y_px: py,
                                w_px: pane_slice.clip_rect.2,
                                h_px: 1.0,
                                color_argb: self.palette.border_strong,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }
                for &br_col in ctx.page_break_cols {
                    if br_col >= domain.left_col && br_col <= domain.right_col {
                        let px = project_axis_px(
                            origin_x,
                            ctx.spatial.col_offset_px(br_col),
                            pane_slice.scroll_off_x,
                        );
                        if px.is_finite() {
                            self.overlays_scratch.push(OverlayCmd {
                                kind: OverlayKind::PageBreak,
                                pane: pane_u8,
                                flags: 1,
                                x_px: px,
                                y_px: pane_slice.clip_rect.1,
                                w_px: 1.0,
                                h_px: pane_slice.clip_rect.3,
                                color_argb: self.palette.border_strong,
                                str_offset: 0,
                                str_byte_len: 0,
                                aux: 0,
                            });
                        }
                    }
                }
            }
        }

        self.serialize_scratch_to_buffer(
            viewport_flags,
            layout.pane_count,
            frozen_x_px,
            frozen_y_px,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn push_cell_borders(
        borders: &mut Vec<BorderSegCmd>,
        ink_map: &mut CellInkMap,
        pane: u8,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        spec: &CellBorders,
    ) {
        let mut emit_edge = |edge: BorderEdge, x1: f32, y1: f32, x2: f32, y2: f32| {
            if edge.is_none() {
                return;
            }
            let (line_style, width_q8) = Rsf1BorderLineStyle::from_model_style(edge.style);
            if matches!(line_style, Rsf1BorderLineStyle::None) {
                return;
            }
            let raw_color = edge.color_argb.unwrap_or(ThemePalette::LIGHT.cell_text);
            let resolved_color = ink_map.resolve_border_argb(raw_color);
            borders.push(BorderSegCmd::new(
                x1,
                y1,
                x2,
                y2,
                resolved_color,
                line_style,
                pane,
                width_q8,
            ));
        };

        emit_edge(spec.top, x, y, x + w, y);
        emit_edge(spec.right, x + w, y, x + w, y + h);
        emit_edge(spec.bottom, x, y + h, x + w, y + h);
        emit_edge(spec.left, x, y, x, y + h);
    }

    /// Emits Light-Mode cell border segments directly without Dark Mode [`CellInkMap`] lifting
    /// (used by [`Self::encode_print_page_frame`]).
    fn push_cell_borders_light(
        borders: &mut Vec<BorderSegCmd>,
        pane: u8,
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        spec: &CellBorders,
    ) {
        let mut emit_edge = |edge: BorderEdge, x1: f32, y1: f32, x2: f32, y2: f32| {
            if edge.is_none() {
                return;
            }
            let (line_style, width_q8) = Rsf1BorderLineStyle::from_model_style(edge.style);
            if matches!(line_style, Rsf1BorderLineStyle::None) {
                return;
            }
            let raw_color = edge.color_argb.unwrap_or(ThemePalette::LIGHT.cell_text);
            borders.push(BorderSegCmd::new(
                x1, y1, x2, y2, raw_color, line_style, pane, width_q8,
            ));
        };

        emit_edge(spec.top, x, y, x + w, y);
        emit_edge(spec.right, x + w, y, x + w, y + h);
        emit_edge(spec.bottom, x, y + h, x + w, y + h);
        emit_edge(spec.left, x, y, x, y + h);
    }

    fn serialize_scratch_to_buffer(
        &mut self,
        viewport_flags: u16,
        pane_count: u16,
        frozen_x_px: f32,
        frozen_y_px: f32,
    ) -> &[u8] {
        let cell_count = self.cells_scratch.len();
        let border_count = self.borders_scratch.len();
        let overlay_count = self.overlays_scratch.len();
        let pool_len = self.string_pool.pool.len();

        let cells_bytes = cell_count * RSF1_CELL_STRIDE;
        let borders_bytes = border_count * RSF1_BORDER_STRIDE;
        let overlays_bytes = overlay_count * RSF1_OVERLAY_STRIDE;
        let string_pool_off = RSF1_HEADER_BYTES + cells_bytes + borders_bytes + overlays_bytes;
        let total_bytes = string_pool_off + pool_len;

        self.buf.clear();
        if self.buf.capacity() < total_bytes {
            self.buf.reserve(total_bytes - self.buf.capacity());
        }

        // 1. Header (32 bytes)
        let safe_fx = if frozen_x_px.is_finite() {
            frozen_x_px.max(0.0)
        } else {
            0.0
        };
        let safe_fy = if frozen_y_px.is_finite() {
            frozen_y_px.max(0.0)
        } else {
            0.0
        };
        push_u32(&mut self.buf, RSF1_MAGIC);
        push_u16(&mut self.buf, viewport_flags);
        push_u16(&mut self.buf, pane_count.clamp(1, 4));
        push_f32(&mut self.buf, safe_fx);
        push_f32(&mut self.buf, safe_fy);
        push_u32(&mut self.buf, cell_count as u32);
        push_u32(&mut self.buf, border_count as u32);
        push_u32(&mut self.buf, overlay_count as u32);
        push_u32(&mut self.buf, string_pool_off as u32);
        debug_assert_eq!(self.buf.len(), RSF1_HEADER_BYTES);

        // 2. CellDrawCmd[cell_count] (32 bytes each)
        for c in &self.cells_scratch {
            push_f32(&mut self.buf, c.x_px);
            push_f32(&mut self.buf, c.y_px);
            push_f32(&mut self.buf, c.w_px);
            push_f32(&mut self.buf, c.h_px);
            push_u32(&mut self.buf, c.bg_argb);
            push_u32(&mut self.buf, c.fg_argb);
            push_u32(&mut self.buf, c.str_offset);
            push_u16(&mut self.buf, c.str_byte_len);
            push_u16(&mut self.buf, c.style_flags);
        }

        // 3. BorderSegCmd[border_count] (24 bytes each)
        for b in &self.borders_scratch {
            push_f32(&mut self.buf, b.x1_px);
            push_f32(&mut self.buf, b.y1_px);
            push_f32(&mut self.buf, b.x2_px);
            push_f32(&mut self.buf, b.y2_px);
            push_u32(&mut self.buf, b.color_argb);
            push_u32(&mut self.buf, b.style_and_pane);
        }

        // 4. OverlayCmd[overlay_count] (32 bytes each)
        for ov in &self.overlays_scratch {
            self.buf.push(ov.kind as u8);
            self.buf.push(ov.pane);
            push_u16(&mut self.buf, ov.flags);
            push_f32(&mut self.buf, ov.x_px);
            push_f32(&mut self.buf, ov.y_px);
            push_f32(&mut self.buf, ov.w_px);
            push_f32(&mut self.buf, ov.h_px);
            push_u32(&mut self.buf, ov.color_argb);
            push_u32(&mut self.buf, ov.str_offset);
            push_u16(&mut self.buf, ov.str_byte_len);
            push_u16(&mut self.buf, ov.aux);
        }
        debug_assert_eq!(self.buf.len(), string_pool_off);

        // 5. UTF-8 String Pool
        self.buf.extend_from_slice(&self.string_pool.pool);
        debug_assert_eq!(self.buf.len(), total_bytes);

        &self.buf
    }
}

fn collect_auto_filters(sheet: &SheetStore) -> Vec<ResolvedAutoFilter<'_>> {
    let mut out = Vec::new();
    if let Some(ref af) = sheet.auto_filter {
        if let Some(rect) = resolve_stable_range(&af.range, &sheet.rows, &sheet.cols) {
            out.push(ResolvedAutoFilter {
                rect,
                filtered_cols: &af.column_filters,
                sort_specs: &af.sort_specs,
            });
        }
    }
    for tbl in &sheet.tables {
        if let Some(ref af) = tbl.auto_filter {
            if let Some(rect) = resolve_stable_range(&af.range, &sheet.rows, &sheet.cols) {
                out.push(ResolvedAutoFilter {
                    rect,
                    filtered_cols: &af.column_filters,
                    sort_specs: &af.sort_specs,
                });
            }
        }
    }
    out
}

pub(crate) fn format_cell_for_display<'a>(
    wb: &'a Workbook,
    value: &CellValue,
    style: &CellStyle,
    extra: Option<&'a rspreadsheet_model::CellExtra>,
    culture: &NumberCulture,
    suppress_text: bool,
) -> (std::borrow::Cow<'a, str>, Option<u32>) {
    use std::borrow::Cow;

    if suppress_text {
        return (Cow::Borrowed(""), None);
    }

    let fmt_opt = style
        .num_fmt_code
        .as_deref()
        .filter(|s| !s.trim().is_empty())
        .or_else(|| builtin_num_fmt_code(style.num_fmt_id));

    match *value {
        CellValue::Empty => {
            if let Some(runs) = extra.and_then(|e| e.rich_text.as_deref()) {
                let mut joined = String::new();
                for run in runs {
                    joined.push_str(&run.text);
                }
                return (Cow::Owned(joined), None);
            }
            (Cow::Borrowed(""), None)
        }
        CellValue::Bool(b) => (Cow::Borrowed(if b { "TRUE" } else { "FALSE" }), None),
        CellValue::Error(err) => (Cow::Borrowed(err.as_str()), None),
        CellValue::Text(sid) => {
            let raw = wb.strings.get(sid);
            if let Some(code) = fmt_opt {
                let trimmed = code.trim();
                if !trimmed.is_empty() && !trimmed.eq_ignore_ascii_case("General") && trimmed != "@"
                {
                    let formatted = format_excel_text(raw, code);
                    return (Cow::Owned(formatted.text), formatted.color_argb);
                }
            }
            (Cow::Borrowed(raw), None)
        }
        CellValue::Number(n) => {
            let code = fmt_opt.unwrap_or("General");
            let formatted = format_excel_value(n, code, culture, wb.date_system_1904);
            (Cow::Owned(formatted.text), formatted.color_argb)
        }
    }
}

pub(crate) fn resolve_h_align(
    align: HorizontalAlign,
    value: &CellValue,
    is_checkbox: bool,
) -> Rsf1HAlign {
    if is_checkbox && matches!(align, HorizontalAlign::General) {
        return Rsf1HAlign::Center;
    }
    match align {
        HorizontalAlign::General => match *value {
            CellValue::Number(_) => Rsf1HAlign::Right,
            CellValue::Bool(_) | CellValue::Error(_) => Rsf1HAlign::Center,
            CellValue::Text(_) | CellValue::Empty => Rsf1HAlign::Left,
        },
        HorizontalAlign::Left | HorizontalAlign::Fill => Rsf1HAlign::Left,
        HorizontalAlign::Center | HorizontalAlign::CenterContinuous => Rsf1HAlign::Center,
        HorizontalAlign::Right => Rsf1HAlign::Right,
        HorizontalAlign::Justify | HorizontalAlign::Distributed => Rsf1HAlign::Justify,
    }
}

pub(crate) const fn resolve_v_align(align: VerticalAlign) -> Rsf1VAlign {
    match align {
        VerticalAlign::Top => Rsf1VAlign::Top,
        VerticalAlign::Middle => Rsf1VAlign::Middle,
        VerticalAlign::Bottom => Rsf1VAlign::Bottom,
        VerticalAlign::Justify | VerticalAlign::Distributed => Rsf1VAlign::Distributed,
    }
}

pub(crate) fn resolve_cell_borders(
    wb: &Workbook,
    sheet: &SheetStore,
    anchor_style: &CellStyle,
    merge_rect: Option<VisualRect>,
    look_override: Option<CellBorders>,
) -> CellBorders {
    let mut borders = anchor_style.borders;
    if let Some(m) = merge_rect {
        if borders.top.is_none() {
            let strip = VisualRect {
                top_row: m.top_row,
                left_col: m.left_col,
                bottom_row: m.top_row,
                right_col: m.right_col,
            };
            sheet.for_each_cell_in_visual_rect(strip, |_, _, _, _, view| {
                if borders.top.is_none() && !view.style.is_default() {
                    let edge = wb.styles.get(view.style).borders.top;
                    if !edge.is_none() {
                        borders.top = edge;
                    }
                }
            });
        }
        if borders.right.is_none() {
            let strip = VisualRect {
                top_row: m.top_row,
                left_col: m.right_col,
                bottom_row: m.bottom_row,
                right_col: m.right_col,
            };
            sheet.for_each_cell_in_visual_rect(strip, |_, _, _, _, view| {
                if borders.right.is_none() && !view.style.is_default() {
                    let edge = wb.styles.get(view.style).borders.right;
                    if !edge.is_none() {
                        borders.right = edge;
                    }
                }
            });
        }
        if borders.bottom.is_none() {
            let strip = VisualRect {
                top_row: m.bottom_row,
                left_col: m.left_col,
                bottom_row: m.bottom_row,
                right_col: m.right_col,
            };
            sheet.for_each_cell_in_visual_rect(strip, |_, _, _, _, view| {
                if borders.bottom.is_none() && !view.style.is_default() {
                    let edge = wb.styles.get(view.style).borders.bottom;
                    if !edge.is_none() {
                        borders.bottom = edge;
                    }
                }
            });
        }
        if borders.left.is_none() {
            let strip = VisualRect {
                top_row: m.top_row,
                left_col: m.left_col,
                bottom_row: m.bottom_row,
                right_col: m.left_col,
            };
            sheet.for_each_cell_in_visual_rect(strip, |_, _, _, _, view| {
                if borders.left.is_none() && !view.style.is_default() {
                    let edge = wb.styles.get(view.style).borders.left;
                    if !edge.is_none() {
                        borders.left = edge;
                    }
                }
            });
        }
    }
    if let Some(ov) = look_override {
        if !ov.top.is_none() {
            borders.top = ov.top;
        }
        if !ov.right.is_none() {
            borders.right = ov.right;
        }
        if !ov.bottom.is_none() {
            borders.bottom = ov.bottom;
        }
        if !ov.left.is_none() {
            borders.left = ov.left;
        }
    }
    borders
}

fn pane_logical_domain(
    pane: PaneId,
    row_count: u32,
    col_count: u32,
    frozen_rows: u32,
    frozen_cols: u32,
) -> Option<VisualRect> {
    if row_count == 0 || col_count == 0 {
        return None;
    }
    let fr = frozen_rows.min(row_count);
    let fc = frozen_cols.min(col_count);

    let (r0, r1) = match pane {
        PaneId::TopLeft | PaneId::TopRight => {
            if fr == 0 {
                return None;
            }
            (0, fr - 1)
        }
        PaneId::BottomLeft | PaneId::Main => {
            if fr >= row_count {
                return None;
            }
            (fr, row_count - 1)
        }
    };

    let (c0, c1) = match pane {
        PaneId::TopLeft | PaneId::BottomLeft => {
            if fc == 0 {
                return None;
            }
            (0, fc - 1)
        }
        PaneId::TopRight | PaneId::Main => {
            if fc >= col_count {
                return None;
            }
            (fc, col_count - 1)
        }
    };

    Some(VisualRect {
        top_row: r0,
        left_col: c0,
        bottom_row: r1,
        right_col: c1,
    })
}

/// Subtracts `scroll_off_px` from `content_offset_px` in full 53-bit `f64` precision *before*
/// casting the viewport-local pixel coordinate to `f32`, preventing catastrophic `f32` cancellation
/// when `content_offset_px` exceeds `2^24 = 16,777,216 px` (up to `1,048,576 × 65,535 ≈ 6.87e10 px`).
#[inline]
fn project_axis_px(origin_px: f32, content_offset_px: u64, scroll_off_px: f64) -> f32 {
    ((origin_px as f64) + ((content_offset_px as f64) - scroll_off_px)) as f32
}

fn rect_to_pane_px(
    spatial: &ViewportSpatialIndex,
    rect: VisualRect,
    origin_x: f32,
    origin_y: f32,
    scroll_off_x: f64,
    scroll_off_y: f64,
) -> Option<(f32, f32, f32, f32)> {
    if spatial.row_count() == 0 || spatial.col_count() == 0 {
        return None;
    }
    let max_r = spatial.row_count() - 1;
    let max_c = spatial.col_count() - 1;
    if rect.top_row > max_r || rect.left_col > max_c {
        return None;
    }
    let r1 = rect.bottom_row.min(max_r);
    let c1 = rect.right_col.min(max_c);
    let w = spatial.range_width_px(rect.left_col, c1) as f32;
    let h = spatial.range_height_px(rect.top_row, r1) as f32;
    let x = project_axis_px(origin_x, spatial.col_offset_px(rect.left_col), scroll_off_x);
    let y = project_axis_px(origin_y, spatial.row_offset_px(rect.top_row), scroll_off_y);
    if !x.is_finite() || !y.is_finite() || !w.is_finite() || !h.is_finite() {
        return None;
    }
    Some((x, y, w, h))
}

#[inline]
fn push_u16(buf: &mut Vec<u8>, v: u16) {
    buf.extend_from_slice(&v.to_le_bytes());
}

#[inline]
fn push_u32(buf: &mut Vec<u8>, v: u32) {
    buf.extend_from_slice(&v.to_le_bytes());
}

#[inline]
fn push_f32(buf: &mut Vec<u8>, v: f32) {
    buf.extend_from_slice(&v.to_le_bytes());
}

/* ============================================================================
 * Reference RSF1 Binary Decoder (strict bounds, overflow, geometry & UTF-8 validation)
 * ============================================================================ */

/// Error produced when decoding or validating a raw `RSF1` binary frame.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum Rsf1DecodeError {
    BufferTooShort {
        len: usize,
    },
    BufferTooLarge {
        len: usize,
        max: usize,
    },
    InvalidMagic(u32),
    ReservedViewportFlags(u16),
    InvalidPaneCount(u16),
    InvalidFrozenBounds,
    SectionOutOfBounds {
        min_pool_off: u64,
        string_pool_off: u32,
        total_len: usize,
    },
    InvalidGeometry {
        section: &'static str,
        index: usize,
    },
    InvalidBorderStyle {
        raw_style: u8,
        index: usize,
    },
    InvalidRecordPane {
        section: &'static str,
        raw_pane: u8,
        index: usize,
    },
    InvalidOverlayKind {
        raw_kind: u8,
        index: usize,
    },
    PaneSliceOutOfBounds {
        index: usize,
        start: u32,
        count: u32,
        cell_count: u32,
    },
    CellCoordTagOutOfBounds {
        index: usize,
        cell_index: u16,
        cell_count: u32,
    },
    StringOutOfBounds {
        offset: u32,
        byte_len: u16,
        pool_len: usize,
    },
    InvalidUtf8 {
        offset: u32,
    },
}

impl fmt::Display for Rsf1DecodeError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::BufferTooShort { len } => {
                write!(f, "RSF1 buffer ({len} B) is smaller than 32-byte header")
            }
            Self::BufferTooLarge { len, max } => {
                write!(f, "RSF1 buffer ({len} B) exceeds safety limit ({max} B)")
            }
            Self::InvalidMagic(m) => {
                write!(f, "invalid RSF1 magic {m:#010x} (expected {RSF1_MAGIC:#010x})")
            }
            Self::ReservedViewportFlags(bits) => {
                write!(f, "unknown RSF1 viewport_flags bits: {bits:#06x}")
            }
            Self::InvalidPaneCount(p) => {
                write!(f, "invalid RSF1 pane_count {p} (expected 1..=4)")
            }
            Self::InvalidFrozenBounds => {
                f.write_str("invalid RSF1 frozen_x_px / frozen_y_px (must be finite and >= 0)")
            }
            Self::SectionOutOfBounds {
                min_pool_off,
                string_pool_off,
                total_len,
            } => write!(
                f,
                "RSF1 section out of bounds: min_pool_off={min_pool_off}, string_pool_off={string_pool_off}, total_len={total_len}"
            ),
            Self::InvalidGeometry { section, index } => {
                write!(f, "non-finite or negative geometry in {section}[{index}]")
            }
            Self::InvalidBorderStyle { raw_style, index } => {
                write!(f, "unknown BorderSegCmd line_style {raw_style} at index {index}")
            }
            Self::InvalidRecordPane {
                section,
                raw_pane,
                index,
            } => {
                write!(f, "invalid pane id {raw_pane} in {section}[{index}]")
            }
            Self::InvalidOverlayKind { raw_kind, index } => {
                write!(f, "unknown OverlayCmd kind {raw_kind} at index {index}")
            }
            Self::PaneSliceOutOfBounds {
                index,
                start,
                count,
                cell_count,
            } => write!(
                f,
                "PaneSlice overlay[{index}] ({start}..{}) exceeds cell_count ({cell_count})",
                (start as u64) + (count as u64)
            ),
            Self::CellCoordTagOutOfBounds {
                index,
                cell_index,
                cell_count,
            } => write!(
                f,
                "CellCoordTag overlay[{index}] cell_index {cell_index} exceeds cell_count ({cell_count})"
            ),
            Self::StringOutOfBounds {
                offset,
                byte_len,
                pool_len,
            } => write!(
                f,
                "RSF1 string slice (offset={offset}, len={byte_len}) exceeds pool length ({pool_len})"
            ),
            Self::InvalidUtf8 { offset } => {
                write!(f, "invalid UTF-8 sequence in RSF1 string pool at offset {offset}")
            }
        }
    }
}

impl std::error::Error for Rsf1DecodeError {}

/// Decoded [`CellDrawCmd`] paired with its resolved UTF-8 display text.
#[derive(Clone, PartialEq, Debug)]
pub struct DecodedCellCmd {
    pub cmd: CellDrawCmd,
    pub text: String,
}

/// Decoded [`OverlayCmd`] paired with its resolved UTF-8 label (when applicable).
#[derive(Clone, PartialEq, Debug)]
pub struct DecodedOverlayCmd {
    pub cmd: OverlayCmd,
    pub label: String,
}

/// Fully validated, decoded representation of an `RSF1` binary render frame.
#[derive(Clone, PartialEq, Debug)]
pub struct DecodedRsf1Frame {
    pub header: Rsf1Header,
    pub cells: Vec<DecodedCellCmd>,
    pub borders: Vec<BorderSegCmd>,
    pub overlays: Vec<DecodedOverlayCmd>,
    pub string_pool_bytes: usize,
}

/// Strictly decodes and validates every header field, section offset, record geometry,
/// and UTF-8 string pool slice in an `RSF1` binary buffer.
pub fn decode_rsf1_frame(bytes: &[u8]) -> Result<DecodedRsf1Frame, Rsf1DecodeError> {
    let total_len = bytes.len();
    if total_len < RSF1_HEADER_BYTES {
        return Err(Rsf1DecodeError::BufferTooShort { len: total_len });
    }
    if total_len > MAX_RSF1_BUFFER_BYTES {
        return Err(Rsf1DecodeError::BufferTooLarge {
            len: total_len,
            max: MAX_RSF1_BUFFER_BYTES,
        });
    }

    let magic = read_u32_le(bytes, 0);
    if magic != RSF1_MAGIC {
        return Err(Rsf1DecodeError::InvalidMagic(magic));
    }
    let viewport_flags = read_u16_le(bytes, 4);
    if (viewport_flags & !RSF1_KNOWN_VIEWPORT_FLAGS_MASK) != 0 {
        return Err(Rsf1DecodeError::ReservedViewportFlags(viewport_flags));
    }
    let pane_count = read_u16_le(bytes, 6);
    if !(1..=4).contains(&pane_count) {
        return Err(Rsf1DecodeError::InvalidPaneCount(pane_count));
    }
    let frozen_x_px = read_f32_le(bytes, 8);
    let frozen_y_px = read_f32_le(bytes, 12);
    if !frozen_x_px.is_finite()
        || frozen_x_px < 0.0
        || !frozen_y_px.is_finite()
        || frozen_y_px < 0.0
    {
        return Err(Rsf1DecodeError::InvalidFrozenBounds);
    }

    let cell_count = read_u32_le(bytes, 16);
    let border_count = read_u32_le(bytes, 20);
    let overlay_count = read_u32_le(bytes, 24);
    let string_pool_off = read_u32_le(bytes, 28);

    let cells_bytes_u64 = (cell_count as u64) * (RSF1_CELL_STRIDE as u64);
    let borders_bytes_u64 = (border_count as u64) * (RSF1_BORDER_STRIDE as u64);
    let overlays_bytes_u64 = (overlay_count as u64) * (RSF1_OVERLAY_STRIDE as u64);
    let min_pool_off =
        (RSF1_HEADER_BYTES as u64) + cells_bytes_u64 + borders_bytes_u64 + overlays_bytes_u64;

    if min_pool_off > total_len as u64
        || (string_pool_off as u64) < min_pool_off
        || (string_pool_off as usize) > total_len
    {
        return Err(Rsf1DecodeError::SectionOutOfBounds {
            min_pool_off,
            string_pool_off,
            total_len,
        });
    }

    let pool = &bytes[string_pool_off as usize..];

    let header = Rsf1Header {
        magic,
        viewport_flags,
        pane_count,
        frozen_x_px,
        frozen_y_px,
        cell_count,
        border_count,
        overlay_count,
        string_pool_off,
    };

    let cells_base = RSF1_HEADER_BYTES;
    let borders_base = cells_base + (cells_bytes_u64 as usize);
    let overlays_base = borders_base + (borders_bytes_u64 as usize);

    let mut cells = Vec::with_capacity(cell_count as usize);
    for i in 0..(cell_count as usize) {
        let base = cells_base + i * RSF1_CELL_STRIDE;
        let x_px = read_f32_le(bytes, base);
        let y_px = read_f32_le(bytes, base + 4);
        let w_px = read_f32_le(bytes, base + 8);
        let h_px = read_f32_le(bytes, base + 12);
        if !x_px.is_finite()
            || !y_px.is_finite()
            || !w_px.is_finite()
            || !h_px.is_finite()
            || w_px < 0.0
            || h_px < 0.0
        {
            return Err(Rsf1DecodeError::InvalidGeometry {
                section: "CellDrawCmd",
                index: i,
            });
        }
        let bg_argb = read_u32_le(bytes, base + 16);
        let fg_argb = read_u32_le(bytes, base + 20);
        let str_offset = read_u32_le(bytes, base + 24);
        let str_byte_len = read_u16_le(bytes, base + 28);
        let style_flags = read_u16_le(bytes, base + 30);
        let text = decode_pool_str(pool, str_offset, str_byte_len)?.to_string();
        cells.push(DecodedCellCmd {
            cmd: CellDrawCmd {
                x_px,
                y_px,
                w_px,
                h_px,
                bg_argb,
                fg_argb,
                str_offset,
                str_byte_len,
                style_flags,
            },
            text,
        });
    }

    let mut borders = Vec::with_capacity(border_count as usize);
    for i in 0..(border_count as usize) {
        let base = borders_base + i * RSF1_BORDER_STRIDE;
        let x1_px = read_f32_le(bytes, base);
        let y1_px = read_f32_le(bytes, base + 4);
        let x2_px = read_f32_le(bytes, base + 8);
        let y2_px = read_f32_le(bytes, base + 12);
        if !x1_px.is_finite() || !y1_px.is_finite() || !x2_px.is_finite() || !y2_px.is_finite() {
            return Err(Rsf1DecodeError::InvalidGeometry {
                section: "BorderSegCmd",
                index: i,
            });
        }
        let color_argb = read_u32_le(bytes, base + 16);
        let style_and_pane = read_u32_le(bytes, base + 20);
        let cmd = BorderSegCmd {
            x1_px,
            y1_px,
            x2_px,
            y2_px,
            color_argb,
            style_and_pane,
        };
        if cmd.line_style().is_none() {
            return Err(Rsf1DecodeError::InvalidBorderStyle {
                raw_style: cmd.line_style_raw(),
                index: i,
            });
        }
        let b_pane = cmd.pane();
        if b_pane > PaneId::Main.as_u8() && b_pane != PaneId::GLOBAL_RAW {
            return Err(Rsf1DecodeError::InvalidRecordPane {
                section: "BorderSegCmd",
                raw_pane: b_pane,
                index: i,
            });
        }
        borders.push(cmd);
    }

    let mut overlays = Vec::with_capacity(overlay_count as usize);
    for i in 0..(overlay_count as usize) {
        let base = overlays_base + i * RSF1_OVERLAY_STRIDE;
        let raw_kind = bytes[base];
        let Some(kind) = OverlayKind::from_u8(raw_kind) else {
            return Err(Rsf1DecodeError::InvalidOverlayKind { raw_kind, index: i });
        };
        let pane = bytes[base + 1];
        if pane > PaneId::Main.as_u8() && pane != PaneId::GLOBAL_RAW {
            return Err(Rsf1DecodeError::InvalidRecordPane {
                section: "OverlayCmd",
                raw_pane: pane,
                index: i,
            });
        }
        let flags = read_u16_le(bytes, base + 2);
        let x_px = read_f32_le(bytes, base + 4);
        let y_px = read_f32_le(bytes, base + 8);
        let w_px = read_f32_le(bytes, base + 12);
        let h_px = read_f32_le(bytes, base + 16);
        if !x_px.is_finite()
            || !y_px.is_finite()
            || !w_px.is_finite()
            || !h_px.is_finite()
            || w_px < 0.0
            || h_px < 0.0
        {
            return Err(Rsf1DecodeError::InvalidGeometry {
                section: "OverlayCmd",
                index: i,
            });
        }
        let color_argb = read_u32_le(bytes, base + 20);
        let str_offset = read_u32_le(bytes, base + 24);
        let str_byte_len = read_u16_le(bytes, base + 28);
        let aux = read_u16_le(bytes, base + 30);

        if matches!(kind, OverlayKind::PaneSlice)
            && (color_argb as u64) + (str_offset as u64) > (cell_count as u64)
        {
            return Err(Rsf1DecodeError::PaneSliceOutOfBounds {
                index: i,
                start: color_argb,
                count: str_offset,
                cell_count,
            });
        }
        if matches!(kind, OverlayKind::CellCoordTag)
            && str_byte_len > 0
            && (aux as u32) >= cell_count
        {
            return Err(Rsf1DecodeError::CellCoordTagOutOfBounds {
                index: i,
                cell_index: aux,
                cell_count,
            });
        }

        let label = if kind.uses_string_pool() {
            decode_pool_str(pool, str_offset, str_byte_len)?.to_string()
        } else {
            String::new()
        };

        overlays.push(DecodedOverlayCmd {
            cmd: OverlayCmd {
                kind,
                pane,
                flags,
                x_px,
                y_px,
                w_px,
                h_px,
                color_argb,
                str_offset,
                str_byte_len,
                aux,
            },
            label,
        });
    }

    Ok(DecodedRsf1Frame {
        header,
        cells,
        borders,
        overlays,
        string_pool_bytes: pool.len(),
    })
}

fn decode_pool_str(pool: &[u8], offset: u32, byte_len: u16) -> Result<&str, Rsf1DecodeError> {
    if byte_len == 0 {
        if (offset as usize) > pool.len() {
            return Err(Rsf1DecodeError::StringOutOfBounds {
                offset,
                byte_len,
                pool_len: pool.len(),
            });
        }
        return Ok("");
    }
    let start = offset as usize;
    let end = start.saturating_add(byte_len as usize);
    if start > pool.len() || end > pool.len() {
        return Err(Rsf1DecodeError::StringOutOfBounds {
            offset,
            byte_len,
            pool_len: pool.len(),
        });
    }
    std::str::from_utf8(&pool[start..end]).map_err(|_| Rsf1DecodeError::InvalidUtf8 { offset })
}

#[inline]
fn read_u16_le(bytes: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([bytes[offset], bytes[offset + 1]])
}

#[inline]
fn read_u32_le(bytes: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes([
        bytes[offset],
        bytes[offset + 1],
        bytes[offset + 2],
        bytes[offset + 3],
    ])
}

#[inline]
fn read_f32_le(bytes: &[u8], offset: usize) -> f32 {
    f32::from_le_bytes([
        bytes[offset],
        bytes[offset + 1],
        bytes[offset + 2],
        bytes[offset + 3],
    ])
}
