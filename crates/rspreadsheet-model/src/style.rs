//! Cell formatting styles, borders, rich-text runs, and `O(1)` `StyleTable` interning.

use std::collections::HashMap;
use std::fmt;
use std::hash::{Hash, Hasher};

use crate::ids::StyleId;

/// Error returned when [`StyleTable`] reaches its `65,536`-entry `u16` [`StyleId`] limit.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum StyleTableError {
    CapacityExceeded { max: usize },
}

impl fmt::Display for StyleTableError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::CapacityExceeded { max } => {
                write!(f, "StyleTable exceeded maximum capacity of {max} styles")
            }
        }
    }
}

impl std::error::Error for StyleTableError {}

/// Horizontal text alignment inside a cell.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum HorizontalAlign {
    /// Type-dependent Excel alignment (left for text, right for numbers/dates, center for booleans/errors).
    #[default]
    General = 0,
    Left = 1,
    Center = 2,
    Right = 3,
    Fill = 4,
    Justify = 5,
    CenterContinuous = 6,
    Distributed = 7,
}

/// Vertical text alignment inside a cell (`Middle` by default per `docs/DESIGN.md`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum VerticalAlign {
    Top = 0,
    #[default]
    Middle = 1,
    Bottom = 2,
    Justify = 3,
    Distributed = 4,
}

/// Font underline style matching OpenXML `<u val="..."/>`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum UnderlineStyle {
    #[default]
    None = 0,
    Single = 1,
    Double = 2,
    SingleAccounting = 3,
    DoubleAccounting = 4,
}

impl UnderlineStyle {
    #[inline]
    pub const fn is_underlined(self) -> bool {
        !matches!(self, Self::None)
    }
}

/// Cell border line style matching OpenXML `ST_BorderStyle`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
#[repr(u8)]
pub enum BorderStyle {
    #[default]
    None = 0,
    Thin = 1,
    Medium = 2,
    Thick = 3,
    Dashed = 4,
    Dotted = 5,
    Double = 6,
    Hair = 7,
    MediumDashed = 8,
    DashDot = 9,
    MediumDashDot = 10,
    DashDotDot = 11,
    MediumDashDotDot = 12,
    SlantDashDot = 13,
}

/// One border edge (`top`, `right`, `bottom`, or `left`) with line style and optional `0xAARRGGBB` color.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub struct BorderEdge {
    pub style: BorderStyle,
    pub color_argb: Option<u32>,
}

impl BorderEdge {
    pub const NONE: Self = Self {
        style: BorderStyle::None,
        color_argb: None,
    };

    #[inline]
    pub const fn new(style: BorderStyle, color_argb: Option<u32>) -> Self {
        Self { style, color_argb }
    }

    #[inline]
    pub const fn is_none(self) -> bool {
        matches!(self.style, BorderStyle::None)
    }
}

/// Four-sided cell borders.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub struct CellBorders {
    pub top: BorderEdge,
    pub right: BorderEdge,
    pub bottom: BorderEdge,
    pub left: BorderEdge,
}

/// Cell protection flags matching OpenXML `<xf><protection locked="..." hidden="..."/></xf>`.
///
/// Per ECMA-376 Part 1 §18.8.33, Excel defaults every cell to `locked = true, hidden = false`
/// when worksheet protection is active.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct CellProtection {
    pub locked: bool,
    pub hidden: bool,
}

impl Default for CellProtection {
    #[inline]
    fn default() -> Self {
        Self {
            locked: true,
            hidden: false,
        }
    }
}

impl CellBorders {
    #[inline]
    pub const fn all(edge: BorderEdge) -> Self {
        Self {
            top: edge,
            right: edge,
            bottom: edge,
            left: edge,
        }
    }

    #[inline]
    pub const fn is_empty(&self) -> bool {
        self.top.is_none() && self.right.is_none() && self.bottom.is_none() && self.left.is_none()
    }
}

#[inline]
fn canonical_f32_bits(val: f32) -> u32 {
    if val == 0.0 {
        0.0f32.to_bits()
    } else if val.is_nan() {
        f32::NAN.to_bits()
    } else {
        val.to_bits()
    }
}

/// Immutable cell style specification interned inside [`StyleTable`].
#[derive(Clone, Debug)]
pub struct CellStyle {
    /// Optional explicit font family (`None` uses theme UI font stack from `docs/DESIGN.md`).
    pub font_family: Option<String>,
    /// Font size in points (`11.0` default per Excel OpenXML; quantized consistently for hashing).
    pub font_size_pt: f32,
    pub bold: bool,
    pub italic: bool,
    pub underline: UnderlineStyle,
    pub strike: bool,
    /// Optional explicit foreground text color (`0xAARRGGBB`). `None` uses theme/auto ink.
    pub fg_argb: Option<u32>,
    /// Optional explicit cell background fill color (`0xAARRGGBB`). `None` uses theme surface.
    pub bg_argb: Option<u32>,
    pub borders: CellBorders,
    pub h_align: HorizontalAlign,
    pub v_align: VerticalAlign,
    pub wrap_text: bool,
    /// Indentation level (`0..=250`).
    pub indent: u8,
    /// Built-in or custom OpenXML `numFmtId` (`0` = General).
    pub num_fmt_id: u16,
    /// Custom Excel SSF format string when `num_fmt_id >= 164` or overridden explicitly.
    pub num_fmt_code: Option<String>,
    /// Renders cell boolean state as an interactive checkbox widget.
    pub checkbox: bool,
    /// Optional explicit OpenXML cell `<protection locked="..." hidden="..."/>` override.
    /// `None` represents Excel's default (`locked = true, hidden = false`).
    pub protection: Option<CellProtection>,
}

impl Default for CellStyle {
    fn default() -> Self {
        Self {
            font_family: None,
            font_size_pt: 11.0,
            bold: false,
            italic: false,
            underline: UnderlineStyle::None,
            strike: false,
            fg_argb: None,
            bg_argb: None,
            borders: CellBorders::default(),
            h_align: HorizontalAlign::General,
            v_align: VerticalAlign::Middle,
            wrap_text: false,
            indent: 0,
            num_fmt_id: 0,
            num_fmt_code: None,
            checkbox: false,
            protection: None,
        }
    }
}

impl PartialEq for CellStyle {
    fn eq(&self, other: &Self) -> bool {
        self.font_family == other.font_family
            && canonical_f32_bits(self.font_size_pt) == canonical_f32_bits(other.font_size_pt)
            && self.bold == other.bold
            && self.italic == other.italic
            && self.underline == other.underline
            && self.strike == other.strike
            && self.fg_argb == other.fg_argb
            && self.bg_argb == other.bg_argb
            && self.borders == other.borders
            && self.h_align == other.h_align
            && self.v_align == other.v_align
            && self.wrap_text == other.wrap_text
            && self.indent == other.indent
            && self.num_fmt_id == other.num_fmt_id
            && self.num_fmt_code == other.num_fmt_code
            && self.checkbox == other.checkbox
            && self.protection == other.protection
    }
}

impl Eq for CellStyle {}

impl Hash for CellStyle {
    fn hash<H: Hasher>(&self, state: &mut H) {
        self.font_family.hash(state);
        canonical_f32_bits(self.font_size_pt).hash(state);
        self.bold.hash(state);
        self.italic.hash(state);
        self.underline.hash(state);
        self.strike.hash(state);
        self.fg_argb.hash(state);
        self.bg_argb.hash(state);
        self.borders.hash(state);
        self.h_align.hash(state);
        self.v_align.hash(state);
        self.wrap_text.hash(state);
        self.indent.hash(state);
        self.num_fmt_id.hash(state);
        self.num_fmt_code.hash(state);
        self.checkbox.hash(state);
        self.protection.hash(state);
    }
}

/// Deduplicated workbook style table where [`StyleId::DEFAULT`] (`0`) is always [`CellStyle::default()`].
#[derive(Clone, Debug)]
pub struct StyleTable {
    styles: Vec<CellStyle>,
    index: HashMap<CellStyle, StyleId>,
    /// The style interned last.
    last: StyleId,
}

impl Default for StyleTable {
    fn default() -> Self {
        Self::new()
    }
}

impl PartialEq for StyleTable {
    fn eq(&self, other: &Self) -> bool {
        self.styles == other.styles
    }
}

impl Eq for StyleTable {}

impl StyleTable {
    /// Maximum number of distinct styles representable by 16-bit [`StyleId`] (`65,536`).
    pub const MAX_CAPACITY: usize = (u16::MAX as usize) + 1;

    /// Creates a new style table pre-populated with `StyleId(0) == CellStyle::default()`.
    pub fn new() -> Self {
        let default_style = CellStyle::default();
        let mut index = HashMap::new();
        index.insert(default_style.clone(), StyleId::DEFAULT);
        Self {
            styles: vec![default_style],
            index,
            last: StyleId::DEFAULT,
        }
    }

    /// Fallibly interns `style` in `O(1)` average time without panicking when capacity (`65,536`) is full.
    pub fn try_intern(&mut self, style: CellStyle) -> Result<StyleId, StyleTableError> {
        // One edit mostly gives cell after cell the same style.
        if *self.get(self.last) == style {
            return Ok(self.last);
        }
        if let Some(&id) = self.index.get(&style) {
            self.last = id;
            return Ok(id);
        }
        let Ok(raw_id) = u16::try_from(self.styles.len()) else {
            return Err(StyleTableError::CapacityExceeded {
                max: Self::MAX_CAPACITY,
            });
        };
        let id = StyleId(raw_id);
        self.styles.push(style.clone());
        self.index.insert(style, id);
        Ok(id)
    }

    /// Interns `style` in `O(1)` average time, returning its existing [`StyleId`] if already interned.
    ///
    /// # Panics
    /// Panics if more than `65,536` distinct styles are interned. Prefer [`Self::try_intern`] in file importers.
    pub fn intern(&mut self, style: CellStyle) -> StyleId {
        self.try_intern(style).unwrap_or_else(|e| panic!("{e}"))
    }

    /// Looks up `style` without inserting it (`O(1)`).
    #[inline]
    pub fn lookup(&self, style: &CellStyle) -> Option<StyleId> {
        self.index.get(style).copied()
    }

    /// Resolves `id` to its [`CellStyle`], falling back to the default style if out of bounds.
    #[inline]
    pub fn get(&self, id: StyleId) -> &CellStyle {
        self.styles.get(id.0 as usize).unwrap_or(&self.styles[0])
    }

    /// Resolves `id` strictly, returning `None` if `id` does not exist.
    #[inline]
    pub fn resolve(&self, id: StyleId) -> Option<&CellStyle> {
        self.styles.get(id.0 as usize)
    }

    /// Fallibly clones the style at `base`, applies `f`, and interns the resulting style.
    pub fn try_modify<F>(&mut self, base: StyleId, f: F) -> Result<StyleId, StyleTableError>
    where
        F: FnOnce(&mut CellStyle),
    {
        let mut next = self.get(base).clone();
        f(&mut next);
        self.try_intern(next)
    }

    /// Clones the style at `base`, applies `f`, and interns the resulting style.
    pub fn modify<F>(&mut self, base: StyleId, f: F) -> StyleId
    where
        F: FnOnce(&mut CellStyle),
    {
        self.try_modify(base, f).unwrap_or_else(|e| panic!("{e}"))
    }

    #[inline]
    pub fn len(&self) -> usize {
        self.styles.len()
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.styles.is_empty()
    }

    pub fn iter(&self) -> impl Iterator<Item = (StyleId, &CellStyle)> {
        self.styles
            .iter()
            .enumerate()
            .map(|(idx, s)| (StyleId(idx as u16), s))
    }
}

/// Inline rich-text run inside a cell.
///
/// - `font_size_pt` is optional (`None` inherits the cell's font size, matching OpenXML `<rPr>`).
/// - Runs never inject synthetic trailing paragraph newlines.
#[derive(Clone, Debug, Default)]
pub struct RichTextRun {
    pub text: String,
    pub font_family: Option<String>,
    pub font_size_pt: Option<f32>,
    pub bold: bool,
    pub italic: bool,
    pub underline: UnderlineStyle,
    pub strike: bool,
    pub fg_argb: Option<u32>,
}

impl PartialEq for RichTextRun {
    fn eq(&self, other: &Self) -> bool {
        self.text == other.text
            && self.font_family == other.font_family
            && self.font_size_pt.map(canonical_f32_bits) == other.font_size_pt.map(canonical_f32_bits)
            && self.bold == other.bold
            && self.italic == other.italic
            && self.underline == other.underline
            && self.strike == other.strike
            && self.fg_argb == other.fg_argb
    }
}

impl Eq for RichTextRun {}
