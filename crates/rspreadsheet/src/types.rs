//! High-level cell values, styling patches, 10-mode border areas, open options, and diagnostics.

use std::fmt;

use rspreadsheet_locale::LocaleId;
use rspreadsheet_model::{
    CellError, CellStyle, HorizontalAlign, UnderlineStyle, VerticalAlign, VisualRect,
};
use rspreadsheet_xlsx::{LoadOptions, UnsupportedContentReport};

use crate::error::SpreadsheetError;

/// Owned typed value of a spreadsheet cell, decoupling callers from internal `StringId` interners.
#[derive(Clone, PartialEq, Debug, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "type", content = "value"))]
pub enum CellData {
    /// Blank cell.
    #[default]
    Empty,
    /// IEEE 754 floating-point number (including Excel serial dates/times).
    Number(f64),
    /// UTF-8 text string.
    Text(String),
    /// Boolean value (`TRUE` / `FALSE`).
    Bool(bool),
    /// Standard Excel error literal (`#DIV/0!`, `#REF!`, `#NAME?`, `#SPILL!`, ...).
    #[cfg_attr(feature = "serde", serde(with = "cell_error_serde"))]
    Error(CellError),
}

#[cfg(feature = "serde")]
mod cell_error_serde {
    use rspreadsheet_model::CellError;
    use serde::{Deserializer, Serializer, de::Error as _};

    pub fn serialize<S: Serializer>(err: &CellError, serializer: S) -> Result<S::Ok, S::Error> {
        serializer.serialize_str(err.as_str())
    }

    pub fn deserialize<'de, D: Deserializer<'de>>(deserializer: D) -> Result<CellError, D::Error> {
        let raw: String = serde::Deserialize::deserialize(deserializer)?;
        CellError::parse(&raw)
            .ok_or_else(|| D::Error::custom(format!("unknown Excel error literal {raw:?}")))
    }
}

impl CellData {
    /// Returns `true` when this cell is [`CellData::Empty`].
    #[inline]
    #[must_use]
    pub const fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    /// Returns the numeric value if this cell is [`CellData::Number`].
    #[inline]
    #[must_use]
    pub const fn as_number(&self) -> Option<f64> {
        match *self {
            Self::Number(n) => Some(n),
            _ => None,
        }
    }

    /// Returns the text slice if this cell is [`CellData::Text`].
    #[inline]
    #[must_use]
    pub fn as_text(&self) -> Option<&str> {
        match self {
            Self::Text(s) => Some(s.as_str()),
            _ => None,
        }
    }

    /// Returns the boolean value if this cell is [`CellData::Bool`].
    #[inline]
    #[must_use]
    pub const fn as_bool(&self) -> Option<bool> {
        match *self {
            Self::Bool(b) => Some(b),
            _ => None,
        }
    }

    /// Returns the [`CellError`] if this cell is [`CellData::Error`].
    #[inline]
    #[must_use]
    pub const fn as_error(&self) -> Option<CellError> {
        match *self {
            Self::Error(err) => Some(err),
            _ => None,
        }
    }
}

impl fmt::Display for CellData {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Empty => Ok(()),
            Self::Number(n) => write!(f, "{n}"),
            Self::Text(s) => f.write_str(s),
            Self::Bool(true) => f.write_str("TRUE"),
            Self::Bool(false) => f.write_str("FALSE"),
            Self::Error(err) => f.write_str(err.as_str()),
        }
    }
}

impl From<f64> for CellData {
    fn from(value: f64) -> Self {
        if value.is_finite() {
            Self::Number(if value == 0.0 { 0.0 } else { value })
        } else {
            Self::Error(CellError::Num)
        }
    }
}

impl From<i64> for CellData {
    fn from(value: i64) -> Self {
        Self::Number(value as f64)
    }
}

impl From<i32> for CellData {
    fn from(value: i32) -> Self {
        Self::Number(f64::from(value))
    }
}

impl From<bool> for CellData {
    fn from(value: bool) -> Self {
        Self::Bool(value)
    }
}

impl From<String> for CellData {
    fn from(value: String) -> Self {
        Self::Text(value)
    }
}

impl From<&str> for CellData {
    fn from(value: &str) -> Self {
        Self::Text(value.to_string())
    }
}

impl From<CellError> for CellData {
    fn from(value: CellError) -> Self {
        Self::Error(value)
    }
}

/// Ten range-border placement modes matching Excel and IronCalc `BorderType`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "camelCase"))]
pub enum BorderArea {
    /// All four edges of every cell in the range.
    All,
    /// Only interior edges shared between adjacent cells inside the range.
    Inner,
    /// Only the outer perimeter edges of the range.
    Outer,
    /// Only the top edge of the top row of the range.
    Top,
    /// Only the right edge of the rightmost column of the range.
    Right,
    /// Only the bottom edge of the bottom row of the range.
    Bottom,
    /// Only the left edge of the leftmost column of the range.
    Left,
    /// Interior horizontal borders between consecutive rows inside the range.
    CenterH,
    /// Interior vertical borders between consecutive columns inside the range.
    CenterV,
    /// Clears all four border edges on every cell in the range.
    None,
}

impl BorderArea {
    /// Parses a case-insensitive border area name (`"all"`, `"outer"`, `"inner"`, `"top"`,
    /// `"right"`, `"bottom"`, `"left"`, `"centerH"`, `"centerV"`, `"none"`).
    #[must_use]
    pub fn parse_name(name: &str) -> Option<Self> {
        match name.trim().to_ascii_lowercase().as_str() {
            "all" => Some(Self::All),
            "inner" => Some(Self::Inner),
            "outer" => Some(Self::Outer),
            "top" => Some(Self::Top),
            "right" => Some(Self::Right),
            "bottom" => Some(Self::Bottom),
            "left" => Some(Self::Left),
            "centerh" | "center_h" | "center-h" | "innerh" => Some(Self::CenterH),
            "centerv" | "center_v" | "center-v" | "innerv" => Some(Self::CenterV),
            "none" | "clear" => Some(Self::None),
            _ => Option::None,
        }
    }
}

/// Partial style update applied across a cell or rectangular range via [`crate::Spreadsheet::set_range_style`].
///
/// Only fields set to `Some(...)` are modified; unset (`None`) fields leave existing cell
/// formatting untouched.
#[derive(Clone, PartialEq, Debug, Default)]
pub struct StylePatch {
    /// `Some(Some("Inter"))` sets font family; `Some(None)` resets to default.
    pub font_family: Option<Option<String>>,
    /// Font size in points (clamped to `1.0..=409.0`).
    pub font_size_pt: Option<f32>,
    /// Bold weight flag.
    pub bold: Option<bool>,
    /// Italic style flag.
    pub italic: Option<bool>,
    /// Underline style.
    pub underline: Option<UnderlineStyle>,
    /// Strikethrough flag.
    pub strike: Option<bool>,
    /// `Some(Some(0xAARRGGBB))` sets foreground text color; `Some(None)` clears to automatic.
    pub fg_argb: Option<Option<u32>>,
    /// `Some(Some(0xAARRGGBB))` sets background fill color; `Some(None)` clears fill.
    pub bg_argb: Option<Option<u32>>,
    /// Horizontal alignment.
    pub h_align: Option<HorizontalAlign>,
    /// Vertical alignment.
    pub v_align: Option<VerticalAlign>,
    /// Wrap text flag.
    pub wrap_text: Option<bool>,
    /// Indentation level (`0..=15`).
    pub indent: Option<u8>,
    /// Optional OpenXML built-in/custom `numFmtId`.
    pub num_fmt_id: Option<u16>,
    /// `Some(Some(code))` sets a custom SSF format code; `Some(None)` clears custom code.
    pub num_fmt_code: Option<Option<String>>,
    /// Interactive checkbox presentation flag.
    pub checkbox: Option<bool>,
}

impl StylePatch {
    /// Creates an empty style patch modifying nothing until fields are configured.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Sets the font family (`""` clears back to workbook default).
    #[must_use]
    pub fn with_font_family(mut self, family: impl Into<String>) -> Self {
        let s = family.into();
        self.font_family = Some(if s.trim().is_empty() { None } else { Some(s) });
        self
    }

    /// Sets the font size in points (`1.0..=409.0`).
    #[must_use]
    pub fn with_font_size(mut self, size_pt: f32) -> Self {
        if size_pt.is_finite() {
            self.font_size_pt = Some(size_pt.clamp(1.0, 409.0));
        }
        self
    }

    /// Sets bold weight.
    #[must_use]
    pub const fn with_bold(mut self, bold: bool) -> Self {
        self.bold = Some(bold);
        self
    }

    /// Sets italic style.
    #[must_use]
    pub const fn with_italic(mut self, italic: bool) -> Self {
        self.italic = Some(italic);
        self
    }

    /// Sets underline style.
    #[must_use]
    pub const fn with_underline(mut self, underline: UnderlineStyle) -> Self {
        self.underline = Some(underline);
        self
    }

    /// Sets strikethrough style.
    #[must_use]
    pub const fn with_strike(mut self, strike: bool) -> Self {
        self.strike = Some(strike);
        self
    }

    /// Sets text foreground color from an `0xAARRGGBB` value.
    #[must_use]
    pub const fn with_fg_argb(mut self, argb: Option<u32>) -> Self {
        self.fg_argb = Some(argb);
        self
    }

    /// Sets text foreground color from a hex string (`"#RRGGBB"`, `"#AARRGGBB"`, or `""` to clear).
    pub fn with_fg_hex(mut self, hex: &str) -> Result<Self, SpreadsheetError> {
        let trimmed = hex.trim();
        self.fg_argb = Some(if trimmed.is_empty() {
            None
        } else {
            Some(parse_hex_color(trimmed)?)
        });
        Ok(self)
    }

    /// Sets background fill color from an `0xAARRGGBB` value.
    #[must_use]
    pub const fn with_bg_argb(mut self, argb: Option<u32>) -> Self {
        self.bg_argb = Some(argb);
        self
    }

    /// Sets background fill color from a hex string (`"#RRGGBB"`, `"#AARRGGBB"`, or `""` to clear).
    pub fn with_bg_hex(mut self, hex: &str) -> Result<Self, SpreadsheetError> {
        let trimmed = hex.trim();
        self.bg_argb = Some(if trimmed.is_empty() {
            None
        } else {
            Some(parse_hex_color(trimmed)?)
        });
        Ok(self)
    }

    /// Sets horizontal alignment.
    #[must_use]
    pub const fn with_h_align(mut self, align: HorizontalAlign) -> Self {
        self.h_align = Some(align);
        self
    }

    /// Sets vertical alignment.
    #[must_use]
    pub const fn with_v_align(mut self, align: VerticalAlign) -> Self {
        self.v_align = Some(align);
        self
    }

    /// Sets text wrapping.
    #[must_use]
    pub const fn with_wrap_text(mut self, wrap: bool) -> Self {
        self.wrap_text = Some(wrap);
        self
    }

    /// Sets indentation level (clamped to `0..=15`).
    #[must_use]
    pub fn with_indent(mut self, indent: u8) -> Self {
        self.indent = Some(indent.min(15));
        self
    }

    /// Sets a custom Excel SSF number format code (e.g. `"#,##0.00"`, `"0.0%"`, `"dd/mm/yyyy"`).
    /// Passing `"General"` or `""` resets to `General` (`num_fmt_id = 0`).
    #[must_use]
    pub fn with_number_format(mut self, code: impl Into<String>) -> Self {
        let s = code.into();
        let trimmed = s.trim();
        if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("General") {
            self.num_fmt_id = Some(0);
            self.num_fmt_code = Some(None);
        } else if trimmed == "@" {
            self.num_fmt_id = Some(49);
            self.num_fmt_code = Some(Some("@".to_string()));
        } else {
            self.num_fmt_id = Some(164);
            self.num_fmt_code = Some(Some(trimmed.to_string()));
        }
        self
    }

    /// Applies a named number-format preset (`"general"`, `"number"`, `"percent"`, `"currency"`,
    /// `"date"`, `"text"`, or any custom SSF pattern) respecting `locale`.
    #[must_use]
    pub fn with_number_format_preset(mut self, preset: &str, locale: LocaleId) -> Self {
        let trimmed = preset.trim();
        let (id, code) = match trimmed.to_ascii_lowercase().as_str() {
            "" | "general" => (0u16, None),
            "number" => (4, None),
            "percent" => (10, None),
            "currency" => (164, Some(locale.currency_format().to_string())),
            "date" => match locale {
                LocaleId::ViVn => (14, None),
                LocaleId::EnUs => (164, Some("mm/dd/yyyy".to_string())),
                LocaleId::ZhCn => (164, Some("yyyy/m/d".to_string())),
            },
            "text" => (49, Some("@".to_string())),
            _ => (164, Some(trimmed.to_string())),
        };
        self.num_fmt_id = Some(id);
        self.num_fmt_code = Some(code);
        self
    }

    /// Sets interactive checkbox presentation.
    #[must_use]
    pub const fn with_checkbox(mut self, checkbox: bool) -> Self {
        self.checkbox = Some(checkbox);
        self
    }

    /// Applies all configured fields of this patch onto `target`.
    pub fn apply_to(&self, target: &mut CellStyle) {
        if let Some(ref font) = self.font_family {
            target.font_family.clone_from(font);
        }
        if let Some(size) = self.font_size_pt {
            if size.is_finite() {
                target.font_size_pt = size.clamp(1.0, 409.0);
            }
        }
        if let Some(bold) = self.bold {
            target.bold = bold;
        }
        if let Some(italic) = self.italic {
            target.italic = italic;
        }
        if let Some(underline) = self.underline {
            target.underline = underline;
        }
        if let Some(strike) = self.strike {
            target.strike = strike;
        }
        if let Some(fg) = self.fg_argb {
            target.fg_argb = fg;
        }
        if let Some(bg) = self.bg_argb {
            target.bg_argb = bg;
        }
        if let Some(ha) = self.h_align {
            target.h_align = ha;
        }
        if let Some(va) = self.v_align {
            target.v_align = va;
        }
        if let Some(wrap) = self.wrap_text {
            target.wrap_text = wrap;
        }
        if let Some(indent) = self.indent {
            target.indent = indent.min(15);
        }
        if let Some(id) = self.num_fmt_id {
            target.num_fmt_id = id;
        }
        if let Some(ref code) = self.num_fmt_code {
            target.num_fmt_code.clone_from(code);
        }
        if let Some(checkbox) = self.checkbox {
            target.checkbox = checkbox;
        }
    }
}

/// Parses a CSS/OpenXML hex color string (`"#RGB"`, `"#RRGGBB"`, `"RRGGBB"`, `"#AARRGGBB"`,
/// or `"AARRGGBB"`) into packed `0xAARRGGBB`.
pub fn parse_hex_color(raw: &str) -> Result<u32, SpreadsheetError> {
    let hex = raw.trim().strip_prefix('#').unwrap_or_else(|| raw.trim());
    match hex.len() {
        3 => {
            let bytes = hex.as_bytes();
            let mut expanded = [0u8; 6];
            for i in 0..3 {
                expanded[i * 2] = bytes[i];
                expanded[i * 2 + 1] = bytes[i];
            }
            let expanded_str = std::str::from_utf8(&expanded)
                .map_err(|_| SpreadsheetError::InvalidColor(raw.to_string()))?;
            let rgb = u32::from_str_radix(expanded_str, 16)
                .map_err(|_| SpreadsheetError::InvalidColor(raw.to_string()))?;
            Ok(0xFF00_0000 | rgb)
        }
        6 => {
            let rgb = u32::from_str_radix(hex, 16)
                .map_err(|_| SpreadsheetError::InvalidColor(raw.to_string()))?;
            Ok(0xFF00_0000 | rgb)
        }
        8 => u32::from_str_radix(hex, 16)
            .map_err(|_| SpreadsheetError::InvalidColor(raw.to_string())),
        _ => Err(SpreadsheetError::InvalidColor(raw.to_string())),
    }
}

/// Formats packed `0xAARRGGBB` into an uppercase `#RRGGBB` CSS hex string.
#[must_use]
pub fn format_hex_rgb(argb: u32) -> String {
    format!("#{:06X}", argb & 0x00FF_FFFF)
}

/// Options controlling how a workbook is opened from `.xlsx`, `.xls`, or `.csv`.
#[derive(Clone, Debug)]
pub struct OpenOptions {
    /// Active display and formula-parsing locale (`LocaleId::ViVn` by default).
    pub locale: LocaleId,
    /// When `true`, recalculates every formula immediately after loading instead of keeping
    /// Excel's cached `<v>` results. Defaults to `false`.
    pub recalculate_on_load: bool,
    /// Low-level OpenXML/CSV loader options (compression budgets, CSV delimiter override, etc.).
    pub load_options: LoadOptions,
}

impl Default for OpenOptions {
    fn default() -> Self {
        Self {
            locale: LocaleId::ViVn,
            recalculate_on_load: false,
            load_options: LoadOptions::default(),
        }
    }
}

impl OpenOptions {
    /// Creates options configured for `locale`.
    #[must_use]
    pub fn with_locale(locale: LocaleId) -> Self {
        Self {
            locale,
            ..Self::default()
        }
    }

    /// Sets whether all formulas should be recalculated immediately on load.
    #[must_use]
    pub fn with_recalculate_on_load(mut self, recalculate: bool) -> Self {
        self.recalculate_on_load = recalculate;
        self.load_options.recalculate_on_load = recalculate;
        self
    }
}

/// Location and code of a formula/value error cell returned by [`crate::Spreadsheet::find_errors`].
#[derive(Clone, PartialEq, Eq, Debug)]
#[cfg_attr(feature = "serde", derive(serde::Serialize))]
pub struct CellErrorLocation {
    /// Zero-based worksheet index.
    pub sheet_index: usize,
    /// Worksheet name.
    pub sheet_name: String,
    /// Zero-based row index.
    pub row: u32,
    /// Zero-based column index.
    pub col: u32,
    /// Qualified A1 address (e.g. `"Sheet1!C4"`).
    pub address: String,
    /// Error code string (e.g. `"#DIV/0!"`, `"#REF!"`, `"#NAME?"`).
    pub error_code: String,
    /// Typed [`CellError`] enum value.
    #[cfg_attr(feature = "serde", serde(skip))]
    pub error: CellError,
}

/// Save-warning diagnostics reporting unsupported OpenXML features or unshifted verbatim formulas.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SaveWarnings {
    /// Number of form/ActiveX `<control>` elements detected on load.
    pub control_count: u32,
    /// Worksheet names containing `<controls>`.
    pub control_sheets: Vec<String>,
    /// Number of embedded `<oleObject>` elements detected on load.
    pub ole_object_count: u32,
    /// Worksheet names containing `<oleObjects>`.
    pub ole_object_sheets: Vec<String>,
    /// Number of unparseable formulas whose internal references could not be shifted after
    /// structural edits (row/column insertion/deletion or sheet rename/deletion).
    pub unshifted_formula_count: u32,
    /// Worksheet names containing unshifted formulas.
    pub unshifted_formula_sheets: Vec<String>,
    /// Number of formula cells relying on uncached external workbook links.
    pub stale_external_formula_count: usize,
}

impl SaveWarnings {
    /// Constructs [`SaveWarnings`] from an [`UnsupportedContentReport`] and stale-external count.
    #[must_use]
    pub fn from_report(report: &UnsupportedContentReport, stale_external_count: usize) -> Self {
        Self {
            control_count: report.control_count,
            control_sheets: report.control_sheets.clone(),
            ole_object_count: report.ole_object_count,
            ole_object_sheets: report.ole_object_sheets.clone(),
            unshifted_formula_count: report.unshifted_formula_count,
            unshifted_formula_sheets: report.unshifted_formula_sheets.clone(),
            stale_external_formula_count: stale_external_count,
        }
    }

    /// Returns `true` when any save warning requires caller attention before overwriting an `.xlsx`.
    #[inline]
    #[must_use]
    pub const fn has_warnings(&self) -> bool {
        self.control_count > 0
            || self.ole_object_count > 0
            || self.unshifted_formula_count > 0
            || self.stale_external_formula_count > 0
    }
}

/// Per-worksheet summary statistics returned by [`crate::Spreadsheet::summary`].
#[derive(Clone, PartialEq, Eq, Debug)]
#[cfg_attr(feature = "serde", derive(serde::Serialize))]
pub struct SheetSummary {
    /// Zero-based worksheet index.
    pub index: usize,
    /// Worksheet tab name.
    pub name: String,
    /// Number of populated cells (non-empty value or formula).
    pub populated_cells: usize,
    /// Number of formula cells on this worksheet.
    pub formula_cells: usize,
    /// Number of cells currently evaluating to an Excel error.
    pub error_cells: usize,
    /// Used visual bounding box (`None` when worksheet is completely empty).
    pub used_range: Option<String>,
    /// Zero-based bounding box coordinates `(top, left, bottom, right)` when populated.
    #[cfg_attr(feature = "serde", serde(skip))]
    pub used_bounds: Option<VisualRect>,
}

/// High-level workbook diagnostics returned by [`crate::Spreadsheet::summary`].
#[derive(Clone, PartialEq, Eq, Debug)]
#[cfg_attr(feature = "serde", derive(serde::Serialize))]
pub struct WorkbookSummary {
    /// Active locale tag (`"vi-VN"`, `"en-US"`, or `"zh-CN"`).
    pub locale: String,
    /// Whether the workbook uses Excel's 1904 date system.
    pub date_system_1904: bool,
    /// Total number of worksheets.
    pub sheet_count: usize,
    /// Total populated cells across all worksheets.
    pub total_populated_cells: usize,
    /// Total formula cells across all worksheets.
    pub total_formula_cells: usize,
    /// Total error cells across all worksheets.
    pub total_error_cells: usize,
    /// Per-sheet summary breakdown.
    pub sheets: Vec<SheetSummary>,
    /// All error cells found across the workbook.
    pub errors: Vec<CellErrorLocation>,
    /// Save-warning diagnostics.
    pub warnings: SaveWarnings,
}
