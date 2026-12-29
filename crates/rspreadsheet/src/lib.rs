//! `rspreadsheet` — High-level headless Rust facade over RSpreadsheet's core engine.
//!
//! Unites `rspreadsheet-model`, `rspreadsheet-locale`, `rspreadsheet-calc`, `rspreadsheet-xlsx`,
//! and (optionally) `rspreadsheet-io-xls` behind a single ergonomic [`Spreadsheet`] (aliased as
//! [`WorkbookSession`]) session type with:
//!
//! - Zero `unsafe` code (`#![forbid(unsafe_code)]`) and zero `Box::leak` allocations.
//! - Direct `.xlsx`, `.xls` (feature `xls`), and `.csv` load/save for byte slices and file paths,
//!   preserving OpenXML Unknown Parts, `_xlfn.` prefixes, and `XLDAPR` dynamic array metadata.
//! - A1 cell and range addressing (`"Sheet1!B2"`, `"'Kho hàng'!A1:D10"`, `"B2:C5"`).
//! - Typed [`CellData`] values, Excel 365 formulas, locale-aware SSF formatting (`vi-VN`, `en-US`,
//!   `zh-CN`), cell styles, and 10-mode range borders ([`BorderArea`]).
//! - Pauseable batch recalculation (`pause_recalc` / `resume_recalc` / `with_paused_recalc`).
//! - Error auditing (`find_errors`) and save-warning inspection (`save_warnings`).
//!
//! # Quick Start
//!
//! ```rust
//! use rspreadsheet::{BorderArea, BorderEdge, BorderStyle, CellData, LocaleId, Spreadsheet, StylePatch};
//!
//! # fn main() -> Result<(), Box<dyn std::error::Error>> {
//! let mut sheet = Spreadsheet::with_locale(LocaleId::EnUs);
//! sheet.set_value_a1("Sheet1!A1", 10.0)?;
//! sheet.set_value_a1("Sheet1!A2", 25.5)?;
//! sheet.set_formula_a1("Sheet1!A3", "=SUM(A1:A2)")?;
//!
//! assert_eq!(sheet.get_value_a1("Sheet1!A3")?, CellData::Number(35.5));
//!
//! let header_style = StylePatch::new().with_bold(true).with_bg_hex("#1F4E79")?;
//! sheet.set_range_style_a1("Sheet1!A1:A3", &header_style)?;
//! sheet.set_range_border_a1(
//!     "Sheet1!A1:A3",
//!     BorderArea::Outer,
//!     BorderEdge::new(BorderStyle::Thin, Some(0xFF1F_4E79)),
//! )?;
//!
//! let xlsx_bytes = sheet.to_xlsx_bytes()?;
//! let reloaded = Spreadsheet::from_xlsx_bytes(&xlsx_bytes)?;
//! assert_eq!(reloaded.get_value_a1("Sheet1!A3")?, CellData::Number(35.5));
//! # Ok(())
//! # }
//! ```

#![forbid(unsafe_code)]
#![deny(clippy::unwrap_used, clippy::expect_used, missing_docs)]

pub mod address;
pub mod atomic_io;
pub mod error;
mod input;
pub mod spreadsheet;
pub mod types;

pub use address::{
    CellAddress, RangeAddress, col_index_to_letters, col_letters_to_index, format_a1,
    parse_cell_address, parse_range_address, quote_sheet_name, unquote_sheet_name,
};
pub use atomic_io::atomic_write_file;
pub use error::SpreadsheetError;
pub use rspreadsheet_calc::{CustomEvalContext, CustomFunction, EvalScalar, EvalValue, RecalcReport};
pub use rspreadsheet_locale::{FormattedText, LocaleId, NumberCulture};
pub use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellBorders, CellError, CellStyle, DefinedName, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS, HorizontalAlign, SheetVisibility, UnderlineStyle, VerticalAlign, VisualRect,
    Workbook,
};
pub use rspreadsheet_xlsx::{LoadOptions, SpreadsheetFileFormat, UnsupportedContentReport};
pub use spreadsheet::{Spreadsheet, WorkbookSession};
pub use types::{
    BorderArea, CellData, CellErrorLocation, OpenOptions, SaveWarnings, SheetSummary, StylePatch,
    WorkbookSummary, format_hex_rgb, parse_hex_color,
};
