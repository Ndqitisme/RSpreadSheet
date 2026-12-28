//! Actionable error types returned by [`crate::Spreadsheet`] operations.

use std::fmt;

use rspreadsheet_calc::ParseError;
use rspreadsheet_model::{
    GridBoundsError, MergeError, StringInternerError, StyleTableError, WorkbookError,
};
use rspreadsheet_xlsx::IoError;

/// Unified error type for all headless [`crate::Spreadsheet`] operations.
#[derive(Debug)]
pub enum SpreadsheetError {
    /// Filesystem I/O failure while reading or writing a spreadsheet file.
    FileIo(std::io::Error),
    /// OpenXML `.xlsx` or `.csv` codec error.
    Xlsx(IoError),
    /// Legacy `.xls` (BIFF8/BIFF5) import error.
    #[cfg(feature = "xls")]
    Xls(rspreadsheet_io_xls::XlsError),
    /// Workbook sheet-management validation error (empty/duplicate/invalid sheet name, etc.).
    Workbook(WorkbookError),
    /// Formula syntax or binding error.
    FormulaParse(ParseError),
    /// Style table capacity limit exceeded (`65,536` distinct styles).
    StyleCapacity(StyleTableError),
    /// String pool capacity limit exceeded.
    StringCapacity(StringInternerError),
    /// Grid row/column dimension limit exceeded.
    GridBounds(GridBoundsError),
    /// Invalid or overlapping merged region.
    Merge(MergeError),
    /// Requested worksheet index is out of range.
    SheetIndexOutOfRange {
        /// Requested 0-based worksheet index.
        index: usize,
        /// Current total number of worksheets in the workbook.
        count: usize,
    },
    /// Requested worksheet name does not exist in the workbook.
    SheetNotFound(String),
    /// Cell coordinate exceeds Excel bounds (`1,048,576` rows x `16,384` columns).
    CellOutOfBounds {
        /// Zero-based row index.
        row: u32,
        /// Zero-based column index.
        col: u32,
    },
    /// Malformed A1 cell or range address string.
    InvalidAddress {
        /// Original address text passed by caller.
        input: String,
        /// Diagnostic detail explaining why parsing failed.
        reason: String,
    },
    /// Malformed hexadecimal color specification.
    InvalidColor(String),
    /// Target cell range exceeds safe bulk-mutation cell limit.
    RangeTooLarge {
        /// Number of cells spanned by the requested rectangle.
        cell_count: u64,
        /// Maximum cells allowed in a single bulk style/border operation.
        max_cells: u64,
    },
    /// Operation requires an optional Cargo feature that was disabled at build time.
    UnsupportedFormat(String),
}

impl fmt::Display for SpreadsheetError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::FileIo(err) => write!(f, "file I/O error: {err}"),
            Self::Xlsx(err) => write!(f, "spreadsheet I/O error: {err}"),
            #[cfg(feature = "xls")]
            Self::Xls(err) => write!(f, "legacy XLS error: {err}"),
            Self::Workbook(err) => write!(f, "workbook error: {err}"),
            Self::FormulaParse(err) => write!(f, "{err}"),
            Self::StyleCapacity(err) => write!(f, "{err}"),
            Self::StringCapacity(err) => write!(f, "{err}"),
            Self::GridBounds(err) => write!(f, "{err}"),
            Self::Merge(err) => write!(f, "merge error: {err}"),
            Self::SheetIndexOutOfRange { index, count } => {
                write!(f, "worksheet index {index} out of range (workbook has {count} sheets)")
            }
            Self::SheetNotFound(name) => write!(f, "worksheet not found: {name:?}"),
            Self::CellOutOfBounds { row, col } => {
                write!(f, "cell coordinate (row={row}, col={col}) exceeds Excel grid bounds")
            }
            Self::InvalidAddress { input, reason } => {
                write!(f, "invalid A1 address {input:?}: {reason}")
            }
            Self::InvalidColor(raw) => {
                write!(f, "invalid hex color {raw:?}; expected #RGB, #RRGGBB, or #AARRGGBB")
            }
            Self::RangeTooLarge {
                cell_count,
                max_cells,
            } => write!(
                f,
                "range spans {cell_count} cells, exceeding maximum of {max_cells} cells per operation"
            ),
            Self::UnsupportedFormat(msg) => write!(f, "unsupported format: {msg}"),
        }
    }
}

impl std::error::Error for SpreadsheetError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::FileIo(err) => Some(err),
            Self::Xlsx(err) => Some(err),
            #[cfg(feature = "xls")]
            Self::Xls(err) => Some(err),
            Self::Workbook(err) => Some(err),
            Self::FormulaParse(err) => Some(err),
            Self::StyleCapacity(err) => Some(err),
            Self::StringCapacity(err) => Some(err),
            Self::GridBounds(err) => Some(err),
            Self::Merge(err) => Some(err),
            _ => None,
        }
    }
}

impl From<std::io::Error> for SpreadsheetError {
    fn from(err: std::io::Error) -> Self {
        Self::FileIo(err)
    }
}

impl From<IoError> for SpreadsheetError {
    fn from(err: IoError) -> Self {
        Self::Xlsx(err)
    }
}

#[cfg(feature = "xls")]
impl From<rspreadsheet_io_xls::XlsError> for SpreadsheetError {
    fn from(err: rspreadsheet_io_xls::XlsError) -> Self {
        Self::Xls(err)
    }
}

impl From<WorkbookError> for SpreadsheetError {
    fn from(err: WorkbookError) -> Self {
        Self::Workbook(err)
    }
}

impl From<ParseError> for SpreadsheetError {
    fn from(err: ParseError) -> Self {
        Self::FormulaParse(err)
    }
}

impl From<StyleTableError> for SpreadsheetError {
    fn from(err: StyleTableError) -> Self {
        Self::StyleCapacity(err)
    }
}

impl From<StringInternerError> for SpreadsheetError {
    fn from(err: StringInternerError) -> Self {
        Self::StringCapacity(err)
    }
}

impl From<GridBoundsError> for SpreadsheetError {
    fn from(err: GridBoundsError) -> Self {
        Self::GridBounds(err)
    }
}

impl From<MergeError> for SpreadsheetError {
    fn from(err: MergeError) -> Self {
        Self::Merge(err)
    }
}
