//! Structured error types and machine-readable error codes for `rspreadsheet-viewer-wasm`.

use std::fmt;

use rspreadsheet_xlsx::{IoError, OpcError, SpreadsheetFileFormat};

/// Maximum accepted raw input buffer size (`512 MiB`) guarding 32-bit WASM linear memory.
pub const MAX_VIEWER_INPUT_BYTES: usize = rspreadsheet_xlsx::MAX_INPUT_FILE_BYTES;

/// Structured error returned by [`crate::ViewerEngine::load_xlsx_native`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum ViewerError {
    /// Input buffer is 0 bytes.
    EmptyFile,
    /// Input or unpacked payload exceeds safe WASM memory budget.
    BudgetExceeded { detail: String },
    /// Password-protected / encrypted workbook (ZIP encryption flag or OLE2 `EncryptedPackage`).
    EncryptedFile,
    /// Legacy `.xls` (OLE2 BIFF8/BIFF5) detected — caller should lazy-load `@rspreadsheet/wasm-xls`.
    LegacyXls,
    /// File is not an OpenXML `.xlsx` workbook (wrong container magic or missing `xl/workbook.xml`).
    UnsupportedFormat { detail: String },
    /// Truncated or malformed ZIP / OpenXML archive.
    CorruptZip { detail: String },
}

impl ViewerError {
    /// Stable machine-readable error code prefixed as `[CODE]` on `JsValue` errors.
    #[must_use]
    pub const fn code(&self) -> &'static str {
        match self {
            Self::EmptyFile => "EMPTY_FILE",
            Self::BudgetExceeded { .. } => "BUDGET_EXCEEDED",
            Self::EncryptedFile => "ENCRYPTED_FILE",
            Self::LegacyXls => "LEGACY_XLS",
            Self::UnsupportedFormat { .. } => "UNSUPPORTED_FORMAT",
            Self::CorruptZip { .. } => "CORRUPT_ZIP",
        }
    }
}

impl fmt::Display for ViewerError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let code = self.code();
        match self {
            Self::EmptyFile => write!(f, "[{code}] Input file is empty (0 bytes)."),
            Self::BudgetExceeded { detail } => write!(f, "[{code}] {detail}"),
            Self::EncryptedFile => {
                write!(f, "[{code}] Workbook is password-protected or encrypted.")
            }
            Self::LegacyXls => write!(
                f,
                "[{code}] Legacy OLE2 .xls file detected; convert via lazy .xls loader."
            ),
            Self::UnsupportedFormat { detail } => write!(f, "[{code}] {detail}"),
            Self::CorruptZip { detail } => write!(f, "[{code}] {detail}"),
        }
    }
}

impl std::error::Error for ViewerError {}

impl From<IoError> for ViewerError {
    fn from(err: IoError) -> Self {
        match err {
            IoError::EmptyInput => Self::EmptyFile,
            IoError::Encrypted => Self::EncryptedFile,
            IoError::FormatMismatch {
                detected: SpreadsheetFileFormat::Xls,
                ..
            } => Self::LegacyXls,
            IoError::FormatMismatch { .. } => Self::UnsupportedFormat {
                detail: err.to_string(),
            },
            IoError::Zip(
                OpcError::DecompressionLimitExceeded { .. } | OpcError::TooManyEntries { .. },
            ) => Self::BudgetExceeded {
                detail: err.to_string(),
            },
            IoError::Zip(OpcError::EmptyArchive) => Self::EmptyFile,
            IoError::Zip(OpcError::EncryptedEntry(_)) => Self::EncryptedFile,
            IoError::MissingRequiredPart(part) => Self::UnsupportedFormat {
                detail: format!("Archive is not a valid Excel .xlsx workbook (missing {part})."),
            },
            IoError::Zip(_)
            | IoError::Xml(_)
            | IoError::InvalidEncoding { .. }
            | IoError::InvalidSpreadsheetStructure(_)
            | IoError::Model(_) => Self::CorruptZip {
                detail: err.to_string(),
            },
        }
    }
}
