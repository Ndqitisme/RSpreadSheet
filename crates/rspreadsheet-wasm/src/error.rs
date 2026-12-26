//! Structured, actionable bilingual error diagnostics for `rspreadsheet-wasm`.

use std::fmt;

use rspreadsheet_calc::ParseError;
#[cfg(feature = "collab")]
use rspreadsheet_collab::CollabError;
use rspreadsheet_model::{EXCEL_MAX_COLS, EXCEL_MAX_ROWS, GridBoundsError, WorkbookError};
use rspreadsheet_xlsx::{IoError, SpreadsheetFileFormat};

/// Maximum accepted raw input buffer size (`128 MiB`) to protect 32-bit WebAssembly linear memory
/// against out-of-memory exhaustion from oversized or adversarial payloads.
pub const MAX_WASM_INPUT_BYTES: usize = 128 * 1024 * 1024;

/// Actionable error type returned by fallible `WorkbookEngine` operations.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum WasmEngineError {
    /// Input byte slice is empty (`0` bytes).
    EmptyInput,
    /// Input payload exceeds [`MAX_WASM_INPUT_BYTES`] (`128 MiB`).
    InputTooLarge { size: usize, max: usize },
    /// Legacy `.xls` (OLE2 Compound File Binary `D0 CF 11 E0 A1 B1 1A E1`) detected;
    /// callers should delegate to lazy-loaded `@rspreadsheet/wasm-xls`.
    LegacyXlsDetected,
    /// Password-protected / encrypted Office workbook.
    EncryptedWorkbook,
    /// Worksheet index `sheet` is outside `0..count`.
    SheetOutOfRange { sheet: u16, count: usize },
    /// Cell coordinates exceed Excel grid bounds (`1,048,576 × 16,384`).
    CellOutOfBounds { row: u32, col: u32 },
    /// The row order passed to a sort is not a permutation of the data rows.
    InvalidRowOrder,
    /// A sort would tear merged cells apart.
    SortAcrossMergedCells,
    /// Formula syntax error reported by `rspreadsheet-calc`.
    FormulaParse(ParseError),
    /// OpenXML `.xlsx` or `.csv` I/O failure.
    Io(String),
    /// Worksheet naming or structural constraint error.
    Workbook(WorkbookError),
    /// Grid dimension or axis capacity error.
    GridBounds(GridBoundsError),
    /// 2D CRDT delta / state-vector synchronization error.
    #[cfg(feature = "collab")]
    Collab(String),
}

impl WasmEngineError {
    /// Stable machine-readable error code prefix for host adapters (`WasmBackendAdapter`).
    #[must_use]
    pub const fn code(&self) -> &'static str {
        match self {
            Self::EmptyInput => "WASM_EMPTY_INPUT",
            Self::InputTooLarge { .. } => "WASM_INPUT_TOO_LARGE",
            Self::LegacyXlsDetected => "WASM_LEGACY_XLS",
            Self::EncryptedWorkbook => "WASM_ENCRYPTED",
            Self::SheetOutOfRange { .. } => "WASM_SHEET_OUT_OF_RANGE",
            Self::CellOutOfBounds { .. } | Self::GridBounds(_) => "WASM_CELL_OUT_OF_BOUNDS",
            Self::InvalidRowOrder => "WASM_INVALID_ROW_ORDER",
            Self::SortAcrossMergedCells => "WASM_SORT_MERGED_CELLS",
            Self::FormulaParse(_) => "WASM_FORMULA_ERROR",
            Self::Io(_) => "WASM_IO_ERROR",
            Self::Workbook(_) => "WASM_WORKBOOK_ERROR",
            #[cfg(feature = "collab")]
            Self::Collab(_) => "WASM_COLLAB_ERROR",
        }
    }
}

impl fmt::Display for WasmEngineError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let code = self.code();
        match self {
            Self::EmptyInput => write!(
                f,
                "[{code}] Dữ liệu đầu vào rỗng (0 byte); vui lòng chọn tệp .xlsx hoặc .csv hợp lệ / Input buffer is empty (0 bytes)."
            ),
            Self::InputTooLarge { size, max } => write!(
                f,
                "[{code}] Kích thước tệp ({size} byte) vượt giới hạn bộ nhớ an toàn WASM ({max} byte = 128 MiB) / Input size ({size} bytes) exceeds safe WASM memory limit ({max} bytes)."
            ),
            Self::LegacyXlsDetected => write!(
                f,
                "[{code}] Phát hiện tệp Excel .xls cổ điển (OLE2 BIFF8); hãy chuyển qua mô-đun tải lười @rspreadsheet/wasm-xls / Legacy OLE2 .xls detected; route through @rspreadsheet/wasm-xls."
            ),
            Self::EncryptedWorkbook => write!(
                f,
                "[{code}] Bảng tính đang được mã hóa bằng mật khẩu; hãy gỡ mật khẩu trong Excel trước khi mở / Workbook is password-protected; remove encryption before opening."
            ),
            Self::SheetOutOfRange { sheet, count } => write!(
                f,
                "[{code}] Chỉ số trang tính {sheet} nằm ngoài phạm vi hợp lệ (0..{count}) / Sheet index {sheet} is out of range (0..{count})."
            ),
            Self::CellOutOfBounds { row, col } => write!(
                f,
                "[{code}] Tọa độ ô ({row}, {col}) vượt giới hạn lưới Excel ({EXCEL_MAX_ROWS} hàng × {EXCEL_MAX_COLS} cột) / Cell ({row}, {col}) exceeds Excel grid bounds."
            ),
            Self::InvalidRowOrder => write!(
                f,
                "[{code}] Thứ tự hàng cần sắp xếp không khớp vùng dữ liệu / Row order does not match the data rows."
            ),
            Self::SortAcrossMergedCells => write!(
                f,
                "[{code}] Vùng sắp xếp có ô gộp; hãy bỏ gộp ô, sau đó sắp xếp lại / The range contains merged cells; unmerge them, then sort again."
            ),
            Self::FormulaParse(err) => write!(
                f,
                "[{code}] Công thức không hợp lệ tại vị trí byte {}: {} / Invalid formula syntax at byte {}: {}.",
                err.offset, err.message, err.offset, err.message
            ),
            Self::Io(detail) => write!(
                f,
                "[{code}] Lỗi đọc/ghi tệp bảng tính ({detail}) / Spreadsheet I/O error ({detail})."
            ),
            Self::Workbook(err) => write!(
                f,
                "[{code}] Thao tác trang tính không hợp lệ ({err}) / Workbook constraint error ({err})."
            ),
            Self::GridBounds(err) => write!(
                f,
                "[{code}] Vượt giới hạn kích thước lưới ({err}) / Grid bounds exceeded ({err})."
            ),
            #[cfg(feature = "collab")]
            Self::Collab(detail) => write!(
                f,
                "[{code}] Lỗi đồng bộ gói CRDT ({detail}) / CRDT synchronization error ({detail})."
            ),
        }
    }
}

impl std::error::Error for WasmEngineError {}

impl From<ParseError> for WasmEngineError {
    fn from(err: ParseError) -> Self {
        Self::FormulaParse(err)
    }
}

impl From<WorkbookError> for WasmEngineError {
    fn from(err: WorkbookError) -> Self {
        Self::Workbook(err)
    }
}

impl From<GridBoundsError> for WasmEngineError {
    fn from(err: GridBoundsError) -> Self {
        Self::GridBounds(err)
    }
}

impl From<IoError> for WasmEngineError {
    fn from(err: IoError) -> Self {
        match err {
            IoError::EmptyInput => Self::EmptyInput,
            IoError::Encrypted => Self::EncryptedWorkbook,
            IoError::FormatMismatch {
                detected: SpreadsheetFileFormat::Xls,
                ..
            } => Self::LegacyXlsDetected,
            other => Self::Io(other.to_string()),
        }
    }
}

#[cfg(feature = "collab")]
impl From<CollabError> for WasmEngineError {
    fn from(err: CollabError) -> Self {
        match err {
            CollabError::Workbook(wb_err) => Self::Workbook(wb_err),
            CollabError::GridBounds(gb_err) => Self::GridBounds(gb_err),
            other => Self::Collab(other.to_string()),
        }
    }
}
