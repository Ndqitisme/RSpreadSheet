//! Structured, actionable bilingual error diagnostics for `rspreadsheet-wasm`.

use std::fmt;

use rspreadsheet_calc::ParseError;
#[cfg(feature = "collab")]
use rspreadsheet_collab::CollabError;
use rspreadsheet_model::{EXCEL_MAX_COLS, EXCEL_MAX_ROWS, GridBoundsError, WorkbookError};
use rspreadsheet_xlsx::{IoError, MAX_INPUT_FILE_BYTES, OpcError, SpreadsheetFileFormat};

/// Maximum accepted raw input buffer size (`512 MiB`) to protect 32-bit WebAssembly linear memory
/// against out-of-memory exhaustion from oversized or adversarial external `.xlsx`/`.xls`/`.csv` payloads.
pub const MAX_WASM_INPUT_BYTES: usize = MAX_INPUT_FILE_BYTES;

/// Maximum accepted size (`128 MiB`) of one collaboration state vector or delta.
#[cfg(feature = "collab")]
pub(crate) const MAX_COLLAB_PAYLOAD_BYTES: usize = 128 * 1024 * 1024;

/// Maximum accepted size (`768 MiB`) for pre-validated internal flat hydrated `RSWB\x01` bundles
/// delivered by the native 64-bit Desktop host over `SharedBuffer`.
pub const MAX_RSWB_INPUT_BYTES: usize = 768 * 1024 * 1024;

/// Actionable error type returned by fallible `WorkbookEngine` operations.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum WasmEngineError {
    /// Input byte slice is empty (`0` bytes).
    EmptyInput,
    /// Input payload exceeds [`MAX_WASM_INPUT_BYTES`] (`512 MiB`).
    InputTooLarge { size: usize, max: usize },
    /// Unpacked XML or buffered archive size exceeds safe decompression budget.
    DecompressionLimitExceeded { limit_bytes: u64 },
    /// Legacy `.xls` (OLE2 Compound File Binary `D0 CF 11 E0 A1 B1 1A E1`) detected;
    /// callers should delegate to lazy-loaded `@rspreadsheet/wasm-xls`.
    LegacyXlsDetected,
    /// Password-protected / encrypted Office workbook.
    EncryptedWorkbook,
    /// Worksheet index `sheet` is outside `0..count`.
    SheetOutOfRange { sheet: u16, count: usize },
    /// Cell coordinates exceed Excel grid bounds (`1,048,576 × 16,384`).
    CellOutOfBounds { row: u32, col: u32 },
    /// A sort would tear merged cells apart.
    SortAcrossMergedCells,
    /// The command cannot work on merged cells.
    MergedCellsInRange,
    /// "Top 10" needs a number of items from 1 up.
    InvalidFilterCount,
    /// Subtotals for a column whose equal values are not next to each other.
    TooManyGroups,
    /// A column of numbers or dates was compared with something else.
    InvalidFilterValue,
    /// The text of a rule value is not a number, date or formula.
    InvalidRuleValue(String),
    /// An entry of a validation list contains the separator used in the file.
    ListItemWithComma(String),
    /// A validation list is longer than Excel can open.
    ListTooLong,
    InvalidName(String),
    /// A rule is missing a part, or has one this version does not know.
    InvalidRule(String),
    /// The only visible sheet cannot be hidden.
    LastVisibleSheet,
    /// A pasted block would reach past the last row or column.
    PasteDoesNotFit,
    /// Inserting rows or columns would push cells with contents off the sheet.
    InsertDoesNotFit,
    /// Cut cells were deleted before they were pasted.
    CutCellsGone,
    /// Cutting and moving across rows hidden by AutoFilter or a Filter View is rejected to protect hidden data.
    CutMoveAcrossFilteredRows,
    /// A series of that kind cannot start from the first cell.
    SeriesNeedsStart,
    /// A series over a single cell has no end.
    SeriesNeedsStop,
    /// The step or stop value of a series is not a number or a date.
    SeriesNeedsNumber,
    /// Formula syntax error reported by `rspreadsheet-calc`.
    FormulaParse(ParseError),
    /// Formula references an external workbook index `[n]` not backed by any `<externalReference>`
    /// link in this workbook (would trigger Excel Repair on `Workbooks.Open`).
    InvalidExternalLink { index: u32, max_links: u32 },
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
            Self::DecompressionLimitExceeded { .. } => "WASM_DECOMPRESSION_LIMIT",
            Self::LegacyXlsDetected => "WASM_LEGACY_XLS",
            Self::EncryptedWorkbook => "WASM_ENCRYPTED",
            Self::SheetOutOfRange { .. } => "WASM_SHEET_OUT_OF_RANGE",
            Self::CellOutOfBounds { .. } | Self::GridBounds(_) => "WASM_CELL_OUT_OF_BOUNDS",
            Self::SortAcrossMergedCells => "WASM_SORT_MERGED_CELLS",
            Self::MergedCellsInRange => "WASM_MERGED_CELLS",
            Self::InvalidFilterCount => "WASM_FILTER_COUNT",
            Self::TooManyGroups => "WASM_TOO_MANY_GROUPS",
            Self::InvalidFilterValue => "WASM_FILTER_VALUE",
            Self::InvalidRuleValue(_) => "WASM_INVALID_RULE_VALUE",
            Self::ListItemWithComma(_) => "WASM_LIST_ITEM_COMMA",
            Self::ListTooLong => "WASM_LIST_TOO_LONG",
            Self::InvalidName(_) => "WASM_INVALID_NAME",
            Self::InvalidRule(_) => "WASM_INVALID_RULE",
            Self::LastVisibleSheet => "WASM_LAST_VISIBLE_SHEET",
            Self::PasteDoesNotFit => "WASM_PASTE_DOES_NOT_FIT",
            Self::InsertDoesNotFit => "WASM_INSERT_DOES_NOT_FIT",
            Self::CutCellsGone => "WASM_CUT_CELLS_GONE",
            Self::CutMoveAcrossFilteredRows => "WASM_CUT_FILTERED_ROWS",
            Self::SeriesNeedsStart => "WASM_SERIES_START",
            Self::SeriesNeedsStop => "WASM_SERIES_STOP",
            Self::SeriesNeedsNumber => "WASM_SERIES_NUMBER",
            Self::FormulaParse(_) => "WASM_FORMULA_ERROR",
            Self::InvalidExternalLink { .. } => "WASM_INVALID_EXTERNAL_LINK",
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
                "[{code}] Dữ liệu đầu vào rỗng (0 byte); chọn tệp .xlsx, .xls hoặc .csv hợp lệ / Input buffer is empty (0 bytes)."
            ),
            Self::InputTooLarge { size, max } => write!(
                f,
                "[{code}] Kích thước tệp ({size} byte) vượt giới hạn bộ nhớ an toàn WASM ({max} byte = {} MiB) / Input size ({size} bytes) exceeds safe WASM memory limit ({max} bytes).",
                max / (1024 * 1024)
            ),
            Self::DecompressionLimitExceeded { limit_bytes } => {
                let limit_mib = (*limit_bytes as f64) / (1024.0 * 1024.0);
                write!(
                    f,
                    "[{code}] Dữ liệu giải nén vượt quá giới hạn an toàn ({limit_mib:.0} MiB). Tách bảng tính hoặc xóa các trang tính/dòng trống, sau đó mở lại / Unpacked spreadsheet data exceeds the safe memory limit ({limit_mib:.0} MiB). Split the workbook or remove unused sheets/rows and try again."
                )
            }
            Self::LegacyXlsDetected => write!(
                f,
                "[{code}] Phát hiện tệp Excel .xls cổ điển (OLE2 BIFF8); chuyển qua mô-đun tải lười @rspreadsheet/wasm-xls / Legacy OLE2 .xls detected; route through @rspreadsheet/wasm-xls."
            ),
            Self::EncryptedWorkbook => write!(
                f,
                "[{code}] Bảng tính đang được mã hóa bằng mật khẩu; gỡ mật khẩu trong Excel trước khi mở / Workbook is password-protected; remove encryption before opening."
            ),
            Self::SheetOutOfRange { sheet, count } => write!(
                f,
                "[{code}] Chỉ số trang tính {sheet} nằm ngoài phạm vi hợp lệ (0..{count}) / Sheet index {sheet} is out of range (0..{count})."
            ),
            Self::CellOutOfBounds { row, col } => write!(
                f,
                "[{code}] Tọa độ ô ({row}, {col}) vượt giới hạn lưới Excel ({EXCEL_MAX_ROWS} dòng × {EXCEL_MAX_COLS} cột) / Cell ({row}, {col}) exceeds Excel grid bounds."
            ),
            Self::SortAcrossMergedCells => write!(
                f,
                "[{code}] Các ô gộp trong vùng sắp xếp có kích thước khác nhau; tách ô, sau đó sắp xếp lại / The merged cells in the range differ in size; unmerge them, then sort again."
            ),
            Self::MergedCellsInRange => write!(
                f,
                "[{code}] Vùng dữ liệu có ô gộp; tách ô, sau đó thực hiện lại / The range contains merged cells; unmerge them, then try again."
            ),
            Self::InvalidFilterCount => write!(
                f,
                "[{code}] Nhập số lượng từ 1 trở lên / Enter a number from 1 up."
            ),
            Self::TooManyGroups => write!(
                f,
                "[{code}] Cột nhóm tạo ra quá nhiều tổng phụ. Sắp xếp dữ liệu theo cột này, sau đó chạy lại lệnh / The grouping column gives too many subtotals. Sort the data by this column, then run the command again."
            ),
            Self::InvalidFilterValue => write!(
                f,
                "[{code}] Nhập số hoặc ngày hợp lệ để lọc cột này / Enter a valid number or date to filter this column."
            ),
            Self::InvalidRuleValue(text) => write!(
                f,
                "[{code}] Giá trị “{text}” không hợp lệ; nhập số, ngày hoặc công thức bắt đầu bằng dấu = / “{text}” is not a valid value; enter a number, a date or a formula starting with =."
            ),
            Self::ListItemWithComma(item) => write!(
                f,
                "[{code}] Mục “{item}” chứa dấu phẩy; nhập danh sách vào các ô, sau đó chọn vùng ô đó làm nguồn / “{item}” contains a comma; put the list in cells, then use that range as the source."
            ),
            Self::ListTooLong => write!(
                f,
                "[{code}] Danh sách dài quá 255 ký tự; nhập danh sách vào các ô, sau đó chọn vùng ô đó làm nguồn / The list is longer than 255 characters; put it in cells, then use that range as the source."
            ),
            Self::InvalidName(name) => write!(
                f,
                "[{code}] Tên “{name}” không hợp lệ; dùng chữ, số, dấu _ và dấu chấm, bắt đầu bằng chữ và không trùng địa chỉ ô / “{name}” is not a valid name; use letters, digits, _ and periods, starting with a letter and not looking like a cell reference."
            ),
            Self::InvalidRule(part) => write!(
                f,
                "[{code}] Quy tắc không hợp lệ ({part}) / Invalid rule ({part})."
            ),
            Self::LastVisibleSheet => write!(
                f,
                "[{code}] Bảng tính phải có ít nhất một trang tính hiển thị; hiện một trang tính khác, sau đó ẩn trang tính này / A workbook must contain at least one visible sheet; unhide another sheet, then hide this one."
            ),
            Self::PasteDoesNotFit => write!(
                f,
                "[{code}] Vùng dán vượt quá dòng hoặc cột cuối cùng của trang tính; chọn ô bắt đầu khác, sau đó dán lại / The pasted area reaches past the last row or column; select another starting cell, then paste again."
            ),
            Self::InsertDoesNotFit => write!(
                f,
                "[{code}] Không đủ chỗ để chèn: các ô có dữ liệu ở cuối trang tính sẽ bị đẩy ra ngoài; xóa dữ liệu ở các dòng hoặc cột cuối cùng, sau đó chèn lại / No room to insert: cells with contents at the end of the sheet would be pushed off it; clear the last rows or columns, then insert again."
            ),
            Self::CutCellsGone => write!(
                f,
                "[{code}] Các ô đã cắt không còn trong bảng tính; cắt lại, sau đó dán / The cut cells are no longer in the workbook; cut again, then paste."
            ),
            Self::CutMoveAcrossFilteredRows => write!(
                f,
                "[{code}] Không thể cắt hoặc di chuyển vùng ô chứa dòng đang ẩn bởi bộ lọc; xóa bộ lọc hoặc chọn vùng các dòng hiển thị liền kề, sau đó thực hiện lại / Cannot cut or move a range across rows hidden by a filter; clear the filter or select contiguous visible rows, then try again."
            ),
            Self::SeriesNeedsStart => write!(
                f,
                "[{code}] Ô đầu tiên của vùng chọn cần chứa số hoặc ngày; nhập giá trị bắt đầu, sau đó điền chuỗi / The first selected cell must contain a number or a date; enter the starting value, then fill the series."
            ),
            Self::SeriesNeedsStop => write!(
                f,
                "[{code}] Vùng chọn không có điểm kết thúc; nhập giá trị dừng nằm trên chiều của bước nhảy, sau đó điền chuỗi / The selection has no end; enter a stop value that the step leads to, then fill the series."
            ),
            Self::SeriesNeedsNumber => write!(
                f,
                "[{code}] Bước nhảy và giá trị dừng phải là số hoặc ngày; sửa giá trị, sau đó điền chuỗi / The step and stop values must be numbers or dates; correct them, then fill the series."
            ),
            Self::FormulaParse(err) => write!(
                f,
                "[{code}] Công thức không hợp lệ tại vị trí byte {}: {} / Invalid formula syntax at byte {}: {}.",
                err.offset, err.message, err.offset, err.message
            ),
            Self::InvalidExternalLink { index, max_links } => {
                if *max_links == 0 {
                    write!(
                        f,
                        "[{code}] Bảng tính này không có liên kết bảng tính ngoài nào nên không thể tham chiếu [{index}] / This workbook has no external workbook links; external reference [{index}] is not allowed."
                    )
                } else {
                    write!(
                        f,
                        "[{code}] Liên kết bảng tính ngoài [{index}] không tồn tại (chỉ hợp lệ từ 1 đến {max_links}) / External workbook link [{index}] does not exist (valid range: 1..={max_links})."
                    )
                }
            }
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
            IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes, .. }) => {
                Self::DecompressionLimitExceeded { limit_bytes }
            }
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
