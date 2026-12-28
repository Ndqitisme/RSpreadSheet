//! `rspreadsheet-model` — Pure-`std` headless spreadsheet data model with CRDT-ready stable IDs,
//! `O(1)` string & style interners, `O(1)` bidirectional axis indices, `64`-row sparse chunks with
//! a `DenseNumericRow` fast-path, and lossless OpenXML `UnknownPartsStore`.

#![forbid(unsafe_code)]

pub mod axis;
pub mod drawing;
pub mod features;
pub mod formula_refs;
pub mod hash;
pub mod ids;
pub mod intern;
pub mod sheet;
pub mod style;
pub mod utf8;
pub mod value;
pub mod workbook;

pub use axis::{
    AxisError, AxisIndex, AxisMetric, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX,
    MIN_COL_WIDTH_PX, MIN_ROW_HEIGHT_PX, SHEET_COL_HEADER_HEIGHT_PX, SHEET_ROW_HEADER_WIDTH_PX,
    TABLE_COL_HEADER_HEIGHT_PX, TABLE_ROW_HEADER_WIDTH_PX,
};
pub use drawing::{
    AnchorPoint, DrawingAnchor, DrawingEditAs, DrawingHAlign, DrawingKind, DrawingVAlign,
    EMU_PER_PX, InitialAnchorCoords, MediaAsset, MediaId, MediaMime, MediaPayload, MediaStore,
    SheetDrawing,
};
pub use features::{
    AutoFilterState, CellComment, CfValueObject, ColumnFilter, ColumnFilterKind,
    ComparisonOperator, ConditionalFormatKind, ConditionalFormatRule, DataBarAxisPosition,
    DataBarDirection, DataBarExt, DataValidationKind, DataValidationRule, DxfStyle,
    FilterCondition, HeaderFooterSetup, Hyperlink, IconSetKind, MergeError, MergedRegion,
    PageMargins, PageOrder, PageOrientation, PageSetup, PaperSize, RuleId, SortOrder, SortSpec,
    TableColumnDef, TableDef, TableStyleInfo, TextOperator, TimePeriod, TotalsRowFunction,
    ValidationErrorStyle, resolve_stable_range, rule_base_cell,
};
pub use hash::{CoordBuildHasher, CoordHashMap, CoordHashSet, CoordHasher};
pub use ids::{
    CellCoord, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId, MAX_PEER_ID, MAX_SEQ, RowId,
    SEQ_BITS, SheetId, StableAxisId, StableRange, StringId, StyleId, VisualRect,
    col_index_to_letters, col_letters_to_index, format_a1, parse_a1_cell, quote_sheet_name,
    unquote_sheet_name,
};
pub use intern::{StringInterner, StringInternerError};
pub use sheet::{
    CHUNK_ROWS, CellExtra, CellView, CompactCell, DenseNumericRow, GridBoundsError, RowView,
    SheetStore, SheetVisibility,
};
pub use style::{
    BorderEdge, BorderStyle, CellBorders, CellProtection, CellStyle, HorizontalAlign, RichTextRun,
    StyleTable, StyleTableError, UnderlineStyle, VerticalAlign,
};
pub use value::{CellError, CellValue};
pub use workbook::{
    DefinedName, MAX_SHEET_NAME_CHARS, UnknownPartsStore, Workbook, WorkbookError,
    excel_names_eq_ignore_case, validate_sheet_name,
};
