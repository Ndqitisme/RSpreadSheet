//! `rspreadsheet-model` — Pure-`std` headless spreadsheet data model with CRDT-ready stable IDs,
//! `O(1)` string & style interners, `O(1)` bidirectional axis indices, `64`-row sparse chunks with
//! a `DenseNumericRow` fast-path, and lossless OpenXML `UnknownPartsStore`.

#![forbid(unsafe_code)]

pub mod axis;
pub mod compact_sort;
pub mod drawing;
pub mod features;
pub mod formula_refs;
pub mod hash;
pub mod ids;
pub mod intern;
pub mod outline;
pub mod sheet;
pub mod style;
pub mod utf8;
pub mod value;
pub mod workbook;
pub mod xlfn;

pub use axis::{
    index_after_insert, index_without_runs, surviving_span, AxisError, AxisIndex, AxisMetric, IndexRun,
    DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX, MIN_COL_WIDTH_PX, MIN_ROW_HEIGHT_PX,
    SHEET_COL_HEADER_HEIGHT_PX, SHEET_ROW_HEADER_WIDTH_PX, TABLE_COL_HEADER_HEIGHT_PX,
    TABLE_ROW_HEADER_WIDTH_PX,
};
pub use compact_sort::CompactSort;
pub use drawing::{
    AnchorPoint, DrawingAnchor, DrawingChart, DrawingEdit, DrawingEditAs, DrawingHAlign, DrawingKind,
    DrawingPlacement, DrawingVAlign,
    EMU_PER_PX, InitialAnchorCoords, MediaAsset, MediaId, MediaMime, MediaPayload, MediaStore,
    SheetDrawing,
};
pub use features::{
    AutoFilterState, CellComment, CfValueObject, ColumnFilter, ColumnFilterKind,
    ComparisonOperator, ConditionalFormatKind, ConditionalFormatRule, DataBarAxisPosition,
    DataBarDirection, DataBarExt, DataValidationKind, DataValidationRule, DateUnit, DxfStyle,
    FilterCondition, FilterPeriod, HeaderFooterSetup, Hyperlink, IconSetKind, MergeError, MergedRegion,
    PageMargins, PageOrder, PageOrientation, PageSetup, PaperSize, RuleId, SortOrder, SortSpec,
    TableColumnDef, TableDef, TableStyleInfo, TextOperator, TimePeriod, TotalsRowFunction,
    ValidationErrorStyle, allocate_unique_table_name, dedupe_table_col_name, resolve_stable_range,
    resolve_table_column_names, rewrite_table_name_in_formula, rule_base_cell,
    table_col_needs_inner_brackets_after_at,
};
pub use hash::{CoordBuildHasher, CoordHashMap, CoordHashSet, CoordHasher};
pub use ids::{
    CellCoord, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId, MAX_PEER_ID, MAX_SEQ, RowId,
    SEQ_BITS, SheetId, StableAxisId, StableRange, StringId, StyleId, VisualRect,
    col_index_to_letters, col_letters_to_index, format_a1, format_rect_a1, parse_a1_cell,
    quote_sheet_name, unquote_sheet_name,
};
pub use intern::{StringInterner, StringInternerError};
pub use outline::{
    MAX_OUTLINE_LEVEL, OUTLINE_APPLY_STYLES, OUTLINE_SUMMARY_ABOVE, OUTLINE_SUMMARY_LEFT, OutlineGroup,
    groups_of_lines, outline_groups, outline_lines,
};
pub use sheet::{
    CHUNK_ROWS, CellExtra, CellView, CompactCell, DENSE_MIXED_PACKED_ABSENT,
    DENSE_MIXED_PACKED_BOOL, DENSE_MIXED_PACKED_EMPTY, DENSE_MIXED_PACKED_ERROR,
    DENSE_MIXED_PACKED_FLOAT_POOL, DENSE_MIXED_PACKED_INLINE_INT, DENSE_MIXED_PACKED_SCALED_100,
    DENSE_MIXED_PACKED_TEXT, DENSE_MIXED_TAG_ABSENT, DENSE_MIXED_TAG_BOOL, DENSE_MIXED_TAG_EMPTY,
    DENSE_MIXED_TAG_ERROR, DENSE_MIXED_TAG_NUMBER, DENSE_MIXED_TAG_TEXT,
    DENSE_MIXED_WORD_PAYLOAD_MASK, DENSE_MIXED_WORD_TAG_SHIFT, DenseMixedRow, DenseNumericRow,
    GridBoundsError, RowView, SheetStore, SheetVisibility, first_of_overlapping,
};
pub use style::{
    BorderEdge, BorderStyle, CellBorders, CellProtection, CellStyle, HorizontalAlign, RichTextRun,
    StyleTable, StyleTableError, UnderlineStyle, VerticalAlign,
};
pub use value::{CellError, CellValue};
pub use workbook::{
    DefinedName, DefinedNames, MAX_SHEET_NAME_CHARS, UnknownPartsStore, Workbook, WorkbookError,
    excel_names_eq_ignore_case, truncate_utf16, validate_sheet_name,
};

/// Resolves external or cross-workbook sheet names during formula evaluation.
/// Missing sheets must evaluate to `#REF!`, never silently falling back to the formula's own sheet.
pub trait SheetReferenceResolver: Send + Sync {
    /// Looks up an external worksheet and its workbook string interner by unquoted sheet name.
    fn resolve_sheet<'a>(&'a self, name: &str) -> Option<(&'a SheetStore, &'a StringInterner)>;

    /// Returns `true` when `(visual_row, visual_col)` is explicitly present in cached external
    /// sheet data. Defaults to `true` for live in-memory external workbooks; read-only
    /// `xl/externalLinks/` caches return `false` for cells omitted from `<sheetData>`.
    fn has_cached_cell(&self, _name: &str, _visual_row: u32, _visual_col: u32) -> bool {
        true
    }

    /// Returns `true` when cached external sheet data exists and covers `rect`.
    fn has_cached_range(
        &self,
        name: &str,
        _rect: VisualRect,
        _whole_cols: bool,
        _whole_rows: bool,
    ) -> bool {
        self.resolve_sheet(name).is_some()
    }

    /// Resolves an external workbook defined name (e.g. `[1]!GlobalRate` or `[1]Sheet1!Rate`) to
    /// its formula text scoped to that external workbook index.
    fn resolve_external_defined_name(&self, _book_or_sheet: &str, _name: &str) -> Option<String> {
        None
    }
}
