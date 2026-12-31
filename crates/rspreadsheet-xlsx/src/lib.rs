//! `rspreadsheet-xlsx` — Bidirectional streaming OpenXML (`.xlsx`) reader/writer on pure-Rust
//! OPC ZIP (`miniz_oxide` + `crc32fast`) + `quick-xml` preserving Unknown Parts, `_xlfn.`
//! prefixes, and `xl/metadata.xml` (`XLDAPR`), plus SIMD RFC 4180 CSV/TSV streaming I/O.

#![forbid(unsafe_code)]

use std::collections::HashMap;
use std::fmt;

use rspreadsheet_model::{CellCoord, FormulaId, VisualRect};

pub mod csv;
pub mod hydrated;
pub mod opc;
pub mod xlsx;

pub use csv::{detect_csv_delimiter, read_csv_streaming, write_csv_bytes};
pub use hydrated::{
    RSWB_MAGIC, RswbStreamDecoder, decode_hydrated_xlsx_bundle, encode_hydrated_xlsx_bundle,
    encode_hydrated_xlsx_bundle_into,
};
pub use opc::{
    DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES, DEFAULT_MAX_UNCOMPRESSED_BYTES,
    LAZY_MEDIA_DEFLATE_THRESHOLD, MAX_INPUT_FILE_BYTES, MAX_ZIP_ENTRIES, OpcArchive, OpcError,
    OpcWriter, ZipCompression, sanitize_opc_path,
};
pub use xlsx::{
    ExternalCachedBook, ExternalCachedSheet, ExternalLinkCache, UnsupportedContentReport,
    XlsxLoadPhase, XlsxMetadata, XlsxStreamLoader, clear_unsupported_content,
    copy_preserved_sheet_protection, ensure_openxml_formula_prefixes, extract_external_link_count,
    extract_unsupported_content, extract_xf0_style, inflate_media_asset, inflate_media_payload,
    inspect_xlsx_metadata, inspect_xlsx_metadata_with_options, parse_external_link_cache,
    read_xlsx_bytes, strip_openxml_formula_prefixes, translate_shared_formula, write_xlsx_bytes,
    write_xlsx_bytes_with_xf0,
};

/// Magic bytes of a standard ZIP Local File Header (`PK\x03\x04`).
pub const ZIP_LOCAL_MAGIC: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];
/// Magic bytes of an empty ZIP End of Central Directory (`PK\x05\x06`).
pub const ZIP_EMPTY_MAGIC: [u8; 4] = [0x50, 0x4B, 0x05, 0x06];
/// Magic bytes of a spanned ZIP archive (`PK\x07\x08`).
pub const ZIP_SPANNED_MAGIC: [u8; 4] = [0x50, 0x4B, 0x07, 0x08];
/// Magic bytes of an OLE2 Compound File Binary (`D0 CF 11 E0 A1 B1 1A E1`) used by `.xls` BIFF8
/// and password-encrypted Office packages.
pub const OLE2_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Detected spreadsheet container format based on leading magic bytes (never trusting file extensions).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum SpreadsheetFileFormat {
    /// OpenXML `.xlsx` / `.xlsm` (OPC ZIP container `PK\x03\x04`).
    Xlsx,
    /// Legacy Excel `.xls` BIFF8/BIFF5 (or OLE2 encrypted container `D0 CF 11 E0 A1 B1 1A E1`).
    Xls,
    /// Plain-text `.csv` / `.tsv` (UTF-8, UTF-8 BOM, UTF-16 BOM, or legacy 8-bit text).
    Csv,
}

/// Fast magic-byte format sniffer (`PK\x03\x04` -> `Xlsx`, `D0 CF 11 E0 A1 B1 1A E1` -> `Xls`, otherwise `Csv`).
#[inline]
pub fn detect_format_magic(bytes: &[u8]) -> SpreadsheetFileFormat {
    if bytes.starts_with(&OLE2_MAGIC) {
        SpreadsheetFileFormat::Xls
    } else if bytes.starts_with(&ZIP_LOCAL_MAGIC)
        || bytes.starts_with(&ZIP_EMPTY_MAGIC)
        || bytes.starts_with(&ZIP_SPANNED_MAGIC)
    {
        SpreadsheetFileFormat::Xlsx
    } else {
        SpreadsheetFileFormat::Csv
    }
}

/// Default workbook-wide ceiling on total materialized row + column axis slots across all sheets
/// (`4,000,000` slots, allowing multiple large sheets while preventing multi-sheet sparse
/// bottom-row allocation amplification).
pub const DEFAULT_MAX_TOTAL_AXIS_SLOTS: u64 = 4_000_000;

/// Configuration options controlling `.xlsx` and `.csv` import behavior.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct LoadOptions {
    /// Defaults to `false` so valid cached Excel `<v>` values render immediately without
    /// redundant mid-load recalculation.
    pub recalculate_on_load: bool,
    /// Optional explicit CSV delimiter byte (`Some(b',')`, `Some(b';')`, `Some(b'\t')`).
    /// When `None`, auto-detects across the first 8 KiB / 16 logical records outside quotes.
    pub csv_delimiter_override: Option<u8>,
    /// Preserves strings with significant leading zeros (such as `"0518431563"`, `00123`) as
    /// `CellValue::Text` in CSV imports (`true` by default).
    pub preserve_leading_zeros_in_csv: bool,
    /// Maximum total uncompressed bytes unpacked into RAM for buffered (non-streamed) OPC entries
    /// (`256 MiB` by default to prevent Zip Bombs / WASM OOM).
    ///
    /// When set to a custom value without an explicit `max_streamed_uncompressed_bytes`, this
    /// ceiling also caps streamed XML entries and the combined archive total.
    pub max_uncompressed_bytes: usize,
    /// Optional separate cumulative ceiling for streamed XML entries (`xl/worksheets/*.xml` and
    /// `xl/sharedStrings.xml`).
    /// - `None` (default): uses [`DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES`] (`8 GiB`) when
    ///   `max_uncompressed_bytes == DEFAULT_MAX_UNCOMPRESSED_BYTES`, or falls back to
    ///   `max_uncompressed_bytes` when the caller explicitly configured a custom ceiling.
    /// - `Some(bytes)`: enforces `bytes` as the streamed XML ceiling (e.g. `256 MiB` on server).
    pub max_streamed_uncompressed_bytes: Option<u64>,
    /// Optional workbook-wide ceiling on cumulative materialized row + column axis slots across all
    /// worksheets (`None` defaults to [`DEFAULT_MAX_TOTAL_AXIS_SLOTS`]).
    pub max_total_axis_slots: Option<u64>,
}

impl LoadOptions {
    /// Resolves the effective workbook-wide materialized axis-slot ceiling.
    #[inline]
    pub(crate) fn effective_max_total_axis_slots(&self) -> u64 {
        self.max_total_axis_slots
            .unwrap_or(DEFAULT_MAX_TOTAL_AXIS_SLOTS)
    }

    /// Resolves `(max_buffered_bytes, max_streamed_bytes, max_combined_bytes)` for
    /// `DecompressionBudget`.
    #[inline]
    pub(crate) fn effective_budget_limits(&self) -> (usize, u64, Option<u64>) {
        match self.max_streamed_uncompressed_bytes {
            Some(streamed) => {
                let buffered_u64 = self.max_uncompressed_bytes as u64;
                if streamed <= buffered_u64 {
                    (self.max_uncompressed_bytes, streamed, Some(buffered_u64))
                } else {
                    (self.max_uncompressed_bytes, streamed, None)
                }
            }
            None => {
                if self.max_uncompressed_bytes == DEFAULT_MAX_UNCOMPRESSED_BYTES {
                    (
                        DEFAULT_MAX_UNCOMPRESSED_BYTES,
                        DEFAULT_MAX_STREAMED_UNCOMPRESSED_BYTES,
                        None,
                    )
                } else {
                    let custom = self.max_uncompressed_bytes as u64;
                    (self.max_uncompressed_bytes, custom, Some(custom))
                }
            }
        }
    }
}

impl Default for LoadOptions {
    fn default() -> Self {
        Self {
            recalculate_on_load: false,
            csv_delimiter_override: None,
            preserve_leading_zeros_in_csv: true,
            max_uncompressed_bytes: DEFAULT_MAX_UNCOMPRESSED_BYTES,
            max_streamed_uncompressed_bytes: None,
            max_total_axis_slots: None,
        }
    }
}

/// Formula record extracted during `read_xlsx_bytes`, decoupled from `rspreadsheet-calc` so I/O
/// remains Tier-1 parallel and lightweight.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct DeferredFormula {
    pub coord: CellCoord,
    pub formula_id: FormulaId,
    /// Clean formula string without leading `'='` and with `_xlfn.`/`_xlws.`/`_xlpm.` prefixes stripped.
    pub formula: String,
    /// Original OpenXML `<f>` text (expanded for shared-formula derived cells).
    pub raw_xml_formula: String,
    /// `true` when the cell's `cm` attribute points to an `XLDAPR` dynamic array record in `xl/metadata.xml`.
    pub is_dynamic_array: bool,
    /// Optional array / spill rectangle from `<f t="array" ref="...">`.
    pub array_ref: Option<VisualRect>,
    /// Optional shared-formula group index (`si`) when originating from `<f t="shared">`.
    pub shared_group_index: Option<u32>,
    /// `true` if `LoadOptions::recalculate_on_load` was enabled or if the cell had no cached `<v>`.
    pub needs_recalc: bool,
}

/// Formula serialization descriptor supplied to `write_xlsx_bytes` via [`FormulaExportSource`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct FormulaExport {
    /// Formula expression (with or without `_xlfn.`/`_xlws.`/`_xlpm.`; `write_xlsx_bytes` normalizes
    /// any missing prefixes automatically and strips any leading `'='`).
    pub xml_formula: String,
    /// When `true`, `write_xlsx_bytes` emits/merges `xl/metadata.xml` (`XLDAPR`), links `sheetMetadata`
    /// in `workbook.xml.rels` and `[Content_Types].xml`, sets `cm="<idx>"` on `<c>`, and writes
    /// `<f t="array" ref="...">`.
    pub is_dynamic_array: bool,
    /// Optional A1 spill rectangle (e.g. `"B2:D10"`). Defaults to the anchor cell's A1 address when `None`.
    pub spill_ref: Option<String>,
}

/// Decoupled trait providing formula strings during `.xlsx` export without depending on `rspreadsheet-calc`.
pub trait FormulaExportSource {
    fn formula_for_cell(&self, coord: CellCoord, formula_id: FormulaId) -> Option<FormulaExport>;
}

/// Default no-op formula export source for workbooks without formulas (or value-only export).
#[derive(Clone, Copy, Debug, Default)]
pub struct EmptyFormulaSource;

impl FormulaExportSource for EmptyFormulaSource {
    #[inline]
    fn formula_for_cell(&self, _coord: CellCoord, _formula_id: FormulaId) -> Option<FormulaExport> {
        None
    }
}

/// Ready-to-use map-backed [`FormulaExportSource`] (ideal for round-tripping `Vec<DeferredFormula>`
/// or testing formula/dynamic-array export without `rspreadsheet-calc`).
#[derive(Clone, Debug, Default)]
pub struct MapFormulaSource {
    by_coord: HashMap<CellCoord, FormulaExport>,
    by_id: HashMap<FormulaId, FormulaExport>,
}

impl MapFormulaSource {
    pub fn new() -> Self {
        Self::default()
    }

    /// Populates from `DeferredFormula` records returned by [`read_xlsx_bytes`].
    pub fn from_deferred(formulas: &[DeferredFormula]) -> Self {
        let mut src = Self::new();
        for df in formulas {
            let spill_ref = df.array_ref.map(|rect| {
                if rect.is_single_cell() {
                    rspreadsheet_model::format_a1(rect.top_row, rect.left_col, false, false)
                } else {
                    format!(
                        "{}:{}",
                        rspreadsheet_model::format_a1(rect.top_row, rect.left_col, false, false),
                        rspreadsheet_model::format_a1(
                            rect.bottom_row,
                            rect.right_col,
                            false,
                            false
                        )
                    )
                }
            });
            src.insert_coord(
                df.coord,
                FormulaExport {
                    xml_formula: df.formula.clone(),
                    is_dynamic_array: df.is_dynamic_array,
                    spill_ref,
                },
            );
        }
        src
    }

    pub fn insert_coord(&mut self, coord: CellCoord, export: FormulaExport) {
        self.by_coord.insert(coord, export);
    }

    pub fn insert_formula_id(&mut self, fid: FormulaId, export: FormulaExport) {
        self.by_id.insert(fid, export);
    }
}

impl FormulaExportSource for MapFormulaSource {
    fn formula_for_cell(&self, coord: CellCoord, formula_id: FormulaId) -> Option<FormulaExport> {
        self.by_coord
            .get(&coord)
            .cloned()
            .or_else(|| self.by_id.get(&formula_id).cloned())
    }
}

/// Convenience alias for [`IoError`] used by OpenXML `.xlsx` inspection and I/O helpers.
pub type XlsxError = IoError;

/// Actionable, user-facing I/O error type for `.xlsx` and `.csv` operations.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum IoError {
    /// Input buffer is 0 bytes.
    EmptyInput,
    /// File is password-protected / encrypted (ZIP encryption flag or OLE2 `EncryptedPackage`).
    Encrypted,
    /// Container format mismatch (e.g. `.xls` OLE2 passed into `read_xlsx_bytes`).
    FormatMismatch {
        expected: &'static str,
        detected: SpreadsheetFileFormat,
    },
    /// Low-level OPC ZIP container error (CRC-32 mismatch, Zip Bomb limit, Path Traversal, truncated ZIP).
    Zip(OpcError),
    /// Malformed OpenXML stream.
    Xml(String),
    /// Non-UTF-8 / corrupted text encoding in CSV with exact byte offset.
    InvalidEncoding { byte_offset: usize, detail: String },
    /// Required OpenXML part (such as `xl/workbook.xml` or a referenced worksheet) is missing.
    MissingRequiredPart(String),
    /// Structural OpenXML violation (e.g. 0 worksheets, out-of-range coordinates).
    InvalidSpreadsheetStructure(String),
    /// Underlying data model limit error (`EXCEL_MAX_ROWS`, `EXCEL_MAX_COLS`, `StyleTable` capacity).
    Model(String),
}

impl fmt::Display for IoError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptyInput => {
                f.write_str("file is empty (0 bytes); please select a valid spreadsheet file")
            }
            Self::Encrypted => f.write_str(
                "workbook is password-protected; please remove encryption in Excel before opening",
            ),
            Self::FormatMismatch { expected, detected } => write!(
                f,
                "file format mismatch: expected {expected}, but detected {detected:?}"
            ),
            Self::Zip(err) => write!(f, "corrupted or unsafe ZIP package: {err}"),
            Self::Xml(msg) => write!(f, "malformed OpenXML content: {msg}"),
            Self::InvalidEncoding {
                byte_offset,
                detail,
            } => write!(f, "text encoding error at byte {byte_offset}: {detail}"),
            Self::MissingRequiredPart(part) => {
                write!(f, "missing required OpenXML part {part:?} in workbook archive")
            }
            Self::InvalidSpreadsheetStructure(msg) => {
                write!(f, "invalid spreadsheet structure: {msg}")
            }
            Self::Model(msg) => write!(f, "spreadsheet model limit exceeded: {msg}"),
        }
    }
}

impl std::error::Error for IoError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Zip(err) => Some(err),
            _ => None,
        }
    }
}

impl From<quick_xml::Error> for IoError {
    fn from(err: quick_xml::Error) -> Self {
        Self::Xml(err.to_string())
    }
}

/// `quick_xml::Writer` reports its errors as `std::io::Error`, and nothing else here does.
impl From<std::io::Error> for IoError {
    fn from(err: std::io::Error) -> Self {
        Self::Xml(err.to_string())
    }
}

impl From<OpcError> for IoError {
    fn from(err: OpcError) -> Self {
        match err {
            OpcError::EmptyArchive => Self::EmptyInput,
            OpcError::EncryptedEntry(_) => Self::Encrypted,
            other => Self::Zip(other),
        }
    }
}
