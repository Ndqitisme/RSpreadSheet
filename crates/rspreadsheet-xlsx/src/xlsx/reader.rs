//! Streaming OpenXML `.xlsx` / `.xlsm` reader (`read_xlsx_bytes`) preserving 100% of Unknown Parts,
//! `<extLst>`, `xl/metadata.xml` (`XLDAPR`), cached `<v>` values, leading-zero `t="str"` / `inlineStr`
//! strings, Rich Text runs (without trailing newlines or missing-font-size panics), out-of-order
//! shared formulas (slave before master), and fast-path `DenseNumericRow` blocks.

use std::collections::{HashMap, HashSet};
use std::io::{BufRead, BufReader};
use std::sync::Arc;

#[cfg(not(target_arch = "wasm32"))]
const PIPELINE_MIN_COMPRESSED_BYTES: usize = 128 * 1024;
#[cfg(not(target_arch = "wasm32"))]
const PIPELINE_CHUNK_BYTES: usize = 256 * 1024;
#[cfg(not(target_arch = "wasm32"))]
const PIPELINE_RING_SLOTS: usize = 6;

/// Zero-copy `BufRead` backed by recycled `256 KiB` chunks filled concurrently on a scoped
/// producer thread (overlapping SIMD `zlib-rs` DEFLATE + `crc32fast` with `quick-xml` parsing).
#[cfg(not(target_arch = "wasm32"))]
struct ChannelBufReader {
    data_rx: std::sync::mpsc::Receiver<std::io::Result<Vec<u8>>>,
    recycle_tx: std::sync::mpsc::SyncSender<Vec<u8>>,
    cur: Vec<u8>,
    pos: usize,
    eof: bool,
}

#[cfg(not(target_arch = "wasm32"))]
impl ChannelBufReader {
    fn recycle_current(&mut self) {
        if self.cur.capacity() > 0 {
            let mut old = std::mem::take(&mut self.cur);
            old.clear();
            let _ = self.recycle_tx.try_send(old);
        }
        self.pos = 0;
    }
}

#[cfg(not(target_arch = "wasm32"))]
impl Drop for ChannelBufReader {
    fn drop(&mut self) {
        self.recycle_current();
    }
}

#[cfg(not(target_arch = "wasm32"))]
impl std::io::Read for ChannelBufReader {
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        let avail = self.fill_buf()?;
        let n = avail.len().min(buf.len());
        buf[..n].copy_from_slice(&avail[..n]);
        self.consume(n);
        Ok(n)
    }
}

#[cfg(not(target_arch = "wasm32"))]
impl BufRead for ChannelBufReader {
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        if self.pos < self.cur.len() {
            return Ok(&self.cur[self.pos..]);
        }
        if self.eof {
            return Ok(&[]);
        }
        self.recycle_current();
        loop {
            match self.data_rx.recv() {
                Ok(Ok(chunk)) => {
                    if chunk.is_empty() {
                        continue;
                    }
                    self.cur = chunk;
                    self.pos = 0;
                    return Ok(&self.cur);
                }
                Ok(Err(io_err)) => {
                    self.eof = true;
                    return Err(io_err);
                }
                Err(_) => {
                    self.eof = true;
                    return Ok(&[]);
                }
            }
        }
    }

    fn consume(&mut self, amt: usize) {
        self.pos = (self.pos + amt).min(self.cur.len());
    }
}

/// Runs `parse` over `stream`, automatically pipelining DEFLATE decompression on a scoped native
/// thread for compressed XML parts `>= 128 KiB` while keeping zero-overhead single-threaded
/// buffering for small parts and `wasm32`.
fn with_xml_stream_reader<B, T, F>(
    #[allow(unused_mut)] mut stream: OpcEntryStream<B>,
    parse: F,
) -> (Result<T, IoError>, OpcEntryStream<B>)
where
    B: AsRef<[u8]> + Send,
    F: FnOnce(&mut dyn BufRead) -> Result<T, IoError>,
{
    #[cfg(not(target_arch = "wasm32"))]
    if stream.compressed_len() >= PIPELINE_MIN_COMPRESSED_BYTES {
        let (data_tx, data_rx) =
            std::sync::mpsc::sync_channel::<std::io::Result<Vec<u8>>>(PIPELINE_RING_SLOTS);
        let (recycle_tx, recycle_rx) =
            std::sync::mpsc::sync_channel::<Vec<u8>>(PIPELINE_RING_SLOTS + 1);
        for _ in 0..PIPELINE_RING_SLOTS {
            let _ = recycle_tx.try_send(Vec::with_capacity(PIPELINE_CHUNK_BYTES));
        }

        let res = std::thread::scope(|scope| {
            let stream_ref = &mut stream;
            scope.spawn(move || {
                use std::io::Read;
                while let Ok(mut buf) = recycle_rx.recv() {
                    buf.resize(PIPELINE_CHUNK_BYTES, 0);
                    match stream_ref.read(&mut buf) {
                        Ok(0) => break,
                        Ok(n) => {
                            buf.truncate(n);
                            if data_tx.send(Ok(buf)).is_err() {
                                break;
                            }
                        }
                        Err(e) => {
                            let _ = data_tx.send(Err(e));
                            break;
                        }
                    }
                }
            });

            let mut reader = ChannelBufReader {
                data_rx,
                recycle_tx,
                cur: Vec::new(),
                pos: 0,
                eof: false,
            };
            parse(&mut reader)
        });
        return (res, stream);
    }

    let mut buf_reader = BufReader::with_capacity(64 * 1024, stream);
    let res = parse(&mut buf_reader);
    (res, buf_reader.into_inner())
}

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use rspreadsheet_locale::parse_date_input;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    AutoFilterState, AxisMetric, CellCoord, CellError, CellValue, CfValueObject, ColId,
    ColumnFilter, ColumnFilterKind, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX, DataValidationKind,
    DataValidationRule, DefinedName, DxfStyle, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FilterCondition,
    FilterPeriod,
    FormulaId, Hyperlink, IconSetKind, MAX_OUTLINE_LEVEL, MergedRegion, OUTLINE_APPLY_STYLES,
    OUTLINE_SUMMARY_ABOVE, OUTLINE_SUMMARY_LEFT, PageOrder, PageOrientation, PaperSize,
    RichTextRun, RowId, RuleId, SheetId, SheetStore, SheetVisibility, SortOrder, SortSpec,
    StableRange, StringId, StyleId, TableColumnDef, TableDef, TableStyleInfo, TextOperator,
    TimePeriod, TotalsRowFunction, ValidationErrorStyle, VisualRect,
    Workbook, col_letters_to_index, parse_a1_cell, unquote_sheet_name, validate_sheet_name,
};

use crate::opc::{
    DecompressionBudget, LAZY_MEDIA_DEFLATE_THRESHOLD, OpcEntryStream, OpcError, OpcLazyEntry,
    OpcPackage,
};
use crate::xlsx::comments::read_sheet_comments;
use crate::xlsx::drawing::{
    DrawingPartLoader, REL_TYPE_DRAWING, REL_TYPE_DRAWING_STRICT, arc_bytes, parse_drawing_xml,
};
use crate::xlsx::metadata::{
    INTERNAL_ROUNDTRIP_SIDECAR_PATH, OpcRelationship, ParsedMetadataInfo, PreservedCellMeta,
    PreservedTableAnchor, PreservedWorkbookTab, REL_TYPE_TABLE, REL_TYPE_TABLE_STRICT,
    RoundtripSidecar, UnsupportedContentReport, encode_roundtrip_sidecar, parse_metadata_xml,
    parse_rels_xml, resolve_opc_target,
};
use crate::xlsx::plain_cells::{take_plain_cells, take_plain_shared_strings};
use crate::xlsx::prefix::{split_top_level_args, strip_openxml_formula_prefixes};
use crate::xlsx::rich_data::{find_rel_target_by_suffix, parse_rich_value_errors};
use crate::xlsx::shared_formula::translate_shared_formula;
use crate::xlsx::styles::{
    ColorPalette, ParsedStylesheet, parse_hex_argb, parse_rich_run_props, parse_styles_xml,
};
use crate::xlsx::xml_util::{
    attr_exact, attr_local, capture_raw_element_with_ns, extract_xmlns_bindings, parse_xml_bool,
    read_element_text, read_element_text_into, skip_element, skip_element_with_buf,
    unescape_openxml_xstring,
};
use crate::{
    DeferredFormula, IoError, LoadOptions, SpreadsheetFileFormat, detect_format_magic,
};

const REL_TYPE_OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const REL_TYPE_OFFICE_DOCUMENT_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";

const REL_TYPE_WORKSHEET: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const REL_TYPE_WORKSHEET_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet";

const REL_TYPE_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const REL_TYPE_STYLES_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/styles";

const REL_TYPE_SHARED_STRINGS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
const REL_TYPE_SHARED_STRINGS_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/sharedStrings";

const REL_TYPE_THEME: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
const REL_TYPE_THEME_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";

const REL_TYPE_SHEET_METADATA: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";

const REL_TYPE_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

#[derive(Clone, Debug)]
pub(super) struct SharedStringEntry {
    pub(super) plain: String,
    #[allow(dead_code)]
    runs: Option<Vec<RichTextRun>>,
}

/// Pre-interned `xl/sharedStrings.xml` entry: each unique `<si>` is interned into
/// `Workbook::strings` ONCE during SST streaming so millions of `t="s"` cells perform an `O(1)`
/// array lookup with zero string hashing and zero duplicate `String` heap allocations.
#[derive(Clone, Debug)]
pub(super) struct InternedSharedString {
    pub(super) sid: StringId,
    pub(super) runs: Option<Vec<RichTextRun>>,
}

#[derive(Clone, Debug)]
pub(crate) struct WorkbookSheetDecl {
    pub(crate) name: String,
    pub(crate) xml_sheet_id: Option<u32>,
    pub(crate) rel_id: String,
    pub(crate) raw_state: Option<String>,
    pub(crate) visibility: SheetVisibility,
}

#[derive(Clone, Debug)]
struct RawDefinedName {
    name: String,
    local_sheet_idx: Option<usize>,
    formula: String,
    comment: Option<String>,
    hidden: bool,
}

/// Checks whether an OLE2 container is actually an encrypted OpenXML workbook (`EncryptedPackage`).
pub(crate) fn contains_ole2_encrypted_package(bytes: &[u8]) -> bool {
    // UTF-16LE `"EncryptedPackage"` inside OLE2 directory sectors.
    const NEEDLE_UTF16LE: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0";
    bytes
        .windows(NEEDLE_UTF16LE.len())
        .any(|w| w == NEEDLE_UTF16LE)
}

/// Lightweight OpenXML workbook metadata returned by [`inspect_xlsx_metadata`] without parsing
/// worksheet XML payloads.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct XlsxMetadata {
    /// Ordered worksheet tab names matching [`read_xlsx_bytes`].
    pub sheet_names: Vec<String>,
    /// Zero-based active worksheet index (`workbookView@activeTab` mapped to worksheet tabs).
    pub active_sheet_index: usize,
}

/// Performs a fast (`<1 ms`) OpenXML header scan over `bytes` without parsing any worksheet XML:
/// - Verifies ZIP magic, Central Directory, every Local File Header, path safety, encryption, and
///   split decompression budgets (`256 MiB` buffered / `1.5 GiB` streamed XML + `200x` ratio guard).
/// - Inflates and parses ONLY `_rels/.rels`, `xl/workbook.xml`, and `xl/_rels/workbook.xml.rels`.
/// - Verifies that every referenced worksheet part exists in the ZIP archive and returns the
///   real worksheet tab names and active tab index.
pub fn inspect_xlsx_metadata(bytes: &[u8]) -> Result<XlsxMetadata, IoError> {
    inspect_xlsx_metadata_with_options(bytes, &LoadOptions::default())
}

/// Variant of [`inspect_xlsx_metadata`] enforcing custom [`LoadOptions`] decompression budgets.
pub fn inspect_xlsx_metadata_with_options(
    bytes: &[u8],
    opts: &LoadOptions,
) -> Result<XlsxMetadata, IoError> {
    if bytes.is_empty() {
        return Err(IoError::EmptyInput);
    }

    match detect_format_magic(bytes) {
        SpreadsheetFileFormat::Xlsx => {}
        SpreadsheetFileFormat::Xls => {
            if contains_ole2_encrypted_package(bytes) {
                return Err(IoError::Encrypted);
            }
            return Err(IoError::FormatMismatch {
                expected: "XLSX (OPC ZIP)",
                detected: SpreadsheetFileFormat::Xls,
            });
        }
        SpreadsheetFileFormat::Csv => {
            return Err(IoError::FormatMismatch {
                expected: "XLSX (OPC ZIP)",
                detected: SpreadsheetFileFormat::Csv,
            });
        }
    }

    let pkg = match OpcPackage::open(bytes) {
        Ok(p) => p,
        Err(OpcError::EncryptedEntry(_)) => return Err(IoError::Encrypted),
        Err(other) => return Err(IoError::Zip(other)),
    };

    let (max_buffered, max_streamed, max_combined) = opts.effective_budget_limits();
    let mut header_budget =
        DecompressionBudget::new_split(max_buffered, max_streamed, max_combined);
    let mut buffered_cache: HashMap<String, Vec<u8>> = HashMap::new();
    let map_opc_err = |err: OpcError| match err {
        OpcError::EncryptedEntry(_) => IoError::Encrypted,
        other => IoError::Zip(other),
    };

    let workbook_path =
        find_workbook_part_path_lazy(&pkg, &mut buffered_cache, &mut header_budget)?;
    let wb_dir = parent_dir(&workbook_path);
    let wb_rels_path = rels_path_for(&workbook_path);

    let workbook_xml = pkg
        .read_entry_buffered(&workbook_path, &mut header_budget)
        .map_err(map_opc_err)?
        .ok_or_else(|| IoError::MissingRequiredPart(workbook_path.clone()))?;

    let wb_rels: Vec<OpcRelationship> = match pkg
        .read_entry_buffered(&wb_rels_path, &mut header_budget)
        .map_err(map_opc_err)?
    {
        Some(raw) => parse_rels_xml(&raw)?,
        None => Vec::new(),
    };
    let rel_by_id: HashMap<&str, &OpcRelationship> =
        wb_rels.iter().map(|r| (r.id.as_str(), r)).collect();

    let sst_path = find_rel_target(
        &wb_rels,
        &wb_dir,
        &[REL_TYPE_SHARED_STRINGS, REL_TYPE_SHARED_STRINGS_STRICT],
    )
    .unwrap_or_else(|| join_dir(&wb_dir, "sharedStrings.xml"));

    let mut streamed_keys_lower: HashSet<String> = HashSet::new();
    if let Some(sst_key) = pkg.resolve_key(&sst_path) {
        streamed_keys_lower.insert(sst_key.to_ascii_lowercase());
    }

    let parsed_wb = parse_workbook_xml(&workbook_xml)?;
    let mut dummy_wb = Workbook::empty();
    let mut sheet_names = Vec::with_capacity(parsed_wb.sheets.len());
    let mut decl_idx_to_sheet_idx: Vec<Option<usize>> = Vec::with_capacity(parsed_wb.sheets.len());

    for decl in &parsed_wb.sheets {
        let Some(rel) = rel_by_id.get(decl.rel_id.as_str()).copied() else {
            decl_idx_to_sheet_idx.push(None);
            continue;
        };
        if rel.rel_type != REL_TYPE_WORKSHEET && rel.rel_type != REL_TYPE_WORKSHEET_STRICT {
            decl_idx_to_sheet_idx.push(None);
            continue;
        }
        let target_path = resolve_opc_target(&wb_dir, &rel.target);
        let Some(actual_key) = pkg.resolve_key(&target_path) else {
            return Err(IoError::MissingRequiredPart(target_path));
        };
        streamed_keys_lower.insert(actual_key.to_ascii_lowercase());
        let safe_name = make_unique_valid_sheet_name(&decl.name, &dummy_wb);
        dummy_wb
            .add_sheet(safe_name.clone())
            .map_err(|e| IoError::Model(e.to_string()))?;
        let idx = sheet_names.len();
        sheet_names.push(safe_name);
        decl_idx_to_sheet_idx.push(Some(idx));
    }

    if sheet_names.is_empty() {
        return Err(IoError::InvalidSpreadsheetStructure(
            "workbook contains no valid worksheets".to_string(),
        ));
    }

    // Validate EVERY entry's declared uncompressed size, method, and cumulative 200x ratio against
    // split buffered vs streamed budgets without inflating worksheet payloads.
    pkg.validate_declared_budget_split(
        max_buffered,
        max_streamed,
        max_combined,
        &streamed_keys_lower,
    )
    .map_err(map_opc_err)?;

    let active_sheet_index = parsed_wb
        .active_tab
        .and_then(|tab| decl_idx_to_sheet_idx.get(tab).copied().flatten())
        .unwrap_or(0);

    Ok(XlsxMetadata {
        sheet_names,
        active_sheet_index,
    })
}

/// Reads an OpenXML `.xlsx` / `.xlsm` byte buffer into a [`Workbook`] and a list of
/// [`DeferredFormula`]s ready for optional AST binding in `rspreadsheet-calc`.
pub fn read_xlsx_bytes(
    bytes: &[u8],
    opts: &LoadOptions,
) -> Result<(Workbook, Vec<DeferredFormula>), IoError> {
    if bytes.is_empty() {
        return Err(IoError::EmptyInput);
    }

    match detect_format_magic(bytes) {
        SpreadsheetFileFormat::Xlsx => {}
        SpreadsheetFileFormat::Xls => {
            if contains_ole2_encrypted_package(bytes) {
                return Err(IoError::Encrypted);
            }
            return Err(IoError::FormatMismatch {
                expected: "XLSX (OPC ZIP)",
                detected: SpreadsheetFileFormat::Xls,
            });
        }
        SpreadsheetFileFormat::Csv => {
            return Err(IoError::FormatMismatch {
                expected: "XLSX (OPC ZIP)",
                detected: SpreadsheetFileFormat::Csv,
            });
        }
    }

    let pkg = match OpcPackage::open(bytes) {
        Ok(p) => p,
        Err(OpcError::EncryptedEntry(_)) => return Err(IoError::Encrypted),
        Err(other) => return Err(IoError::Zip(other)),
    };

    let (max_buffered, max_streamed, max_combined) = opts.effective_budget_limits();
    let mut budget = DecompressionBudget::new_split(max_buffered, max_streamed, max_combined);
    let mut buffered_cache: HashMap<String, Vec<u8>> = HashMap::new();
    let map_opc_err = |err: OpcError| match err {
        OpcError::EncryptedEntry(_) => IoError::Encrypted,
        other => IoError::Zip(other),
    };
    let read_part = |path: &str,
                     cache: &mut HashMap<String, Vec<u8>>,
                     budget: &mut DecompressionBudget|
     -> Result<Option<Vec<u8>>, IoError> {
        let Some(canon) = pkg.resolve_key(path) else {
            return Ok(None);
        };
        if let Some(existing) = cache.get(canon) {
            return Ok(Some(existing.clone()));
        }
        let Some(data) = pkg
            .read_entry_buffered(canon, budget)
            .map_err(map_opc_err)?
        else {
            return Ok(None);
        };
        cache.insert(canon.to_string(), data.clone());
        Ok(Some(data))
    };

    // 1. Locate main workbook part via `_rels/.rels` (defaulting to `xl/workbook.xml`).
    let workbook_path = find_workbook_part_path_lazy(&pkg, &mut buffered_cache, &mut budget)?;
    let wb_dir = parent_dir(&workbook_path);
    let wb_rels_path = rels_path_for(&workbook_path);

    let workbook_xml = read_part(&workbook_path, &mut buffered_cache, &mut budget)?
        .ok_or_else(|| IoError::MissingRequiredPart(workbook_path.clone()))?;

    let wb_rels: Vec<OpcRelationship> =
        match read_part(&wb_rels_path, &mut buffered_cache, &mut budget)? {
            Some(raw) => parse_rels_xml(&raw)?,
            None => Vec::new(),
        };
    let rel_by_id: HashMap<&str, &OpcRelationship> =
        wb_rels.iter().map(|r| (r.id.as_str(), r)).collect();

    // 2. Locate optional `theme1.xml`, `styles.xml`, `sharedStrings.xml`, and `metadata.xml`.
    let theme_path = find_rel_target(&wb_rels, &wb_dir, &[REL_TYPE_THEME, REL_TYPE_THEME_STRICT])
        .unwrap_or_else(|| join_dir(&wb_dir, "theme/theme1.xml"));
    let styles_path =
        find_rel_target(&wb_rels, &wb_dir, &[REL_TYPE_STYLES, REL_TYPE_STYLES_STRICT])
            .unwrap_or_else(|| join_dir(&wb_dir, "styles.xml"));
    let sst_path = find_rel_target(
        &wb_rels,
        &wb_dir,
        &[REL_TYPE_SHARED_STRINGS, REL_TYPE_SHARED_STRINGS_STRICT],
    )
    .unwrap_or_else(|| join_dir(&wb_dir, "sharedStrings.xml"));
    let metadata_path = find_rel_target(&wb_rels, &wb_dir, &[REL_TYPE_SHEET_METADATA])
        .unwrap_or_else(|| join_dir(&wb_dir, "metadata.xml"));

    let mut wb = Workbook::empty();

    // 3. Parse theme + styles.
    let palette = match read_part(&theme_path, &mut buffered_cache, &mut budget)? {
        Some(raw) => ColorPalette::from_theme_xml(&raw),
        None => ColorPalette::default(),
    };
    let stylesheet = match read_part(&styles_path, &mut buffered_cache, &mut budget)? {
        Some(raw) => parse_styles_xml(&raw, palette, &mut wb.styles)?,
        None => ParsedStylesheet {
            palette,
            ..ParsedStylesheet::default()
        },
    };

    // 4. Stream-parse `sharedStrings.xml` without materializing the full XML in RAM,
    //    interning each `<si>` once directly into `wb.strings` and charging the cumulative budget.
    let sst: Vec<InternedSharedString> = match pkg
        .stream_entry(&sst_path, &budget)
        .map_err(map_opc_err)?
    {
        Some(stream) => {
            let (res, mut stream) = with_xml_stream_reader(stream, |reader| {
                parse_shared_strings_xml_reader(reader, &stylesheet.palette, &mut wb)
            });
            if let Some(opc_err) = stream.take_error() {
                return Err(map_opc_err(opc_err));
            }
            let items = res?;
            stream.finish().map_err(map_opc_err)?;
            let (uncomp, comp) = stream.byte_counts();
            budget.record_streamed(uncomp, comp);
            items
        }
        None => Vec::new(),
    };

    // 5. Parse `xl/metadata.xml` (`XLDAPR` dynamic array + `XLRICHVALUE` error indices).
    let meta_info: ParsedMetadataInfo = match read_part(&metadata_path, &mut buffered_cache, &mut budget)? {
        Some(raw) => {
            let mut info = parse_metadata_xml(&raw)?;
            let rv_path = find_rel_target_by_suffix(&wb_rels, &wb_dir, "/rdRichValue")
                .unwrap_or_else(|| join_dir(&wb_dir, "richData/rdrichvalue.xml"));
            let struct_path = find_rel_target_by_suffix(&wb_rels, &wb_dir, "/rdRichValueStructure")
                .unwrap_or_else(|| join_dir(&wb_dir, "richData/rdrichvaluestructure.xml"));
            if let (Some(rv_raw), Some(st_raw)) = (
                read_part(&rv_path, &mut buffered_cache, &mut budget)?,
                read_part(&struct_path, &mut buffered_cache, &mut budget)?,
            ) {
                info.rich_value_errors = parse_rich_value_errors(&raw, &rv_raw, &st_raw)?;
            }
            info
        }
        None => ParsedMetadataInfo::default(),
    };

    // 6. Parse `workbook.xml` (`date1904`, `activeTab`, `<sheets>`, `<definedNames>`, `<extLst>`).
    let parsed_wb = parse_workbook_xml(&workbook_xml)?;
    wb.date_system_1904 = parsed_wb.date1904;
    wb.unknown_parts.workbook_ext_lst = parsed_wb.ext_lst;

    if let Some(ct) = read_part("[Content_Types].xml", &mut buffered_cache, &mut budget)? {
        wb.unknown_parts.preserved_content_types = ct;
    }
    if let Some(wrels) = read_part(&wb_rels_path, &mut buffered_cache, &mut budget)? {
        wb.unknown_parts.preserved_workbook_rels = wrels;
    }

    // Track which ZIP parts we actively parse & regenerate so every other part in the ZIP
    // is preserved 100% byte-for-byte in `wb.unknown_parts.raw_zip_entries` without duplicating
    // multi-megabyte worksheet XML in RAM!
    let mut regenerated_keys_lower: HashSet<String> = HashSet::new();
    if let Some(k) = pkg.resolve_key(&styles_path) {
        regenerated_keys_lower.insert(k.to_ascii_lowercase());
    }
    if let Some(k) = pkg.resolve_key(&sst_path) {
        regenerated_keys_lower.insert(k.to_ascii_lowercase());
    }

    let xf0_style_id = stylesheet
        .xf_to_style_id
        .first()
        .copied()
        .filter(|&sid| sid != StyleId::DEFAULT);
    let xf0_style = xf0_style_id.and_then(|sid| wb.styles.resolve(sid).cloned());
    let mut sidecar = RoundtripSidecar {
        orig_wb_path: Some(workbook_path.clone()),
        xf0_style_id,
        xf0_style,
        tabs: Vec::with_capacity(parsed_wb.sheets.len()),
        cell_meta: Vec::new(),
        sheet_protections: Vec::new(),
        external_ref_rids: parsed_wb.external_ref_rids.clone(),
        tables: Vec::new(),
        unsupported: UnsupportedContentReport::default(),
    };

    let mut used_xml_sheet_ids: HashSet<u32> = parsed_wb
        .sheets
        .iter()
        .filter_map(|d| d.xml_sheet_id.filter(|&id| id > 0))
        .collect();
    let mut next_fallback_xml_sheet_id = 1u32;

    let mut all_formulas: Vec<DeferredFormula> = Vec::new();
    let mut next_formula_id: u32 = 0;
    let mut next_drawing_id: u32 = 1;
    let mut wb_decl_idx_to_sheet_id: Vec<Option<SheetId>> =
        Vec::with_capacity(parsed_wb.sheets.len());

    for decl in &parsed_wb.sheets {
        let xml_sheet_id = match decl.xml_sheet_id.filter(|&id| id > 0) {
            Some(id) => id,
            None => {
                while used_xml_sheet_ids.contains(&next_fallback_xml_sheet_id) {
                    next_fallback_xml_sheet_id = next_fallback_xml_sheet_id.saturating_add(1);
                }
                let id = next_fallback_xml_sheet_id;
                used_xml_sheet_ids.insert(id);
                id
            }
        };

        let Some(rel) = rel_by_id.get(decl.rel_id.as_str()).copied() else {
            wb_decl_idx_to_sheet_id.push(None);
            continue;
        };
        if rel.rel_type != REL_TYPE_WORKSHEET && rel.rel_type != REL_TYPE_WORKSHEET_STRICT {
            // Chartsheet / Dialogsheet / Macrosheet: preserve tab entry & keep part untouched in `unknown_parts`!
            sidecar.tabs.push(PreservedWorkbookTab::NonWorksheet {
                name: decl.name.clone(),
                xml_sheet_id,
                state: decl.raw_state.clone(),
                rel_id: decl.rel_id.clone(),
            });
            wb_decl_idx_to_sheet_id.push(None);
            continue;
        }

        let target_path = resolve_opc_target(&wb_dir, &rel.target);
        let Some(actual_key) = pkg.resolve_key(&target_path).map(str::to_string) else {
            return Err(IoError::MissingRequiredPart(target_path));
        };
        regenerated_keys_lower.insert(actual_key.to_ascii_lowercase());

        let rel_target_from_xl = if wb_dir.eq_ignore_ascii_case("xl") {
            rel.target.clone()
        } else if let Some(sub) = target_path.strip_prefix("xl/") {
            sub.to_string()
        } else {
            format!("/{target_path}")
        };

        let sheet_rels_path = rels_path_for(&target_path);
        let sheet_rels = match read_part(&sheet_rels_path, &mut buffered_cache, &mut budget)? {
            Some(raw) => parse_rels_xml(&raw)?,
            None => Vec::new(),
        };

        let safe_name = make_unique_valid_sheet_name(&decl.name, &wb);
        let sid = wb
            .add_sheet(safe_name)
            .map_err(|e| IoError::Model(e.to_string()))?;
        if let Some(sh) = wb.sheet_mut(sid) {
            sh.visible = decl.visibility;
        }

        sidecar.tabs.push(PreservedWorkbookTab::Worksheet {
            model_sheet_id: sid,
            xml_sheet_id,
            rel_id: decl.rel_id.clone(),
            rel_target: rel_target_from_xl,
            zip_path: target_path.clone(),
        });

        let Some(sheet_stream) = pkg
            .stream_entry(&actual_key, &budget)
            .map_err(map_opc_err)?
        else {
            return Err(IoError::MissingRequiredPart(target_path));
        };
        let sheet_dir = parent_dir(&target_path);
        let (parse_res, mut sheet_stream) = with_xml_stream_reader(sheet_stream, |reader| {
            parse_worksheet_xml_reader(
                reader,
                &sheet_rels,
                &sheet_dir,
                &mut wb,
                sid,
                &sst,
                &stylesheet,
                &meta_info,
                opts,
                &mut next_formula_id,
                &mut all_formulas,
                &mut sidecar.cell_meta,
                &mut sidecar.sheet_protections,
                &mut sidecar.unsupported,
            )
        });
        if let Some(opc_err) = sheet_stream.take_error() {
            return Err(map_opc_err(opc_err));
        }
        parse_res?;
        sheet_stream.finish().map_err(map_opc_err)?;
        let (uncomp, comp) = sheet_stream.byte_counts();
        budget.record_streamed(uncomp, comp);

        // Preload comment part + drawings + table range anchors referenced by this sheet.
        load_sheet_comments_and_drawings(
            &pkg,
            &target_path,
            &sheet_rels,
            &stylesheet.palette,
            &mut wb,
            sid,
            opts.effective_max_total_axis_slots(),
            &mut buffered_cache,
            &mut budget,
            &mut regenerated_keys_lower,
            &mut next_drawing_id,
            &mut sidecar.tables,
        )?;

        wb_decl_idx_to_sheet_id.push(Some(sid));
    }

    finalize_workbook_after_sheets(
        &pkg,
        &mut wb,
        parsed_wb.active_tab,
        parsed_wb.defined_names,
        &wb_decl_idx_to_sheet_id,
        &regenerated_keys_lower,
        opts.effective_max_total_axis_slots(),
        &mut buffered_cache,
        &mut budget,
        &all_formulas,
        &mut sidecar,
    )?;

    Ok((wb, all_formulas))
}

/// Ensures `sheet_id` has at least `(min_rows, min_cols)` materialized while enforcing a
/// workbook-wide ceiling (`max_total_slots`) across all worksheets BEFORE allocating.
/// Fast-paths in O(1) when the target dimensions are already materialized.
pub(crate) fn ensure_grid_size_budgeted(
    wb: &mut Workbook,
    sheet_id: SheetId,
    min_rows: u32,
    min_cols: u32,
    max_total_slots: u64,
) -> Result<(), IoError> {
    let Some(cur_sh) = wb.sheet(sheet_id) else {
        return Err(IoError::InvalidSpreadsheetStructure(format!(
            "missing worksheet {sheet_id:?}"
        )));
    };
    let cur_rows = cur_sh.rows.len();
    let cur_cols = cur_sh.cols.len();
    if min_rows <= cur_rows && min_cols <= cur_cols {
        return Ok(());
    }
    let target_rows = cur_rows.max(min_rows);
    let target_cols = cur_cols.max(min_cols);
    let added = u64::from(target_rows - cur_rows).saturating_add(u64::from(target_cols - cur_cols));
    let existing_total: u64 = wb
        .sheets
        .iter()
        .map(|s| u64::from(s.rows.len()).saturating_add(u64::from(s.cols.len())))
        .fold(0u64, u64::saturating_add);
    let projected = existing_total.saturating_add(added);
    if projected > max_total_slots {
        return Err(IoError::Model(format!(
            "workbook axis allocation budget exceeded ({projected} slots requested, limit {max_total_slots})"
        )));
    }
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    sh.ensure_grid_size(target_rows, target_cols)
        .map_err(|e| IoError::Model(e.to_string()))
}

#[allow(clippy::too_many_arguments)]
fn load_sheet_comments_and_drawings<B: AsRef<[u8]>>(
    pkg: &OpcPackage<B>,
    target_path: &str,
    sheet_rels: &[OpcRelationship],
    palette: &ColorPalette,
    wb: &mut Workbook,
    sid: SheetId,
    max_total_axis_slots: u64,
    buffered_cache: &mut HashMap<String, Vec<u8>>,
    budget: &mut DecompressionBudget,
    regenerated_keys_lower: &mut HashSet<String>,
    next_drawing_id: &mut u32,
    preserved_tables: &mut Vec<PreservedTableAnchor>,
) -> Result<(), IoError> {
    let map_opc_err = |err: OpcError| match err {
        OpcError::EncryptedEntry(_) => IoError::Encrypted,
        other => IoError::Zip(other),
    };
    let read_part = |path: &str,
                     cache: &mut HashMap<String, Vec<u8>>,
                     budget: &mut DecompressionBudget|
     -> Result<Option<Vec<u8>>, IoError> {
        let Some(canon) = pkg.resolve_key(path) else {
            return Ok(None);
        };
        if let Some(existing) = cache.get(canon) {
            return Ok(Some(existing.clone()));
        }
        let Some(data) = pkg
            .read_entry_buffered(canon, budget)
            .map_err(map_opc_err)?
        else {
            return Ok(None);
        };
        cache.insert(canon.to_string(), data.clone());
        Ok(Some(data))
    };

    let sheet_dir = parent_dir(target_path);
    for r in sheet_rels {
        if r.rel_type.ends_with("/comments") {
            let cpath = resolve_opc_target(&sheet_dir, &r.target);
            let _ = read_part(&cpath, buffered_cache, budget)?;
        }
    }
    let comments = read_sheet_comments(&sheet_dir, sheet_rels, |path| {
        let trimmed = path.trim_start_matches('/');
        buffered_cache.get(trimmed).map(Vec::as_slice).or_else(|| {
            buffered_cache
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case(trimmed))
                .map(|(_, v)| v.as_slice())
        })
    })?;
    for ((row, col), comment) in comments {
        ensure_grid_size_budgeted(
            wb,
            sid,
            row.saturating_add(1),
            col.saturating_add(1),
            max_total_axis_slots,
        )?;
        if let Some(sheet) = wb.sheet_mut(sid) {
            let (rid, cid) = sheet
                .ensure_cell_ids(row, col)
                .map_err(|e| IoError::Model(e.to_string()))?;
            sheet.set_comment(rid, cid, Some(comment));
        }
    }

    let mut next_z_order: u32 = 0;
    for r in sheet_rels {
        if r.rel_type != REL_TYPE_DRAWING && r.rel_type != REL_TYPE_DRAWING_STRICT {
            continue;
        }
        if r.target_mode
            .as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        {
            continue;
        }
        let dpath = resolve_opc_target(&sheet_dir, &r.target);
        let Some(canon_dpath) = pkg.resolve_key(&dpath).map(str::to_string) else {
            continue;
        };
        let Some(dxml) = read_part(&canon_dpath, buffered_cache, budget)? else {
            continue;
        };
        let drels_path = rels_path_for(&canon_dpath);
        let drels = match read_part(&drels_path, buffered_cache, budget)? {
            Some(raw) => parse_rels_xml(&raw)?,
            None => Vec::new(),
        };
        struct OpcDrawingLoader<'p, B: AsRef<[u8]>> {
            pkg: &'p OpcPackage<B>,
            buffered_cache: &'p mut HashMap<String, Vec<u8>>,
            budget: &'p mut DecompressionBudget,
            regenerated_keys_lower: &'p mut HashSet<String>,
        }
        impl<B: AsRef<[u8]>> DrawingPartLoader for OpcDrawingLoader<'_, B> {
            fn load_media(
                &mut self,
                media_path: &str,
            ) -> Result<
                Option<(rspreadsheet_model::MediaMime, rspreadsheet_model::MediaPayload)>,
                IoError,
            > {
                let Some(canon_mpath) = self.pkg.resolve_key(media_path).map(str::to_string) else {
                    return Ok(None);
                };
                self.regenerated_keys_lower
                    .insert(canon_mpath.to_ascii_lowercase());
                if let Some(cached) = self.buffered_cache.remove(&canon_mpath) {
                    let mime = rspreadsheet_model::MediaMime::detect(&cached, &canon_mpath);
                    return Ok(Some((
                        mime,
                        rspreadsheet_model::MediaPayload::Raw(arc_bytes(cached)),
                    )));
                }
                let Some(entry) = self
                    .pkg
                    .read_entry_lazy_if_large(
                        &canon_mpath,
                        LAZY_MEDIA_DEFLATE_THRESHOLD,
                        self.budget,
                    )
                    .map_err(|err| match err {
                        OpcError::EncryptedEntry(_) => IoError::Encrypted,
                        other => IoError::Zip(other),
                    })?
                else {
                    return Ok(None);
                };
                match entry {
                    OpcLazyEntry::Raw(data) => {
                        let mime = rspreadsheet_model::MediaMime::detect(&data, &canon_mpath);
                        Ok(Some((
                            mime,
                            rspreadsheet_model::MediaPayload::Raw(arc_bytes(data)),
                        )))
                    }
                    OpcLazyEntry::Deflated {
                        compressed,
                        uncompressed_len,
                        crc32,
                        header_preview,
                        header_preview_len,
                    } => {
                        let mime = rspreadsheet_model::MediaMime::detect(
                            &header_preview[..header_preview_len],
                            &canon_mpath,
                        );
                        Ok(Some((
                            mime,
                            rspreadsheet_model::MediaPayload::Deflated {
                                compressed: arc_bytes(compressed),
                                uncompressed_len,
                                crc32,
                            },
                        )))
                    }
                }
            }

            fn part_name(&self, part_path: &str) -> String {
                self.pkg.resolve_key(part_path).unwrap_or(part_path).to_string()
            }

            fn read_part(&mut self, part_path: &str) -> Result<Option<Vec<u8>>, IoError> {
                let Some(canon) = self.pkg.resolve_key(part_path) else {
                    return Ok(None);
                };
                if let Some(existing) = self.buffered_cache.get(canon) {
                    return Ok(Some(existing.clone()));
                }
                let Some(data) = self
                    .pkg
                    .read_entry_buffered(canon, self.budget)
                    .map_err(|err| match err {
                        OpcError::EncryptedEntry(_) => IoError::Encrypted,
                        other => IoError::Zip(other),
                    })?
                else {
                    return Ok(None);
                };
                self.buffered_cache.insert(canon.to_string(), data.clone());
                Ok(Some(data))
            }
        }
        let mut loader = OpcDrawingLoader {
            pkg,
            buffered_cache,
            budget,
            regenerated_keys_lower,
        };
        parse_drawing_xml(
            &canon_dpath,
            &dxml,
            &drels,
            palette,
            wb,
            sid,
            next_drawing_id,
            &mut next_z_order,
            max_total_axis_slots,
            &mut loader,
        )?;
    }

    for r in sheet_rels {
        if r.rel_type != REL_TYPE_TABLE && r.rel_type != REL_TYPE_TABLE_STRICT {
            continue;
        }
        if r.target_mode
            .as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        {
            continue;
        }
        let tpath = resolve_opc_target(&sheet_dir, &r.target);
        let Some(canon_tpath) = pkg.resolve_key(&tpath).map(str::to_string) else {
            continue;
        };
        let Some(txml) = read_part(&canon_tpath, buffered_cache, budget)? else {
            continue;
        };
        if let Some(anchor) = parse_preserved_table_anchor(
            &canon_tpath,
            &r.id,
            &txml,
            wb,
            sid,
            max_total_axis_slots,
        )? {
            preserved_tables.push(anchor);
        }
    }

    Ok(())
}

struct RawTableCol {
    id: u32,
    name: String,
    calculated_column_formula: Option<String>,
    totals_row_label: Option<String>,
    totals_row_function: Option<TotalsRowFunction>,
    totals_row_formula: Option<String>,
}

fn parse_totals_row_function(raw: &str) -> Option<TotalsRowFunction> {
    match raw.trim().to_ascii_lowercase().as_str() {
        "none" => Some(TotalsRowFunction::None),
        "sum" => Some(TotalsRowFunction::Sum),
        "average" => Some(TotalsRowFunction::Average),
        "count" => Some(TotalsRowFunction::Count),
        "countnums" => Some(TotalsRowFunction::CountNums),
        "min" => Some(TotalsRowFunction::Min),
        "max" => Some(TotalsRowFunction::Max),
        "stddev" => Some(TotalsRowFunction::StdDev),
        "var" => Some(TotalsRowFunction::Var),
        "custom" => Some(TotalsRowFunction::Custom),
        _ => None,
    }
}

fn parse_preserved_table_anchor(
    zip_path: &str,
    rel_id: &str,
    table_xml: &[u8],
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<Option<PreservedTableAnchor>, IoError> {
    let mut reader = Reader::from_reader(table_xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut initial_ref: Option<VisualRect> = None;
    let mut initial_autofilter_ref: Option<VisualRect> = None;
    let mut table_is_filtered = false;
    let mut table_id: u32 = 1;
    let mut table_name = String::new();
    let mut table_display_name = String::new();
    let mut header_row_count: u32 = 1;
    let mut totals_row_count: u32 = 0;
    let mut raw_cols: Vec<RawTableCol> = Vec::new();
    let mut in_table_columns = false;
    let mut active_col: Option<RawTableCol> = None;
    let mut style_info = TableStyleInfo::default();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "table" if initial_ref.is_none() => {
                    if let Some(id_str) = attr_local(&e, "id")? {
                        if let Ok(n) = id_str.trim().parse::<u32>() {
                            table_id = n;
                        }
                    }
                    if let Some(nm) = attr_local(&e, "name")? {
                        table_name = nm;
                    }
                    if let Some(dn) = attr_local(&e, "displayName")? {
                        table_display_name = dn;
                    }
                    if let Some(r_str) = attr_local(&e, "ref")? {
                        initial_ref = parse_a1_range_or_cell(&r_str);
                    }
                    if let Some(h_str) = attr_local(&e, "headerRowCount")? {
                        if let Ok(n) = h_str.trim().parse::<u32>() {
                            header_row_count = n;
                        }
                    }
                    if let Some(t_str) = attr_local(&e, "totalsRowCount")? {
                        if let Ok(n) = t_str.trim().parse::<u32>() {
                            totals_row_count = n;
                        }
                    }
                }
                "autoFilter" if initial_autofilter_ref.is_none() => {
                    if let Some(af_str) = attr_local(&e, "ref")? {
                        initial_autofilter_ref = parse_a1_range_or_cell(&af_str);
                    }
                }
                // One without criteria is an empty element.
                "filterColumn" => table_is_filtered = true,
                "tableColumns" => {
                    in_table_columns = true;
                }
                "tableColumn" if in_table_columns => {
                    let col_id = attr_local(&e, "id")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or_else(|| (raw_cols.len() as u32).saturating_add(1));
                    let col_name = attr_local(&e, "name")?.unwrap_or_default();
                    let totals_row_label = attr_local(&e, "totalsRowLabel")?;
                    let totals_row_function = attr_local(&e, "totalsRowFunction")?
                        .as_deref()
                        .and_then(parse_totals_row_function);
                    active_col = Some(RawTableCol {
                        id: col_id,
                        name: col_name,
                        calculated_column_formula: None,
                        totals_row_label,
                        totals_row_function,
                        totals_row_formula: None,
                    });
                }
                "calculatedColumnFormula" => {
                    if let Some(ref mut col) = active_col {
                        let txt = read_element_text(&mut reader, &e)?;
                        if !txt.trim().is_empty() {
                            col.calculated_column_formula = Some(txt);
                        }
                    }
                }
                "totalsRowFormula" => {
                    if let Some(ref mut col) = active_col {
                        let txt = read_element_text(&mut reader, &e)?;
                        if !txt.trim().is_empty() {
                            col.totals_row_formula = Some(txt);
                        }
                    }
                }
                "tableStyleInfo" => {
                    style_info = TableStyleInfo {
                        style_name: attr_local(&e, "name")?.filter(|s| !s.is_empty()),
                        show_first_column: attr_local(&e, "showFirstColumn")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                        show_last_column: attr_local(&e, "showLastColumn")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                        show_row_stripes: attr_local(&e, "showRowStripes")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                        show_column_stripes: attr_local(&e, "showColumnStripes")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                    };
                }
                _ => {}
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "table" if initial_ref.is_none() => {
                    if let Some(id_str) = attr_local(&e, "id")? {
                        if let Ok(n) = id_str.trim().parse::<u32>() {
                            table_id = n;
                        }
                    }
                    if let Some(nm) = attr_local(&e, "name")? {
                        table_name = nm;
                    }
                    if let Some(dn) = attr_local(&e, "displayName")? {
                        table_display_name = dn;
                    }
                    if let Some(r_str) = attr_local(&e, "ref")? {
                        initial_ref = parse_a1_range_or_cell(&r_str);
                    }
                    if let Some(h_str) = attr_local(&e, "headerRowCount")? {
                        if let Ok(n) = h_str.trim().parse::<u32>() {
                            header_row_count = n;
                        }
                    }
                    if let Some(t_str) = attr_local(&e, "totalsRowCount")? {
                        if let Ok(n) = t_str.trim().parse::<u32>() {
                            totals_row_count = n;
                        }
                    }
                }
                "autoFilter" if initial_autofilter_ref.is_none() => {
                    if let Some(af_str) = attr_local(&e, "ref")? {
                        initial_autofilter_ref = parse_a1_range_or_cell(&af_str);
                    }
                }
                "tableColumn" if in_table_columns => {
                    let col_id = attr_local(&e, "id")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or_else(|| (raw_cols.len() as u32).saturating_add(1));
                    let col_name = attr_local(&e, "name")?.unwrap_or_default();
                    let totals_row_label = attr_local(&e, "totalsRowLabel")?;
                    let totals_row_function = attr_local(&e, "totalsRowFunction")?
                        .as_deref()
                        .and_then(parse_totals_row_function);
                    raw_cols.push(RawTableCol {
                        id: col_id,
                        name: col_name,
                        calculated_column_formula: None,
                        totals_row_label,
                        totals_row_function,
                        totals_row_formula: None,
                    });
                }
                "tableStyleInfo" => {
                    style_info = TableStyleInfo {
                        style_name: attr_local(&e, "name")?.filter(|s| !s.is_empty()),
                        show_first_column: attr_local(&e, "showFirstColumn")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                        show_last_column: attr_local(&e, "showLastColumn")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                        show_row_stripes: attr_local(&e, "showRowStripes")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                        show_column_stripes: attr_local(&e, "showColumnStripes")?
                            .as_deref()
                            .is_some_and(parse_xml_bool),
                    };
                }
                _ => {}
            },
            Event::End(e) => match e.local_name().as_ref() {
                "tableColumn" => {
                    if let Some(col) = active_col.take() {
                        raw_cols.push(col);
                    }
                }
                "tableColumns" => {
                    if let Some(col) = active_col.take() {
                        raw_cols.push(col);
                    }
                    in_table_columns = false;
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    let Some(rect) = initial_ref else {
        return Ok(None);
    };
    if rect.bottom_row >= EXCEL_MAX_ROWS || rect.right_col >= EXCEL_MAX_COLS {
        return Ok(None);
    }
    ensure_grid_size_budgeted(
        wb,
        sheet_id,
        rect.bottom_row + 1,
        rect.right_col + 1,
        max_total_axis_slots,
    )?;
    let Some(sheet) = wb.sheet_mut(sheet_id) else {
        return Ok(None);
    };

    let (Some(start_row_id), Some(end_row_id), Some(start_col_id), Some(end_col_id)) = (
        sheet.rows.id_at(rect.top_row),
        sheet.rows.id_at(rect.bottom_row),
        sheet.cols.id_at(rect.left_col),
        sheet.cols.id_at(rect.right_col),
    ) else {
        return Ok(None);
    };

    if table_name.is_empty() {
        table_name = if !table_display_name.is_empty() {
            table_display_name.clone()
        } else {
            format!("Table{table_id}")
        };
    }
    if table_display_name.is_empty() {
        table_display_name = table_name.clone();
    }

    let span_cols = rect.col_span() as usize;
    let mut columns = Vec::with_capacity(raw_cols.len().max(span_cols));
    for (idx, raw) in raw_cols.into_iter().enumerate() {
        let vc = rect.left_col.saturating_add(idx as u32);
        if vc > rect.right_col {
            break;
        }
        if let Some(cid) = sheet.cols.id_at(vc) {
            columns.push(TableColumnDef {
                id: raw.id,
                col: cid,
                name: raw.name,
                calculated_column_formula: raw.calculated_column_formula,
                totals_row_label: raw.totals_row_label,
                totals_row_function: raw.totals_row_function,
                totals_row_formula: raw.totals_row_formula,
            });
        }
    }

    if let (true, Some(af)) = (table_is_filtered, initial_autofilter_ref) {
        mark_rows_hidden_by_filter(sheet, af);
    }

    let auto_filter = initial_autofilter_ref.and_then(|af| {
        if af.bottom_row >= EXCEL_MAX_ROWS || af.right_col >= EXCEL_MAX_COLS {
            return None;
        }
        Some(AutoFilterState {
            range: StableRange {
                start_row: sheet.rows.id_at(af.top_row)?,
                start_col: sheet.cols.id_at(af.left_col)?,
                end_row: sheet.rows.id_at(af.bottom_row)?,
                end_col: sheet.cols.id_at(af.right_col)?,
            },
            column_filters: Vec::new(),
            sort_specs: Vec::new(),
        })
    });

    if !sheet.tables.iter().any(|existing| {
        existing.id == table_id
            && existing.name.eq_ignore_ascii_case(&table_name)
    }) {
        sheet.tables.push(TableDef {
            id: table_id,
            name: table_name,
            display_name: table_display_name,
            range: StableRange {
                start_row: start_row_id,
                start_col: start_col_id,
                end_row: end_row_id,
                end_col: end_col_id,
            },
            header_row_count,
            totals_row_count,
            columns,
            style_info,
            auto_filter,
        });
    }

    Ok(Some(PreservedTableAnchor {
        sheet_id,
        rel_id: rel_id.to_string(),
        zip_path: zip_path.to_string(),
        initial_ref: rect,
        initial_autofilter_ref,
        header_row_count,
        totals_row_count,
        start_row_id,
        end_row_id,
        start_col_id,
        end_col_id,
    }))
}

#[allow(clippy::too_many_arguments)]
fn finalize_workbook_after_sheets<B: AsRef<[u8]>>(
    pkg: &OpcPackage<B>,
    wb: &mut Workbook,
    active_tab: Option<usize>,
    defined_names: Vec<RawDefinedName>,
    wb_decl_idx_to_sheet_id: &[Option<SheetId>],
    regenerated_keys_lower: &HashSet<String>,
    max_total_axis_slots: u64,
    buffered_cache: &mut HashMap<String, Vec<u8>>,
    budget: &mut DecompressionBudget,
    all_formulas: &[DeferredFormula],
    sidecar: &mut RoundtripSidecar,
) -> Result<(), IoError> {
    let map_opc_err = |err: OpcError| match err {
        OpcError::EncryptedEntry(_) => IoError::Encrypted,
        other => IoError::Zip(other),
    };
    if wb.sheets.is_empty() {
        return Err(IoError::InvalidSpreadsheetStructure(
            "workbook contains no valid worksheets".to_string(),
        ));
    }

    if let Some(active_tab) = active_tab {
        if let Some(Some(sid)) = wb_decl_idx_to_sheet_id.get(active_tab) {
            wb.active_sheet = *sid;
        }
    }

    for raw_dn in defined_names {
        let scope = match raw_dn.local_sheet_idx {
            Some(idx) => match wb_decl_idx_to_sheet_id.get(idx).copied().flatten() {
                Some(sid) => Some(sid),
                None => continue,
            },
            None => None,
        };
        if raw_dn.name.eq_ignore_ascii_case("_xlnm.Print_Area") {
            if let Some(sid) = scope {
                if apply_print_area_defined_name(wb, sid, &raw_dn.formula, max_total_axis_slots) {
                    continue;
                }
            }
        } else if raw_dn.name.eq_ignore_ascii_case("_xlnm.Print_Titles") {
            if let Some(sid) = scope {
                if apply_print_titles_defined_name(wb, sid, &raw_dn.formula, max_total_axis_slots) {
                    continue;
                }
            }
        }
        let mut def = DefinedName::new(raw_dn.name, scope, raw_dn.formula);
        def.comment = raw_dn.comment;
        def.hidden = raw_dn.hidden;
        wb.set_defined_name(def);
    }

    let all_keys: Vec<String> = pkg.keys().map(str::to_string).collect();
    for path in all_keys {
        let lower = path.to_ascii_lowercase();
        if regenerated_keys_lower.contains(&lower) {
            continue;
        }
        if lower.starts_with("xl/media/") {
            let entry = if let Some(cached) = buffered_cache.remove(&path) {
                OpcLazyEntry::Raw(cached)
            } else if let Some(lazy) = pkg
                .read_entry_lazy_if_large(&path, LAZY_MEDIA_DEFLATE_THRESHOLD, budget)
                .map_err(map_opc_err)?
            {
                lazy
            } else {
                continue;
            };
            match entry {
                OpcLazyEntry::Raw(data) => {
                    wb.media.insert_raw(path, arc_bytes(data));
                }
                OpcLazyEntry::Deflated {
                    compressed,
                    uncompressed_len,
                    crc32,
                    header_preview,
                    header_preview_len,
                } => {
                    let mime = rspreadsheet_model::MediaMime::detect(
                        &header_preview[..header_preview_len],
                        &path,
                    );
                    wb.media.insert_deflated(
                        path,
                        mime,
                        arc_bytes(compressed),
                        uncompressed_len,
                        crc32,
                    );
                }
            }
            continue;
        }
        let data = if let Some(cached) = buffered_cache.remove(&path) {
            cached
        } else if let Some(unpacked) = pkg
            .read_entry_buffered(&path, budget)
            .map_err(map_opc_err)?
        {
            unpacked
        } else {
            continue;
        };
        wb.unknown_parts
            .raw_zip_entries
            .insert(path, Arc::from(data));
    }
    let _ = all_formulas;
    let sidecar_bytes = encode_roundtrip_sidecar(sidecar)?;
    wb.unknown_parts.raw_zip_entries.insert(
        INTERNAL_ROUNDTRIP_SIDECAR_PATH.to_string(),
        Arc::from(sidecar_bytes),
    );
    super::external_links::validate_external_link_axis_budget(wb, max_total_axis_slots)?;
    Ok(())
}

/// High-level phase reported by [`XlsxStreamLoader::progress`] for UI progress bars.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum XlsxLoadPhase {
    SharedStrings,
    Worksheets,
    Finalizing,
    Done,
}

impl XlsxLoadPhase {
    #[inline]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::SharedStrings => "sharedStrings",
            Self::Worksheets => "worksheets",
            Self::Finalizing => "finalizing",
            Self::Done => "done",
        }
    }
}

#[derive(Clone)]
struct SharedBytes(Arc<Vec<u8>>);

impl AsRef<[u8]> for SharedBytes {
    #[inline]
    fn as_ref(&self) -> &[u8] {
        self.0.as_slice()
    }
}

/// Where a part's XML comes from. One type for both ways of loading, so that the parser below is
/// compiled once: the editor's download has a size limit.
enum XmlSource<'a> {
    Part(Box<BufReader<OpcEntryStream<SharedBytes>>>),
    Borrowed(&'a mut dyn BufRead),
}

impl XmlSource<'_> {
    fn part(stream: OpcEntryStream<SharedBytes>) -> Self {
        Self::Part(Box::new(BufReader::with_capacity(64 * 1024, stream)))
    }

    fn part_ref(&self) -> Option<&OpcEntryStream<SharedBytes>> {
        match self {
            Self::Part(part) => Some(part.get_ref()),
            Self::Borrowed(_) => None,
        }
    }

    fn into_part(self) -> Option<OpcEntryStream<SharedBytes>> {
        match self {
            Self::Part(part) => Some(part.into_inner()),
            Self::Borrowed(_) => None,
        }
    }

    fn take_part_error(&mut self) -> Option<OpcError> {
        match self {
            Self::Part(part) => part.get_mut().take_error(),
            Self::Borrowed(_) => None,
        }
    }
}

impl std::io::Read for XmlSource<'_> {
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::Part(part) => part.read(buf),
            Self::Borrowed(part) => part.read(buf),
        }
    }
}

impl BufRead for XmlSource<'_> {
    #[inline]
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        match self {
            Self::Part(part) => part.fill_buf(),
            Self::Borrowed(part) => part.fill_buf(),
        }
    }

    #[inline]
    fn consume(&mut self, amount: usize) {
        match self {
            Self::Part(part) => part.consume(amount),
            Self::Borrowed(part) => part.consume(amount),
        }
    }
}

struct SstStreamState {
    reader: Reader<XmlSource<'static>>,
    buf: Vec<u8>,
    item_buf: Vec<u8>,
    val_buf: Vec<u8>,
    plain_buf: String,
    raw_t_buf: String,
    /// The reader stands right after `<sst>` or an item, so the next event starts a new one.
    after_item: bool,
}

struct SheetStreamState {
    reader: Reader<XmlSource<'static>>,
    sheet_id: SheetId,
    target_path: String,
    sheet_rels: Vec<OpcRelationship>,
    hyperlink_targets: HashMap<String, String>,
    shared_masters: HashMap<u32, SharedFormulaMaster>,
    pending_slaves: Vec<PendingSharedSlave>,
    raw_merge_refs: Vec<VisualRect>,
    raw_row_breaks: Vec<u32>,
    raw_col_breaks: Vec<u32>,
    root_xmlns: Vec<(String, String)>,
    top_buf: Vec<u8>,
    in_sheet_data: bool,
    next_auto_row: u32,
    scratch: SheetParseScratch,
}

enum StreamLoaderStage {
    SharedStrings(Box<SstStreamState>),
    NextSheet,
    SheetStream(Box<SheetStreamState>),
    Finalize,
    Done,
}

/// Incremental, resumable `.xlsx` loader that processes bounded chunks of `<si>` shared strings
/// and worksheet `<row>` records per [`Self::step`] call while reporting exact streamed-byte
/// progress — keeping browser/WebView UI threads responsive at 60 FPS with zero extra copies.
pub struct XlsxStreamLoader {
    pkg: OpcPackage<SharedBytes>,
    opts: LoadOptions,
    budget: DecompressionBudget,
    buffered_cache: HashMap<String, Vec<u8>>,
    wb_dir: String,
    wb_rels: Vec<OpcRelationship>,
    stylesheet: ParsedStylesheet,
    meta_info: ParsedMetadataInfo,
    parsed_wb: ParsedWorkbookXml,
    regenerated_keys_lower: HashSet<String>,
    sidecar: RoundtripSidecar,
    used_xml_sheet_ids: HashSet<u32>,
    next_fallback_xml_sheet_id: u32,
    wb: Option<Workbook>,
    sst: Vec<InternedSharedString>,
    all_formulas: Vec<DeferredFormula>,
    next_formula_id: u32,
    next_drawing_id: u32,
    wb_decl_idx_to_sheet_id: Vec<Option<SheetId>>,
    next_sheet_decl_idx: usize,
    total_streamed_bytes: u64,
    completed_streamed_bytes: u64,
    stage: StreamLoaderStage,
}

impl XlsxStreamLoader {
    /// Validates headers, opens the ZIP Central Directory, parses workbook metadata/styles, and
    /// prepares incremental streaming of `sharedStrings.xml` and every worksheet part.
    pub fn start(bytes: Vec<u8>, opts: LoadOptions) -> Result<Self, IoError> {
        if bytes.is_empty() {
            return Err(IoError::EmptyInput);
        }
        match detect_format_magic(&bytes) {
            SpreadsheetFileFormat::Xlsx => {}
            SpreadsheetFileFormat::Xls => {
                if contains_ole2_encrypted_package(&bytes) {
                    return Err(IoError::Encrypted);
                }
                return Err(IoError::FormatMismatch {
                    expected: "XLSX (OPC ZIP)",
                    detected: SpreadsheetFileFormat::Xls,
                });
            }
            SpreadsheetFileFormat::Csv => {
                return Err(IoError::FormatMismatch {
                    expected: "XLSX (OPC ZIP)",
                    detected: SpreadsheetFileFormat::Csv,
                });
            }
        }

        let pkg = match OpcPackage::open(SharedBytes(Arc::new(bytes))) {
            Ok(p) => p,
            Err(OpcError::EncryptedEntry(_)) => return Err(IoError::Encrypted),
            Err(other) => return Err(IoError::Zip(other)),
        };

        let (max_buffered, max_streamed, max_combined) = opts.effective_budget_limits();
        let mut budget = DecompressionBudget::new_split(max_buffered, max_streamed, max_combined);
        let mut buffered_cache: HashMap<String, Vec<u8>> = HashMap::new();
        let map_opc_err = |err: OpcError| match err {
            OpcError::EncryptedEntry(_) => IoError::Encrypted,
            other => IoError::Zip(other),
        };
        let read_part = |path: &str,
                         cache: &mut HashMap<String, Vec<u8>>,
                         budget: &mut DecompressionBudget|
         -> Result<Option<Vec<u8>>, IoError> {
            let Some(canon) = pkg.resolve_key(path) else {
                return Ok(None);
            };
            if let Some(existing) = cache.get(canon) {
                return Ok(Some(existing.clone()));
            }
            let Some(data) = pkg
                .read_entry_buffered(canon, budget)
                .map_err(map_opc_err)?
            else {
                return Ok(None);
            };
            cache.insert(canon.to_string(), data.clone());
            Ok(Some(data))
        };

        let workbook_path = find_workbook_part_path_lazy(&pkg, &mut buffered_cache, &mut budget)?;
        let wb_dir = parent_dir(&workbook_path);
        let wb_rels_path = rels_path_for(&workbook_path);

        let workbook_xml = read_part(&workbook_path, &mut buffered_cache, &mut budget)?
            .ok_or_else(|| IoError::MissingRequiredPart(workbook_path.clone()))?;
        let wb_rels: Vec<OpcRelationship> =
            match read_part(&wb_rels_path, &mut buffered_cache, &mut budget)? {
                Some(raw) => parse_rels_xml(&raw)?,
                None => Vec::new(),
            };

        let theme_path =
            find_rel_target(&wb_rels, &wb_dir, &[REL_TYPE_THEME, REL_TYPE_THEME_STRICT])
                .unwrap_or_else(|| join_dir(&wb_dir, "theme/theme1.xml"));
        let styles_path = find_rel_target(
            &wb_rels,
            &wb_dir,
            &[REL_TYPE_STYLES, REL_TYPE_STYLES_STRICT],
        )
        .unwrap_or_else(|| join_dir(&wb_dir, "styles.xml"));
        let sst_path = find_rel_target(
            &wb_rels,
            &wb_dir,
            &[REL_TYPE_SHARED_STRINGS, REL_TYPE_SHARED_STRINGS_STRICT],
        )
        .unwrap_or_else(|| join_dir(&wb_dir, "sharedStrings.xml"));
        let metadata_path = find_rel_target(&wb_rels, &wb_dir, &[REL_TYPE_SHEET_METADATA])
            .unwrap_or_else(|| join_dir(&wb_dir, "metadata.xml"));

        let mut wb = Workbook::empty();
        let palette = match read_part(&theme_path, &mut buffered_cache, &mut budget)? {
            Some(raw) => ColorPalette::from_theme_xml(&raw),
            None => ColorPalette::default(),
        };
        let stylesheet = match read_part(&styles_path, &mut buffered_cache, &mut budget)? {
            Some(raw) => parse_styles_xml(&raw, palette, &mut wb.styles)?,
            None => ParsedStylesheet {
                palette,
                ..ParsedStylesheet::default()
            },
        };
        let meta_info: ParsedMetadataInfo =
            match read_part(&metadata_path, &mut buffered_cache, &mut budget)? {
                Some(raw) => {
                    let mut info = parse_metadata_xml(&raw)?;
                    let rv_path = find_rel_target_by_suffix(&wb_rels, &wb_dir, "/rdRichValue")
                        .unwrap_or_else(|| join_dir(&wb_dir, "richData/rdrichvalue.xml"));
                    let struct_path =
                        find_rel_target_by_suffix(&wb_rels, &wb_dir, "/rdRichValueStructure")
                            .unwrap_or_else(|| {
                                join_dir(&wb_dir, "richData/rdrichvaluestructure.xml")
                            });
                    if let (Some(rv_raw), Some(st_raw)) = (
                        read_part(&rv_path, &mut buffered_cache, &mut budget)?,
                        read_part(&struct_path, &mut buffered_cache, &mut budget)?,
                    ) {
                        info.rich_value_errors = parse_rich_value_errors(&raw, &rv_raw, &st_raw)?;
                    }
                    info
                }
                None => ParsedMetadataInfo::default(),
            };
        let parsed_wb = parse_workbook_xml(&workbook_xml)?;
        wb.date_system_1904 = parsed_wb.date1904;
        wb.unknown_parts.workbook_ext_lst = parsed_wb.ext_lst.clone();

        if let Some(ct) = read_part("[Content_Types].xml", &mut buffered_cache, &mut budget)? {
            wb.unknown_parts.preserved_content_types = ct;
        }
        if let Some(wrels) = read_part(&wb_rels_path, &mut buffered_cache, &mut budget)? {
            wb.unknown_parts.preserved_workbook_rels = wrels;
        }

        // Pre-validate declared budget & compute exact total streamed XML bytes for real progress.
        let mut streamed_keys_lower: HashSet<String> = HashSet::new();
        let mut total_streamed_bytes: u64 = 0;
        if let Some(k) = pkg.resolve_key(&sst_path) {
            streamed_keys_lower.insert(k.to_ascii_lowercase());
            total_streamed_bytes =
                total_streamed_bytes.saturating_add(pkg.declared_uncomp_size(k).unwrap_or(0));
        }
        for decl in &parsed_wb.sheets {
            if let Some(rel) = wb_rels.iter().find(|r| r.id == decl.rel_id) {
                if rel.rel_type == REL_TYPE_WORKSHEET || rel.rel_type == REL_TYPE_WORKSHEET_STRICT
                {
                    let target = resolve_opc_target(&wb_dir, &rel.target);
                    if let Some(k) = pkg.resolve_key(&target) {
                        streamed_keys_lower.insert(k.to_ascii_lowercase());
                        total_streamed_bytes = total_streamed_bytes
                            .saturating_add(pkg.declared_uncomp_size(k).unwrap_or(0));
                    }
                }
            }
        }
        pkg.validate_declared_budget_split(
            max_buffered,
            max_streamed,
            max_combined,
            &streamed_keys_lower,
        )
        .map_err(map_opc_err)?;

        let mut regenerated_keys_lower: HashSet<String> = HashSet::new();
        if let Some(k) = pkg.resolve_key(&styles_path) {
            regenerated_keys_lower.insert(k.to_ascii_lowercase());
        }
        if let Some(k) = pkg.resolve_key(&sst_path) {
            regenerated_keys_lower.insert(k.to_ascii_lowercase());
        }

        let xf0_style_id = stylesheet
            .xf_to_style_id
            .first()
            .copied()
            .filter(|&sid| sid != StyleId::DEFAULT);
        let xf0_style = xf0_style_id.and_then(|sid| wb.styles.resolve(sid).cloned());
        let sidecar = RoundtripSidecar {
            orig_wb_path: Some(workbook_path),
            xf0_style_id,
            xf0_style,
            tabs: Vec::with_capacity(parsed_wb.sheets.len()),
            cell_meta: Vec::new(),
            sheet_protections: Vec::new(),
            external_ref_rids: parsed_wb.external_ref_rids.clone(),
            tables: Vec::new(),
            unsupported: UnsupportedContentReport::default(),
        };
        let used_xml_sheet_ids: HashSet<u32> = parsed_wb
            .sheets
            .iter()
            .filter_map(|d| d.xml_sheet_id.filter(|&id| id > 0))
            .collect();

        let stage = match pkg.stream_entry(&sst_path, &budget).map_err(map_opc_err)? {
            Some(stream) => {
                let mut reader = Reader::from_reader(XmlSource::part(stream));
                reader.config_mut().trim_text(false);
                StreamLoaderStage::SharedStrings(Box::new(SstStreamState {
                    reader,
                    buf: Vec::with_capacity(256),
                    item_buf: Vec::with_capacity(256),
                    val_buf: Vec::with_capacity(256),
                    plain_buf: String::with_capacity(128),
                    raw_t_buf: String::with_capacity(128),
                    after_item: false,
                }))
            }
            None => StreamLoaderStage::NextSheet,
        };

        let sheet_cap = parsed_wb.sheets.len();
        Ok(Self {
            pkg,
            opts,
            budget,
            buffered_cache,
            wb_dir,
            wb_rels,
            stylesheet,
            meta_info,
            parsed_wb,
            regenerated_keys_lower,
            sidecar,
            used_xml_sheet_ids,
            next_fallback_xml_sheet_id: 1,
            wb: Some(wb),
            sst: Vec::new(),
            all_formulas: Vec::new(),
            next_formula_id: 0,
            next_drawing_id: 1,
            wb_decl_idx_to_sheet_id: Vec::with_capacity(sheet_cap),
            next_sheet_decl_idx: 0,
            total_streamed_bytes: total_streamed_bytes.max(1),
            completed_streamed_bytes: 0,
            stage,
        })
    }

    /// Returns `(processed_uncomp_bytes, total_streamed_uncomp_bytes, phase)`.
    pub fn progress(&self) -> (u64, u64, XlsxLoadPhase) {
        let (in_flight, phase) = match &self.stage {
            StreamLoaderStage::SharedStrings(st) => (
                st.reader
                    .get_ref()
                    .part_ref()
                    .map_or(0, OpcEntryStream::emitted_bytes),
                XlsxLoadPhase::SharedStrings,
            ),
            StreamLoaderStage::NextSheet => (0, XlsxLoadPhase::Worksheets),
            StreamLoaderStage::SheetStream(st) => (
                st.reader
                    .get_ref()
                    .part_ref()
                    .map_or(0, OpcEntryStream::emitted_bytes),
                XlsxLoadPhase::Worksheets,
            ),
            StreamLoaderStage::Finalize => (0, XlsxLoadPhase::Finalizing),
            StreamLoaderStage::Done => (0, XlsxLoadPhase::Done),
        };
        let done_bytes = self
            .completed_streamed_bytes
            .saturating_add(in_flight)
            .min(self.total_streamed_bytes);
        (done_bytes, self.total_streamed_bytes, phase)
    }

    /// Processes up to `max_items` `<si>` shared strings or worksheet `<row>` records.
    /// Returns `Ok(true)` once the workbook is completely parsed and ready for [`Self::finish`].
    pub fn step(&mut self, max_items: usize) -> Result<bool, IoError> {
        let budget_items = max_items.max(1);
        let map_opc_err = |err: OpcError| match err {
            OpcError::EncryptedEntry(_) => IoError::Encrypted,
            other => IoError::Zip(other),
        };

        let mut remaining = budget_items;
        while remaining > 0 {
            match &mut self.stage {
                StreamLoaderStage::Done => return Ok(true),
                StreamLoaderStage::SharedStrings(st) => {
                    let Some(wb) = self.wb.as_mut() else {
                        return Err(IoError::InvalidSpreadsheetStructure(
                            "loader already finalized".to_string(),
                        ));
                    };
                    let mut reached_eof = false;
                    while remaining > 0 {
                        if st.after_item {
                            let taken = take_plain_shared_strings(
                                &mut st.reader,
                                wb,
                                remaining,
                                &mut self.sst,
                            )?;
                            remaining -= taken;
                            if remaining == 0 {
                                break;
                            }
                        }
                        st.after_item = false;
                        st.buf.clear();
                        match st
                            .reader
                            .read_event_into(&mut st.buf)
                            .map_err(|e| IoError::Xml(e.to_string()))?
                        {
                            Event::Start(e) if e.local_name().as_ref() == "si" => {
                                let runs = parse_string_item_into(
                                    &mut st.reader,
                                    &self.stylesheet.palette,
                                    "si",
                                    &mut st.item_buf,
                                    &mut st.val_buf,
                                    &mut st.plain_buf,
                                    &mut st.raw_t_buf,
                                )?;
                                let sid = wb
                                    .strings
                                    .try_intern(&st.plain_buf)
                                    .map_err(|e| IoError::Model(e.to_string()))?;
                                self.sst.push(InternedSharedString { sid, runs });
                                st.after_item = true;
                                remaining = remaining.saturating_sub(1);
                            }
                            Event::Empty(e) if e.local_name().as_ref() == "si" => {
                                let sid = wb
                                    .strings
                                    .try_intern("")
                                    .map_err(|e| IoError::Model(e.to_string()))?;
                                self.sst.push(InternedSharedString { sid, runs: None });
                                remaining = remaining.saturating_sub(1);
                            }
                            Event::Start(e) if e.local_name().as_ref() == "sst" => {
                                st.after_item = true;
                            }
                            Event::Eof => {
                                reached_eof = true;
                                break;
                            }
                            _ => {}
                        }
                    }
                    if reached_eof {
                        let prev = std::mem::replace(&mut self.stage, StreamLoaderStage::NextSheet);
                        if let StreamLoaderStage::SharedStrings(st_owned) = prev {
                            let Some(mut stream) = st_owned.reader.into_inner().into_part() else {
                                unreachable!("the loader reads package parts");
                            };
                            if let Some(opc_err) = stream.take_error() {
                                return Err(map_opc_err(opc_err));
                            }
                            stream.finish().map_err(map_opc_err)?;
                            let (uncomp, comp) = stream.byte_counts();
                            self.budget.record_streamed(uncomp, comp);
                            self.completed_streamed_bytes =
                                self.completed_streamed_bytes.saturating_add(uncomp);
                        }
                    } else if let Some(opc_err) = st.reader.get_mut().take_part_error() {
                        return Err(map_opc_err(opc_err));
                    }
                }
                StreamLoaderStage::NextSheet => {
                    if self.next_sheet_decl_idx >= self.parsed_wb.sheets.len() {
                        self.stage = StreamLoaderStage::Finalize;
                        continue;
                    }
                    let decl = self.parsed_wb.sheets[self.next_sheet_decl_idx].clone();
                    self.next_sheet_decl_idx += 1;

                    let xml_sheet_id = match decl.xml_sheet_id.filter(|&id| id > 0) {
                        Some(id) => id,
                        None => {
                            while self
                                .used_xml_sheet_ids
                                .contains(&self.next_fallback_xml_sheet_id)
                            {
                                self.next_fallback_xml_sheet_id =
                                    self.next_fallback_xml_sheet_id.saturating_add(1);
                            }
                            let id = self.next_fallback_xml_sheet_id;
                            self.used_xml_sheet_ids.insert(id);
                            id
                        }
                    };

                    let Some(rel) = self
                        .wb_rels
                        .iter()
                        .find(|r| r.id == decl.rel_id)
                        .cloned()
                    else {
                        self.wb_decl_idx_to_sheet_id.push(None);
                        continue;
                    };
                    if rel.rel_type != REL_TYPE_WORKSHEET
                        && rel.rel_type != REL_TYPE_WORKSHEET_STRICT
                    {
                        self.sidecar.tabs.push(PreservedWorkbookTab::NonWorksheet {
                            name: decl.name,
                            xml_sheet_id,
                            state: decl.raw_state,
                            rel_id: decl.rel_id,
                        });
                        self.wb_decl_idx_to_sheet_id.push(None);
                        continue;
                    }

                    let target_path = resolve_opc_target(&self.wb_dir, &rel.target);
                    let Some(actual_key) =
                        self.pkg.resolve_key(&target_path).map(str::to_string)
                    else {
                        return Err(IoError::MissingRequiredPart(target_path));
                    };
                    self.regenerated_keys_lower
                        .insert(actual_key.to_ascii_lowercase());

                    let rel_target_from_xl = if self.wb_dir.eq_ignore_ascii_case("xl") {
                        rel.target.clone()
                    } else if let Some(sub) = target_path.strip_prefix("xl/") {
                        sub.to_string()
                    } else {
                        format!("/{target_path}")
                    };

                    let sheet_rels_path = rels_path_for(&target_path);
                    let sheet_rels = if let Some(canon) = self.pkg.resolve_key(&sheet_rels_path) {
                        let raw = if let Some(existing) = self.buffered_cache.get(canon) {
                            existing.clone()
                        } else if let Some(data) = self
                            .pkg
                            .read_entry_buffered(canon, &mut self.budget)
                            .map_err(map_opc_err)?
                        {
                            self.buffered_cache.insert(canon.to_string(), data.clone());
                            data
                        } else {
                            Vec::new()
                        };
                        if raw.is_empty() {
                            Vec::new()
                        } else {
                            parse_rels_xml(&raw)?
                        }
                    } else {
                        Vec::new()
                    };

                    let Some(wb) = self.wb.as_mut() else {
                        return Err(IoError::InvalidSpreadsheetStructure(
                            "loader already finalized".to_string(),
                        ));
                    };
                    let safe_name = make_unique_valid_sheet_name(&decl.name, wb);
                    let sid = wb
                        .add_sheet(safe_name)
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    if let Some(sh) = wb.sheet_mut(sid) {
                        sh.visible = decl.visibility;
                    }
                    self.sidecar.tabs.push(PreservedWorkbookTab::Worksheet {
                        model_sheet_id: sid,
                        xml_sheet_id,
                        rel_id: decl.rel_id,
                        rel_target: rel_target_from_xl,
                        zip_path: target_path.clone(),
                    });

                    let Some(sheet_stream) = self
                        .pkg
                        .stream_entry(&actual_key, &self.budget)
                        .map_err(map_opc_err)?
                    else {
                        return Err(IoError::MissingRequiredPart(target_path));
                    };
                    let mut reader = Reader::from_reader(XmlSource::part(sheet_stream));
                    reader.config_mut().trim_text(false);
                    let hyperlink_targets: HashMap<String, String> = sheet_rels
                        .iter()
                        .filter(|r| r.rel_type == REL_TYPE_HYPERLINK)
                        .map(|r| (r.id.clone(), r.target.clone()))
                        .collect();

                    self.stage = StreamLoaderStage::SheetStream(Box::new(SheetStreamState {
                        reader,
                        sheet_id: sid,
                        target_path,
                        sheet_rels,
                        hyperlink_targets,
                        shared_masters: HashMap::new(),
                        pending_slaves: Vec::new(),
                        raw_merge_refs: Vec::new(),
                        raw_row_breaks: Vec::new(),
                        raw_col_breaks: Vec::new(),
                        root_xmlns: Vec::new(),
                        top_buf: Vec::with_capacity(256),
                        in_sheet_data: false,
                        next_auto_row: 0,
                        scratch: SheetParseScratch::new(),
                    }));
                }
                StreamLoaderStage::SheetStream(st) => {
                    let Some(wb) = self.wb.as_mut() else {
                        return Err(IoError::InvalidSpreadsheetStructure(
                            "loader already finalized".to_string(),
                        ));
                    };
                    let mut reached_eof = false;
                    while remaining > 0 {
                        if st.in_sheet_data {
                            st.scratch.row_buf.clear();
                            match st
                                .reader
                                .read_event_into(&mut st.scratch.row_buf)
                                .map_err(|e| IoError::Xml(e.to_string()))?
                            {
                                Event::Start(e) if e.local_name().as_ref() == "row" => {
                                    let v_row = parse_row_start_and_metrics(
                                        &e,
                                        st.next_auto_row,
                                        wb,
                                        st.sheet_id,
                                        self.opts.effective_max_total_axis_slots(),
                                    )?;
                                    st.next_auto_row = v_row.saturating_add(1);
                                    st.scratch.row_cells.clear();
                                    parse_row_cells(
                                        &mut st.reader,
                                        wb,
                                        v_row,
                                        &self.sst,
                                        &self.stylesheet,
                                        &self.meta_info,
                                        &mut st.scratch,
                                    )?;
                                    commit_worksheet_row(
                                        wb,
                                        st.sheet_id,
                                        v_row,
                                        &mut st.scratch.row_cells,
                                        &self.opts,
                                        &mut st.shared_masters,
                                        &mut st.pending_slaves,
                                        &mut self.next_formula_id,
                                        &mut self.all_formulas,
                                        &mut self.sidecar.cell_meta,
                                        &mut st.scratch.dense_nums,
                                        &mut st.scratch.opt_dense_nums,
                                        &mut st.scratch.dense_styles,
                                        &mut st.scratch.bulk_cells,
                                    )?;
                                    remaining = remaining.saturating_sub(1);
                                }
                                Event::Empty(e) if e.local_name().as_ref() == "row" => {
                                    let v_row = parse_row_start_and_metrics(
                                        &e,
                                        st.next_auto_row,
                                        wb,
                                        st.sheet_id,
                                        self.opts.effective_max_total_axis_slots(),
                                    )?;
                                    st.next_auto_row = v_row.saturating_add(1);
                                    remaining = remaining.saturating_sub(1);
                                }
                                Event::End(e) if e.local_name().as_ref() == "sheetData" => {
                                    st.in_sheet_data = false;
                                }
                                Event::Eof => {
                                    st.in_sheet_data = false;
                                    reached_eof = true;
                                    break;
                                }
                                _ => {}
                            }
                        } else {
                            st.top_buf.clear();
                            match st
                                .reader
                                .read_event_into(&mut st.top_buf)
                                .map_err(|e| IoError::Xml(e.to_string()))?
                            {
                                Event::Start(e) => match e.local_name().as_ref() {
                                    "worksheet" => {
                                        extract_xmlns_bindings(&e, &mut st.root_xmlns)?;
                                    }
                                    "sheetPr" => parse_sheet_pr(
                                        &mut st.reader,
                                        wb,
                                        st.sheet_id,
                                        &self.stylesheet.palette,
                                    )?,
                                    "dimension" => skip_element(&mut st.reader, &e)?,
                                    "sheetViews" => {
                                        parse_sheet_views(&mut st.reader, wb, st.sheet_id)?
                                    }
                                    "sheetFormatPr" => {
                                        apply_sheet_format_pr(&e, wb, st.sheet_id)?;
                                        skip_element(&mut st.reader, &e)?;
                                    }
                                    "cols" => parse_cols_section(
                                        &mut st.reader,
                                        wb,
                                        st.sheet_id,
                                        self.opts.effective_max_total_axis_slots(),
                                    )?,
                                    "sheetData" => {
                                        st.in_sheet_data = true;
                                        st.next_auto_row = 0;
                                    }
                                    "mergeCells" => parse_merge_cells_section(
                                        &mut st.reader,
                                        &mut st.raw_merge_refs,
                                    )?,
                                    "autoFilter" => parse_auto_filter_section(
                                        &mut st.reader,
                                        &e,
                                        wb,
                                        st.sheet_id,
                                        &self.stylesheet.dxfs,
                                        self.opts.effective_max_total_axis_slots(),
                                    )?,
                                    "dataValidations" => parse_data_validations_section(
                                        &mut st.reader,
                                        wb,
                                        st.sheet_id,
                                        self.opts.effective_max_total_axis_slots(),
                                    )?,
                                    "conditionalFormatting" => {
                                        parse_conditional_formatting_section(
                                            &mut st.reader,
                                            &e,
                                            wb,
                                            st.sheet_id,
                                            &self.stylesheet,
                                            self.opts.effective_max_total_axis_slots(),
                                        )?
                                    }
                                    "hyperlinks" => {
                                        let h_ref: HashMap<&str, &str> = st
                                            .hyperlink_targets
                                            .iter()
                                            .map(|(k, v)| (k.as_str(), v.as_str()))
                                            .collect();
                                        parse_hyperlinks_section(
                                            &mut st.reader,
                                            wb,
                                            st.sheet_id,
                                            &h_ref,
                                            self.opts.effective_max_total_axis_slots(),
                                        )?;
                                    }
                                    "printOptions" => {
                                        apply_print_options(&e, wb, st.sheet_id)?;
                                        skip_element(&mut st.reader, &e)?;
                                    }
                                    "pageMargins" => {
                                        apply_page_margins(&e, wb, st.sheet_id)?;
                                        skip_element(&mut st.reader, &e)?;
                                    }
                                    "pageSetup" => {
                                        apply_page_setup_tag(&e, wb, st.sheet_id)?;
                                        skip_element(&mut st.reader, &e)?;
                                    }
                                    "headerFooter" => {
                                        parse_header_footer_section(&mut st.reader, &e, wb, st.sheet_id)?
                                    }
                                    "rowBreaks" => parse_breaks_section(
                                        &mut st.reader,
                                        "rowBreaks",
                                        &mut st.raw_row_breaks,
                                    )?,
                                    "colBreaks" => parse_breaks_section(
                                        &mut st.reader,
                                        "colBreaks",
                                        &mut st.raw_col_breaks,
                                    )?,
                                    "sheetProtection" => {
                                        let raw = capture_raw_element_with_ns(
                                            &mut st.reader,
                                            &e,
                                            false,
                                            &st.root_xmlns,
                                        )?;
                                        if let Ok(xml_str) = String::from_utf8(raw) {
                                            record_sheet_protection(
                                                &mut self.sidecar.sheet_protections,
                                                st.sheet_id,
                                                xml_str,
                                            );
                                        }
                                    }
                                    "controls" | "oleObjects" | "AlternateContent" => {
                                        let mut prot_xml: Option<String> = None;
                                        let mut controls = 0u32;
                                        let mut ole_objects = 0u32;
                                        scan_unsupported_worksheet_section(
                                            &mut st.reader,
                                            e.local_name().as_ref(),
                                            &st.root_xmlns,
                                            &mut prot_xml,
                                            &mut controls,
                                            &mut ole_objects,
                                        )?;
                                        if let Some(xml_str) = prot_xml {
                                            record_sheet_protection(
                                                &mut self.sidecar.sheet_protections,
                                                st.sheet_id,
                                                xml_str,
                                            );
                                        }
                                        if let Some(sh) = wb.sheet(st.sheet_id) {
                                            self.sidecar
                                                .unsupported
                                                .record_controls(&sh.name, controls);
                                            self.sidecar
                                                .unsupported
                                                .record_ole_objects(&sh.name, ole_objects);
                                        }
                                    }
                                    "extLst" => {
                                        let raw = capture_raw_element_with_ns(
                                            &mut st.reader,
                                            &e,
                                            false,
                                            &st.root_xmlns,
                                        )?;
                                        let raw = take_ext_data_validations(
                                            raw,
                                            wb,
                                            st.sheet_id,
                                            self.opts.effective_max_total_axis_slots(),
                                        )?;
                                        let raw = match raw {
                                            Some(bytes) => {
                                                crate::xlsx::x14_cf::take_ext_conditional_formattings(
                                                    bytes,
                                                    wb,
                                                    st.sheet_id,
                                                    &self.stylesheet.palette,
                                                )?
                                            }
                                            None => None,
                                        };
                                        sheet_mut_or_err(wb, st.sheet_id)?.raw_ext_lst = raw;
                                    }
                                    _ => skip_element(&mut st.reader, &e)?,
                                },
                                Event::Empty(e) => match e.local_name().as_ref() {
                                    "dimension" => {}
                                    "sheetFormatPr" => apply_sheet_format_pr(&e, wb, st.sheet_id)?,
                                    "sheetProtection" => {
                                        let raw = capture_raw_element_with_ns(
                                            &mut st.reader,
                                            &e,
                                            true,
                                            &st.root_xmlns,
                                        )?;
                                        if let Ok(xml_str) = String::from_utf8(raw) {
                                            record_sheet_protection(
                                                &mut self.sidecar.sheet_protections,
                                                st.sheet_id,
                                                xml_str,
                                            );
                                        }
                                    }
                                    "autoFilter" => apply_empty_auto_filter(
                                        &e,
                                        wb,
                                        st.sheet_id,
                                        self.opts.effective_max_total_axis_slots(),
                                    )?,
                                    "printOptions" => apply_print_options(&e, wb, st.sheet_id)?,
                                    "pageMargins" => apply_page_margins(&e, wb, st.sheet_id)?,
                                    "pageSetup" => apply_page_setup_tag(&e, wb, st.sheet_id)?,
                                    "extLst" => {
                                        let raw = capture_raw_element_with_ns(
                                            &mut st.reader,
                                            &e,
                                            true,
                                            &st.root_xmlns,
                                        )?;
                                        sheet_mut_or_err(wb, st.sheet_id)?.raw_ext_lst = Some(raw);
                                    }
                                    _ => {}
                                },
                                Event::Eof => {
                                    reached_eof = true;
                                    break;
                                }
                                _ => {}
                            }
                        }
                    }
                    if reached_eof {
                        let prev = std::mem::replace(&mut self.stage, StreamLoaderStage::NextSheet);
                        if let StreamLoaderStage::SheetStream(st_owned) = prev {
                            let Some(mut stream) = st_owned.reader.into_inner().into_part() else {
                                unreachable!("the loader reads package parts");
                            };
                            if let Some(opc_err) = stream.take_error() {
                                return Err(map_opc_err(opc_err));
                            }
                            stream.finish().map_err(map_opc_err)?;
                            let (uncomp, comp) = stream.byte_counts();
                            self.budget.record_streamed(uncomp, comp);
                            self.completed_streamed_bytes =
                                self.completed_streamed_bytes.saturating_add(uncomp);

                            finalize_worksheet_post_xml(
                                wb,
                                st_owned.sheet_id,
                                &self.opts,
                                &st_owned.shared_masters,
                                st_owned.pending_slaves,
                                &mut self.next_formula_id,
                                &mut self.all_formulas,
                                st_owned.raw_merge_refs,
                                st_owned.raw_row_breaks,
                                st_owned.raw_col_breaks,
                            )?;
                            load_sheet_comments_and_drawings(
                                &self.pkg,
                                &st_owned.target_path,
                                &st_owned.sheet_rels,
                                &self.stylesheet.palette,
                                wb,
                                st_owned.sheet_id,
                                self.opts.effective_max_total_axis_slots(),
                                &mut self.buffered_cache,
                                &mut self.budget,
                                &mut self.regenerated_keys_lower,
                                &mut self.next_drawing_id,
                                &mut self.sidecar.tables,
                            )?;
                            self.wb_decl_idx_to_sheet_id.push(Some(st_owned.sheet_id));
                        }
                    } else if let Some(opc_err) = st.reader.get_mut().take_part_error() {
                        return Err(map_opc_err(opc_err));
                    }
                }
                StreamLoaderStage::Finalize => {
                    let Some(wb) = self.wb.as_mut() else {
                        return Err(IoError::InvalidSpreadsheetStructure(
                            "loader already finalized".to_string(),
                        ));
                    };
                    let defined_names = std::mem::take(&mut self.parsed_wb.defined_names);
                    finalize_workbook_after_sheets(
                        &self.pkg,
                        wb,
                        self.parsed_wb.active_tab,
                        defined_names,
                        &self.wb_decl_idx_to_sheet_id,
                        &self.regenerated_keys_lower,
                        self.opts.effective_max_total_axis_slots(),
                        &mut self.buffered_cache,
                        &mut self.budget,
                        &self.all_formulas,
                        &mut self.sidecar,
                    )?;
                    self.stage = StreamLoaderStage::Done;
                    return Ok(true);
                }
            }
        }

        Ok(matches!(self.stage, StreamLoaderStage::Done))
    }

    /// Consumes a completed loader (advancing to completion if not already finished) and returns
    /// the parsed `(Workbook, Vec<DeferredFormula>)`.
    pub fn finish(mut self) -> Result<(Workbook, Vec<DeferredFormula>), IoError> {
        while !matches!(self.stage, StreamLoaderStage::Done) {
            self.step(8_192)?;
        }
        let wb = self.wb.take().ok_or_else(|| {
            IoError::InvalidSpreadsheetStructure("loader already finalized".to_string())
        })?;
        Ok((wb, self.all_formulas))
    }
}

fn find_workbook_part_path_lazy<B: AsRef<[u8]>>(
    pkg: &OpcPackage<B>,
    cache: &mut HashMap<String, Vec<u8>>,
    budget: &mut DecompressionBudget,
) -> Result<String, IoError> {
    if let Some(canon) = pkg.resolve_key("_rels/.rels") {
        let root_rels_raw = if let Some(existing) = cache.get(canon) {
            existing.clone()
        } else {
            let data = pkg
                .read_entry_buffered(canon, budget)
                .map_err(|e| match e {
                    OpcError::EncryptedEntry(_) => IoError::Encrypted,
                    other => IoError::Zip(other),
                })?
                .unwrap_or_default();
            cache.insert(canon.to_string(), data.clone());
            data
        };
        let rels = parse_rels_xml(&root_rels_raw)?;
        for r in &rels {
            if r.rel_type == REL_TYPE_OFFICE_DOCUMENT
                || r.rel_type == REL_TYPE_OFFICE_DOCUMENT_STRICT
            {
                return Ok(resolve_opc_target("", &r.target));
            }
        }
    }
    if pkg.contains("xl/workbook.xml") {
        return Ok("xl/workbook.xml".to_string());
    }
    Err(IoError::MissingRequiredPart("xl/workbook.xml".to_string()))
}

fn find_rel_target(rels: &[OpcRelationship], base_dir: &str, types: &[&str]) -> Option<String> {
    rels.iter()
        .find(|r| types.contains(&r.rel_type.as_str()))
        .map(|r| resolve_opc_target(base_dir, &r.target))
}

pub(crate) fn parent_dir(path: &str) -> String {
    match path.rfind('/') {
        Some(idx) => path[..idx].to_string(),
        None => String::new(),
    }
}

pub(crate) fn join_dir(dir: &str, sub: &str) -> String {
    if dir.is_empty() {
        sub.to_string()
    } else {
        format!("{dir}/{sub}")
    }
}

pub(crate) fn rels_path_for(part_path: &str) -> String {
    match part_path.rfind('/') {
        Some(idx) => {
            let dir = &part_path[..idx];
            let file = &part_path[idx + 1..];
            format!("{dir}/_rels/{file}.rels")
        }
        None => format!("_rels/{part_path}.rels"),
    }
}

#[inline]
fn sheet_mut_or_err(wb: &mut Workbook, sheet_id: SheetId) -> Result<&mut SheetStore, IoError> {
    wb.sheet_mut(sheet_id)
        .ok_or_else(|| IoError::Model(format!("worksheet SheetId({}) missing", sheet_id.0)))
}

struct ParsedWorkbookXml {
    date1904: bool,
    active_tab: Option<usize>,
    sheets: Vec<WorkbookSheetDecl>,
    external_ref_rids: Vec<String>,
    defined_names: Vec<RawDefinedName>,
    ext_lst: Option<Vec<u8>>,
}

pub(crate) fn parse_workbook_sheet_decls_and_ext_refs(
    bytes: &[u8],
) -> Result<(Vec<WorkbookSheetDecl>, Vec<String>), IoError> {
    let parsed = parse_workbook_xml(bytes)?;
    Ok((parsed.sheets, parsed.external_ref_rids))
}

fn parse_workbook_xml(bytes: &[u8]) -> Result<ParsedWorkbookXml, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);

    let mut date1904 = false;
    let mut active_tab = None;
    let mut sheets = Vec::new();
    let mut external_ref_rids = Vec::new();
    let mut defined_names = Vec::new();
    let mut ext_lst = None;
    let mut root_xmlns: Vec<(String, String)> = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "workbook" => {
                    extract_xmlns_bindings(&e, &mut root_xmlns)?;
                }
                "workbookPr" => {
                    if let Some(d) = attr_local(&e, "date1904")? {
                        date1904 = parse_xml_bool(&d);
                    }
                    skip_element(&mut reader, &e)?;
                }
                "workbookView" => {
                    if let Some(at) = attr_local(&e, "activeTab")? {
                        active_tab = at.trim().parse::<usize>().ok();
                    }
                    skip_element(&mut reader, &e)?;
                }
                "sheet" => {
                    if let Some(decl) = extract_sheet_decl(&e)? {
                        sheets.push(decl);
                    }
                    skip_element(&mut reader, &e)?;
                }
                "externalReference" => {
                    if let Some(rid) = attr_exact(&e, "r:id")?.or(attr_local(&e, "id")?) {
                        if !rid.is_empty() {
                            external_ref_rids.push(rid);
                        }
                    }
                    skip_element(&mut reader, &e)?;
                }
                "definedName" => {
                    let name = attr_local(&e, "name")?.unwrap_or_default();
                    let local_sheet_idx = attr_local(&e, "localSheetId")?
                        .and_then(|s| s.trim().parse::<usize>().ok());
                    let comment = attr_local(&e, "comment")?;
                    let hidden = attr_local(&e, "hidden")?
                        .as_deref()
                        .map(parse_xml_bool)
                        .unwrap_or(false);
                    let raw_f = read_element_text(&mut reader, &e)?;
                    let formula = strip_openxml_formula_prefixes(raw_f.trim());
                    if !name.is_empty() && !formula.is_empty() {
                        defined_names.push(RawDefinedName {
                            name,
                            local_sheet_idx,
                            formula,
                            comment,
                            hidden,
                        });
                    }
                }
                "extLst" => {
                    ext_lst = Some(capture_raw_element_with_ns(
                        &mut reader,
                        &e,
                        false,
                        &root_xmlns,
                    )?);
                }
                _ => {}
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "workbookPr" => {
                    if let Some(d) = attr_local(&e, "date1904")? {
                        date1904 = parse_xml_bool(&d);
                    }
                }
                "workbookView" => {
                    if let Some(at) = attr_local(&e, "activeTab")? {
                        active_tab = at.trim().parse::<usize>().ok();
                    }
                }
                "sheet" => {
                    if let Some(decl) = extract_sheet_decl(&e)? {
                        sheets.push(decl);
                    }
                }
                "externalReference" => {
                    if let Some(rid) = attr_exact(&e, "r:id")?.or(attr_local(&e, "id")?) {
                        if !rid.is_empty() {
                            external_ref_rids.push(rid);
                        }
                    }
                }
                "extLst" => {
                    ext_lst = Some(capture_raw_element_with_ns(
                        &mut reader,
                        &e,
                        true,
                        &root_xmlns,
                    )?);
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(ParsedWorkbookXml {
        date1904,
        active_tab,
        sheets,
        external_ref_rids,
        defined_names,
        ext_lst,
    })
}

fn extract_sheet_decl(e: &BytesStart<'_>) -> Result<Option<WorkbookSheetDecl>, IoError> {
    let Some(name) = attr_local(e, "name")? else {
        return Ok(None);
    };
    let xml_sheet_id = attr_local(e, "sheetId")?.and_then(|s| s.trim().parse::<u32>().ok());
    let rel_id = match attr_exact(e, "r:id")? {
        Some(id) => id,
        None => match attr_local(e, "id")? {
            Some(id) => id,
            None => return Ok(None),
        },
    };
    let raw_state = attr_local(e, "state")?;
    let visibility = match raw_state.as_deref() {
        Some("hidden") => SheetVisibility::Hidden,
        Some("veryHidden") => SheetVisibility::VeryHidden,
        _ => SheetVisibility::Visible,
    };
    Ok(Some(WorkbookSheetDecl {
        name,
        xml_sheet_id,
        rel_id,
        raw_state,
        visibility,
    }))
}

fn make_unique_valid_sheet_name(raw_name: &str, wb: &Workbook) -> String {
    if validate_sheet_name(raw_name).is_ok() && wb.sheet_by_name(raw_name).is_none() {
        return raw_name.to_string();
    }

    let mut cleaned: String = raw_name
        .chars()
        .map(|ch| {
            if ch.is_control() || matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']') {
                '_'
            } else {
                ch
            }
        })
        .collect();
    cleaned = cleaned.trim_matches('\'').to_string();
    if cleaned.is_empty() {
        cleaned = "Sheet".to_string();
    }
    // Truncate to at most 31 UTF-16 code units.
    cleaned = truncate_utf16(&cleaned, 31);
    cleaned = cleaned.trim_matches('\'').to_string();
    if cleaned.is_empty() {
        cleaned = "Sheet".to_string();
    }

    if validate_sheet_name(&cleaned).is_ok() && wb.sheet_by_name(&cleaned).is_none() {
        return cleaned;
    }

    for suffix_num in 2..=65535u32 {
        let suffix = format!("_{suffix_num}");
        let max_base = 31usize.saturating_sub(suffix.len());
        let base = truncate_utf16(&cleaned, max_base);
        let candidate = format!("{}{suffix}", base.trim_matches('\''));
        if validate_sheet_name(&candidate).is_ok() && wb.sheet_by_name(&candidate).is_none() {
            return candidate;
        }
    }
    format!("Sheet{}", wb.sheets.len() + 1)
}

fn truncate_utf16(s: &str, max_units: usize) -> String {
    let mut used = 0usize;
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        let w = ch.len_utf16();
        if used + w > max_units {
            break;
        }
        used += w;
        out.push(ch);
    }
    out
}

/// Parses `xl/sharedStrings.xml`:
/// - Concatenates `<r><t>` runs directly with no synthetic trailing newline.
/// - Leaves `font_size_pt: None` when `<sz>` is omitted in `<rPr>`.
/// - Skips `<rPh>` (phonetic furigana) and `<phoneticPr>`.
/// - Interns each `<si>` once into `strings` so `t="s"` cells resolve in `O(1)`.
fn parse_shared_strings_xml_reader(
    src: &mut dyn BufRead,
    palette: &ColorPalette,
    wb: &mut Workbook,
) -> Result<Vec<InternedSharedString>, IoError> {
    let mut reader = Reader::from_reader(XmlSource::Borrowed(src));
    reader.config_mut().trim_text(false);

    let mut items = Vec::new();
    let mut buf = Vec::with_capacity(256);
    let mut item_buf = Vec::with_capacity(256);
    let mut val_buf = Vec::with_capacity(256);
    let mut plain_buf = String::with_capacity(128);
    let mut raw_t_buf = String::with_capacity(128);

    let mut after_item = false;
    loop {
        if after_item {
            take_plain_shared_strings(&mut reader, wb, usize::MAX, &mut items)?;
        }
        after_item = false;
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "si" => {
                let runs = parse_string_item_into(
                    &mut reader,
                    palette,
                    "si",
                    &mut item_buf,
                    &mut val_buf,
                    &mut plain_buf,
                    &mut raw_t_buf,
                )?;
                let sid = wb
                    .strings
                    .try_intern(&plain_buf)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                items.push(InternedSharedString { sid, runs });
                after_item = true;
            }
            Event::Empty(e) if e.local_name().as_ref() == "si" => {
                let sid = wb
                    .strings
                    .try_intern("")
                    .map_err(|e| IoError::Model(e.to_string()))?;
                items.push(InternedSharedString { sid, runs: None });
            }
            Event::Start(e) if e.local_name().as_ref() == "sst" => after_item = true,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(items)
}

fn parse_string_item_into<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
    end_tag: &str,
    buf: &mut Vec<u8>,
    val_buf: &mut Vec<u8>,
    plain: &mut String,
    raw_t: &mut String,
) -> Result<Option<Vec<RichTextRun>>, IoError> {
    plain.clear();
    let mut runs: Vec<RichTextRun> = Vec::new();
    let mut saw_run = false;

    loop {
        buf.clear();
        match reader
            .read_event_into(buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "t" => {
                    read_element_text_into(reader, &e, val_buf, raw_t)?;
                    let unescaped = unescape_openxml_xstring(raw_t);
                    plain.push_str(&unescaped);
                }
                "r" => {
                    saw_run = true;
                    let run = parse_rich_text_run(reader, palette)?;
                    plain.push_str(&run.text);
                    if !run.text.is_empty() {
                        runs.push(run);
                    }
                }
                "rPh" | "phoneticPr" => {
                    skip_element_with_buf(reader, &e, val_buf)?;
                }
                _ => skip_element_with_buf(reader, &e, val_buf)?,
            },
            Event::End(e) if e.local_name().as_ref() == end_tag => break,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(if saw_run && !runs.is_empty() {
        Some(runs)
    } else {
        None
    })
}

pub(super) fn parse_string_item<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
    end_tag: &str,
) -> Result<SharedStringEntry, IoError> {
    let mut plain = String::new();
    let mut raw_t = String::new();
    let mut buf = Vec::new();
    let mut val_buf = Vec::new();
    let runs = parse_string_item_into(
        reader,
        palette,
        end_tag,
        &mut buf,
        &mut val_buf,
        &mut plain,
        &mut raw_t,
    )?;
    Ok(SharedStringEntry { plain, runs })
}

fn parse_rich_text_run<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
) -> Result<RichTextRun, IoError> {
    let mut run = RichTextRun::default();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "rPr" => parse_rich_run_props(reader, palette, &mut run)?,
                "t" => {
                    let raw = read_element_text(reader, &e)?;
                    run.text.push_str(&unescape_openxml_xstring(&raw));
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) if e.local_name().as_ref() == "rPr" => {}
            Event::End(e) if e.local_name().as_ref() == "r" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(run)
}

#[derive(Clone, Debug)]
struct SharedFormulaMaster {
    master_pos: (u32, u32),
    raw_xml_formula: String,
}

#[derive(Clone, Debug)]
struct PendingSharedSlave {
    shared_index: u32,
    slave_pos: (u32, u32),
    coord: CellCoord,
    had_cached_value: bool,
}

#[derive(Clone, Debug)]
pub(super) enum ParsedCellFormula {
    Normal {
        raw_xml: String,
        array_ref: Option<VisualRect>,
        is_array_tag: bool,
    },
    SharedMaster {
        si: u32,
        raw_xml: String,
    },
    SharedSlave {
        si: u32,
    },
}

pub(super) struct ParsedRowCell {
    pub(super) v_col: u32,
    pub(super) style: StyleId,
    pub(super) value: CellValue,
    pub(super) had_cached_value: bool,
    pub(super) rich_runs: Option<Vec<RichTextRun>>,
    pub(super) formula: Option<ParsedCellFormula>,
    pub(super) is_xldapr_cm: bool,
    pub(super) non_xldapr_cm: Option<u32>,
    pub(super) vm: Option<u32>,
}

#[allow(clippy::too_many_arguments)]
fn parse_worksheet_xml_reader(
    src: &mut dyn BufRead,
    sheet_rels: &[OpcRelationship],
    _sheet_dir: &str,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sst: &[InternedSharedString],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    opts: &LoadOptions,
    next_formula_id: &mut u32,
    all_formulas: &mut Vec<DeferredFormula>,
    preserved_cell_meta: &mut Vec<PreservedCellMeta>,
    sheet_protections: &mut Vec<(SheetId, String)>,
    unsupported: &mut UnsupportedContentReport,
) -> Result<(), IoError> {
    let mut reader = Reader::from_reader(XmlSource::Borrowed(src));
    reader.config_mut().trim_text(false);

    let hyperlink_targets: HashMap<&str, &str> = sheet_rels
        .iter()
        .filter(|r| r.rel_type == REL_TYPE_HYPERLINK)
        .map(|r| (r.id.as_str(), r.target.as_str()))
        .collect();

    let mut shared_masters: HashMap<u32, SharedFormulaMaster> = HashMap::new();
    let mut pending_slaves: Vec<PendingSharedSlave> = Vec::new();
    let mut raw_merge_refs: Vec<VisualRect> = Vec::new();
    let mut raw_row_breaks: Vec<u32> = Vec::new();
    let mut raw_col_breaks: Vec<u32> = Vec::new();
    let mut root_xmlns: Vec<(String, String)> = Vec::new();

    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "worksheet" => {
                    extract_xmlns_bindings(&e, &mut root_xmlns)?;
                }
                "sheetPr" => parse_sheet_pr(&mut reader, wb, sheet_id, &stylesheet.palette)?,
                "dimension" => {
                    skip_element(&mut reader, &e)?;
                }
                "sheetViews" => parse_sheet_views(&mut reader, wb, sheet_id)?,
                "sheetFormatPr" => {
                    apply_sheet_format_pr(&e, wb, sheet_id)?;
                    skip_element(&mut reader, &e)?;
                }
                "cols" => parse_cols_section(
                    &mut reader,
                    wb,
                    sheet_id,
                    opts.effective_max_total_axis_slots(),
                )?,
                "sheetData" => parse_sheet_data_section(
                    &mut reader,
                    wb,
                    sheet_id,
                    sst,
                    stylesheet,
                    meta_info,
                    opts,
                    &mut shared_masters,
                    &mut pending_slaves,
                    next_formula_id,
                    all_formulas,
                    preserved_cell_meta,
                )?,
                "mergeCells" => parse_merge_cells_section(&mut reader, &mut raw_merge_refs)?,
                "autoFilter" => parse_auto_filter_section(
                    &mut reader,
                    &e,
                    wb,
                    sheet_id,
                    &stylesheet.dxfs,
                    opts.effective_max_total_axis_slots(),
                )?,
                "dataValidations" => parse_data_validations_section(
                    &mut reader,
                    wb,
                    sheet_id,
                    opts.effective_max_total_axis_slots(),
                )?,
                "conditionalFormatting" => parse_conditional_formatting_section(
                    &mut reader,
                    &e,
                    wb,
                    sheet_id,
                    stylesheet,
                    opts.effective_max_total_axis_slots(),
                )?,
                "hyperlinks" => parse_hyperlinks_section(
                    &mut reader,
                    wb,
                    sheet_id,
                    &hyperlink_targets,
                    opts.effective_max_total_axis_slots(),
                )?,
                "printOptions" => {
                    apply_print_options(&e, wb, sheet_id)?;
                    skip_element(&mut reader, &e)?;
                }
                "pageMargins" => {
                    apply_page_margins(&e, wb, sheet_id)?;
                    skip_element(&mut reader, &e)?;
                }
                "pageSetup" => {
                    apply_page_setup_tag(&e, wb, sheet_id)?;
                    skip_element(&mut reader, &e)?;
                }
                "headerFooter" => parse_header_footer_section(&mut reader, &e, wb, sheet_id)?,
                "rowBreaks" => parse_breaks_section(&mut reader, "rowBreaks", &mut raw_row_breaks)?,
                "colBreaks" => parse_breaks_section(&mut reader, "colBreaks", &mut raw_col_breaks)?,
                "sheetProtection" => {
                    let raw = capture_raw_element_with_ns(&mut reader, &e, false, &root_xmlns)?;
                    if let Ok(xml_str) = String::from_utf8(raw) {
                        record_sheet_protection(sheet_protections, sheet_id, xml_str);
                    }
                }
                "controls" | "oleObjects" | "AlternateContent" => {
                    let mut prot_xml: Option<String> = None;
                    let mut controls = 0u32;
                    let mut ole_objects = 0u32;
                    scan_unsupported_worksheet_section(
                        &mut reader,
                        e.local_name().as_ref(),
                        &root_xmlns,
                        &mut prot_xml,
                        &mut controls,
                        &mut ole_objects,
                    )?;
                    if let Some(xml_str) = prot_xml {
                        record_sheet_protection(sheet_protections, sheet_id, xml_str);
                    }
                    if let Some(sh) = wb.sheet(sheet_id) {
                        unsupported.record_controls(&sh.name, controls);
                        unsupported.record_ole_objects(&sh.name, ole_objects);
                    }
                }
                "extLst" => {
                    let raw = capture_raw_element_with_ns(&mut reader, &e, false, &root_xmlns)?;
                    let raw = take_ext_data_validations(
                        raw,
                        wb,
                        sheet_id,
                        opts.effective_max_total_axis_slots(),
                    )?;
                    let raw = match raw {
                        Some(bytes) => crate::xlsx::x14_cf::take_ext_conditional_formattings(
                            bytes,
                            wb,
                            sheet_id,
                            &stylesheet.palette,
                        )?,
                        None => None,
                    };
                    sheet_mut_or_err(wb, sheet_id)?.raw_ext_lst = raw;
                }
                _ => skip_element(&mut reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "dimension" => {}
                "sheetFormatPr" => apply_sheet_format_pr(&e, wb, sheet_id)?,
                "sheetProtection" => {
                    let raw = capture_raw_element_with_ns(&mut reader, &e, true, &root_xmlns)?;
                    if let Ok(xml_str) = String::from_utf8(raw) {
                        record_sheet_protection(sheet_protections, sheet_id, xml_str);
                    }
                }
                "autoFilter" => apply_empty_auto_filter(
                    &e,
                    wb,
                    sheet_id,
                    opts.effective_max_total_axis_slots(),
                )?,
                "printOptions" => apply_print_options(&e, wb, sheet_id)?,
                "pageMargins" => apply_page_margins(&e, wb, sheet_id)?,
                "pageSetup" => apply_page_setup_tag(&e, wb, sheet_id)?,
                "extLst" => {
                    let raw = capture_raw_element_with_ns(&mut reader, &e, true, &root_xmlns)?;
                    sheet_mut_or_err(wb, sheet_id)?.raw_ext_lst = Some(raw);
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    finalize_worksheet_post_xml(
        wb,
        sheet_id,
        opts,
        &shared_masters,
        pending_slaves,
        next_formula_id,
        all_formulas,
        raw_merge_refs,
        raw_row_breaks,
        raw_col_breaks,
    )?;

    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn finalize_worksheet_post_xml(
    wb: &mut Workbook,
    sheet_id: SheetId,
    opts: &LoadOptions,
    shared_masters: &HashMap<u32, SharedFormulaMaster>,
    pending_slaves: Vec<PendingSharedSlave>,
    next_formula_id: &mut u32,
    all_formulas: &mut Vec<DeferredFormula>,
    raw_merge_refs: Vec<VisualRect>,
    raw_row_breaks: Vec<u32>,
    raw_col_breaks: Vec<u32>,
) -> Result<(), IoError> {
    // Resolve all deferred shared-formula slaves after scanning the entire `<sheetData>` so slave
    // cells that appear before their master in XML still resolve, and a missing/empty master
    // preserves the cached `<v>` without panicking.
    for slave in pending_slaves {
        let Some(master) = shared_masters.get(&slave.shared_index) else {
            continue;
        };
        if master.raw_xml_formula.trim().is_empty() {
            continue;
        }
        let shifted_raw = translate_shared_formula(
            &master.raw_xml_formula,
            master.master_pos,
            slave.slave_pos,
        );
        let clean_formula = strip_openxml_formula_prefixes(&shifted_raw);
        let fid = FormulaId(*next_formula_id);
        *next_formula_id = next_formula_id.saturating_add(1);

        if let Some(sh) = wb.sheet_mut(sheet_id) {
            sh.set_formula(slave.coord.row, slave.coord.col, Some(fid));
        }
        all_formulas.push(DeferredFormula {
            coord: slave.coord,
            formula_id: fid,
            formula: clean_formula,
            raw_xml_formula: shifted_raw,
            is_dynamic_array: false,
            array_ref: None,
            shared_group_index: Some(slave.shared_index),
            needs_recalc: opts.recalculate_on_load || !slave.had_cached_value,
        });
    }

    // Apply merged regions & manual page breaks under the workbook axis-slot budget.
    let max_slots = opts.effective_max_total_axis_slots();
    for rect in raw_merge_refs {
        if rect.bottom_row < EXCEL_MAX_ROWS && rect.right_col < EXCEL_MAX_COLS {
            ensure_grid_size_budgeted(
                wb,
                sheet_id,
                rect.bottom_row + 1,
                rect.right_col + 1,
                max_slots,
            )?;
            if let Some(sh) = wb.sheet_mut(sheet_id) {
                if let (Some(tr), Some(lc), Some(br), Some(rc)) = (
                    sh.rows.id_at(rect.top_row),
                    sh.cols.id_at(rect.left_col),
                    sh.rows.id_at(rect.bottom_row),
                    sh.cols.id_at(rect.right_col),
                ) {
                    let _ = sh.add_merge(MergedRegion::new(tr, lc, br, rc));
                }
            }
        }
    }

    for r_break in raw_row_breaks {
        if r_break < EXCEL_MAX_ROWS {
            ensure_grid_size_budgeted(wb, sheet_id, r_break + 1, 0, max_slots)?;
            if let Some(sh) = wb.sheet_mut(sheet_id) {
                if let Some(rid) = sh.rows.id_at(r_break) {
                    if !sh.page_setup.manual_row_breaks.contains(&rid) {
                        sh.page_setup.manual_row_breaks.push(rid);
                    }
                }
            }
        }
    }

    for c_break in raw_col_breaks {
        if c_break < EXCEL_MAX_COLS {
            ensure_grid_size_budgeted(wb, sheet_id, 0, c_break + 1, max_slots)?;
            if let Some(sh) = wb.sheet_mut(sheet_id) {
                if let Some(cid) = sh.cols.id_at(c_break) {
                    if !sh.page_setup.manual_col_breaks.contains(&cid) {
                        sh.page_setup.manual_col_breaks.push(cid);
                    }
                }
            }
        }
    }

    Ok(())
}

fn record_sheet_protection(
    list: &mut Vec<(SheetId, String)>,
    sheet_id: SheetId,
    raw_xml: String,
) {
    if let Some(slot) = list.iter_mut().find(|(sid, _)| *sid == sheet_id) {
        slot.1 = raw_xml;
    } else {
        list.push((sheet_id, raw_xml));
    }
}

/// Scans `<controls>`, `<oleObjects>`, or top-level `<mc:AlternateContent>` sections in a
/// worksheet stream, counting `<control>` / `<oleObject>` items while honoring `<mc:Choice>` vs
/// `<mc:Fallback>` so alternate branches are never double-counted, and capturing any wrapped
/// `<sheetProtection>` element verbatim.
fn scan_unsupported_worksheet_section<R: BufRead>(
    reader: &mut Reader<R>,
    root_tag: &str,
    ancestor_ns: &[(String, String)],
    out_sheet_protection_xml: &mut Option<String>,
    out_controls: &mut u32,
    out_ole_objects: &mut u32,
) -> Result<(), IoError> {
    struct AltFrame {
        saw_choice: bool,
        active: bool,
    }

    let mut alt_stack: Vec<AltFrame> = Vec::new();
    let mut controls_depth = usize::from(root_tag == "controls");
    let mut ole_depth = usize::from(root_tag == "oleObjects");
    if root_tag == "AlternateContent" {
        alt_stack.push(AltFrame {
            saw_choice: false,
            active: true,
        });
    }

    let mut depth = 1usize;
    let mut buf = Vec::with_capacity(128);

    while depth > 0 {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                let name = e.local_name();
                let tag = name.as_ref();
                let branch_active = alt_stack.iter().all(|f| f.active);
                if branch_active && tag == "sheetProtection" {
                    let raw = capture_raw_element_with_ns(reader, &e, false, ancestor_ns)?;
                    if out_sheet_protection_xml.is_none() {
                        if let Ok(xml_str) = String::from_utf8(raw) {
                            *out_sheet_protection_xml = Some(xml_str);
                        }
                    }
                    continue;
                }
                depth += 1;
                match tag {
                    "AlternateContent" => alt_stack.push(AltFrame {
                        saw_choice: false,
                        active: true,
                    }),
                    "Choice" => {
                        if let Some(frame) = alt_stack.last_mut() {
                            if !frame.saw_choice {
                                frame.saw_choice = true;
                                frame.active = true;
                            } else {
                                frame.active = false;
                            }
                        }
                    }
                    "Fallback" => {
                        if let Some(frame) = alt_stack.last_mut() {
                            frame.active = !frame.saw_choice;
                        }
                    }
                    _ => {
                        if branch_active {
                            match tag {
                                "controls" => controls_depth += 1,
                                "oleObjects" => ole_depth += 1,
                                "control" if controls_depth > 0 => {
                                    *out_controls = out_controls.saturating_add(1);
                                }
                                "oleObject" if ole_depth > 0 => {
                                    *out_ole_objects = out_ole_objects.saturating_add(1);
                                }
                                _ => {}
                            }
                        }
                    }
                }
            }
            Event::Empty(e) => {
                let branch_active = alt_stack.iter().all(|f| f.active);
                if branch_active {
                    match e.local_name().as_ref() {
                        "control" if controls_depth > 0 => {
                            *out_controls = out_controls.saturating_add(1);
                        }
                        "oleObject" if ole_depth > 0 => {
                            *out_ole_objects = out_ole_objects.saturating_add(1);
                        }
                        "sheetProtection" if out_sheet_protection_xml.is_none() => {
                            let raw =
                                capture_raw_element_with_ns(reader, &e, true, ancestor_ns)?;
                            if let Ok(xml_str) = String::from_utf8(raw) {
                                *out_sheet_protection_xml = Some(xml_str);
                            }
                        }
                        _ => {}
                    }
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                let name = e.local_name();
                let tag = name.as_ref();
                match tag {
                    "AlternateContent" => {
                        alt_stack.pop();
                    }
                    "Choice" | "Fallback" => {
                        if let Some(frame) = alt_stack.last_mut() {
                            frame.active = true;
                        }
                    }
                    "controls" => {
                        controls_depth = controls_depth.saturating_sub(1);
                    }
                    "oleObjects" => {
                        ole_depth = ole_depth.saturating_sub(1);
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(())
}

/// Converts OpenXML row height in points (`72 pt/in`) to pixels at 96 DPI.
#[inline]
pub(crate) fn points_to_px(pt: f64) -> u16 {
    ((pt * 96.0 / 72.0).round().clamp(1.0, u16::MAX as f64)) as u16
}

/// Converts pixels at 96 DPI back to OpenXML points (`72 pt/in`).
#[inline]
pub(crate) fn px_to_points(px: u16) -> f64 {
    (px as f64) * 72.0 / 96.0
}

/// Converts OpenXML column width (character units) to pixels at 96 DPI (`width * 7 + 5`).
#[inline]
pub(crate) fn excel_col_width_to_px(width: f64) -> u16 {
    if !width.is_finite() || width <= 0.0 {
        0
    } else if width < 1.0 {
        (width * 12.0).round().clamp(0.0, u16::MAX as f64) as u16
    } else {
        (width * 7.0 + 5.0).round().clamp(1.0, u16::MAX as f64) as u16
    }
}

/// Exact inverse of [`excel_col_width_to_px`].
#[inline]
pub(crate) fn px_to_excel_col_width(px: u16) -> f64 {
    if px == 0 {
        0.0
    } else if px < 12 {
        (px as f64) / 12.0
    } else {
        ((px as f64) - 5.0) / 7.0
    }
}

fn parse_sheet_pr<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    palette: &ColorPalette,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                apply_sheet_pr_child(&e, wb, sheet_id, palette)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) => {
                apply_sheet_pr_child(&e, wb, sheet_id, palette)?;
            }
            Event::End(e) if e.local_name().as_ref() == "sheetPr" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_sheet_pr_child(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    palette: &ColorPalette,
) -> Result<(), IoError> {
    match e.local_name().as_ref() {
        "tabColor" => {
            if let Some(argb) = palette.resolve_color_tag(e)? {
                sheet_mut_or_err(wb, sheet_id)?.tab_color_argb = Some(argb);
            }
        }
        "pageSetUpPr" => {
            if let Some(fit) = attr_local(e, "fitToPage")? {
                sheet_mut_or_err(wb, sheet_id)?.page_setup.use_fit_to_page = parse_xml_bool(&fit);
            }
        }
        "outlinePr" => {
            let mut flags = 0;
            for (name, default, bit) in [
                ("summaryBelow", true, OUTLINE_SUMMARY_ABOVE),
                ("summaryRight", true, OUTLINE_SUMMARY_LEFT),
                ("applyStyles", false, OUTLINE_APPLY_STYLES),
            ] {
                if attr_local(e, name)?.is_some_and(|v| parse_xml_bool(&v) != default) {
                    flags |= bit;
                }
            }
            wb.unknown_parts.set_outline_flags(sheet_id, flags);
        }
        _ => {}
    }
    Ok(())
}

fn parse_sheet_views<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    let mut primary_view_applied = false;
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "sheetView" => {
                if !primary_view_applied {
                    primary_view_applied = apply_sheet_view_attrs(&e, wb, sheet_id)?;
                }
            }
            Event::Empty(e) if e.local_name().as_ref() == "sheetView" => {
                if !primary_view_applied {
                    primary_view_applied = apply_sheet_view_attrs(&e, wb, sheet_id)?;
                }
            }
            Event::Start(e) if e.local_name().as_ref() == "pane" => {
                apply_pane_freeze(&e, wb, sheet_id)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "pane" => {
                apply_pane_freeze(&e, wb, sheet_id)?;
            }
            Event::End(e) if e.local_name().as_ref() == "sheetViews" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_sheet_view_attrs(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<bool, IoError> {
    if let Some(vid) = attr_local(e, "workbookViewId")? {
        if vid.trim() != "0" {
            return Ok(false);
        }
    }
    let show_gridlines = attr_local(e, "showGridLines")?.map(|v| parse_xml_bool(&v));
    let show_formulas = attr_local(e, "showFormulas")?.map(|v| parse_xml_bool(&v));
    if show_gridlines.is_some() || show_formulas.is_some() {
        let sh = sheet_mut_or_err(wb, sheet_id)?;
        if let Some(g) = show_gridlines {
            sh.show_gridlines = g;
        }
        if let Some(f) = show_formulas {
            sh.show_formulas = f;
        }
    }
    Ok(true)
}

fn apply_pane_freeze(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let state = attr_local(e, "state")?;
    let is_frozen = matches!(state.as_deref(), Some("frozen" | "frozenSplit"));
    if !is_frozen {
        return Ok(());
    }
    let x_split = attr_local(e, "xSplit")?
        .and_then(|s| s.trim().parse::<f64>().ok())
        .map(|v| v.max(0.0).round() as u32)
        .unwrap_or(0);
    let y_split = attr_local(e, "ySplit")?
        .and_then(|s| s.trim().parse::<f64>().ok())
        .map(|v| v.max(0.0).round() as u32)
        .unwrap_or(0);
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    sh.frozen_cols = x_split;
    sh.frozen_rows = y_split;
    Ok(())
}

fn apply_sheet_format_pr(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    if let Some(ht_s) = attr_local(e, "defaultRowHeight")? {
        if let Ok(pt) = ht_s.trim().parse::<f64>() {
            if pt.is_finite() && pt > 0.0 {
                sh.rows.set_default_size_px(points_to_px(pt));
            }
        }
    }
    if let Some(cw_s) = attr_local(e, "defaultColWidth")? {
        if let Ok(w) = cw_s.trim().parse::<f64>() {
            if w.is_finite() && w > 0.0 {
                sh.cols.set_default_size_px(excel_col_width_to_px(w));
            }
        }
    }
    Ok(())
}

fn parse_cols_section<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "col" => {
                apply_col_tag(&e, wb, sheet_id, max_total_axis_slots)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "col" => {
                apply_col_tag(&e, wb, sheet_id, max_total_axis_slots)?;
            }
            Event::End(e) if e.local_name().as_ref() == "cols" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_col_tag(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let Some(min_1b) = attr_local(e, "min")?.and_then(|s| s.trim().parse::<u32>().ok()) else {
        return Ok(());
    };
    let Some(max_1b) = attr_local(e, "max")?.and_then(|s| s.trim().parse::<u32>().ok()) else {
        return Ok(());
    };
    if min_1b == 0 || max_1b < min_1b {
        return Ok(());
    }
    let start_col = min_1b - 1;
    if start_col >= EXCEL_MAX_COLS {
        return Ok(());
    }
    // Note: Excel sometimes writes `<col min="10" max="16384" hidden="1"/>` or default styling across
    // all remaining columns; cap bulk expansion safely when purely default, or cap to `EXCEL_MAX_COLS - 1`.
    let end_col = (max_1b - 1).min(EXCEL_MAX_COLS - 1);

    let width_opt = attr_local(e, "width")?.and_then(|s| s.trim().parse::<f64>().ok());
    let custom_width = attr_local(e, "customWidth")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let hidden = attr_local(e, "hidden")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let outline_level = attr_local(e, "outlineLevel")?
        .and_then(|s| s.trim().parse::<u8>().ok())
        .map_or(0, |level| level.min(MAX_OUTLINE_LEVEL));
    let collapsed = attr_local(e, "collapsed")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);

    let explicitly_sized = custom_width || width_opt.is_some();
    if !explicitly_sized && !hidden && outline_level == 0 && !collapsed {
        return Ok(());
    }

    ensure_grid_size_budgeted(wb, sheet_id, 0, end_col + 1, max_total_axis_slots)?;
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    let default_px = sh.cols.default_size_px();
    let size_px = width_opt
        .map(excel_col_width_to_px)
        .unwrap_or(if default_px > 0 {
            default_px
        } else {
            DEFAULT_COL_WIDTH_PX
        });
    let metric = AxisMetric {
        size_px,
        explicitly_sized,
        hidden,
        hidden_by_hand: hidden,
        hidden_by_filter: false,
        outline_level,
        collapsed,
    };
    for c in start_col..=end_col {
        if let Some(cid) = sh.cols.id_at(c) {
            sh.cols.set_metric(cid, metric);
        }
    }
    Ok(())
}

/// Reusable per-worksheet scratch buffers eliminating ~140M per-row/per-cell heap allocations
/// on large workbooks (e.g. 20M+ cells).
struct SheetParseScratch {
    row_buf: Vec<u8>,
    cell_buf: Vec<u8>,
    val_buf: Vec<u8>,
    inner_buf: Vec<u8>,
    is_buf1: Vec<u8>,
    is_buf2: Vec<u8>,
    v_text: String,
    is_plain: String,
    is_raw_t: String,
    row_cells: Vec<ParsedRowCell>,
    dense_nums: Vec<f64>,
    opt_dense_nums: Vec<Option<f64>>,
    dense_styles: Vec<StyleId>,
    bulk_cells: Vec<(u32, CellValue, Option<FormulaId>, StyleId)>,
}

impl SheetParseScratch {
    fn new() -> Self {
        Self {
            row_buf: Vec::with_capacity(256),
            cell_buf: Vec::with_capacity(256),
            val_buf: Vec::with_capacity(256),
            inner_buf: Vec::with_capacity(256),
            is_buf1: Vec::with_capacity(256),
            is_buf2: Vec::with_capacity(256),
            v_text: String::with_capacity(64),
            is_plain: String::with_capacity(128),
            is_raw_t: String::with_capacity(128),
            row_cells: Vec::with_capacity(128),
            dense_nums: Vec::with_capacity(64),
            opt_dense_nums: Vec::with_capacity(64),
            dense_styles: Vec::with_capacity(64),
            bulk_cells: Vec::with_capacity(128),
        }
    }
}

const POW10_F64: [f64; 23] = [
    1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16,
    1e17, 1e18, 1e19, 1e20, 1e21, 1e22,
];

/// Clinger fast-path IEEE-754 decimal parser directly on ASCII `&[u8]` for numbers with `<= 15`
/// significant digits and `0..=22` fractional digits (both operands exact in 53-bit `f64`).
/// Returns `None` for scientific notation, `> 15` significant digits, `> 22` fractional digits,
/// or non-numeric strings so callers fall back to `str::parse::<f64>()` with bit-for-bit fidelity.
#[inline]
fn parse_fast_ascii_f64(bytes: &[u8]) -> Option<f64> {
    let b = trim_ascii_bytes(bytes);
    if b.is_empty() {
        return None;
    }
    let (neg, rest) = match b[0] {
        b'-' => (true, &b[1..]),
        b'+' => (false, &b[1..]),
        _ => (false, b),
    };
    if rest.is_empty() {
        return None;
    }

    let mut mantissa: u64 = 0;
    let mut sig_digits: u32 = 0;
    let mut frac_digits: usize = 0;
    let mut seen_dot = false;
    let mut seen_digit = false;

    for &ch in rest {
        if ch.is_ascii_digit() {
            seen_digit = true;
            let d = (ch - b'0') as u64;
            if mantissa != 0 || d != 0 {
                sig_digits += 1;
                if sig_digits > 15 {
                    return None;
                }
                mantissa = mantissa * 10 + d;
            }
            if seen_dot {
                frac_digits += 1;
                if frac_digits > 22 {
                    return None;
                }
            }
        } else if ch == b'.' && !seen_dot {
            seen_dot = true;
        } else {
            return None;
        }
    }

    if !seen_digit {
        return None;
    }
    let val = if frac_digits == 0 {
        mantissa as f64
    } else {
        (mantissa as f64) / POW10_F64[frac_digits]
    };
    Some(if neg { -val } else { val })
}

/// The number written in a `<v>`, or `None` when its text is not a plain number.
pub(super) fn parse_v_number(raw: &str) -> Option<f64> {
    parse_fast_ascii_f64(raw.as_bytes()).or_else(|| {
        let plain = raw
            .bytes()
            .all(|b| (0x20..0x80).contains(&b) || matches!(b, b'\t' | b'\n'));
        if plain {
            raw.trim().parse::<f64>().ok()
        } else {
            None
        }
    })
}

#[derive(Clone, Copy)]
enum FastVParsed {
    None,
    SstIndex(usize),
    Number(f64),
    BufferedText,
}

#[inline]
fn push_xml10_text_event(t: &quick_xml::events::BytesText<'_>, out: &mut String) {
    let raw_str: &str = t.as_ref();
    let raw = raw_str.as_bytes();
    if !raw.contains(&b'\r')
        && raw
            .iter()
            .all(|&b| (0x20..0x80).contains(&b) || matches!(b, b'\t' | b'\n'))
    {
        out.push_str(raw_str);
        return;
    }
    let s = t.xml10_content();
    if s.chars().all(crate::xlsx::xml_util::is_valid_xml10_char) {
        out.push_str(&s);
    } else {
        out.extend(
            s.chars()
                .filter(|&ch| crate::xlsx::xml_util::is_valid_xml10_char(ch)),
        );
    }
}

fn drain_v_element_remaining<R: BufRead>(
    reader: &mut Reader<R>,
    end_name: quick_xml::name::QName<'_>,
    mut depth: usize,
    buf: &mut Vec<u8>,
    out: &mut String,
) -> Result<(), IoError> {
    while depth > 0 {
        buf.clear();
        match reader
            .read_event_into(buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.name() == end_name {
                    depth += 1;
                }
            }
            Event::End(e) => {
                if e.name() == end_name {
                    depth -= 1;
                }
            }
            Event::Text(t) => push_xml10_text_event(&t, out),
            Event::CData(c) => {
                let s = c.xml10_content();
                if s.chars().all(crate::xlsx::xml_util::is_valid_xml10_char) {
                    out.push_str(&s);
                } else {
                    out.extend(
                        s.chars()
                            .filter(|&ch| crate::xlsx::xml_util::is_valid_xml10_char(ch)),
                    );
                }
            }
            Event::GeneralRef(r) => {
                crate::xlsx::xml_util::push_general_ref(&r, out)?;
            }
            Event::Eof => {
                return Err(IoError::Xml(format!(
                    "unexpected EOF inside <{}>",
                    end_name.as_ref()
                )));
            }
            _ => {}
        }
    }
    Ok(())
}

fn read_v_tag_fast<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    cell_type: CellTypeAttr,
    buf1: &mut Vec<u8>,
    buf2: &mut Vec<u8>,
    v_text: &mut String,
) -> Result<FastVParsed, IoError> {
    let end_name = start.name();
    v_text.clear();
    buf1.clear();
    match reader
        .read_event_into(buf1)
        .map_err(|e| IoError::Xml(e.to_string()))?
    {
        Event::End(e) if e.name() == end_name => Ok(FastVParsed::BufferedText),
        Event::Text(t) => {
            let raw_str: &str = t.as_ref();
            let raw = raw_str.as_bytes();
            let fast_candidate = match cell_type {
                CellTypeAttr::SharedString => parse_ascii_usize(raw).map(FastVParsed::SstIndex),
                CellTypeAttr::Number | CellTypeAttr::None => {
                    parse_v_number(raw_str).map(FastVParsed::Number)
                }
                _ => None,
            };

            buf2.clear();
            match reader
                .read_event_into(buf2)
                .map_err(|e| IoError::Xml(e.to_string()))?
            {
                Event::End(e2) if e2.name() == end_name => {
                    if let Some(fast) = fast_candidate {
                        return Ok(fast);
                    }
                    push_xml10_text_event(&t, v_text);
                    Ok(FastVParsed::BufferedText)
                }
                other => {
                    push_xml10_text_event(&t, v_text);
                    let mut depth = 1usize;
                    match other {
                        Event::Start(e2) if e2.name() == end_name => depth += 1,
                        Event::End(e2) if e2.name() == end_name => depth -= 1,
                        Event::Text(t2) => push_xml10_text_event(&t2, v_text),
                        Event::CData(c2) => {
                            let s = c2.xml10_content();
                            if s.chars().all(crate::xlsx::xml_util::is_valid_xml10_char) {
                                v_text.push_str(&s);
                            } else {
                                v_text.extend(
                                    s.chars().filter(|&ch| {
                                        crate::xlsx::xml_util::is_valid_xml10_char(ch)
                                    }),
                                );
                            }
                        }
                        Event::GeneralRef(r2) => {
                            crate::xlsx::xml_util::push_general_ref(&r2, v_text)?;
                        }
                        Event::Eof => {
                            return Err(IoError::Xml(format!(
                                "unexpected EOF inside <{}>",
                                end_name.as_ref()
                            )));
                        }
                        _ => {}
                    }
                    drain_v_element_remaining(reader, end_name, depth, buf2, v_text)?;
                    Ok(FastVParsed::BufferedText)
                }
            }
        }
        other => {
            let mut depth = 1usize;
            match other {
                Event::Start(e) if e.name() == end_name => depth += 1,
                Event::End(e) if e.name() == end_name => depth -= 1,
                Event::CData(c) => {
                    let s = c.xml10_content();
                    if s.chars().all(crate::xlsx::xml_util::is_valid_xml10_char) {
                        v_text.push_str(&s);
                    } else {
                        v_text.extend(
                            s.chars()
                                .filter(|&ch| crate::xlsx::xml_util::is_valid_xml10_char(ch)),
                        );
                    }
                }
                Event::GeneralRef(r) => {
                    crate::xlsx::xml_util::push_general_ref(&r, v_text)?;
                }
                Event::Eof => {
                    return Err(IoError::Xml(format!(
                        "unexpected EOF inside <{}>",
                        end_name.as_ref()
                    )));
                }
                _ => {}
            }
            drain_v_element_remaining(reader, end_name, depth, buf2, v_text)?;
            Ok(FastVParsed::BufferedText)
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum CellTypeAttr {
    None,
    SharedString,
    InlineStr,
    Str,
    Bool,
    Error,
    Date,
    Number,
    Other,
}

#[inline]
fn trim_ascii_bytes(mut bytes: &[u8]) -> &[u8] {
    while let Some((&first, rest)) = bytes.split_first() {
        if first.is_ascii_whitespace() {
            bytes = rest;
        } else {
            break;
        }
    }
    while let Some((&last, rest)) = bytes.split_last() {
        if last.is_ascii_whitespace() {
            bytes = rest;
        } else {
            break;
        }
    }
    bytes
}

#[inline]
pub(super) fn parse_ascii_u32(bytes: &[u8]) -> Option<u32> {
    let b = trim_ascii_bytes(bytes);
    if b.is_empty() {
        return None;
    }
    let mut acc: u32 = 0;
    for &ch in b {
        if !ch.is_ascii_digit() {
            return None;
        }
        acc = acc.checked_mul(10)?.checked_add((ch - b'0') as u32)?;
    }
    Some(acc)
}

#[inline]
pub(super) fn parse_ascii_usize(bytes: &[u8]) -> Option<usize> {
    let b = trim_ascii_bytes(bytes);
    if b.is_empty() {
        return None;
    }
    let mut acc: usize = 0;
    for &ch in b {
        if !ch.is_ascii_digit() {
            return None;
        }
        acc = acc.checked_mul(10)?.checked_add((ch - b'0') as usize)?;
    }
    Some(acc)
}

#[inline]
pub(super) fn parse_fast_a1_col(bytes: &[u8]) -> Option<u32> {
    let mut i = 0usize;
    let len = bytes.len();
    let mut col: u32 = 0;
    while i < len && bytes[i].is_ascii_alphabetic() {
        let d = (bytes[i].to_ascii_uppercase() - b'A') as u32 + 1;
        col = col.checked_mul(26)?.checked_add(d)?;
        i += 1;
    }
    if i == 0 || i > 3 || col == 0 || col > EXCEL_MAX_COLS || i >= len {
        return None;
    }
    if bytes[i] == b'0' {
        return None;
    }
    let mut row: u32 = 0;
    while i < len {
        let ch = bytes[i];
        if !ch.is_ascii_digit() {
            return None;
        }
        row = row.checked_mul(10)?.checked_add((ch - b'0') as u32)?;
        i += 1;
    }
    if row == 0 || row > EXCEL_MAX_ROWS {
        return None;
    }
    Some(col - 1)
}

#[inline]
fn attr_raw_or_normalized<'a>(
    attr: &'a quick_xml::events::attributes::Attribute<'a>,
) -> Result<std::borrow::Cow<'a, [u8]>, IoError> {
    let raw = attr.value.as_ref().as_bytes();
    if !raw.contains(&b'&')
        && raw
            .iter()
            .all(|&b| b >= 0x20 || matches!(b, b'\t' | b'\n' | b'\r'))
    {
        return Ok(std::borrow::Cow::Borrowed(raw));
    }
    let norm = crate::xlsx::xml_util::decode_attr_xml10_lenient(attr)?;
    Ok(std::borrow::Cow::Owned(norm.into_owned().into_bytes()))
}

#[allow(clippy::too_many_arguments)]
fn parse_sheet_data_section<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sst: &[InternedSharedString],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    opts: &LoadOptions,
    shared_masters: &mut HashMap<u32, SharedFormulaMaster>,
    pending_slaves: &mut Vec<PendingSharedSlave>,
    next_formula_id: &mut u32,
    all_formulas: &mut Vec<DeferredFormula>,
    preserved_cell_meta: &mut Vec<PreservedCellMeta>,
) -> Result<(), IoError> {
    let mut next_auto_row: u32 = 0;
    let mut scratch = SheetParseScratch::new();

    loop {
        scratch.row_buf.clear();
        match reader
            .read_event_into(&mut scratch.row_buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "row" => {
                let v_row = parse_row_start_and_metrics(
                    &e,
                    next_auto_row,
                    wb,
                    sheet_id,
                    opts.effective_max_total_axis_slots(),
                )?;
                next_auto_row = v_row.saturating_add(1);

                scratch.row_cells.clear();
                parse_row_cells(
                    reader,
                    wb,
                    v_row,
                    sst,
                    stylesheet,
                    meta_info,
                    &mut scratch,
                )?;

                commit_worksheet_row(
                    wb,
                    sheet_id,
                    v_row,
                    &mut scratch.row_cells,
                    opts,
                    shared_masters,
                    pending_slaves,
                    next_formula_id,
                    all_formulas,
                    preserved_cell_meta,
                    &mut scratch.dense_nums,
                    &mut scratch.opt_dense_nums,
                    &mut scratch.dense_styles,
                    &mut scratch.bulk_cells,
                )?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "row" => {
                let v_row = parse_row_start_and_metrics(
                    &e,
                    next_auto_row,
                    wb,
                    sheet_id,
                    opts.effective_max_total_axis_slots(),
                )?;
                next_auto_row = v_row.saturating_add(1);
            }
            Event::End(e) if e.local_name().as_ref() == "sheetData" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

/// Single-pass zero-alloc `<row>` attribute scanner extracting `r`, `ht`, `customHeight`, `hidden`,
/// `outlineLevel` and `collapsed` in one iteration over attributes.
fn parse_row_start_and_metrics(
    e: &BytesStart<'_>,
    fallback: u32,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<u32, IoError> {
    let mut r_opt: Option<u32> = None;
    let mut ht_opt: Option<f64> = None;
    let mut custom_height = false;
    let mut hidden = false;
    let mut outline_level: u8 = 0;
    let mut collapsed = false;

    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        match attr.key.local_name().as_ref() {
            "r" => {
                let val = attr_raw_or_normalized(&attr)?;
                let r_1b = parse_ascii_u32(&val).ok_or_else(|| {
                    let s = String::from_utf8_lossy(&val);
                    IoError::InvalidSpreadsheetStructure(format!("invalid row index r={s:?}"))
                })?;
                if r_1b == 0 || r_1b > EXCEL_MAX_ROWS {
                    return Err(IoError::InvalidSpreadsheetStructure(format!(
                        "row index r={r_1b} out of Excel bounds 1..={EXCEL_MAX_ROWS}"
                    )));
                }
                r_opt = Some(r_1b - 1);
            }
            "ht" => {
                let val = attr_raw_or_normalized(&attr)?;
                if let Ok(s) = std::str::from_utf8(&val) {
                    ht_opt = s.trim().parse::<f64>().ok();
                }
            }
            "customHeight" => {
                let val = attr_raw_or_normalized(&attr)?;
                if let Ok(s) = std::str::from_utf8(&val) {
                    custom_height = parse_xml_bool(s);
                }
            }
            "hidden" => {
                let val = attr_raw_or_normalized(&attr)?;
                if let Ok(s) = std::str::from_utf8(&val) {
                    hidden = parse_xml_bool(s);
                }
            }
            "outlineLevel" => {
                let val = attr_raw_or_normalized(&attr)?;
                outline_level = parse_ascii_u32(&val)
                    .and_then(|v| u8::try_from(v).ok())
                    .map_or(0, |level| level.min(MAX_OUTLINE_LEVEL));
            }
            "collapsed" => {
                let val = attr_raw_or_normalized(&attr)?;
                collapsed = std::str::from_utf8(&val).is_ok_and(parse_xml_bool);
            }
            _ => {}
        }
    }

    let v_row = match r_opt {
        Some(r) => r,
        None => {
            if fallback >= EXCEL_MAX_ROWS {
                return Err(IoError::InvalidSpreadsheetStructure(format!(
                    "row count exceeds Excel limit {EXCEL_MAX_ROWS}"
                )));
            }
            fallback
        }
    };

    let explicitly_sized = custom_height || ht_opt.is_some();
    if explicitly_sized || hidden || outline_level != 0 || collapsed {
        ensure_grid_size_budgeted(wb, sheet_id, v_row + 1, 0, max_total_axis_slots)?;
        let sh = sheet_mut_or_err(wb, sheet_id)?;
        let default_px = sh.rows.default_size_px();
        let size_px = ht_opt
            .filter(|&pt| pt.is_finite() && pt > 0.0)
            .map(points_to_px)
            .unwrap_or(if default_px > 0 {
                default_px
            } else {
                DEFAULT_ROW_HEIGHT_PX
            });
        if let Some(rid) = sh.rows.id_at(v_row) {
            sh.rows.set_metric(
                rid,
                AxisMetric {
                    size_px,
                    explicitly_sized,
                    hidden,
                    hidden_by_hand: hidden,
                    hidden_by_filter: false,
                    outline_level,
                    collapsed,
                },
            );
        }
    }

    Ok(v_row)
}

fn parse_row_cells<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    v_row: u32,
    sst: &[InternedSharedString],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    scratch: &mut SheetParseScratch,
) -> Result<(), IoError> {
    let mut next_auto_col: u32 = 0;

    // Whether the reader stands right after a tag, as after `<row>` and after a cell.
    let mut after_tag = true;
    loop {
        if after_tag {
            take_plain_cells(
                reader,
                wb,
                sst,
                &stylesheet.xf_to_style_id,
                &mut next_auto_col,
                &mut scratch.row_cells,
            )?;
        }
        after_tag = true;
        scratch.cell_buf.clear();
        match reader
            .read_event_into(&mut scratch.cell_buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "c" => {
                let cell = parse_single_cell(
                    reader,
                    &e,
                    false,
                    wb,
                    v_row,
                    &mut next_auto_col,
                    sst,
                    stylesheet,
                    meta_info,
                    &mut scratch.val_buf,
                    &mut scratch.inner_buf,
                    &mut scratch.is_buf1,
                    &mut scratch.is_buf2,
                    &mut scratch.v_text,
                    &mut scratch.is_plain,
                    &mut scratch.is_raw_t,
                )?;
                scratch.row_cells.push(cell);
            }
            Event::Empty(e) if e.local_name().as_ref() == "c" => {
                let cell = parse_single_cell(
                    reader,
                    &e,
                    true,
                    wb,
                    v_row,
                    &mut next_auto_col,
                    sst,
                    stylesheet,
                    meta_info,
                    &mut scratch.val_buf,
                    &mut scratch.inner_buf,
                    &mut scratch.is_buf1,
                    &mut scratch.is_buf2,
                    &mut scratch.v_text,
                    &mut scratch.is_plain,
                    &mut scratch.is_raw_t,
                )?;
                scratch.row_cells.push(cell);
            }
            Event::End(e) if e.local_name().as_ref() == "row" => break,
            Event::Eof => break,
            _ => after_tag = false,
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn parse_single_cell<R: BufRead>(
    reader: &mut Reader<R>,
    c_elem: &BytesStart<'_>,
    is_empty_tag: bool,
    wb: &mut Workbook,
    v_row: u32,
    next_auto_col: &mut u32,
    sst: &[InternedSharedString],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    val_buf: &mut Vec<u8>,
    inner_buf: &mut Vec<u8>,
    is_buf1: &mut Vec<u8>,
    is_buf2: &mut Vec<u8>,
    v_text: &mut String,
    is_plain: &mut String,
    is_raw_t: &mut String,
) -> Result<ParsedRowCell, IoError> {
    let _ = v_row;
    let default_xf_style = stylesheet
        .xf_to_style_id
        .first()
        .copied()
        .unwrap_or(StyleId::DEFAULT);

    let mut v_col_opt: Option<u32> = None;
    let mut style = default_xf_style;
    let mut cell_type = CellTypeAttr::None;
    let mut raw_cm: Option<u32> = None;
    let mut vm: Option<u32> = None;

    // Single-pass zero-alloc attribute scan over `<c r="..." s="..." t="..." cm="..." vm="...">`.
    for attr_res in c_elem.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        match attr.key.local_name().as_ref() {
            "r" => {
                let raw = attr_raw_or_normalized(&attr)?;
                let col = if let Some(c) = parse_fast_a1_col(&raw) {
                    c
                } else {
                    let s = std::str::from_utf8(&raw).map_err(|_| {
                        IoError::InvalidSpreadsheetStructure(
                            "non-UTF8 cell reference r".to_string(),
                        )
                    })?;
                    let (_r, c, _, _) = parse_a1_cell(s.trim()).ok_or_else(|| {
                        IoError::InvalidSpreadsheetStructure(format!(
                            "invalid cell reference r={s:?}"
                        ))
                    })?;
                    c
                };
                v_col_opt = Some(col);
            }
            "s" => {
                let raw = attr_raw_or_normalized(&attr)?;
                if let Some(xf_idx) = parse_ascii_usize(&raw) {
                    style = stylesheet
                        .xf_to_style_id
                        .get(xf_idx)
                        .copied()
                        .unwrap_or(default_xf_style);
                }
            }
            "t" => {
                let raw = attr_raw_or_normalized(&attr)?;
                cell_type = match raw.as_ref() {
                    b"s" => CellTypeAttr::SharedString,
                    b"inlineStr" | b"is" => CellTypeAttr::InlineStr,
                    b"str" => CellTypeAttr::Str,
                    b"b" => CellTypeAttr::Bool,
                    b"e" => CellTypeAttr::Error,
                    b"d" => CellTypeAttr::Date,
                    b"n" => CellTypeAttr::Number,
                    _ => CellTypeAttr::Other,
                };
            }
            "cm" => {
                let raw = attr_raw_or_normalized(&attr)?;
                raw_cm = parse_ascii_u32(&raw);
            }
            "vm" => {
                let raw = attr_raw_or_normalized(&attr)?;
                vm = parse_ascii_u32(&raw);
            }
            _ => {}
        }
    }

    let v_col = if let Some(c) = v_col_opt {
        *next_auto_col = c.saturating_add(1);
        c
    } else {
        let c = *next_auto_col;
        if c >= EXCEL_MAX_COLS {
            return Err(IoError::InvalidSpreadsheetStructure(format!(
                "column count exceeds Excel limit {EXCEL_MAX_COLS}"
            )));
        }
        *next_auto_col = c + 1;
        c
    };

    let is_xldapr_cm = raw_cm.is_some_and(|cm| meta_info.xldapr_cm_indices.contains(&cm));
    let non_xldapr_cm = raw_cm.filter(|cm| !meta_info.xldapr_cm_indices.contains(cm));

    if is_empty_tag {
        return Ok(ParsedRowCell {
            v_col,
            style,
            value: CellValue::Empty,
            had_cached_value: false,
            rich_runs: None,
            formula: None,
            is_xldapr_cm,
            non_xldapr_cm,
            vm,
        });
    }

    let mut has_v = false;
    let mut fast_v = FastVParsed::None;
    let mut has_inline_str = false;
    let mut inline_runs: Option<Vec<RichTextRun>> = None;
    let mut formula: Option<ParsedCellFormula> = None;

    loop {
        val_buf.clear();
        match reader
            .read_event_into(val_buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "v" => {
                    fast_v = read_v_tag_fast(reader, &e, cell_type, inner_buf, is_buf1, v_text)?;
                    has_v = true;
                }
                "f" => {
                    formula = parse_f_tag(reader, &e, false)?;
                }
                "is" => {
                    inline_runs = parse_string_item_into(
                        reader,
                        &stylesheet.palette,
                        "is",
                        is_buf1,
                        is_buf2,
                        is_plain,
                        is_raw_t,
                    )?;
                    has_inline_str = true;
                }
                _ => skip_element_with_buf(reader, &e, inner_buf)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "v" => {
                    v_text.clear();
                    fast_v = FastVParsed::BufferedText;
                    has_v = true;
                }
                "f" => {
                    formula = parse_f_tag(reader, &e, true)?;
                }
                "is" => {
                    is_plain.clear();
                    inline_runs = None;
                    has_inline_str = true;
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "c" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    // `t="str"`, `t="inlineStr"`, and `t="s"` cells must never be coerced through a numeric parser
    // so strings with leading zeros (e.g. `"0518431563"`) remain verbatim `CellValue::Text`.
    let mut rich_runs = None;
    let mut had_cached_value = false;

    let value = match cell_type {
        CellTypeAttr::SharedString => {
            if let FastVParsed::SstIndex(idx) = fast_v {
                let entry = sst.get(idx).ok_or_else(|| {
                    IoError::InvalidSpreadsheetStructure(format!(
                        "SST index {idx} out of bounds (len={})",
                        sst.len()
                    ))
                })?;
                had_cached_value = true;
                if entry.runs.is_some() {
                    rich_runs = entry.runs.clone();
                }
                CellValue::Text(entry.sid)
            } else if has_v && !v_text.trim().is_empty() {
                let idx = parse_ascii_usize(v_text.as_bytes()).ok_or_else(|| {
                    IoError::InvalidSpreadsheetStructure(format!("invalid SST index {v_text:?}"))
                })?;
                let entry = sst.get(idx).ok_or_else(|| {
                    IoError::InvalidSpreadsheetStructure(format!(
                        "SST index {idx} out of bounds (len={})",
                        sst.len()
                    ))
                })?;
                had_cached_value = true;
                if entry.runs.is_some() {
                    rich_runs = entry.runs.clone();
                }
                CellValue::Text(entry.sid)
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::InlineStr => {
            if has_inline_str {
                had_cached_value = true;
                rich_runs = inline_runs;
                let sid = wb
                    .strings
                    .try_intern(is_plain.as_str())
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            } else if has_v {
                had_cached_value = true;
                let unescaped = unescape_openxml_xstring(v_text);
                let sid = wb
                    .strings
                    .try_intern(&unescaped)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::Str => {
            if has_v {
                had_cached_value = true;
                let unescaped = unescape_openxml_xstring(v_text);
                let sid = wb
                    .strings
                    .try_intern(&unescaped)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::Bool => {
            if has_v && !v_text.trim().is_empty() {
                had_cached_value = true;
                CellValue::Bool(parse_xml_bool(v_text))
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::Error => {
            if has_v && !v_text.trim().is_empty() {
                had_cached_value = true;
                let mut err = CellError::parse(v_text).unwrap_or(CellError::Value);
                if err == CellError::Value {
                    if let Some(vm_idx) = vm {
                        if let Some(&rich_err) = meta_info.rich_value_errors.get(&vm_idx) {
                            err = rich_err;
                            if matches!(rich_err, CellError::Spill | CellError::Calc) {
                                // Native `CellError::Spill`/`Calc` replaces the synthetic error
                                // `vm` so later edits do not preserve a stale rich-error `vm`.
                                vm = None;
                            }
                        }
                    }
                }
                CellValue::Error(err)
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::Date => {
            if has_v && !v_text.trim().is_empty() {
                had_cached_value = true;
                if let Some(serial) = parse_date_input(v_text, wb.date_system_1904) {
                    CellValue::from_f64(serial)
                } else {
                    let sid = wb
                        .strings
                        .try_intern(v_text)
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    CellValue::Text(sid)
                }
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::Number | CellTypeAttr::None => {
            if let FastVParsed::Number(num) = fast_v {
                had_cached_value = true;
                CellValue::from_f64(num)
            } else if has_v && !v_text.trim().is_empty() {
                had_cached_value = true;
                let trimmed = v_text.trim();
                if let Ok(num) = trimmed.parse::<f64>() {
                    CellValue::from_f64(num)
                } else if let Some(err) = CellError::parse(trimmed) {
                    CellValue::Error(err)
                } else if cell_type == CellTypeAttr::None {
                    let sid = wb
                        .strings
                        .try_intern(v_text)
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    CellValue::Text(sid)
                } else {
                    CellValue::Error(CellError::Value)
                }
            } else {
                CellValue::Empty
            }
        }
        CellTypeAttr::Other => {
            if has_v && !v_text.is_empty() {
                had_cached_value = true;
                let sid = wb
                    .strings
                    .try_intern(v_text)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            } else {
                CellValue::Empty
            }
        }
    };

    Ok(ParsedRowCell {
        v_col,
        style,
        value,
        had_cached_value,
        rich_runs,
        formula,
        is_xldapr_cm,
        non_xldapr_cm,
        vm,
    })
}

fn parse_f_tag<R: BufRead>(
    reader: &mut Reader<R>,
    e: &BytesStart<'_>,
    is_empty_tag: bool,
) -> Result<Option<ParsedCellFormula>, IoError> {
    let f_type = attr_local(e, "t")?;
    let si_opt = attr_local(e, "si")?.and_then(|s| s.trim().parse::<u32>().ok());
    let ref_rect = attr_local(e, "ref")?.and_then(|r| parse_a1_range_or_cell(&r));

    let raw_xml = if is_empty_tag {
        String::new()
    } else {
        read_element_text(reader, e)?
    };

    match f_type.as_deref() {
        Some("shared") => {
            let Some(si) = si_opt else {
                if raw_xml.trim().is_empty() {
                    return Ok(None);
                }
                return Ok(Some(ParsedCellFormula::Normal {
                    raw_xml,
                    array_ref: ref_rect,
                    is_array_tag: false,
                }));
            };
            if !raw_xml.trim().is_empty() {
                Ok(Some(ParsedCellFormula::SharedMaster { si, raw_xml }))
            } else {
                Ok(Some(ParsedCellFormula::SharedSlave { si }))
            }
        }
        Some("array") => {
            if raw_xml.trim().is_empty() {
                Ok(None)
            } else {
                Ok(Some(ParsedCellFormula::Normal {
                    raw_xml,
                    array_ref: ref_rect,
                    is_array_tag: true,
                }))
            }
        }
        _ => {
            if raw_xml.trim().is_empty() {
                Ok(None)
            } else {
                Ok(Some(ParsedCellFormula::Normal {
                    raw_xml,
                    array_ref: ref_rect,
                    is_array_tag: false,
                }))
            }
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn commit_worksheet_row(
    wb: &mut Workbook,
    sheet_id: SheetId,
    v_row: u32,
    row_cells: &mut [ParsedRowCell],
    opts: &LoadOptions,
    shared_masters: &mut HashMap<u32, SharedFormulaMaster>,
    pending_slaves: &mut Vec<PendingSharedSlave>,
    next_formula_id: &mut u32,
    all_formulas: &mut Vec<DeferredFormula>,
    preserved_cell_meta: &mut Vec<PreservedCellMeta>,
    dense_nums: &mut Vec<f64>,
    opt_dense_nums: &mut Vec<Option<f64>>,
    dense_styles: &mut Vec<StyleId>,
    bulk_cells: &mut Vec<(u32, CellValue, Option<FormulaId>, StyleId)>,
) -> Result<(), IoError> {
    if row_cells.is_empty() {
        return Ok(());
    }

    if !row_cells.windows(2).all(|w| w[0].v_col <= w[1].v_col) {
        row_cells.compact_sort_by_key(|c| c.v_col);
    }
    let min_col = row_cells.first().map_or(0, |c| c.v_col);
    let max_col = row_cells.last().map_or(0, |c| c.v_col);

    let max_slots = opts.effective_max_total_axis_slots();

    // Preserve any non-`XLDAPR` `cm` and/or `vm` attributes (e.g. Excel 365 Rich Data) keyed by
    // stable `(SheetId, RowId, ColId)` even if the row uses the `DenseNumericRow` fast-path!
    if row_cells
        .iter()
        .any(|c| c.non_xldapr_cm.is_some() || c.vm.is_some())
    {
        ensure_grid_size_budgeted(wb, sheet_id, v_row + 1, max_col + 1, max_slots)?;
        let sh = sheet_mut_or_err(wb, sheet_id)?;
        if let Some(rid) = sh.rows.id_at(v_row) {
            for c in row_cells.iter() {
                if c.non_xldapr_cm.is_some() || c.vm.is_some() {
                    if let Some(cid) = sh.cols.id_at(c.v_col) {
                        let was_empty_on_import = c.value.is_empty()
                            && c.formula.is_none()
                            && c.rich_runs.is_none();
                        preserved_cell_meta.push(PreservedCellMeta {
                            sheet_id,
                            row_id: rid,
                            col_id: cid,
                            non_xldapr_cm: c.non_xldapr_cm,
                            vm: c.vm,
                            was_empty_on_import,
                        });
                    }
                }
            }
        }
    }

    // Check if this row qualifies for the `DenseNumericRow` fast-path (including styled numeric
    // rows compressed via Boyer-Moore majority style + sorted exception list):
    // Every populated cell on the row must be a finite `CellValue::Number` with no formula and no
    // rich text, and the row must not already carry cells from a duplicate `<row>` element.
    let eligible_dense = row_cells.iter().all(|c| {
        c.formula.is_none()
            && c.rich_runs.is_none()
            && matches!(c.value, CellValue::Number(n) if n.is_finite())
    });

    if eligible_dense {
        let span_len = (max_col - min_col + 1) as usize;

        // Ensure dense bitmask storage isn't wasted on ultra-wide empty gaps (e.g. col 0 and col 5000).
        if span_len <= row_cells.len().saturating_mul(4) {
            let row_empty = wb.sheet(sheet_id).is_some_and(|sh| {
                v_row >= sh.rows.len()
                    || sh
                        .rows
                        .id_at(v_row)
                        .is_none_or(|rid| sh.row_view(rid).is_empty())
            });
            if row_empty {
                ensure_grid_size_budgeted(wb, sheet_id, v_row + 1, max_col + 1, max_slots)?;
                let sh = sheet_mut_or_err(wb, sheet_id)?;
                let rid = sh
                    .rows
                    .id_at(v_row)
                    .ok_or_else(|| IoError::Model(format!("missing RowId at row {v_row}")))?;
                let all_default_style = row_cells.iter().all(|c| c.style.is_default());
                let strictly_contiguous = span_len == row_cells.len()
                    && row_cells.windows(2).all(|w| w[0].v_col < w[1].v_col);

                if strictly_contiguous {
                    dense_nums.clear();
                    dense_nums.reserve(span_len);
                    for c in row_cells.iter() {
                        if let CellValue::Number(n) = c.value {
                            dense_nums.push(n);
                        }
                    }
                    if all_default_style {
                        sh.try_bulk_load_row_numbers(rid, min_col, dense_nums)
                            .map_err(|e| IoError::Model(e.to_string()))?;
                    } else {
                        dense_styles.clear();
                        dense_styles.reserve(span_len);
                        for c in row_cells.iter() {
                            dense_styles.push(c.style);
                        }
                        sh.try_bulk_load_row_numbers_with_styles(
                            rid,
                            min_col,
                            dense_nums,
                            dense_styles,
                        )
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    }
                } else {
                    opt_dense_nums.clear();
                    opt_dense_nums.resize(span_len, None);
                    if all_default_style {
                        for c in row_cells.iter() {
                            if let CellValue::Number(n) = c.value {
                                opt_dense_nums[(c.v_col - min_col) as usize] = Some(n);
                            }
                        }
                        sh.try_bulk_load_row_optional_numbers(rid, min_col, opt_dense_nums)
                            .map_err(|e| IoError::Model(e.to_string()))?;
                    } else {
                        dense_styles.clear();
                        dense_styles.resize(span_len, StyleId::DEFAULT);
                        for c in row_cells.iter() {
                            if let CellValue::Number(n) = c.value {
                                let off = (c.v_col - min_col) as usize;
                                opt_dense_nums[off] = Some(n);
                                dense_styles[off] = c.style;
                            }
                        }
                        sh.try_bulk_load_row_optional_numbers_with_styles(
                            rid,
                            min_col,
                            opt_dense_nums,
                            dense_styles,
                        )
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    }
                }
                return Ok(());
            }
        }
    }

    // General sparse path (mixed values, styles, formulas, rich-text runs).
    let row_already_existed = wb
        .sheet(sheet_id)
        .is_some_and(|sh| v_row < sh.rows.len());
    ensure_grid_size_budgeted(wb, sheet_id, v_row + 1, max_col + 1, max_slots)?;
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    let rid = sh
        .rows
        .id_at(v_row)
        .ok_or_else(|| IoError::Model(format!("missing RowId at row {v_row}")))?;
    // Only use the single-allocation bulk row loader when the row currently holds no data
    // (guarantees duplicate `<row r="...">` tags in malformed files still merge cell-by-cell).
    let use_bulk_row = !row_already_existed || sh.row_view(rid).is_empty();
    if use_bulk_row {
        bulk_cells.clear();
        bulk_cells.reserve(row_cells.len());
    }

    for c in row_cells.iter_mut() {
        let Some(cid) = sh.cols.id_at(c.v_col) else {
            continue;
        };
        let coord = CellCoord::new(sheet_id, rid, cid);

        let assigned_fid = match c.formula.take() {
            None => None,
            Some(ParsedCellFormula::Normal {
                raw_xml,
                array_ref,
                is_array_tag,
            }) => {
                let fid = FormulaId(*next_formula_id);
                *next_formula_id = next_formula_id.saturating_add(1);
                let clean = strip_openxml_formula_prefixes(&raw_xml);
                let is_dyn = c.is_xldapr_cm;
                let effective_array_ref = if is_array_tag {
                    Some(
                        array_ref.unwrap_or_else(|| {
                            VisualRect::normalized(v_row, c.v_col, v_row, c.v_col)
                        }),
                    )
                } else {
                    array_ref
                };
                all_formulas.push(DeferredFormula {
                    coord,
                    formula_id: fid,
                    formula: clean,
                    raw_xml_formula: raw_xml,
                    is_dynamic_array: is_dyn,
                    array_ref: effective_array_ref,
                    shared_group_index: None,
                    needs_recalc: opts.recalculate_on_load || !c.had_cached_value,
                });
                Some(fid)
            }
            Some(ParsedCellFormula::SharedMaster { si, raw_xml }) => {
                shared_masters.insert(
                    si,
                    SharedFormulaMaster {
                        master_pos: (v_row, c.v_col),
                        raw_xml_formula: raw_xml.clone(),
                    },
                );
                let fid = FormulaId(*next_formula_id);
                *next_formula_id = next_formula_id.saturating_add(1);
                let clean = strip_openxml_formula_prefixes(&raw_xml);
                all_formulas.push(DeferredFormula {
                    coord,
                    formula_id: fid,
                    formula: clean,
                    raw_xml_formula: raw_xml,
                    is_dynamic_array: c.is_xldapr_cm,
                    array_ref: None,
                    shared_group_index: Some(si),
                    needs_recalc: opts.recalculate_on_load || !c.had_cached_value,
                });
                Some(fid)
            }
            Some(ParsedCellFormula::SharedSlave { si }) => {
                pending_slaves.push(PendingSharedSlave {
                    shared_index: si,
                    slave_pos: (v_row, c.v_col),
                    coord,
                    had_cached_value: c.had_cached_value,
                });
                None
            }
        };

        if use_bulk_row {
            bulk_cells.push((c.v_col, std::mem::take(&mut c.value), assigned_fid, c.style));
        } else {
            sh.set_cell(rid, cid, std::mem::take(&mut c.value), assigned_fid, c.style);
        }
        if let Some(runs) = c.rich_runs.take() {
            sh.set_rich_text(rid, cid, Some(runs));
        }
    }

    if use_bulk_row {
        sh.try_bulk_load_row_cells(rid, bulk_cells)
            .map_err(|e| IoError::Model(e.to_string()))?;
    }

    Ok(())
}

pub(crate) fn parse_a1_range_or_cell(s: &str) -> Option<VisualRect> {
    let trimmed = s.trim();
    if let Some((a, b)) = trimmed.split_once(':') {
        let (r1, c1, _, _) = parse_a1_cell(a.trim())?;
        let (r2, c2, _, _) = parse_a1_cell(b.trim())?;
        Some(VisualRect::normalized(r1, c1, r2, c2))
    } else {
        let (r, c, _, _) = parse_a1_cell(trimmed)?;
        Some(VisualRect::normalized(r, c, r, c))
    }
}

fn ensure_stable_range(
    wb: &mut Workbook,
    sheet_id: SheetId,
    rect: VisualRect,
    max_total_axis_slots: u64,
) -> Result<StableRange, IoError> {
    ensure_grid_size_budgeted(
        wb,
        sheet_id,
        rect.bottom_row + 1,
        rect.right_col + 1,
        max_total_axis_slots,
    )?;
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    let top = sh
        .rows
        .id_at(rect.top_row)
        .ok_or_else(|| IoError::Model("missing top RowId".to_string()))?;
    let left = sh
        .cols
        .id_at(rect.left_col)
        .ok_or_else(|| IoError::Model("missing left ColId".to_string()))?;
    let bot = sh
        .rows
        .id_at(rect.bottom_row)
        .ok_or_else(|| IoError::Model("missing bottom RowId".to_string()))?;
    let right = sh
        .cols
        .id_at(rect.right_col)
        .ok_or_else(|| IoError::Model("missing right ColId".to_string()))?;
    Ok(StableRange::new(top, left, bot, right))
}

fn parse_sqref_ranges(
    wb: &mut Workbook,
    sheet_id: SheetId,
    sqref: &str,
    max_total_axis_slots: u64,
) -> Result<Vec<StableRange>, IoError> {
    let mut out = Vec::new();
    for tok in sqref.split_whitespace() {
        if let Some(rect) = parse_a1_range_or_cell(tok) {
            // Rules on whole columns are common; they must not create a million rows.
            let bottom = if rect.bottom_row == EXCEL_MAX_ROWS - 1 {
                rect.top_row
            } else {
                rect.bottom_row
            };
            let right = if rect.right_col == EXCEL_MAX_COLS - 1 {
                rect.left_col
            } else {
                rect.right_col
            };
            ensure_grid_size_budgeted(wb, sheet_id, bottom + 1, right + 1, max_total_axis_slots)?;
            let sh = sheet_mut_or_err(wb, sheet_id)?;
            out.extend(sh.stable_range(rect));
        }
    }
    Ok(out)
}

fn parse_merge_cells_section<R: BufRead>(
    reader: &mut Reader<R>,
    out_merges: &mut Vec<VisualRect>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "mergeCell" => {
                if let Some(r) = attr_local(&e, "ref")? {
                    if let Some(rect) = parse_a1_range_or_cell(&r) {
                        out_merges.push(rect);
                    }
                }
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "mergeCell" => {
                if let Some(r) = attr_local(&e, "ref")? {
                    if let Some(rect) = parse_a1_range_or_cell(&r) {
                        out_merges.push(rect);
                    }
                }
            }
            Event::End(e) if e.local_name().as_ref() == "mergeCells" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_empty_auto_filter(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    if let Some(r) = attr_local(e, "ref")? {
        if let Some(rect) = parse_a1_range_or_cell(&r) {
            let range = ensure_stable_range(wb, sheet_id, rect, max_total_axis_slots)?;
            let sh = sheet_mut_or_err(wb, sheet_id)?;
            sh.auto_filter = Some(AutoFilterState {
                range,
                column_filters: Vec::new(),
                sort_specs: Vec::new(),
            });
        }
    }
    Ok(())
}

fn parse_auto_filter_section<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    dxfs: &[DxfStyle],
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let Some(ref_str) = attr_local(start, "ref")? else {
        return skip_element(reader, start);
    };
    let Some(rect) = parse_a1_range_or_cell(&ref_str) else {
        return skip_element(reader, start);
    };

    let range = ensure_stable_range(wb, sheet_id, rect, max_total_axis_slots)?;

    let mut column_filters: Vec<ColumnFilter> = Vec::new();
    let mut sort_specs: Vec<SortSpec> = Vec::new();
    let mut is_filtered = false;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "filterColumn" => {
                    is_filtered = true;
                    let col_offset = attr_local(&e, "colId")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or(0);
                    let target_vcol = rect.left_col.saturating_add(col_offset);
                    let cid_opt = {
                        let _ = ensure_grid_size_budgeted(
                            wb,
                            sheet_id,
                            0,
                            target_vcol.saturating_add(1),
                            max_total_axis_slots,
                        );
                        sheet_mut_or_err(wb, sheet_id)?.cols.id_at(target_vcol)
                    };
                    let kind_opt = parse_filter_column_inner(reader, dxfs)?;
                    if let (Some(cid), Some(kind)) = (cid_opt, kind_opt) {
                        column_filters.push(ColumnFilter { col: cid, kind });
                    }
                }
                "sortState" => {
                    parse_sort_state_inner(
                        reader,
                        wb,
                        sheet_id,
                        &mut sort_specs,
                        max_total_axis_slots,
                    )?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.local_name().as_ref() == "autoFilter" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let sheet = sheet_mut_or_err(wb, sheet_id)?;
    if is_filtered {
        mark_rows_hidden_by_filter(sheet, rect);
    }
    sheet.auto_filter = Some(AutoFilterState {
        range,
        column_filters,
        sort_specs,
    });
    Ok(())
}

/// Files store one `hidden` flag per row. Under the header of a filter in use the filter set it, which is
/// what `SUBTOTAL(9, ...)` has to know.
fn mark_rows_hidden_by_filter(sheet: &mut SheetStore, filter: VisualRect) {
    let filtered: Vec<_> = sheet
        .rows
        .iter()
        .skip_while(|(row, _)| *row <= filter.top_row)
        .take_while(|(row, _)| *row <= filter.bottom_row)
        .map(|(_, id)| (id, sheet.rows.metric_of(id)))
        .filter(|(_, metric)| metric.hidden)
        .collect();
    for (id, mut metric) in filtered {
        metric.hidden_by_hand = false;
        metric.hidden_by_filter = true;
        sheet.rows.set_metric(id, metric);
    }
}

fn parse_filter_column_inner<R: BufRead>(
    reader: &mut Reader<R>,
    dxfs: &[DxfStyle],
) -> Result<Option<ColumnFilterKind>, IoError> {
    let mut allowed = HashSet::new();
    let mut include_blanks = false;
    let mut dates = Vec::new();
    let mut saw_filters = false;
    let mut kind = None;
    let mut conditions = Vec::new();
    let mut any = true;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "filters" => {
                    saw_filters = true;
                    if let Some(bl) = attr_local(&e, "blank")? {
                        include_blanks = parse_xml_bool(&bl);
                    }
                }
                "filter" => {
                    saw_filters = true;
                    if let Some(v) = attr_local(&e, "val")? {
                        allowed.insert(v);
                    }
                    skip_element(reader, &e)?;
                }
                "customFilters" => {
                    any = !attr_local(&e, "and")?.is_some_and(|v| parse_xml_bool(&v));
                }
                // Filters by the icon sets of Excel 2010 come wrapped.
                "extLst" | "ext" | "AlternateContent" | "Choice" => {}
                _ => {
                    kind = kind.or(parse_whole_filter(&e, dxfs)?);
                    skip_element(reader, &e)?;
                }
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "dateGroupItem" => {
                    let mut parts = Vec::new();
                    for name in ["year", "month", "day", "hour", "minute", "second"] {
                        match attr_local(&e, name)?.and_then(|v| v.trim().parse().ok()) {
                            Some(part) => parts.push(part),
                            None => break,
                        }
                    }
                    if !parts.is_empty() {
                        dates.push(parts);
                    }
                }
                "customFilter" => conditions.push(FilterCondition {
                    operator: match attr_local(&e, "operator")? {
                        None => ComparisonOperator::Equal,
                        Some(op) => parse_comparison_operator(Some(&op)),
                    },
                    value: attr_local(&e, "val")?.unwrap_or_default(),
                }),
                "filters" => {
                    saw_filters = true;
                    if let Some(bl) = attr_local(&e, "blank")? {
                        include_blanks = parse_xml_bool(&bl);
                    }
                }
                "filter" => {
                    saw_filters = true;
                    if let Some(v) = attr_local(&e, "val")? {
                        allowed.insert(v);
                    }
                }
                _ => kind = kind.or(parse_whole_filter(&e, dxfs)?),
            },
            Event::End(e) if e.local_name().as_ref() == "filterColumn" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(if saw_filters {
        Some(ColumnFilterKind::Values {
            allowed,
            include_blanks,
            dates,
        })
    } else if conditions.is_empty() {
        kind
    } else {
        Some(ColumnFilterKind::Custom { conditions, any })
    })
}

/// Reads a filter that is a single element.
fn parse_whole_filter(
    e: &BytesStart<'_>,
    dxfs: &[DxfStyle],
) -> Result<Option<ColumnFilterKind>, IoError> {
    let flag = |name, default| {
        attr_local(e, name).map(|v| v.map_or(default, |v| parse_xml_bool(&v)))
    };
    let number = |name| -> Result<Option<f64>, IoError> {
        Ok(attr_local(e, name)?.and_then(|v| v.trim().parse().ok()).filter(|n: &f64| n.is_finite()))
    };
    Ok(Some(match e.local_name().as_ref() {
        "colorFilter" => {
            let cell_color = flag("cellColor", true)?;
            let color_argb = attr_local(e, "dxfId")?
                .and_then(|s| s.trim().parse::<usize>().ok())
                .and_then(|id| dxfs.get(id))
                .and_then(|dxf| {
                    if cell_color {
                        dxf.bg_argb
                    } else {
                        dxf.bg_argb.or(dxf.fg_argb)
                    }
                });
            ColumnFilterKind::Color {
                cell_color,
                color_argb,
            }
        }
        "top10" => ColumnFilterKind::Top {
            count: number("val")?.unwrap_or(10.0),
            percent: flag("percent", false)?,
            bottom: !flag("top", true)?,
        },
        "dynamicFilter" => match attr_local(e, "type")?.as_deref() {
            Some("aboveAverage") => ColumnFilterKind::Average { above: true },
            Some("belowAverage") => ColumnFilterKind::Average { above: false },
            name => {
                let Some(period) = name.and_then(FilterPeriod::from_name) else {
                    return Ok(None);
                };
                ColumnFilterKind::Period {
                    period,
                    window: number("val")?.zip(number("maxVal")?).filter(|_| period.months().is_none()),
                }
            }
        },
        "iconFilter" => {
            let icon = attr_local(e, "iconId")?.and_then(|v| v.trim().parse().ok());
            match attr_local(e, "iconSet")?.unwrap_or_default() {
                set if set == "NoIcons" => return Ok(None),
                set if matches!(set.as_str(), "3Stars" | "3Triangles" | "5Boxes") => {
                    ColumnFilterKind::ForeignIcon { set, icon }
                }
                set => ColumnFilterKind::Icon {
                    set: icon_set_kind(Some(&set)),
                    icon,
                },
            }
        }
        _ => return Ok(None),
    }))
}

fn parse_sort_state_inner<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sort_specs: &mut Vec<SortSpec>,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "sortCondition" => {
                apply_sort_condition(&e, wb, sheet_id, sort_specs, max_total_axis_slots)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "sortCondition" => {
                apply_sort_condition(&e, wb, sheet_id, sort_specs, max_total_axis_slots)?;
            }
            Event::End(e) if e.local_name().as_ref() == "sortState" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_sort_condition(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sort_specs: &mut Vec<SortSpec>,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let desc = attr_local(e, "descending")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    if let Some(r) = attr_local(e, "ref")? {
        if let Some(rect) = parse_a1_range_or_cell(&r) {
            let _ = ensure_grid_size_budgeted(
                wb,
                sheet_id,
                0,
                rect.left_col.saturating_add(1),
                max_total_axis_slots,
            );
            let sh = sheet_mut_or_err(wb, sheet_id)?;
            if let Some(cid) = sh.cols.id_at(rect.left_col) {
                sort_specs.push(SortSpec {
                    col: cid,
                    order: if desc {
                        SortOrder::Descending
                    } else {
                        SortOrder::Ascending
                    },
                });
            }
        }
    }
    Ok(())
}

fn parse_data_validations_section<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "dataValidation" => {
                parse_single_data_validation(
                    reader,
                    &e,
                    false,
                    wb,
                    sheet_id,
                    max_total_axis_slots,
                )?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "dataValidation" => {
                parse_single_data_validation(
                    reader,
                    &e,
                    true,
                    wb,
                    sheet_id,
                    max_total_axis_slots,
                )?;
            }
            Event::End(e) if e.local_name().as_ref() == "dataValidations" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

/// Excel keeps the rules that refer to another worksheet in the sheet's `<extLst>`. Reads them like
/// the others and returns the list without them, `None` when nothing else was in it.
fn take_ext_data_validations(
    raw: Vec<u8>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<Option<Vec<u8>>, IoError> {
    let mut rest = Vec::with_capacity(raw.len());
    let mut kept_from = 0usize;
    let mut has_other = false;
    let mut src = raw.as_slice();
    let mut reader = Reader::from_reader(XmlSource::Borrowed(&mut src));
    let mut ext_start = 0usize;
    let (mut buf, mut end) = (Vec::new(), Vec::new());
    loop {
        buf.clear();
        let start = reader.buffer_position() as usize;
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "ext" => ext_start = start,
            Event::Start(e) if e.local_name().as_ref() == "dataValidations" => {
                parse_data_validations_section(&mut reader, wb, sheet_id, max_total_axis_slots)?;
                rest.extend_from_slice(&raw[kept_from..ext_start]);
                // The rest of this `<ext>` holds nothing but its end tag.
                while !matches!(
                    reader
                        .read_event_into(&mut end)
                        .map_err(|e| IoError::Xml(e.to_string()))?,
                    Event::End(_) | Event::Eof
                ) {}
                kept_from = reader.buffer_position() as usize;
            }
            Event::Empty(e) if e.local_name().as_ref() == "dataValidations" => {
                rest.extend_from_slice(&raw[kept_from..ext_start]);
                while !matches!(
                    reader
                        .read_event_into(&mut end)
                        .map_err(|e| IoError::Xml(e.to_string()))?,
                    Event::End(_) | Event::Eof
                ) {}
                kept_from = reader.buffer_position() as usize;
            }
            Event::Start(e) if e.local_name().as_ref() != "extLst" => {
                has_other = true;
                skip_element(&mut reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() != "extLst" => {
                has_other = true;
            }
            Event::Eof => break,
            _ => {}
        }
    }
    rest.extend_from_slice(&raw[kept_from..]);
    Ok((has_other || kept_from == 0).then_some(rest))
}

fn parse_single_data_validation<R: BufRead>(
    reader: &mut Reader<R>,
    e: &BytesStart<'_>,
    is_empty: bool,
    wb: &mut Workbook,
    sheet_id: SheetId,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let mut sqref = attr_local(e, "sqref")?.unwrap_or_default();
    let v_type = attr_local(e, "type")?;
    let operator = parse_comparison_operator(attr_local(e, "operator")?.as_deref());
    let allow_blank = attr_local(e, "allowBlank")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    // Note: in OpenXML, `showDropDown="1"` bizarrely means **HIDE** the dropdown arrow!
    let hide_dropdown = attr_local(e, "showDropDown")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let show_input_message = attr_local(e, "showInputMessage")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let show_error_message = attr_local(e, "showErrorMessage")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let error_style = match attr_local(e, "errorStyle")?.as_deref() {
        Some("warning") => ValidationErrorStyle::Warning,
        Some("information") => ValidationErrorStyle::Information,
        _ => ValidationErrorStyle::Stop,
    };
    let prompt_title = attr_local(e, "promptTitle")?;
    let prompt_message = attr_local(e, "prompt")?;
    let error_title = attr_local(e, "errorTitle")?;
    let error_message = attr_local(e, "error")?;

    let mut formula1 = String::new();
    let mut formula2: Option<String> = None;

    if !is_empty {
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader
                .read_event_into(&mut buf)
                .map_err(|err| IoError::Xml(err.to_string()))?
            {
                Event::Start(inner) => match inner.local_name().as_ref() {
                    "formula1" => {
                        formula1 = strip_openxml_formula_prefixes(&read_element_text(reader, &inner)?);
                    }
                    "formula2" => {
                        let f2 = strip_openxml_formula_prefixes(&read_element_text(reader, &inner)?);
                        if !f2.is_empty() {
                            formula2 = Some(f2);
                        }
                    }
                    "sqref" => sqref = read_element_text(reader, &inner)?,
                    _ => skip_element(reader, &inner)?,
                },
                Event::End(end) if end.local_name().as_ref() == "dataValidation" => break,
                Event::Eof => break,
                _ => {}
            }
        }
    }

    let ranges = parse_sqref_ranges(wb, sheet_id, &sqref, max_total_axis_slots)?;
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    if ranges.is_empty() {
        return Ok(());
    }

    let kind = match v_type.as_deref() {
        None | Some("none") => DataValidationKind::Any,
        Some("list") => DataValidationKind::List {
            source: formula1,
            show_dropdown: !hide_dropdown,
        },
        Some("whole") => DataValidationKind::Whole {
            operator,
            formula1,
            formula2,
        },
        Some("decimal") => DataValidationKind::Decimal {
            operator,
            formula1,
            formula2,
        },
        Some("date") => DataValidationKind::Date {
            operator,
            formula1,
            formula2,
        },
        Some("time") => DataValidationKind::Time {
            operator,
            formula1,
            formula2,
        },
        Some("textLength") => DataValidationKind::TextLength {
            operator,
            formula1,
            formula2,
        },
        Some("custom") => DataValidationKind::Custom { formula: formula1 },
        Some(_) => return Ok(()),
    };

    let id = RuleId(sh.data_validations.len() as u64 + 1);
    sh.data_validations.push(DataValidationRule {
        id,
        ranges,
        kind,
        allow_blank,
        show_input_message,
        prompt_title,
        prompt_message,
        show_error_message,
        error_style,
        error_title,
        error_message,
    });
    Ok(())
}

pub(crate) fn parse_comparison_operator(op: Option<&str>) -> ComparisonOperator {
    match op {
        None | Some("between") => ComparisonOperator::Between,
        Some("notBetween") => ComparisonOperator::NotBetween,
        Some("equal") => ComparisonOperator::Equal,
        Some("notEqual") => ComparisonOperator::NotEqual,
        Some("greaterThan") => ComparisonOperator::GreaterThan,
        Some("lessThan") => ComparisonOperator::LessThan,
        Some("greaterThanOrEqual") => ComparisonOperator::GreaterOrEqual,
        Some("lessThanOrEqual") => ComparisonOperator::LessOrEqual,
        Some(_) => ComparisonOperator::Between,
    }
}

fn parse_conditional_formatting_section<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    stylesheet: &ParsedStylesheet,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let sqref = attr_local(start, "sqref")?.unwrap_or_default();
    let ranges = parse_sqref_ranges(wb, sheet_id, &sqref, max_total_axis_slots)?;

    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "cfRule" => {
                let sh = sheet_mut_or_err(wb, sheet_id)?;
                parse_cf_rule(reader, &e, false, &ranges, stylesheet, sh)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "cfRule" => {
                let sh = sheet_mut_or_err(wb, sheet_id)?;
                parse_cf_rule(reader, &e, true, &ranges, stylesheet, sh)?;
            }
            Event::End(e) if e.local_name().as_ref() == "conditionalFormatting" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn parse_cf_rule<R: BufRead>(
    reader: &mut Reader<R>,
    e: &BytesStart<'_>,
    is_empty: bool,
    ranges: &[StableRange],
    stylesheet: &ParsedStylesheet,
    sh: &mut SheetStore,
) -> Result<(), IoError> {
    let rule_type = attr_local(e, "type")?.unwrap_or_default();
    let priority = attr_local(e, "priority")?
        .and_then(|s| s.trim().parse::<i32>().ok())
        .unwrap_or(1);
    let stop_if_true = attr_local(e, "stopIfTrue")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let operator = parse_comparison_operator(attr_local(e, "operator")?.as_deref());
    let flag = |name: &str, default: bool| -> Result<bool, IoError> {
        Ok(attr_local(e, name)?.as_deref().map_or(default, parse_xml_bool))
    };
    let number = |name: &str, default: u32| -> Result<u32, IoError> {
        Ok(attr_local(e, name)?.and_then(|s| s.trim().parse().ok()).unwrap_or(default))
    };
    let dxf_style = attr_local(e, "dxfId")?
        .and_then(|s| s.trim().parse::<usize>().ok())
        .and_then(|id| stylesheet.dxfs.get(id).cloned())
        .unwrap_or_default();

    let mut formulas: Vec<String> = Vec::new();
    let mut color_scale: Option<ConditionalFormatKind> = None;
    let mut data_bar: Option<ConditionalFormatKind> = None;
    let mut icon_set: Option<ConditionalFormatKind> = None;
    let mut x14_id: Option<String> = None;

    if !is_empty {
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader
                .read_event_into(&mut buf)
                .map_err(|err| IoError::Xml(err.to_string()))?
            {
                Event::Start(inner) => match inner.local_name().as_ref() {
                    "formula" => {
                        let f = strip_openxml_formula_prefixes(&read_element_text(reader, &inner)?);
                        formulas.push(f);
                    }
                    "colorScale" => {
                        color_scale = parse_color_scale_inner(reader, &stylesheet.palette)?;
                    }
                    "dataBar" => {
                        data_bar = parse_data_bar_inner(reader, &inner, &stylesheet.palette)?;
                    }
                    "iconSet" => {
                        icon_set = parse_icon_set_inner(reader, &inner)?;
                    }
                    "extLst" => {
                        if let Some(found_id) =
                            crate::xlsx::x14_cf::parse_cf_rule_ext_x14_id(reader)?
                        {
                            x14_id = Some(found_id);
                        }
                    }
                    _ => skip_element(reader, &inner)?,
                },
                Event::End(end) if end.local_name().as_ref() == "cfRule" => break,
                Event::Eof => break,
                _ => {}
            }
        }
    }

    if ranges.is_empty() {
        return Ok(());
    }

    let text_operator = match rule_type.as_str() {
        "containsText" => Some(TextOperator::Contains),
        "notContainsText" => Some(TextOperator::NotContains),
        "beginsWith" => Some(TextOperator::BeginsWith),
        "endsWith" => Some(TextOperator::EndsWith),
        _ => None,
    };
    let kind = match rule_type.as_str() {
        "cellIs" => ConditionalFormatKind::CellValue {
            operator,
            formula1: formulas.first().cloned().unwrap_or_default(),
            formula2: formulas.get(1).cloned(),
            style: dxf_style,
        },
        "containsBlanks" | "notContainsBlanks" => ConditionalFormatKind::Blanks {
            blank: rule_type == "containsBlanks",
            style: dxf_style,
        },
        "containsErrors" | "notContainsErrors" => ConditionalFormatKind::Errors {
            error: rule_type == "containsErrors",
            style: dxf_style,
        },
        "duplicateValues" | "uniqueValues" => ConditionalFormatKind::Duplicates {
            unique: rule_type == "uniqueValues",
            style: dxf_style,
        },
        "top10" => ConditionalFormatKind::Top {
            rank: number("rank", 10)?,
            percent: flag("percent", false)?,
            bottom: flag("bottom", false)?,
            style: dxf_style,
        },
        "aboveAverage" => ConditionalFormatKind::Average {
            below: !flag("aboveAverage", true)?,
            or_equal: flag("equalAverage", false)?,
            std_dev: number("stdDev", 0)?,
            style: dxf_style,
        },
        "timePeriod" => match attr_local(e, "timePeriod")?.as_deref().and_then(TimePeriod::from_name) {
            Some(period) => ConditionalFormatKind::TimePeriod {
                period,
                style: dxf_style,
            },
            None => return Ok(()),
        },
        "colorScale" => match color_scale {
            Some(k) => k,
            None => return Ok(()),
        },
        "dataBar" => match data_bar {
            Some(k) => k,
            None => return Ok(()),
        },
        "iconSet" => match icon_set {
            Some(k) => k,
            None => return Ok(()),
        },
        _ => match (text_operator, attr_local(e, "text")?, formulas.into_iter().next()) {
            (Some(operator), Some(text), _) => ConditionalFormatKind::Text {
                operator,
                text,
                style: dxf_style,
            },
            // `expression`, or a text rule that takes its text from a cell.
            (_, _, Some(formula)) => ConditionalFormatKind::Formula {
                formula,
                style: dxf_style,
            },
            _ => return Ok(()),
        },
    };

    let id = RuleId(sh.conditional_formats.len() as u64 + 1);
    if matches!(kind, ConditionalFormatKind::DataBar { .. }) {
        if let Some(guid) = x14_id {
            sh.data_bar_exts.insert(
                id,
                rspreadsheet_model::DataBarExt {
                    x14_id: Some(guid),
                    ..rspreadsheet_model::DataBarExt::default()
                },
            );
        }
    }
    sh.conditional_formats.push(ConditionalFormatRule {
        id,
        ranges: ranges.to_vec(),
        priority,
        stop_if_true,
        kind,
    });
    Ok(())
}

fn parse_cfvo_tag(e: &BytesStart<'_>) -> Result<(CfValueObject, bool), IoError> {
    let t = attr_local(e, "type")?.unwrap_or_default();
    let val_str = attr_local(e, "val")?.unwrap_or_default();
    let gte = attr_local(e, "gte")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(true);
    let obj = match t.as_str() {
        "min" => CfValueObject::Min,
        "max" => CfValueObject::Max,
        "num" => CfValueObject::Number(val_str.trim().parse::<f64>().unwrap_or(0.0)),
        "percent" => CfValueObject::Percent(val_str.trim().parse::<f64>().unwrap_or(0.0)),
        "percentile" => CfValueObject::Percentile(val_str.trim().parse::<f64>().unwrap_or(0.0)),
        "formula" => CfValueObject::Formula(strip_openxml_formula_prefixes(&val_str)),
        _ => CfValueObject::Min,
    };
    Ok((obj, gte))
}

fn parse_color_scale_inner<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
) -> Result<Option<ConditionalFormatKind>, IoError> {
    let mut cfvos = Vec::new();
    let mut colors = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "cfvo" => {
                    cfvos.push(parse_cfvo_tag(&e)?.0);
                    skip_element(reader, &e)?;
                }
                "color" => {
                    colors.push(palette.resolve_color_tag(&e)?.unwrap_or(0xFFFF_FFFF));
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "cfvo" => cfvos.push(parse_cfvo_tag(&e)?.0),
                "color" => colors.push(palette.resolve_color_tag(&e)?.unwrap_or(0xFFFF_FFFF)),
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "colorScale" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    if cfvos.len() >= 3 && colors.len() >= 3 {
        Ok(Some(ConditionalFormatKind::ColorScale {
            min: (cfvos[0].clone(), colors[0]),
            mid: Some((cfvos[1].clone(), colors[1])),
            max: (cfvos[2].clone(), colors[2]),
        }))
    } else if cfvos.len() >= 2 && colors.len() >= 2 {
        Ok(Some(ConditionalFormatKind::ColorScale {
            min: (cfvos[0].clone(), colors[0]),
            mid: None,
            max: (cfvos[1].clone(), colors[1]),
        }))
    } else {
        Ok(None)
    }
}

fn parse_data_bar_inner<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    palette: &ColorPalette,
) -> Result<Option<ConditionalFormatKind>, IoError> {
    let show_value = attr_local(start, "showValue")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(true);
    let mut cfvos = Vec::new();
    let mut fill_argb = 0xFF63_8EC6;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "cfvo" => {
                    cfvos.push(parse_cfvo_tag(&e)?.0);
                    skip_element(reader, &e)?;
                }
                "color" => {
                    if let Some(c) = palette.resolve_color_tag(&e)? {
                        fill_argb = c;
                    }
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "cfvo" => cfvos.push(parse_cfvo_tag(&e)?.0),
                "color" => {
                    if let Some(c) = palette.resolve_color_tag(&e)? {
                        fill_argb = c;
                    }
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "dataBar" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    if cfvos.len() >= 2 {
        Ok(Some(ConditionalFormatKind::DataBar {
            min: cfvos[0].clone(),
            max: cfvos[1].clone(),
            fill_argb,
            border_argb: None,
            negative_fill_argb: None,
            show_value,
        }))
    } else {
        Ok(None)
    }
}

/// The icon set called `name`, or the one drawn in its place.
fn icon_set_kind(name: Option<&str>) -> IconSetKind {
    match name.unwrap_or_default() {
        "3TrafficLights2" => IconSetKind::TrafficLights3,
        "3Symbols2" => IconSetKind::Symbols3,
        "4ArrowsGray" => IconSetKind::Arrows4,
        "5ArrowsGray" => IconSetKind::Arrows5,
        name => IconSetKind::from_name(name).unwrap_or(IconSetKind::Arrows3),
    }
}

fn parse_icon_set_inner<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
) -> Result<Option<ConditionalFormatKind>, IoError> {
    let kind = icon_set_kind(attr_local(start, "iconSet")?.as_deref());
    let show_value = attr_local(start, "showValue")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(true);
    let reverse = attr_local(start, "reverse")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);

    let mut thresholds = Vec::new();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "cfvo" => {
                thresholds.push(parse_cfvo_tag(&e)?);
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "cfvo" => {
                thresholds.push(parse_cfvo_tag(&e)?);
            }
            Event::End(e) if e.local_name().as_ref() == "iconSet" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(Some(ConditionalFormatKind::IconSet {
        kind,
        thresholds,
        reverse,
        show_value,
    }))
}

fn parse_hyperlinks_section<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    hyperlink_targets: &HashMap<&str, &str>,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "hyperlink" => {
                apply_hyperlink_tag(&e, wb, sheet_id, hyperlink_targets, max_total_axis_slots)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "hyperlink" => {
                apply_hyperlink_tag(&e, wb, sheet_id, hyperlink_targets, max_total_axis_slots)?;
            }
            Event::End(e) if e.local_name().as_ref() == "hyperlinks" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_hyperlink_tag(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    hyperlink_targets: &HashMap<&str, &str>,
    max_total_axis_slots: u64,
) -> Result<(), IoError> {
    let Some(ref_str) = attr_local(e, "ref")? else {
        return Ok(());
    };
    let Some(rect) = parse_a1_range_or_cell(&ref_str) else {
        return Ok(());
    };
    let rel_id = attr_exact(e, "r:id")?.or(attr_local(e, "id")?);
    let location = attr_local(e, "location")?;
    let tooltip = attr_local(e, "tooltip")?;
    let display = attr_local(e, "display")?;

    let target = match rel_id
        .as_deref()
        .and_then(|id| hyperlink_targets.get(id).copied())
    {
        Some(ext) => ext.to_string(),
        None => location.clone().unwrap_or_default(),
    };
    if target.is_empty() && location.is_none() {
        return Ok(());
    }

    ensure_grid_size_budgeted(
        wb,
        sheet_id,
        rect.top_row.saturating_add(1),
        rect.left_col.saturating_add(1),
        max_total_axis_slots,
    )?;
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    let (rid, cid) = sh
        .ensure_cell_ids(rect.top_row, rect.left_col)
        .map_err(|err| IoError::Model(err.to_string()))?;
    sh.set_hyperlink(
        rid,
        cid,
        Some(Hyperlink {
            target,
            location,
            tooltip,
            display,
        }),
    );
    Ok(())
}

fn apply_print_options(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let ps = &mut sheet_mut_or_err(wb, sheet_id)?.page_setup;
    if let Some(v) = attr_local(e, "gridLines")? {
        ps.print_gridlines = parse_xml_bool(&v);
    }
    if let Some(v) = attr_local(e, "headings")? {
        ps.print_headings = parse_xml_bool(&v);
    }
    if let Some(v) = attr_local(e, "horizontalCentered")? {
        ps.center_horizontally = parse_xml_bool(&v);
    }
    if let Some(v) = attr_local(e, "verticalCentered")? {
        ps.center_vertically = parse_xml_bool(&v);
    }
    Ok(())
}

fn apply_page_margins(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let m = &mut sheet_mut_or_err(wb, sheet_id)?.page_setup.margins;
    if let Some(v) = attr_local(e, "left")?.and_then(|s| s.trim().parse::<f64>().ok()) {
        if v.is_finite() && v >= 0.0 {
            m.left_in = v;
        }
    }
    if let Some(v) = attr_local(e, "right")?.and_then(|s| s.trim().parse::<f64>().ok()) {
        if v.is_finite() && v >= 0.0 {
            m.right_in = v;
        }
    }
    if let Some(v) = attr_local(e, "top")?.and_then(|s| s.trim().parse::<f64>().ok()) {
        if v.is_finite() && v >= 0.0 {
            m.top_in = v;
        }
    }
    if let Some(v) = attr_local(e, "bottom")?.and_then(|s| s.trim().parse::<f64>().ok()) {
        if v.is_finite() && v >= 0.0 {
            m.bottom_in = v;
        }
    }
    if let Some(v) = attr_local(e, "header")?.and_then(|s| s.trim().parse::<f64>().ok()) {
        if v.is_finite() && v >= 0.0 {
            m.header_in = v;
        }
    }
    if let Some(v) = attr_local(e, "footer")?.and_then(|s| s.trim().parse::<f64>().ok()) {
        if v.is_finite() && v >= 0.0 {
            m.footer_in = v;
        }
    }
    Ok(())
}

fn apply_page_setup_tag(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let ps = &mut sheet_mut_or_err(wb, sheet_id)?.page_setup;
    if let Some(code) = attr_local(e, "paperSize")?.and_then(|s| s.trim().parse::<u16>().ok()) {
        if let Some(paper) = PaperSize::from_openxml_code(code) {
            ps.paper_size = paper;
        }
    }
    if let Some(orient) = attr_local(e, "orientation")? {
        ps.orientation = if orient.eq_ignore_ascii_case("landscape") {
            PageOrientation::Landscape
        } else {
            PageOrientation::Portrait
        };
    }
    if let Some(scale) = attr_local(e, "scale")?.and_then(|s| s.trim().parse::<u16>().ok()) {
        ps.scale_percent = scale.clamp(10, 400);
    }
    if let Some(ftw) = attr_local(e, "fitToWidth")?.and_then(|s| s.trim().parse::<u16>().ok()) {
        ps.fit_to_width = if ftw == 0 { None } else { Some(ftw) };
    }
    if let Some(fth) = attr_local(e, "fitToHeight")?.and_then(|s| s.trim().parse::<u16>().ok()) {
        ps.fit_to_height = if fth == 0 { None } else { Some(fth) };
    }
    if let Some(po) = attr_local(e, "pageOrder")? {
        ps.page_order = if po.eq_ignore_ascii_case("overThenDown") {
            PageOrder::OverThenDown
        } else {
            PageOrder::DownThenOver
        };
    }
    if let Some(bw) = attr_local(e, "blackAndWhite")? {
        ps.black_and_white = parse_xml_bool(&bw);
    }
    Ok(())
}

fn parse_header_footer_section<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
) -> Result<(), IoError> {
    let different_odd_even = attr_local(start, "differentOddEven")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let different_first = attr_local(start, "differentFirst")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);

    let mut odd_header = None;
    let mut odd_footer = None;
    let mut even_header = None;
    let mut even_footer = None;
    let mut first_header = None;
    let mut first_footer = None;

    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "oddHeader" => odd_header = Some(read_element_text(reader, &e)?),
                "oddFooter" => odd_footer = Some(read_element_text(reader, &e)?),
                "evenHeader" => even_header = Some(read_element_text(reader, &e)?),
                "evenFooter" => even_footer = Some(read_element_text(reader, &e)?),
                "firstHeader" => first_header = Some(read_element_text(reader, &e)?),
                "firstFooter" => first_footer = Some(read_element_text(reader, &e)?),
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.local_name().as_ref() == "headerFooter" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let hf = &mut sheet_mut_or_err(wb, sheet_id)?.page_setup.header_footer;
    hf.different_odd_even = different_odd_even;
    hf.different_first = different_first;
    hf.odd_header = odd_header;
    hf.odd_footer = odd_footer;
    hf.even_header = even_header;
    hf.even_footer = even_footer;
    hf.first_header = first_header;
    hf.first_footer = first_footer;
    Ok(())
}

fn parse_breaks_section<R: BufRead>(
    reader: &mut Reader<R>,
    end_tag: &str,
    out_breaks: &mut Vec<u32>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "brk" => {
                if let Some(id_1b) = attr_local(&e, "id")?.and_then(|s| s.trim().parse::<u32>().ok())
                {
                    let is_man = attr_local(&e, "man")?
                        .as_deref()
                        .map(parse_xml_bool)
                        .unwrap_or(true);
                    if is_man && id_1b > 0 {
                        out_breaks.push(id_1b);
                    }
                }
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "brk" => {
                if let Some(id_1b) = attr_local(&e, "id")?.and_then(|s| s.trim().parse::<u32>().ok())
                {
                    let is_man = attr_local(&e, "man")?
                        .as_deref()
                        .map(parse_xml_bool)
                        .unwrap_or(true);
                    if is_man && id_1b > 0 {
                        out_breaks.push(id_1b);
                    }
                }
            }
            Event::End(e) if e.local_name().as_ref() == end_tag => break,
            Event::Eof => break,
            _ => {}
        }
    }
    let _ = parse_hex_argb;
    let _ = unquote_sheet_name;
    Ok(())
}

fn apply_print_area_defined_name(
    wb: &mut Workbook,
    sheet_id: SheetId,
    formula: &str,
    max_total_axis_slots: u64,
) -> bool {
    let parts = split_top_level_args(formula);
    if parts.len() != 1 {
        return false;
    }
    let rhs = match parts[0].rfind('!') {
        Some(pos) => &parts[0][pos + 1..],
        None => parts[0],
    };
    if let Some(rect) = parse_a1_range_or_cell(rhs) {
        if let Ok(sr) = ensure_stable_range(wb, sheet_id, rect, max_total_axis_slots) {
            if let Some(sh) = wb.sheet_mut(sheet_id) {
                sh.page_setup.print_area = Some(sr);
                return true;
            }
        }
    }
    false
}

fn apply_print_titles_defined_name(
    wb: &mut Workbook,
    sheet_id: SheetId,
    formula: &str,
    max_total_axis_slots: u64,
) -> bool {
    let parts = split_top_level_args(formula);
    if parts.is_empty() {
        return false;
    }
    let mut applied_any = false;
    for part in parts {
        let rhs = match part.rfind('!') {
            Some(pos) => part[pos + 1..].trim(),
            None => part.trim(),
        };
        let Some((a, b)) = rhs.split_once(':') else {
            return false;
        };
        let a_clean = a.trim().trim_start_matches('$');
        let b_clean = b.trim().trim_start_matches('$');

        if a_clean.bytes().all(|c| c.is_ascii_digit())
            && b_clean.bytes().all(|c| c.is_ascii_digit())
        {
            if let (Ok(r1), Ok(r2)) = (a_clean.parse::<u32>(), b_clean.parse::<u32>()) {
                if r1 > 0
                    && r2 >= r1
                    && r2 <= EXCEL_MAX_ROWS
                    && ensure_grid_size_budgeted(wb, sheet_id, r2, 0, max_total_axis_slots).is_ok()
                {
                    if let Some(sh) = wb.sheet_mut(sheet_id) {
                        if let (Some(id1), Some(id2)) =
                            (sh.rows.id_at(r1 - 1), sh.rows.id_at(r2 - 1))
                        {
                            sh.page_setup.print_title_rows = Some((id1, id2));
                            applied_any = true;
                            continue;
                        }
                    }
                }
            }
            return false;
        } else if let (Some(c1), Some(c2)) =
            (col_letters_to_index(a_clean), col_letters_to_index(b_clean))
        {
            if c2 >= c1
                && c2 < EXCEL_MAX_COLS
                && ensure_grid_size_budgeted(wb, sheet_id, 0, c2 + 1, max_total_axis_slots).is_ok()
            {
                if let Some(sh) = wb.sheet_mut(sheet_id) {
                    if let (Some(id1), Some(id2)) = (sh.cols.id_at(c1), sh.cols.id_at(c2)) {
                        sh.page_setup.print_title_cols = Some((id1, id2));
                        applied_any = true;
                        continue;
                    }
                }
            }
            return false;
        } else {
            return false;
        }
    }
    let _ = RowId::INVALID;
    let _ = ColId::INVALID;
    applied_any
}

#[cfg(test)]
mod fast_reader_and_opc_tests {
    use super::*;
    use crate::opc::{OpcWriter, ZipCompression};
    use crate::{LoadOptions, read_xlsx_bytes};

    #[test]
    fn parse_fast_ascii_f64_matches_std_parse_bit_for_bit() {
        let exact_samples = [
            "0",
            "-0",
            "0.0",
            "-0.0",
            "42",
            "-42",
            "+19.95",
            ".5",
            "5.",
            "0.000123",
            "123456789012345",
            "-123456789012345",
            "12345.678901234",
            "0.1",
            "0.2",
            "0.3",
            "999999999999999",
            "  3.14159265358979  ",
        ];
        for s in exact_samples {
            let fast = parse_fast_ascii_f64(s.as_bytes())
                .unwrap_or_else(|| panic!("expected fast path to handle {s:?}"));
            let std_val: f64 = s.trim().parse().unwrap();
            assert_eq!(
                fast.to_bits(),
                std_val.to_bits(),
                "bit mismatch on {s:?}: fast={fast} std={std_val}"
            );
        }

        // Fallback cases must return None rather than approximate
        for fallback in [
            "",
            "   ",
            "-",
            "+",
            ".",
            "1e5",
            "1.5E-9",
            "1234567890123456",
            "0.33333333333333331",
            "0.00000000000000000000001",
            "#DIV/0!",
            "abc",
        ] {
            assert!(
                parse_fast_ascii_f64(fallback.as_bytes()).is_none(),
                "expected None fallback for {fallback:?}"
            );
        }
    }

    #[test]
    fn fast_v_tag_and_inline_str_scratch_preserve_entities_rich_runs_and_zlib_stream() {
        let mut opc = OpcWriter::new();
        opc.add_auto(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>"#,
        )
        .unwrap();
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/sharedStrings.xml",
            br#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
  <si><t>MaDon-001</t></si>
  <si><t>MaDon-002</t></si>
</sst>"#,
        )
        .unwrap();

        {
            use std::io::Write;
            let mut stream = opc
                .begin_stream_entry("xl/worksheets/sheet1.xml", ZipCompression::Deflate)
                .unwrap();
            stream
                .write_all(
                    br#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>&#49;</v></c>
      <c r="C1"><v>1234.56</v></c>
      <c r="D1"><v>1.25e-9</v></c>
      <c r="E1"><v>&#50;5.5</v></c>
      <c r="F1" t="inlineStr"><is><t>0518431563</t></is></c>
      <c r="G1" t="inlineStr"><is><r><rPr><b/></rPr><t>Bold</t></r><r><t>Plain</t></r></is></c>
    </row>
  </sheetData>
</worksheet>"#,
                )
                .unwrap();
            stream.finish().unwrap();
        }

        let bytes = opc.finish();
        let (workbook, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
        let sh = &workbook.sheets[0];
        let text_at = |c: u32| -> String {
            let (rid, cid) = sh.cell_ids_at(0, c).unwrap();
            match sh.get_cell(rid, cid).value {
                CellValue::Text(sid) => workbook.strings.resolve(sid).unwrap().to_string(),
                other => panic!("expected Text at col {c}, got {other:?}"),
            }
        };
        let num_at = |c: u32| -> f64 {
            let (rid, cid) = sh.cell_ids_at(0, c).unwrap();
            match sh.get_cell(rid, cid).value {
                CellValue::Number(n) => n,
                other => panic!("expected Number at col {c}, got {other:?}"),
            }
        };
        assert_eq!(text_at(0), "MaDon-001");
        assert_eq!(text_at(1), "MaDon-002");
        assert_eq!(num_at(2), 1234.56);
        assert_eq!(num_at(3), 1.25e-9);
        assert_eq!(num_at(4), 25.5);
        assert_eq!(text_at(5), "0518431563");
        assert_eq!(text_at(6), "BoldPlain");
        let (r0, c6) = sh.cell_ids_at(0, 6).unwrap();
        assert_eq!(sh.get_rich_text(r0, c6).unwrap().len(), 2);
    }
}
