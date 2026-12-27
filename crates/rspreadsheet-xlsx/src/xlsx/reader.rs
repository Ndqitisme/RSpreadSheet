//! Streaming OpenXML `.xlsx` / `.xlsm` reader (`read_xlsx_bytes`) preserving 100% of Unknown Parts,
//! `<extLst>`, `xl/metadata.xml` (`XLDAPR`), cached `<v>` values, leading-zero `t="str"` / `inlineStr`
//! strings, Rich Text runs (without trailing newlines or missing-font-size panics), out-of-order
//! shared formulas (slave before master), and fast-path `DenseNumericRow` blocks.

use std::collections::{HashMap, HashSet};
use std::io::{BufRead, BufReader};
use std::sync::Arc;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use rspreadsheet_locale::parse_date_input;
use rspreadsheet_model::{
    AutoFilterState, AxisMetric, CellCoord, CellError, CellValue, CfValueObject, ColId,
    ColumnFilter, ColumnFilterKind, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX, DataValidationKind,
    DataValidationRule, DefinedName, DxfStyle, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FilterCondition,
    FormulaId, Hyperlink, IconSetKind, MergedRegion, PageOrder, PageOrientation, PaperSize,
    RichTextRun, RowId, RuleId, SheetId, SheetStore, SheetVisibility, SortOrder, SortSpec,
    StableRange, StyleId, TextOperator, TimePeriod, ValidationErrorStyle, VisualRect, Workbook,
    col_letters_to_index, parse_a1_cell, unquote_sheet_name, validate_sheet_name,
};

use crate::opc::{
    DecompressionBudget, LAZY_MEDIA_DEFLATE_THRESHOLD, OpcError, OpcLazyEntry, OpcPackage,
};
use crate::xlsx::comments::read_sheet_comments;
use crate::xlsx::drawing::{
    DrawingPartLoader, REL_TYPE_DRAWING, REL_TYPE_DRAWING_STRICT, arc_bytes, parse_drawing_xml,
};
use crate::xlsx::metadata::{
    INTERNAL_ROUNDTRIP_SIDECAR_PATH, OpcRelationship, ParsedMetadataInfo, PreservedCellMeta,
    PreservedWorkbookTab, RoundtripSidecar, encode_roundtrip_sidecar, parse_metadata_xml,
    parse_rels_xml, resolve_opc_target,
};
use crate::xlsx::prefix::{split_top_level_args, strip_openxml_formula_prefixes};
use crate::xlsx::shared_formula::translate_shared_formula;
use crate::xlsx::styles::{
    ColorPalette, ParsedStylesheet, parse_hex_argb, parse_rich_run_props, parse_styles_xml,
};
use crate::xlsx::xml_util::{
    attr_exact, attr_local, capture_raw_element_with_ns, extract_xmlns_bindings, parse_xml_bool,
    read_element_text, skip_element, unescape_openxml_xstring,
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
    runs: Option<Vec<RichTextRun>>,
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
///   archive-wide decompression budget (`256 MiB` + expansion-ratio guard).
/// - Inflates and parses ONLY `_rels/.rels`, `xl/workbook.xml`, and `xl/_rels/workbook.xml.rels`.
/// - Verifies that every referenced worksheet part exists in the ZIP archive and returns the
///   real worksheet tab names and active tab index.
pub fn inspect_xlsx_metadata(bytes: &[u8]) -> Result<XlsxMetadata, IoError> {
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

    let limit = crate::DEFAULT_MAX_UNCOMPRESSED_BYTES;
    pkg.validate_declared_budget(limit).map_err(|err| match err {
        OpcError::EncryptedEntry(_) => IoError::Encrypted,
        other => IoError::Zip(other),
    })?;

    let mut budget = DecompressionBudget::new(limit);
    let mut buffered_cache: HashMap<String, Vec<u8>> = HashMap::new();
    let map_opc_err = |err: OpcError| match err {
        OpcError::EncryptedEntry(_) => IoError::Encrypted,
        other => IoError::Zip(other),
    };

    let workbook_path = find_workbook_part_path_lazy(&pkg, &mut buffered_cache, &mut budget)?;
    let wb_dir = parent_dir(&workbook_path);
    let wb_rels_path = rels_path_for(&workbook_path);

    let workbook_xml = pkg
        .read_entry_buffered(&workbook_path, &mut budget)
        .map_err(map_opc_err)?
        .ok_or_else(|| IoError::MissingRequiredPart(workbook_path.clone()))?;

    let wb_rels: Vec<OpcRelationship> = match pkg
        .read_entry_buffered(&wb_rels_path, &mut budget)
        .map_err(map_opc_err)?
    {
        Some(raw) => parse_rels_xml(&raw)?,
        None => Vec::new(),
    };
    let rel_by_id: HashMap<&str, &OpcRelationship> =
        wb_rels.iter().map(|r| (r.id.as_str(), r)).collect();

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
        if pkg.resolve_key(&target_path).is_none() {
            return Err(IoError::MissingRequiredPart(target_path));
        }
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

    let mut budget = DecompressionBudget::new(opts.max_uncompressed_bytes);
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
    //    charging the archive-wide cumulative decompression budget.
    let sst: Vec<SharedStringEntry> = match pkg
        .stream_entry(&sst_path, &budget)
        .map_err(map_opc_err)?
    {
        Some(stream) => {
            let mut buf_reader = BufReader::with_capacity(64 * 1024, stream);
            let res = parse_shared_strings_xml_reader(&mut buf_reader, &stylesheet.palette);
            let mut stream = buf_reader.into_inner();
            if let Some(opc_err) = stream.take_error() {
                return Err(map_opc_err(opc_err));
            }
            let items = res?;
            stream.finish().map_err(map_opc_err)?;
            let (uncomp, comp) = stream.byte_counts();
            budget.record(uncomp, comp);
            items
        }
        None => Vec::new(),
    };

    // 5. Parse `xl/metadata.xml` (`XLDAPR` dynamic array indices).
    let meta_info: ParsedMetadataInfo =
        match read_part(&metadata_path, &mut buffered_cache, &mut budget)? {
            Some(raw) => parse_metadata_xml(&raw)?,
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
        let mut sheet_buf_reader = BufReader::with_capacity(64 * 1024, sheet_stream);
        let parse_res = parse_worksheet_xml_reader(
            &mut sheet_buf_reader,
            &sheet_rels,
            &parent_dir(&target_path),
            &mut wb,
            sid,
            &sst,
            &stylesheet,
            &meta_info,
            opts,
            &mut next_formula_id,
            &mut all_formulas,
            &mut sidecar.cell_meta,
        );
        let mut sheet_stream = sheet_buf_reader.into_inner();
        if let Some(opc_err) = sheet_stream.take_error() {
            return Err(map_opc_err(opc_err));
        }
        parse_res?;
        sheet_stream.finish().map_err(map_opc_err)?;
        let (uncomp, comp) = sheet_stream.byte_counts();
        budget.record(uncomp, comp);

        // Preload comment part referenced by this sheet into `buffered_cache` so `read_sheet_comments`
        // can inspect it cleanly.
        let sheet_dir = parent_dir(&target_path);
        for r in &sheet_rels {
            if r.rel_type.ends_with("/comments") {
                let cpath = resolve_opc_target(&sheet_dir, &r.target);
                let _ = read_part(&cpath, &mut buffered_cache, &mut budget)?;
            }
        }
        let comments = read_sheet_comments(&sheet_dir, &sheet_rels, |path| {
            let trimmed = path.trim_start_matches('/');
            buffered_cache.get(trimmed).map(Vec::as_slice).or_else(|| {
                buffered_cache
                    .iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case(trimmed))
                    .map(|(_, v)| v.as_slice())
            })
        })?;
        if let Some(sheet) = wb.sheet_mut(sid) {
            for ((row, col), comment) in comments {
                let (rid, cid) = sheet
                    .ensure_cell_ids(row, col)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                sheet.set_comment(rid, cid, Some(comment));
            }
        }

        // Parse worksheet drawings (`xl/drawings/drawing*.xml` + `.rels` + `xl/media/*`),
        // loading large DEFLATE media entries lazily without inflating multi-MB bitmaps!
        let mut next_z_order: u32 = 0;
        for r in &sheet_rels {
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
            let Some(dxml) = read_part(&canon_dpath, &mut buffered_cache, &mut budget)? else {
                continue;
            };
            let drels_path = rels_path_for(&canon_dpath);
            let drels = match read_part(&drels_path, &mut buffered_cache, &mut budget)? {
                Some(raw) => parse_rels_xml(&raw)?,
                None => Vec::new(),
            };
            struct OpcDrawingLoader<'p, 'b> {
                pkg: &'p OpcPackage<'b>,
                buffered_cache: &'p mut HashMap<String, Vec<u8>>,
                budget: &'p mut DecompressionBudget,
                regenerated_keys_lower: &'p mut HashSet<String>,
            }
            impl DrawingPartLoader for OpcDrawingLoader<'_, '_> {
                fn load_media(
                    &mut self,
                    media_path: &str,
                ) -> Result<
                    Option<(rspreadsheet_model::MediaMime, rspreadsheet_model::MediaPayload)>,
                    IoError,
                > {
                    let Some(canon_mpath) = self.pkg.resolve_key(media_path).map(str::to_string)
                    else {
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
                pkg: &pkg,
                buffered_cache: &mut buffered_cache,
                budget: &mut budget,
                regenerated_keys_lower: &mut regenerated_keys_lower,
            };
            parse_drawing_xml(
                &canon_dpath,
                &dxml,
                &drels,
                &stylesheet.palette,
                &mut wb,
                sid,
                &mut next_drawing_id,
                &mut next_z_order,
                &mut loader,
            )?;
        }

        wb_decl_idx_to_sheet_id.push(Some(sid));
    }

    if wb.sheets.is_empty() {
        return Err(IoError::InvalidSpreadsheetStructure(
            "workbook contains no valid worksheets".to_string(),
        ));
    }

    // Set active sheet from `workbookView@activeTab` if valid.
    if let Some(active_tab) = parsed_wb.active_tab {
        if let Some(Some(sid)) = wb_decl_idx_to_sheet_id.get(active_tab) {
            wb.active_sheet = *sid;
        }
    }

    // 7. Resolve `<definedNames>` (routing `_xlnm.Print_Area` and `_xlnm.Print_Titles` to their
    //    authoritative `SheetStore::page_setup` fields without storing stale duplicate copies in
    //    `wb.defined_names`, and never leaking invalid/non-worksheet `localSheetId` to global scope).
    for raw_dn in parsed_wb.defined_names {
        let scope = match raw_dn.local_sheet_idx {
            Some(idx) => match wb_decl_idx_to_sheet_id.get(idx).copied().flatten() {
                Some(sid) => Some(sid),
                None => continue,
            },
            None => None,
        };
        if raw_dn.name.eq_ignore_ascii_case("_xlnm.Print_Area") {
            if let Some(sid) = scope {
                if apply_print_area_defined_name(&mut wb, sid, &raw_dn.formula) {
                    continue;
                }
            }
        } else if raw_dn.name.eq_ignore_ascii_case("_xlnm.Print_Titles") {
            if let Some(sid) = scope {
                if apply_print_titles_defined_name(&mut wb, sid, &raw_dn.formula) {
                    continue;
                }
            }
        }
        let mut def = DefinedName::new(raw_dn.name, scope, raw_dn.formula);
        def.comment = raw_dn.comment;
        def.hidden = raw_dn.hidden;
        wb.set_defined_name(def);
    }

    // 8. Populate `wb.unknown_parts.raw_zip_entries` with 100% of untouched ZIP entries byte-for-byte
    //    (as shared `Arc<[u8]>` so CRDT bootstrap does zero deep clones!) and keep any unreferenced
    //    `xl/media/*` entries in `wb.media` with lazy DEFLATE storage, plus our internal round-trip sidecar.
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
                .read_entry_lazy_if_large(&path, LAZY_MEDIA_DEFLATE_THRESHOLD, &mut budget)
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
            .read_entry_buffered(&path, &mut budget)
            .map_err(map_opc_err)?
        {
            unpacked
        } else {
            continue;
        };
        wb.unknown_parts.raw_zip_entries.insert(path, Arc::from(data));
    }
    let sidecar_bytes = encode_roundtrip_sidecar(&sidecar)?;
    wb.unknown_parts
        .raw_zip_entries
        .insert(INTERNAL_ROUNDTRIP_SIDECAR_PATH.to_string(), Arc::from(sidecar_bytes));

    Ok((wb, all_formulas))
}

fn find_workbook_part_path_lazy(
    pkg: &OpcPackage<'_>,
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
    defined_names: Vec<RawDefinedName>,
    ext_lst: Option<Vec<u8>>,
}

pub(crate) fn parse_workbook_sheet_decls(bytes: &[u8]) -> Result<Vec<WorkbookSheetDecl>, IoError> {
    Ok(parse_workbook_xml(bytes)?.sheets)
}

fn parse_workbook_xml(bytes: &[u8]) -> Result<ParsedWorkbookXml, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);

    let mut date1904 = false;
    let mut active_tab = None;
    let mut sheets = Vec::new();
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

/// Parses `xl/sharedStrings.xml` following ReoGrid `NOTICE.md` (2026-12-22):
/// - Direct concatenation of `<r><t>` runs with **NO synthetic trailing newline**.
/// - Missing `<sz>` in `<rPr>` leaves `font_size_pt: None` cleanly without panic.
/// - Skips `<rPh>` (phonetic furigana) and `<phoneticPr>` completely.
fn parse_shared_strings_xml_reader<R: BufRead>(
    src: R,
    palette: &ColorPalette,
) -> Result<Vec<SharedStringEntry>, IoError> {
    let mut reader = Reader::from_reader(src);
    reader.config_mut().trim_text(false);

    let mut items = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "si" => {
                items.push(parse_string_item(&mut reader, palette, "si")?);
            }
            Event::Empty(e) if e.local_name().as_ref() == "si" => {
                items.push(SharedStringEntry {
                    plain: String::new(),
                    runs: None,
                });
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(items)
}

pub(super) fn parse_string_item<R: BufRead>(
    reader: &mut Reader<R>,
    palette: &ColorPalette,
    end_tag: &str,
) -> Result<SharedStringEntry, IoError> {
    let mut plain = String::new();
    let mut runs: Vec<RichTextRun> = Vec::new();
    let mut saw_run = false;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "t" => {
                    let raw = read_element_text(reader, &e)?;
                    let unescaped = unescape_openxml_xstring(&raw);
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
                    // Phonetic guide runs (furigana): MUST skip so plain text isn't polluted!
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.local_name().as_ref() == end_tag => break,
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(SharedStringEntry {
        plain,
        runs: if saw_run && !runs.is_empty() {
            Some(runs)
        } else {
            None
        },
    })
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
enum ParsedCellFormula {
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

struct ParsedRowCell {
    v_col: u32,
    style: StyleId,
    value: CellValue,
    had_cached_value: bool,
    rich_runs: Option<Vec<RichTextRun>>,
    formula: Option<ParsedCellFormula>,
    is_xldapr_cm: bool,
    non_xldapr_cm: Option<u32>,
    vm: Option<u32>,
}

#[allow(clippy::too_many_arguments)]
fn parse_worksheet_xml_reader<R: BufRead>(
    src: R,
    sheet_rels: &[OpcRelationship],
    _sheet_dir: &str,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sst: &[SharedStringEntry],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    opts: &LoadOptions,
    next_formula_id: &mut u32,
    all_formulas: &mut Vec<DeferredFormula>,
    preserved_cell_meta: &mut Vec<PreservedCellMeta>,
) -> Result<(), IoError> {
    let mut reader = Reader::from_reader(src);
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
                "cols" => parse_cols_section(&mut reader, wb, sheet_id)?,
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
                "autoFilter" => {
                    parse_auto_filter_section(&mut reader, &e, wb, sheet_id, &stylesheet.dxfs)?
                }
                "dataValidations" => parse_data_validations_section(&mut reader, wb, sheet_id)?,
                "conditionalFormatting" => parse_conditional_formatting_section(
                    &mut reader,
                    &e,
                    wb,
                    sheet_id,
                    stylesheet,
                )?,
                "hyperlinks" => {
                    parse_hyperlinks_section(&mut reader, wb, sheet_id, &hyperlink_targets)?
                }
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
                "extLst" => {
                    let raw = capture_raw_element_with_ns(&mut reader, &e, false, &root_xmlns)?;
                    let raw = take_ext_data_validations(raw, wb, sheet_id)?;
                    sheet_mut_or_err(wb, sheet_id)?.raw_ext_lst = raw;
                }
                _ => skip_element(&mut reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "dimension" => {}
                "sheetFormatPr" => apply_sheet_format_pr(&e, wb, sheet_id)?,
                "autoFilter" => apply_empty_auto_filter(&e, wb, sheet_id)?,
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

    // Resolve all deferred shared-formula slaves AFTER scanning the entire `<sheetData>`!
    // Per ReoGrid `NOTICE.md` (2026-12-02): works seamlessly even when a slave cell appeared
    // BEFORE its master cell in XML, and never panics or overwrites cached `<v>` if the master
    // is missing or empty!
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

    // Apply merged regions & manual page breaks.
    if let Some(sh) = wb.sheet_mut(sheet_id) {
        for rect in raw_merge_refs {
            if rect.bottom_row < EXCEL_MAX_ROWS
                && rect.right_col < EXCEL_MAX_COLS
                && sh
                    .ensure_grid_size(rect.bottom_row + 1, rect.right_col + 1)
                    .is_ok()
            {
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

        for r_break in raw_row_breaks {
            if r_break < EXCEL_MAX_ROWS && sh.rows.try_ensure_len(r_break + 1).is_ok() {
                if let Some(rid) = sh.rows.id_at(r_break) {
                    if !sh.page_setup.manual_row_breaks.contains(&rid) {
                        sh.page_setup.manual_row_breaks.push(rid);
                    }
                }
            }
        }

        for c_break in raw_col_breaks {
            if c_break < EXCEL_MAX_COLS && sh.cols.try_ensure_len(c_break + 1).is_ok() {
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
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "col" => {
                apply_col_tag(&e, wb, sheet_id)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "col" => {
                apply_col_tag(&e, wb, sheet_id)?;
            }
            Event::End(e) if e.local_name().as_ref() == "cols" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn apply_col_tag(e: &BytesStart<'_>, wb: &mut Workbook, sheet_id: SheetId) -> Result<(), IoError> {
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
        .unwrap_or(0);

    let explicitly_sized = custom_width || width_opt.is_some();
    if !explicitly_sized && !hidden && outline_level == 0 {
        return Ok(());
    }

    let sh = sheet_mut_or_err(wb, sheet_id)?;
    let default_px = sh.cols.default_size_px();
    let size_px = width_opt
        .map(excel_col_width_to_px)
        .unwrap_or(if default_px > 0 {
            default_px
        } else {
            DEFAULT_COL_WIDTH_PX
        });

    sh.cols
        .try_ensure_len(end_col + 1)
        .map_err(|err| IoError::Model(err.to_string()))?;
    let metric = AxisMetric {
        size_px,
        explicitly_sized,
        hidden,
        hidden_by_hand: false,
        hidden_by_filter: false,
        outline_level,
    };
    for c in start_col..=end_col {
        if let Some(cid) = sh.cols.id_at(c) {
            sh.cols.set_metric(cid, metric);
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn parse_sheet_data_section<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sst: &[SharedStringEntry],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    opts: &LoadOptions,
    shared_masters: &mut HashMap<u32, SharedFormulaMaster>,
    pending_slaves: &mut Vec<PendingSharedSlave>,
    next_formula_id: &mut u32,
    all_formulas: &mut Vec<DeferredFormula>,
    preserved_cell_meta: &mut Vec<PreservedCellMeta>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    let mut next_auto_row: u32 = 0;
    let mut row_cells: Vec<ParsedRowCell> = Vec::with_capacity(32);
    let mut dense_nums: Vec<f64> = Vec::with_capacity(32);
    let mut opt_dense_nums: Vec<Option<f64>> = Vec::with_capacity(32);

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "row" => {
                let v_row = extract_row_index(&e, next_auto_row)?;
                next_auto_row = v_row.saturating_add(1);
                apply_row_metric_attrs(&e, wb, sheet_id, v_row)?;

                row_cells.clear();
                parse_row_cells(
                    reader,
                    wb,
                    v_row,
                    sst,
                    stylesheet,
                    meta_info,
                    &mut row_cells,
                )?;

                commit_worksheet_row(
                    wb,
                    sheet_id,
                    v_row,
                    &mut row_cells,
                    opts,
                    shared_masters,
                    pending_slaves,
                    next_formula_id,
                    all_formulas,
                    preserved_cell_meta,
                    &mut dense_nums,
                    &mut opt_dense_nums,
                )?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "row" => {
                let v_row = extract_row_index(&e, next_auto_row)?;
                next_auto_row = v_row.saturating_add(1);
                apply_row_metric_attrs(&e, wb, sheet_id, v_row)?;
            }
            Event::End(e) if e.local_name().as_ref() == "sheetData" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn extract_row_index(e: &BytesStart<'_>, fallback: u32) -> Result<u32, IoError> {
    if let Some(r_str) = attr_local(e, "r")? {
        let r_1b = r_str.trim().parse::<u32>().map_err(|_| {
            IoError::InvalidSpreadsheetStructure(format!("invalid row index r={r_str:?}"))
        })?;
        if r_1b == 0 || r_1b > EXCEL_MAX_ROWS {
            return Err(IoError::InvalidSpreadsheetStructure(format!(
                "row index r={r_1b} out of Excel bounds 1..={EXCEL_MAX_ROWS}"
            )));
        }
        Ok(r_1b - 1)
    } else {
        if fallback >= EXCEL_MAX_ROWS {
            return Err(IoError::InvalidSpreadsheetStructure(format!(
                "row count exceeds Excel limit {EXCEL_MAX_ROWS}"
            )));
        }
        Ok(fallback)
    }
}

fn apply_row_metric_attrs(
    e: &BytesStart<'_>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    v_row: u32,
) -> Result<(), IoError> {
    let ht_opt = attr_local(e, "ht")?.and_then(|s| s.trim().parse::<f64>().ok());
    let custom_height = attr_local(e, "customHeight")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let hidden = attr_local(e, "hidden")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    let outline_level = attr_local(e, "outlineLevel")?
        .and_then(|s| s.trim().parse::<u8>().ok())
        .unwrap_or(0);

    let explicitly_sized = custom_height || ht_opt.is_some();
    if !explicitly_sized && !hidden && outline_level == 0 {
        return Ok(());
    }

    let sh = sheet_mut_or_err(wb, sheet_id)?;
    sh.rows
        .try_ensure_len(v_row + 1)
        .map_err(|err| IoError::Model(err.to_string()))?;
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
            },
        );
    }
    Ok(())
}

fn parse_row_cells<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    v_row: u32,
    sst: &[SharedStringEntry],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
    out_cells: &mut Vec<ParsedRowCell>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    let mut next_auto_col: u32 = 0;

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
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
                )?;
                out_cells.push(cell);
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
                )?;
                out_cells.push(cell);
            }
            Event::End(e) if e.local_name().as_ref() == "row" => break,
            Event::Eof => break,
            _ => {}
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
    sst: &[SharedStringEntry],
    stylesheet: &ParsedStylesheet,
    meta_info: &ParsedMetadataInfo,
) -> Result<ParsedRowCell, IoError> {
    let v_col = if let Some(r_attr) = attr_local(c_elem, "r")? {
        let (_r, c, _, _) = parse_a1_cell(r_attr.trim()).ok_or_else(|| {
            IoError::InvalidSpreadsheetStructure(format!("invalid cell reference r={r_attr:?}"))
        })?;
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
    let _ = v_row;

    let default_xf_style = stylesheet
        .xf_to_style_id
        .first()
        .copied()
        .unwrap_or(StyleId::DEFAULT);
    let style = match attr_local(c_elem, "s")? {
        Some(s_str) => s_str
            .trim()
            .parse::<usize>()
            .ok()
            .and_then(|xf_idx| stylesheet.xf_to_style_id.get(xf_idx).copied())
            .unwrap_or(default_xf_style),
        None => default_xf_style,
    };

    let cell_type = attr_local(c_elem, "t")?;
    let raw_cm = attr_local(c_elem, "cm")?.and_then(|s| s.trim().parse::<u32>().ok());
    let vm = attr_local(c_elem, "vm")?.and_then(|s| s.trim().parse::<u32>().ok());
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

    let mut raw_v: Option<String> = None;
    let mut inline_str: Option<SharedStringEntry> = None;
    let mut formula: Option<ParsedCellFormula> = None;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "f" => {
                    formula = parse_f_tag(reader, &e, false)?;
                }
                "v" => {
                    raw_v = Some(read_element_text(reader, &e)?);
                }
                "is" => {
                    inline_str = Some(parse_string_item(reader, &stylesheet.palette, "is")?);
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "f" => {
                    formula = parse_f_tag(reader, &e, true)?;
                }
                "v" => {
                    raw_v = Some(String::new());
                }
                "is" => {
                    inline_str = Some(SharedStringEntry {
                        plain: String::new(),
                        runs: None,
                    });
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "c" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    // Decode cell value according to `t` attribute:
    // CRITICAL RULE #4 & ReoGrid `NOTICE.md` (2026-12-23):
    // `t="str"` and `t="inlineStr"` / `t="s"` MUST NEVER be coerced through a number parser!
    // Strings with leading zeros such as `"0518431563"` stay `CellValue::Text` verbatim!
    let mut rich_runs = None;
    let mut had_cached_value = false;

    let value = match cell_type.as_deref() {
        Some("inlineStr" | "is") => {
            if let Some(entry) = inline_str {
                had_cached_value = true;
                rich_runs = entry.runs;
                let sid = wb
                    .strings
                    .try_intern(&entry.plain)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            } else if let Some(v) = raw_v {
                had_cached_value = true;
                let unescaped = unescape_openxml_xstring(&v);
                let sid = wb
                    .strings
                    .try_intern(&unescaped)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            } else {
                CellValue::Empty
            }
        }
        Some("str") => match raw_v {
            Some(v) => {
                had_cached_value = true;
                let unescaped = unescape_openxml_xstring(&v);
                let sid = wb
                    .strings
                    .try_intern(&unescaped)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            }
            None => CellValue::Empty,
        },
        Some("s") => match raw_v {
            Some(v) if !v.trim().is_empty() => {
                let idx = v.trim().parse::<usize>().map_err(|_| {
                    IoError::InvalidSpreadsheetStructure(format!("invalid SST index {v:?}"))
                })?;
                let entry = sst.get(idx).ok_or_else(|| {
                    IoError::InvalidSpreadsheetStructure(format!(
                        "SST index {idx} out of bounds (len={})",
                        sst.len()
                    ))
                })?;
                had_cached_value = true;
                rich_runs = entry.runs.clone();
                let sid = wb
                    .strings
                    .try_intern(&entry.plain)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            }
            _ => CellValue::Empty,
        },
        Some("b") => match raw_v {
            Some(v) if !v.trim().is_empty() => {
                had_cached_value = true;
                CellValue::Bool(parse_xml_bool(&v))
            }
            _ => CellValue::Empty,
        },
        Some("e") => match raw_v {
            Some(v) if !v.trim().is_empty() => {
                had_cached_value = true;
                CellValue::Error(CellError::parse(&v).unwrap_or(CellError::Value))
            }
            _ => CellValue::Empty,
        },
        Some("d") => match raw_v {
            Some(v) if !v.trim().is_empty() => {
                had_cached_value = true;
                if let Some(serial) = parse_date_input(&v, wb.date_system_1904) {
                    CellValue::from_f64(serial)
                } else {
                    let sid = wb
                        .strings
                        .try_intern(&v)
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    CellValue::Text(sid)
                }
            }
            _ => CellValue::Empty,
        },
        Some("n") | None => match raw_v {
            Some(v) if !v.trim().is_empty() => {
                had_cached_value = true;
                if let Ok(num) = v.trim().parse::<f64>() {
                    CellValue::from_f64(num)
                } else if let Some(err) = CellError::parse(v.trim()) {
                    CellValue::Error(err)
                } else if cell_type.is_none() {
                    let sid = wb
                        .strings
                        .try_intern(&v)
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    CellValue::Text(sid)
                } else {
                    CellValue::Error(CellError::Value)
                }
            }
            _ => CellValue::Empty,
        },
        Some(_) => match raw_v {
            Some(v) if !v.is_empty() => {
                had_cached_value = true;
                let sid = wb
                    .strings
                    .try_intern(&v)
                    .map_err(|e| IoError::Model(e.to_string()))?;
                CellValue::Text(sid)
            }
            _ => CellValue::Empty,
        },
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
) -> Result<(), IoError> {
    if row_cells.is_empty() {
        return Ok(());
    }

    row_cells.sort_by_key(|c| c.v_col);
    let min_col = row_cells.first().map_or(0, |c| c.v_col);
    let max_col = row_cells.last().map_or(0, |c| c.v_col);

    // Preserve any non-`XLDAPR` `cm` and/or `vm` attributes (e.g. Excel 365 Rich Data) keyed by
    // stable `(SheetId, RowId, ColId)` even if the row uses the `DenseNumericRow` fast-path!
    if row_cells
        .iter()
        .any(|c| c.non_xldapr_cm.is_some() || c.vm.is_some())
    {
        let sh = sheet_mut_or_err(wb, sheet_id)?;
        sh.ensure_grid_size(v_row + 1, max_col + 1)
            .map_err(|e| IoError::Model(e.to_string()))?;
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

    // Check if this row qualifies for the `DenseNumericRow` fast-path:
    // Every populated cell on the row must be a finite `CellValue::Number`, default style (`StyleId::DEFAULT`),
    // with no formula and no rich text!
    let eligible_dense = row_cells.iter().all(|c| {
        c.style.is_default()
            && c.formula.is_none()
            && c.rich_runs.is_none()
            && matches!(c.value, CellValue::Number(n) if n.is_finite())
    });

    if eligible_dense {
        let span_len = (max_col - min_col + 1) as usize;

        // Ensure dense bitmask storage isn't wasted on ultra-wide empty gaps (e.g. col 0 and col 5000).
        if span_len <= row_cells.len().saturating_mul(4) {
            let sh = sheet_mut_or_err(wb, sheet_id)?;
            sh.ensure_grid_size(v_row + 1, max_col + 1)
                .map_err(|e| IoError::Model(e.to_string()))?;
            let rid = sh
                .rows
                .id_at(v_row)
                .ok_or_else(|| IoError::Model(format!("missing RowId at row {v_row}")))?;

            if span_len == row_cells.len() {
                dense_nums.clear();
                dense_nums.reserve(span_len);
                for c in row_cells.iter() {
                    if let CellValue::Number(n) = c.value {
                        dense_nums.push(n);
                    }
                }
                sh.try_bulk_load_row_numbers(rid, min_col, dense_nums)
                    .map_err(|e| IoError::Model(e.to_string()))?;
            } else {
                opt_dense_nums.clear();
                opt_dense_nums.resize(span_len, None);
                for c in row_cells.iter() {
                    if let CellValue::Number(n) = c.value {
                        opt_dense_nums[(c.v_col - min_col) as usize] = Some(n);
                    }
                }
                sh.try_bulk_load_row_optional_numbers(rid, min_col, opt_dense_nums)
                    .map_err(|e| IoError::Model(e.to_string()))?;
            }
            return Ok(());
        }
    }

    // General sparse path (mixed values, styles, formulas, rich-text runs).
    let sh = sheet_mut_or_err(wb, sheet_id)?;
    sh.ensure_grid_size(v_row + 1, max_col + 1)
        .map_err(|e| IoError::Model(e.to_string()))?;
    let rid = sh
        .rows
        .id_at(v_row)
        .ok_or_else(|| IoError::Model(format!("missing RowId at row {v_row}")))?;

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

        sh.set_cell(rid, cid, c.value.clone(), assigned_fid, c.style);
        if let Some(runs) = c.rich_runs.take() {
            sh.set_rich_text(rid, cid, Some(runs));
        }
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

fn ensure_stable_range(sh: &mut SheetStore, rect: VisualRect) -> Result<StableRange, IoError> {
    sh.ensure_grid_size(rect.bottom_row + 1, rect.right_col + 1)
        .map_err(|e| IoError::Model(e.to_string()))?;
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

fn parse_sqref_ranges(sh: &mut SheetStore, sqref: &str) -> Result<Vec<StableRange>, IoError> {
    let mut out = Vec::new();
    for tok in sqref.split_whitespace() {
        if let Some(rect) = parse_a1_range_or_cell(tok) {
            // Rules on whole columns are common; they must not create a million rows.
            let bottom = if rect.bottom_row == EXCEL_MAX_ROWS - 1 { rect.top_row } else { rect.bottom_row };
            let right = if rect.right_col == EXCEL_MAX_COLS - 1 { rect.left_col } else { rect.right_col };
            sh.ensure_grid_size(bottom + 1, right + 1)
                .map_err(|e| IoError::Model(e.to_string()))?;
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
) -> Result<(), IoError> {
    if let Some(r) = attr_local(e, "ref")? {
        if let Some(rect) = parse_a1_range_or_cell(&r) {
            let sh = sheet_mut_or_err(wb, sheet_id)?;
            let range = ensure_stable_range(sh, rect)?;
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
) -> Result<(), IoError> {
    let Some(ref_str) = attr_local(start, "ref")? else {
        return skip_element(reader, start);
    };
    let Some(rect) = parse_a1_range_or_cell(&ref_str) else {
        return skip_element(reader, start);
    };

    let range = {
        let sh = sheet_mut_or_err(wb, sheet_id)?;
        ensure_stable_range(sh, rect)?
    };

    let mut column_filters: Vec<ColumnFilter> = Vec::new();
    let mut sort_specs: Vec<SortSpec> = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "filterColumn" => {
                    let col_offset = attr_local(&e, "colId")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or(0);
                    let target_vcol = rect.left_col.saturating_add(col_offset);
                    let cid_opt = {
                        let sh = sheet_mut_or_err(wb, sheet_id)?;
                        let _ = sh.cols.try_ensure_len(target_vcol + 1);
                        sh.cols.id_at(target_vcol)
                    };
                    let kind_opt = parse_filter_column_inner(reader, dxfs)?;
                    if let (Some(cid), Some(kind)) = (cid_opt, kind_opt) {
                        column_filters.push(ColumnFilter { col: cid, kind });
                    }
                }
                "sortState" => {
                    parse_sort_state_inner(reader, wb, sheet_id, &mut sort_specs)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::End(e) if e.local_name().as_ref() == "autoFilter" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    sheet_mut_or_err(wb, sheet_id)?.auto_filter = Some(AutoFilterState {
        range,
        column_filters,
        sort_specs,
    });
    Ok(())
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
                "colorFilter" => {
                    let cell_color = attr_local(&e, "cellColor")?
                        .as_deref()
                        .map(parse_xml_bool)
                        .unwrap_or(true);
                    let color_argb = attr_local(&e, "dxfId")?
                        .and_then(|s| s.trim().parse::<usize>().ok())
                        .and_then(|id| dxfs.get(id))
                        .and_then(|dxf| {
                            if cell_color {
                                dxf.bg_argb
                            } else {
                                dxf.bg_argb.or(dxf.fg_argb)
                            }
                        });
                    kind = Some(ColumnFilterKind::Color {
                        cell_color,
                        color_argb,
                    });
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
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
                "colorFilter" => {
                    let cell_color = attr_local(&e, "cellColor")?
                        .as_deref()
                        .map(parse_xml_bool)
                        .unwrap_or(true);
                    let color_argb = attr_local(&e, "dxfId")?
                        .and_then(|s| s.trim().parse::<usize>().ok())
                        .and_then(|id| dxfs.get(id))
                        .and_then(|dxf| {
                            if cell_color {
                                dxf.bg_argb
                            } else {
                                dxf.bg_argb.or(dxf.fg_argb)
                            }
                        });
                    kind = Some(ColumnFilterKind::Color {
                        cell_color,
                        color_argb,
                    });
                }
                "top10" => {
                    let flag = |name, default| {
                        attr_local(&e, name).map(|v| v.map_or(default, |v| parse_xml_bool(&v)))
                    };
                    kind = Some(ColumnFilterKind::Top {
                        count: attr_local(&e, "val")?.and_then(|v| v.parse().ok()).unwrap_or(10.0),
                        percent: flag("percent", false)?,
                        bottom: !flag("top", true)?,
                    });
                }
                "dynamicFilter" => match attr_local(&e, "type")?.as_deref() {
                    Some("aboveAverage") => kind = Some(ColumnFilterKind::Average { above: true }),
                    Some("belowAverage") => kind = Some(ColumnFilterKind::Average { above: false }),
                    _ => {}
                },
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
                _ => {}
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

fn parse_sort_state_inner<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    sort_specs: &mut Vec<SortSpec>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "sortCondition" => {
                apply_sort_condition(&e, wb, sheet_id, sort_specs)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "sortCondition" => {
                apply_sort_condition(&e, wb, sheet_id, sort_specs)?;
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
) -> Result<(), IoError> {
    let desc = attr_local(e, "descending")?
        .as_deref()
        .map(parse_xml_bool)
        .unwrap_or(false);
    if let Some(r) = attr_local(e, "ref")? {
        if let Some(rect) = parse_a1_range_or_cell(&r) {
            let sh = sheet_mut_or_err(wb, sheet_id)?;
            let _ = sh.cols.try_ensure_len(rect.left_col + 1);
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
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "dataValidation" => {
                parse_single_data_validation(reader, &e, false, wb, sheet_id)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "dataValidation" => {
                parse_single_data_validation(reader, &e, true, wb, sheet_id)?;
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
) -> Result<Option<Vec<u8>>, IoError> {
    let mut rest = Vec::with_capacity(raw.len());
    let mut kept_from = 0usize;
    let mut has_other = false;
    let mut reader = Reader::from_reader(raw.as_slice());
    let mut ext_start = 0usize;
    let mut buf = Vec::new();
    loop {
        buf.clear();
        let start = reader.buffer_position() as usize;
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "ext" => ext_start = start,
            Event::Start(e) if e.local_name().as_ref() == "dataValidations" => {
                parse_data_validations_section(&mut reader, wb, sheet_id)?;
                rest.extend_from_slice(&raw[kept_from..ext_start]);
                // The rest of this `<ext>` holds nothing but its end tag.
                while !matches!(
                    reader.read_event().map_err(|e| IoError::Xml(e.to_string()))?,
                    Event::End(_) | Event::Eof
                ) {}
                kept_from = reader.buffer_position() as usize;
            }
            Event::Empty(e) if e.local_name().as_ref() == "dataValidations" => {
                rest.extend_from_slice(&raw[kept_from..ext_start]);
                while !matches!(
                    reader.read_event().map_err(|e| IoError::Xml(e.to_string()))?,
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

    let sh = sheet_mut_or_err(wb, sheet_id)?;
    let ranges = parse_sqref_ranges(sh, &sqref)?;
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
) -> Result<(), IoError> {
    let sqref = attr_local(start, "sqref")?.unwrap_or_default();
    let ranges = {
        let sh = sheet_mut_or_err(wb, sheet_id)?;
        parse_sqref_ranges(sh, &sqref)?
    };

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

fn parse_icon_set_inner<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
) -> Result<Option<ConditionalFormatKind>, IoError> {
    let kind = match attr_local(start, "iconSet")?.as_deref() {
        Some("3TrafficLights1" | "3TrafficLights2") => IconSetKind::TrafficLights3,
        Some("3Flags") => IconSetKind::Flags3,
        Some("3Symbols" | "3Symbols2") => IconSetKind::Symbols3,
        Some("4Arrows" | "4ArrowsGray") => IconSetKind::Arrows4,
        Some("4Rating") => IconSetKind::Ratings4,
        Some("4TrafficLights") => IconSetKind::TrafficLights4,
        Some("5Arrows" | "5ArrowsGray") => IconSetKind::Arrows5,
        Some("5Quarters") => IconSetKind::Quarters5,
        Some("5Rating") => IconSetKind::Ratings5,
        _ => IconSetKind::Arrows3,
    };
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
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "hyperlink" => {
                apply_hyperlink_tag(&e, wb, sheet_id, hyperlink_targets)?;
                skip_element(reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() == "hyperlink" => {
                apply_hyperlink_tag(&e, wb, sheet_id, hyperlink_targets)?;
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

fn apply_print_area_defined_name(wb: &mut Workbook, sheet_id: SheetId, formula: &str) -> bool {
    let parts = split_top_level_args(formula);
    if parts.len() != 1 {
        return false;
    }
    let rhs = match parts[0].rfind('!') {
        Some(pos) => &parts[0][pos + 1..],
        None => parts[0],
    };
    if let Some(rect) = parse_a1_range_or_cell(rhs) {
        if let Some(sh) = wb.sheet_mut(sheet_id) {
            if let Ok(sr) = ensure_stable_range(sh, rect) {
                sh.page_setup.print_area = Some(sr);
                return true;
            }
        }
    }
    false
}

fn apply_print_titles_defined_name(wb: &mut Workbook, sheet_id: SheetId, formula: &str) -> bool {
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
                if r1 > 0 && r2 >= r1 && r2 <= EXCEL_MAX_ROWS {
                    if let Some(sh) = wb.sheet_mut(sheet_id) {
                        if sh.rows.try_ensure_len(r2).is_ok() {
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
            }
            return false;
        } else if let (Some(c1), Some(c2)) =
            (col_letters_to_index(a_clean), col_letters_to_index(b_clean))
        {
            if c2 >= c1 && c2 < EXCEL_MAX_COLS {
                if let Some(sh) = wb.sheet_mut(sheet_id) {
                    if sh.cols.try_ensure_len(c2 + 1).is_ok() {
                        if let (Some(id1), Some(id2)) = (sh.cols.id_at(c1), sh.cols.id_at(c2)) {
                            sh.page_setup.print_title_cols = Some((id1, id2));
                            applied_any = true;
                            continue;
                        }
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
