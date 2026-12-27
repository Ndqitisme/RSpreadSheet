//! Streaming OpenXML `.xlsx` / `.xlsm` writer (`write_xlsx_bytes`) with:
//! - Automatic `[MS-XLSX]` `_xlfn.` / `_xlws.` / `_xlpm.` formula prefixing.
//! - Automatic creation or depth-safe non-destructive splicing of `xl/metadata.xml` (`XLDAPR`
//!   `{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`), `sheetMetadata` relationship, `[Content_Types].xml`
//!   override, `cm="<idx>"` + `<f t="array" ref="...">` on Dynamic Array anchor cells, AND
//!   preservation of non-`XLDAPR` `cm`/`vm` attributes (e.g. Excel 365 Rich Data).
//! - Exact `SheetId` ↔ `(sheetId, r:id, target path)` binding preservation (immune to out-of-order
//!   `.rels` or sheet deletion/insertion), orphan `sheet{k}.xml.rels` cleanup on deleted sheets
//!   and deleted external hyperlinks, and preservation of non-worksheet tabs (Chartsheets).
//! - Complete W3C XML Namespace validity (`0 Undeclared prefix`) across `<extLst>` round-trips.
//! - 100% byte-for-byte preservation of Unknown Parts (`xl/charts/*`, `xl/pivotTables/*`,
//!   `xl/pivotCache/*`, `xl/drawings/*`, `xl/media/*`, `xl/slicers/*`, `xl/vbaProject.bin`,
//!   `docProps/*`, `customXml/*`), `<drawing>`/`<legacyDrawing>`/`<tableParts>`, `.rels`, and
//!   `[Content_Types].xml`.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::{BufWriter, Write};
use std::sync::Arc;

use quick_xml::Reader;
use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::writer::Writer;
use rspreadsheet_locale::round_15_significant;
use rspreadsheet_model::{
    CellCoord, CellError, CellStyle, CellValue, CellView, CfValueObject, ColId, ColumnFilterKind,
    ComparisonOperator, ConditionalFormatKind, DataValidationKind, Hyperlink, IconSetKind,
    PageOrder, PageOrientation, RichTextRun, RowId, SheetId, SheetStore, SheetVisibility,
    SortOrder, StableRange, StringId, StyleId, TextOperator, ValidationErrorStyle, VisualRect,
    Workbook, col_index_to_letters, excel_names_eq_ignore_case, format_a1, quote_sheet_name,
    resolve_stable_range, rule_base_cell,
};

use crate::opc::{OpcWriter, ZipCompression};
use crate::xlsx::comments::{
    CT_COMMENTS, CT_VML_DRAWING, REL_TYPE_VML_DRAWING, plan_sheet_comments,
};
use crate::xlsx::drawing::{
    REL_TYPE_DRAWING_STRICT, collect_shifted_drawing_parts, rewrite_drawing_xml_anchors,
};
use crate::xlsx::metadata::{
    CONTENT_TYPE_SHEET_METADATA, INTERNAL_ROUNDTRIP_SIDECAR_PATH, OpcRelationship,
    PreservedCellMeta, PreservedWorkbookTab, REL_TYPE_SHEET_METADATA, RoundtripSidecar,
    UnsupportedContentReport, build_or_merge_xldapr_metadata, decode_roundtrip_sidecar,
    encode_roundtrip_sidecar, is_internal_sidecar_path, parse_rels_xml, resolve_opc_target,
    write_rels_xml,
};
use crate::xlsx::prefix::ensure_openxml_formula_prefixes;
use crate::xlsx::reader::{
    parse_a1_range_or_cell, parse_workbook_sheet_decls_and_ext_refs, px_to_excel_col_width,
    px_to_points, rels_path_for,
};
use crate::xlsx::styles::{ExportDxf, write_styles_xml_with_export_dxfs, write_underline_tag};
use crate::xlsx::xml_util::{
    attr_local, ensure_ext_lst_namespaces, escape_openxml_xstring, needs_xml_space_preserve,
    skip_element,
};
use crate::{FormulaExport, FormulaExportSource, IoError};

const REL_TYPE_OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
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
const REL_TYPE_CALC_CHAIN: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain";
const REL_TYPE_CALC_CHAIN_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/calcChain";
const REL_TYPE_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const REL_TYPE_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
const REL_TYPE_TABLE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

const CT_WORKBOOK_XLSX: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const CT_WORKBOOK_XLSM: &str = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
const CT_WORKSHEET: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const CT_STYLES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const CT_SHARED_STRINGS: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const CT_RELS: &str = "application/vnd.openxmlformats-package.relationships+xml";
const CT_XML: &str = "application/xml";
const CT_VBA_PROJECT: &str = "application/vnd.ms-office.vbaProject";

#[derive(Clone, PartialEq, Eq, Hash)]
struct RichRunHashKey {
    text: String,
    font_family: Option<String>,
    font_size_bits: Option<u32>,
    bold: bool,
    italic: bool,
    underline: rspreadsheet_model::UnderlineStyle,
    strike: bool,
    fg_argb: Option<u32>,
}

impl RichRunHashKey {
    fn from_run(r: &RichTextRun) -> Self {
        let font_size_bits = r.font_size_pt.map(|v| {
            if v == 0.0 {
                0.0f32.to_bits()
            } else if v.is_nan() {
                f32::NAN.to_bits()
            } else {
                v.to_bits()
            }
        });
        Self {
            text: r.text.clone(),
            font_family: r.font_family.clone(),
            font_size_bits,
            bold: r.bold,
            italic: r.italic,
            underline: r.underline,
            strike: r.strike,
            fg_argb: r.fg_argb,
        }
    }
}

enum SstItem {
    Plain(StringId),
    Rich(Vec<RichTextRun>),
}

#[derive(Default)]
struct SharedStringsBuilder {
    entries: Vec<SstItem>,
    /// Direct `StringId -> sst_idx` lookup (`u32::MAX` = not yet emitted), avoiding cloning every
    /// unique workbook string twice during export.
    sid_to_sst: Vec<u32>,
    rich_index: HashMap<Vec<RichRunHashKey>, u32>,
    total_refs: u32,
}

impl SharedStringsBuilder {
    fn intern_plain_id(&mut self, sid: StringId) -> u32 {
        self.total_refs = self.total_refs.saturating_add(1);
        let idx = sid.0 as usize;
        if idx >= self.sid_to_sst.len() {
            self.sid_to_sst.resize(idx + 1, u32::MAX);
        }
        let existing = self.sid_to_sst[idx];
        if existing != u32::MAX {
            return existing;
        }
        let sst_idx = self.entries.len() as u32;
        self.entries.push(SstItem::Plain(sid));
        self.sid_to_sst[idx] = sst_idx;
        sst_idx
    }

    fn intern_rich(&mut self, runs: &[RichTextRun]) -> u32 {
        self.total_refs = self.total_refs.saturating_add(1);
        let key: Vec<RichRunHashKey> = runs.iter().map(RichRunHashKey::from_run).collect();
        if let Some(&idx) = self.rich_index.get(&key) {
            return idx;
        }
        let idx = self.entries.len() as u32;
        self.entries.push(SstItem::Rich(runs.to_vec()));
        self.rich_index.insert(key, idx);
        idx
    }

    fn write_xml_to<W: Write>(self, wb: &Workbook, out: W) -> Result<W, IoError> {
        let SharedStringsBuilder {
            entries,
            sid_to_sst,
            rich_index,
            total_refs,
        } = self;
        drop(sid_to_sst);
        drop(rich_index);

        let mut writer = Writer::new(out);
        writer
            .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
            .map_err(|e| IoError::Xml(e.to_string()))?;

        let mut root = BytesStart::new("sst");
        let count_s = total_refs.to_string();
        let uniq_s = entries.len().to_string();
        root.extend_attributes([
            (
                "xmlns",
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            ),
            ("count", count_s.as_str()),
            ("uniqueCount", uniq_s.as_str()),
        ]);
        writer
            .write_event(Event::Start(root))
            .map_err(|e| IoError::Xml(e.to_string()))?;

        for item in &entries {
            writer
                .write_event(Event::Start(BytesStart::new("si")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            match item {
                SstItem::Plain(sid) => {
                    write_t_tag(&mut writer, wb.strings.get(*sid))?;
                }
                SstItem::Rich(runs) => {
                    for run in runs {
                        write_rich_run(&mut writer, run)?;
                    }
                }
            }
            writer
                .write_event(Event::End(BytesEnd::new("si")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }

        writer
            .write_event(Event::End(BytesEnd::new("sst")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        Ok(writer.into_inner())
    }
}

fn write_t_tag<W: Write>(writer: &mut Writer<W>, text: &str) -> Result<(), IoError> {
    let escaped_x = escape_openxml_xstring(text);
    let mut t = BytesStart::new("t");
    if needs_xml_space_preserve(&escaped_x) {
        t.push_attribute(("xml:space", "preserve"));
    }
    writer
        .write_event(Event::Start(t))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::Text(BytesText::new(&escaped_x)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("t")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_rich_run<W: Write>(writer: &mut Writer<W>, run: &RichTextRun) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("r")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let has_props = run.font_family.is_some()
        || run.font_size_pt.is_some()
        || run.bold
        || run.italic
        || run.strike
        || run.underline.is_underlined()
        || run.fg_argb.is_some();

    if has_props {
        writer
            .write_event(Event::Start(BytesStart::new("rPr")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        if run.bold {
            writer
                .write_event(Event::Empty(BytesStart::new("b")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if run.italic {
            writer
                .write_event(Event::Empty(BytesStart::new("i")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if run.strike {
            writer
                .write_event(Event::Empty(BytesStart::new("strike")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        write_underline_tag(writer, run.underline)?;
        if let Some(sz_pt) = run.font_size_pt {
            if sz_pt.is_finite() && sz_pt > 0.0 {
                let mut sz = BytesStart::new("sz");
                let sz_s = format!("{sz_pt}");
                sz.push_attribute(("val", sz_s.as_str()));
                writer
                    .write_event(Event::Empty(sz))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
        }
        if let Some(argb) = run.fg_argb {
            let mut col = BytesStart::new("color");
            let hex = format!("{argb:08X}");
            col.push_attribute(("rgb", hex.as_str()));
            writer
                .write_event(Event::Empty(col))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if let Some(ref fam) = run.font_family {
            let mut rf = BytesStart::new("rFont");
            rf.push_attribute(("val", fam.as_str()));
            writer
                .write_event(Event::Empty(rf))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("rPr")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    write_t_tag(writer, &run.text)?;

    writer
        .write_event(Event::End(BytesEnd::new("r")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

enum SheetRelsUpdate {
    Unchanged,
    Updated(Vec<u8>),
    RemoveEmpty,
}

#[derive(Clone, Debug)]
struct PlannedSheet {
    xml_sheet_id: u32,
    rel_id: String,
    rel_target: String, // relative to `xl/`, e.g. `"worksheets/sheet1.xml"`
    zip_path: String,   // `"xl/worksheets/sheet1.xml"`
}

#[derive(Clone, Debug)]
enum FinalWorkbookTab {
    Worksheet {
        sheet_idx: usize,
        xml_sheet_id: u32,
        rel_id: String,
    },
    NonWorksheet {
        name: String,
        xml_sheet_id: u32,
        state: Option<String>,
        rel_id: String,
    },
}

/// Recovers round-trip binding info from `INTERNAL_ROUNDTRIP_SIDECAR_PATH`, falling back to
/// parsing any preserved `"xl/workbook.xml"` + `preserved_wb_rels` if the sidecar wasn't present.
fn load_or_fallback_roundtrip_sidecar(
    wb: &Workbook,
    preserved_wb_rels: &[OpcRelationship],
) -> Result<RoundtripSidecar, IoError> {
    if let Some(raw_sidecar) = find_raw_entry_ci(
        &wb.unknown_parts.raw_zip_entries,
        INTERNAL_ROUNDTRIP_SIDECAR_PATH,
    ) {
        return decode_roundtrip_sidecar(raw_sidecar);
    }

    let Some(raw_wb_xml) = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "xl/workbook.xml")
    else {
        return Ok(RoundtripSidecar::default());
    };

    let (decls, external_ref_rids) = parse_workbook_sheet_decls_and_ext_refs(raw_wb_xml)?;
    let rel_by_id: HashMap<&str, &OpcRelationship> = preserved_wb_rels
        .iter()
        .map(|r| (r.id.as_str(), r))
        .collect();

    let mut tabs = Vec::with_capacity(decls.len());
    let mut used_xml_ids: HashSet<u32> = decls
        .iter()
        .filter_map(|d| d.xml_sheet_id.filter(|&id| id > 0))
        .collect();
    let mut next_fallback_id = 1u32;
    let mut next_model_ws_idx = 0u16;

    for decl in decls {
        let xml_sheet_id = match decl.xml_sheet_id.filter(|&id| id > 0) {
            Some(id) => id,
            None => {
                while used_xml_ids.contains(&next_fallback_id) {
                    next_fallback_id = next_fallback_id.saturating_add(1);
                }
                let id = next_fallback_id;
                used_xml_ids.insert(id);
                id
            }
        };
        let Some(rel) = rel_by_id.get(decl.rel_id.as_str()).copied() else {
            continue;
        };
        if rel.rel_type == REL_TYPE_WORKSHEET || rel.rel_type == REL_TYPE_WORKSHEET_STRICT {
            let zip_path = resolve_opc_target("xl", &rel.target);
            tabs.push(PreservedWorkbookTab::Worksheet {
                model_sheet_id: SheetId(next_model_ws_idx),
                xml_sheet_id,
                rel_id: decl.rel_id,
                rel_target: rel.target.clone(),
                zip_path,
            });
            next_model_ws_idx = next_model_ws_idx.saturating_add(1);
        } else {
            tabs.push(PreservedWorkbookTab::NonWorksheet {
                name: decl.name,
                xml_sheet_id,
                state: decl.raw_state,
                rel_id: decl.rel_id,
            });
        }
    }

    Ok(RoundtripSidecar {
        orig_wb_path: Some("xl/workbook.xml".to_string()),
        xf0_style_id: None,
        xf0_style: None,
        tabs,
        cell_meta: Vec::new(),
        sheet_protections: Vec::new(),
        external_ref_rids,
        unsupported: UnsupportedContentReport::default(),
    })
}

/// Extracts the authoritative `cellXfs[0]` default [`CellStyle`] recorded during `.xlsx` import,
/// before any subsequent CRDT `StyleTable` re-indexing can invalidate `xf0StyleId`.
pub fn extract_xf0_style(wb: &Workbook) -> Option<CellStyle> {
    let raw_sidecar = find_raw_entry_ci(
        &wb.unknown_parts.raw_zip_entries,
        INTERNAL_ROUNDTRIP_SIDECAR_PATH,
    )?;
    let sidecar = decode_roundtrip_sidecar(raw_sidecar).ok()?;
    if let Some(style) = sidecar.xf0_style {
        return Some(style);
    }
    match sidecar.xf0_style_id {
        Some(sid) if sid != StyleId::DEFAULT => wb.styles.resolve(sid).cloned(),
        _ => Some(CellStyle::default()),
    }
}

/// Extracts the [`UnsupportedContentReport`] recorded during `.xlsx` import from the internal
/// round-trip sidecar, returning an empty report for new or clean workbooks.
pub fn extract_unsupported_content(wb: &Workbook) -> UnsupportedContentReport {
    let Some(raw_sidecar) = find_raw_entry_ci(
        &wb.unknown_parts.raw_zip_entries,
        INTERNAL_ROUNDTRIP_SIDECAR_PATH,
    ) else {
        return UnsupportedContentReport::default();
    };
    decode_roundtrip_sidecar(raw_sidecar)
        .map(|s| s.unsupported)
        .unwrap_or_default()
}

/// Clears the recorded [`UnsupportedContentReport`] on an in-memory workbook (for example after
/// the user confirms overwriting the original `.xlsx`), while preserving all other round-trip
/// sidecar metadata (`xf0Style`, sheet tab mappings, non-XLDAPR cell metadata).
pub fn clear_unsupported_content(wb: &mut Workbook) {
    let existing_key = wb
        .unknown_parts
        .raw_zip_entries
        .keys()
        .find(|k| k.eq_ignore_ascii_case(INTERNAL_ROUNDTRIP_SIDECAR_PATH))
        .cloned();
    let Some(key) = existing_key else {
        return;
    };
    let Some(raw) = wb.unknown_parts.raw_zip_entries.get(&key) else {
        return;
    };
    let Ok(mut sidecar) = decode_roundtrip_sidecar(raw) else {
        return;
    };
    if !sidecar.unsupported.has_unsupported() {
        return;
    }
    sidecar.unsupported = UnsupportedContentReport::default();
    if let Ok(encoded) = encode_roundtrip_sidecar(&sidecar) {
        wb.unknown_parts
            .raw_zip_entries
            .insert(key, Arc::from(encoded));
    }
}

/// Serializes a [`Workbook`] and its formulas (via [`FormulaExportSource`]) into a valid OpenXML
/// `.xlsx` / `.xlsm` OPC ZIP byte buffer, preserving 100% of Unknown Parts.
pub fn write_xlsx_bytes(
    wb: &Workbook,
    formulas: &dyn FormulaExportSource,
) -> Result<Vec<u8>, IoError> {
    write_xlsx_bytes_with_xf0(wb, formulas, None)
}

/// Like [`write_xlsx_bytes`], but uses `xf0_style_override` as the authoritative `cellXfs[0]`
/// default style instead of trusting a potentially stale `xf0StyleId` after CRDT `StyleTable`
/// re-indexing.
pub fn write_xlsx_bytes_with_xf0(
    wb: &Workbook,
    formulas: &dyn FormulaExportSource,
    xf0_style_override: Option<&CellStyle>,
) -> Result<Vec<u8>, IoError> {
    if wb.sheets.is_empty() {
        return Err(IoError::InvalidSpreadsheetStructure(
            "cannot export a workbook with 0 sheets".to_string(),
        ));
    }

    let preserved_wb_rels = if !wb.unknown_parts.preserved_workbook_rels.is_empty() {
        parse_rels_xml(&wb.unknown_parts.preserved_workbook_rels)?
    } else if let Some(raw) =
        find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "xl/_rels/workbook.xml.rels")
    {
        parse_rels_xml(raw)?
    } else {
        Vec::new()
    };

    let sidecar = load_or_fallback_roundtrip_sidecar(wb, &preserved_wb_rels)?;

    // 1. Collect differential `<dxf>` styles for conditional formatting rules and color filters,
    //    then serialize `xl/styles.xml` (preserving non-Calibri workbook default `xf[0]` font).
    let (dxfs, dxf_index_map, filter_color_dxf_map) = collect_workbook_dxfs(wb);
    let effective_xf0_override = xf0_style_override.or(sidecar.xf0_style.as_ref());
    let (styles_xml, style_to_xf) = write_styles_xml_with_export_dxfs(
        &wb.styles,
        &dxfs,
        sidecar.xf0_style_id,
        effective_xf0_override,
    )?;

    // 2. Pre-resolve exported formulas across all worksheets without materializing a full-sheet
    //    populated-cells `Vec` (zero intermediate cell copies on multi-million-cell workbooks!).
    let mut resolved_formulas: HashMap<CellCoord, FormulaExport> = HashMap::new();
    let mut any_dynamic_array = false;

    for sh in &wb.sheets {
        sh.for_each_populated_cell(|_, _, rid, cid, cell| {
            if let Some(fid) = cell.formula {
                let coord = CellCoord::new(sh.id, rid, cid);
                if let Some(mut fe) = formulas.formula_for_cell(coord, fid) {
                    fe.xml_formula = ensure_openxml_formula_prefixes(&fe.xml_formula);
                    if fe.is_dynamic_array {
                        any_dynamic_array = true;
                    }
                    resolved_formulas.insert(coord, fe);
                }
            }
        });
    }

    // 3. Build or non-destructively merge `xl/metadata.xml` when `any_dynamic_array == true`.
    let existing_meta_raw = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "xl/metadata.xml");
    let (merged_metadata_xml, xldapr_cm_idx) = if any_dynamic_array {
        let (xml, cm_idx) = build_or_merge_xldapr_metadata(existing_meta_raw)?;
        (Some(xml), Some(cm_idx))
    } else {
        (None, None)
    };

    // 4. Plan `xl/_rels/workbook.xml.rels` and `<sheets>` mapping each `SheetId` directly to its
    //    exact original `(sheetId, r:id, target path)` (never by `.rels` positional index `i`!).
    let existing_ws_rels: Vec<&OpcRelationship> = preserved_wb_rels
        .iter()
        .filter(|r| r.rel_type == REL_TYPE_WORKSHEET || r.rel_type == REL_TYPE_WORKSHEET_STRICT)
        .collect();

    let mut orig_ws_by_sheet_id: HashMap<SheetId, (u32, String, String, String)> = HashMap::new();
    let mut all_orig_ws_zip_paths_lower: HashSet<String> = HashSet::new();
    let mut used_xml_sheet_ids: HashSet<u32> = HashSet::new();
    let mut used_rel_ids: HashSet<String> =
        preserved_wb_rels.iter().map(|r| r.id.clone()).collect();

    for old_ws in &existing_ws_rels {
        all_orig_ws_zip_paths_lower
            .insert(resolve_opc_target("xl", &old_ws.target).to_ascii_lowercase());
    }
    for tab in &sidecar.tabs {
        match tab {
            PreservedWorkbookTab::Worksheet {
                model_sheet_id,
                xml_sheet_id,
                rel_id,
                rel_target,
                zip_path,
            } => {
                used_xml_sheet_ids.insert(*xml_sheet_id);
                used_rel_ids.insert(rel_id.clone());
                all_orig_ws_zip_paths_lower.insert(zip_path.to_ascii_lowercase());
                orig_ws_by_sheet_id.insert(
                    *model_sheet_id,
                    (
                        *xml_sheet_id,
                        rel_id.clone(),
                        rel_target.clone(),
                        zip_path.clone(),
                    ),
                );
            }
            PreservedWorkbookTab::NonWorksheet {
                xml_sheet_id,
                rel_id,
                ..
            } => {
                used_xml_sheet_ids.insert(*xml_sheet_id);
                used_rel_ids.insert(rel_id.clone());
            }
        }
    }

    let mut used_ws_targets_lower: HashSet<String> = HashSet::new();
    let mut planned_sheets: Vec<PlannedSheet> = Vec::with_capacity(wb.sheets.len());

    for (i, sh) in wb.sheets.iter().enumerate() {
        if let Some((xml_sheet_id, rel_id, rel_target, zip_path)) = orig_ws_by_sheet_id.get(&sh.id)
        {
            if !used_ws_targets_lower.contains(&zip_path.to_ascii_lowercase()) {
                used_ws_targets_lower.insert(zip_path.to_ascii_lowercase());
                planned_sheets.push(PlannedSheet {
                    xml_sheet_id: *xml_sheet_id,
                    rel_id: rel_id.clone(),
                    rel_target: rel_target.clone(),
                    zip_path: zip_path.clone(),
                });
                continue;
            }
        } else if sidecar.tabs.is_empty() {
            // Manual workbook without sidecar / `xl/workbook.xml`: match by `sh.id.0`, never `i`!
            if let Some(old_rel) = existing_ws_rels.get(sh.id.0 as usize) {
                let zip_path = resolve_opc_target("xl", &old_rel.target);
                if !used_ws_targets_lower.contains(&zip_path.to_ascii_lowercase()) {
                    used_ws_targets_lower.insert(zip_path.to_ascii_lowercase());
                    let xml_sheet_id = alloc_next_xml_sheet_id(&mut used_xml_sheet_ids);
                    planned_sheets.push(PlannedSheet {
                        xml_sheet_id,
                        rel_id: old_rel.id.clone(),
                        rel_target: old_rel.target.clone(),
                        zip_path,
                    });
                    continue;
                }
            }
        }

        // Newly added worksheet: allocate fresh `rId`, fresh `sheetId`, and a `worksheets/sheet{n}.xml`
        // target that NEVER collides with any live OR deleted original worksheet (preventing a new
        // sheet from inheriting a deleted sheet's `sheet{k}.xml.rels` drawings/charts!).
        let rel_id = alloc_next_rel_id(&mut used_rel_ids);
        let xml_sheet_id = alloc_next_xml_sheet_id(&mut used_xml_sheet_ids);
        let mut sheet_num = i + 1;
        let (rel_target, zip_path) = loop {
            let rt = format!("worksheets/sheet{sheet_num}.xml");
            let zp = format!("xl/{rt}");
            let zp_lower = zp.to_ascii_lowercase();
            if !used_ws_targets_lower.contains(&zp_lower)
                && !all_orig_ws_zip_paths_lower.contains(&zp_lower)
            {
                used_ws_targets_lower.insert(zp_lower);
                break (rt, zp);
            }
            sheet_num += 1;
        };
        planned_sheets.push(PlannedSheet {
            xml_sheet_id,
            rel_id,
            rel_target,
            zip_path,
        });
    }

    // Track deleted worksheet paths AND their orphan `xl/worksheets/_rels/sheet{k}.xml.rels` files!
    let mut deleted_part_paths_lower: HashSet<String> = HashSet::new();
    // Always drop stale `xl/calcChain.xml` (and any calcChain relationship target): Excel
    // regenerates the calculation chain automatically on open, whereas a stale `calcChain.xml`
    // referencing modified/deleted formulas triggers a File Repair / Corruption dialog in Excel!
    deleted_part_paths_lower.insert("xl/calcchain.xml".to_string());
    for r in &preserved_wb_rels {
        if r.rel_type == REL_TYPE_CALC_CHAIN || r.rel_type == REL_TYPE_CALC_CHAIN_STRICT {
            deleted_part_paths_lower
                .insert(resolve_opc_target("xl", &r.target).to_ascii_lowercase());
        }
    }
    for orig_zp_lower in &all_orig_ws_zip_paths_lower {
        if !used_ws_targets_lower.contains(orig_zp_lower) {
            deleted_part_paths_lower.insert(orig_zp_lower.clone());
            deleted_part_paths_lower.insert(rels_path_for(orig_zp_lower).to_ascii_lowercase());
        }
    }
    if let Some(ref orig_wb) = sidecar.orig_wb_path {
        if !orig_wb.eq_ignore_ascii_case("xl/workbook.xml") {
            deleted_part_paths_lower.insert(orig_wb.to_ascii_lowercase());
            deleted_part_paths_lower.insert(rels_path_for(orig_wb).to_ascii_lowercase());
        }
    }

    // Index preserved non-`XLDAPR` `cm`/`vm` attributes per worksheet.
    let mut cell_meta_by_sheet: HashMap<SheetId, HashMap<(RowId, ColId), PreservedCellMeta>> =
        HashMap::new();
    for cm in &sidecar.cell_meta {
        cell_meta_by_sheet
            .entry(cm.sheet_id)
            .or_default()
            .insert((cm.row_id, cm.col_id), *cm);
    }

    let mut sheet_protections_by_sheet: HashMap<SheetId, &str> = HashMap::new();
    for (sid, raw_xml) in &sidecar.sheet_protections {
        sheet_protections_by_sheet.insert(*sid, raw_xml.as_str());
    }

    // 5. Plan comments & worksheet `.rels` ahead of time so `[Content_Types].xml` can be built
    //    before streaming multi-megabyte worksheet XML directly into the ZIP DEFLATE writer.
    let mut comment_parts: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut taken_paths: HashSet<String> = wb
        .unknown_parts
        .raw_zip_entries
        .keys()
        .map(|p| p.to_ascii_lowercase())
        .collect();
    let mut planned_sheet_rels: Vec<(String, Vec<OpcRelationship>, bool)> =
        Vec::with_capacity(wb.sheets.len());

    for (idx, sh) in wb.sheets.iter().enumerate() {
        let plan = &planned_sheets[idx];
        let sh_rels_path = rels_path_for(&plan.zip_path);
        let existing_sh_rels =
            match find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &sh_rels_path) {
                Some(raw) => parse_rels_xml(raw)?,
                None => Vec::new(),
            };
        let sheet_dir = plan.zip_path.rsplit_once('/').map_or("", |(dir, _)| dir);
        let comments = plan_sheet_comments(
            sh,
            sheet_dir,
            &existing_sh_rels,
            |path| find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, path),
            &mut taken_paths,
        )?;
        comment_parts.extend(comments.written);
        for path in comments.removed {
            deleted_part_paths_lower.insert(path.to_ascii_lowercase());
        }
        let comment_rels_changed = comments.rels.is_some();
        let existing_sh_rels = comments.rels.unwrap_or(existing_sh_rels);
        planned_sheet_rels.push((sh_rels_path, existing_sh_rels, comment_rels_changed));
    }

    // 6. Build final `xl/_rels/workbook.xml.rels`.
    let mut final_wb_rels: Vec<OpcRelationship> = Vec::new();
    for ps in &planned_sheets {
        final_wb_rels.push(OpcRelationship {
            id: ps.rel_id.clone(),
            rel_type: REL_TYPE_WORKSHEET.to_string(),
            target: ps.rel_target.clone(),
            target_mode: None,
        });
    }

    let mut has_styles_rel = false;
    let mut has_sst_rel = false;
    let mut has_meta_rel = false;

    for r in &preserved_wb_rels {
        if r.rel_type == REL_TYPE_WORKSHEET
            || r.rel_type == REL_TYPE_WORKSHEET_STRICT
            || r.rel_type == REL_TYPE_CALC_CHAIN
            || r.rel_type == REL_TYPE_CALC_CHAIN_STRICT
        {
            continue; // Emitted accurately for surviving/added worksheets above; stale calcChain dropped.
        }
        if r.rel_type == REL_TYPE_STYLES || r.rel_type == REL_TYPE_STYLES_STRICT {
            has_styles_rel = true;
            final_wb_rels.push(OpcRelationship {
                id: r.id.clone(),
                rel_type: REL_TYPE_STYLES.to_string(),
                target: "styles.xml".to_string(),
                target_mode: None,
            });
            continue;
        }
        if r.rel_type == REL_TYPE_SHARED_STRINGS || r.rel_type == REL_TYPE_SHARED_STRINGS_STRICT {
            has_sst_rel = true;
            final_wb_rels.push(OpcRelationship {
                id: r.id.clone(),
                rel_type: REL_TYPE_SHARED_STRINGS.to_string(),
                target: "sharedStrings.xml".to_string(),
                target_mode: None,
            });
            continue;
        }
        if r.rel_type == REL_TYPE_SHEET_METADATA {
            has_meta_rel = true;
        }
        // Keep 100% of non-worksheet relationships (`chartsheet`, `vbaProject.bin`, `pivotCache`, `theme`, `customXml`, etc.)!
        final_wb_rels.push(r.clone());
    }

    if !has_styles_rel {
        final_wb_rels.push(OpcRelationship {
            id: alloc_next_rel_id(&mut used_rel_ids),
            rel_type: REL_TYPE_STYLES.to_string(),
            target: "styles.xml".to_string(),
            target_mode: None,
        });
    }
    if !has_sst_rel {
        final_wb_rels.push(OpcRelationship {
            id: alloc_next_rel_id(&mut used_rel_ids),
            rel_type: REL_TYPE_SHARED_STRINGS.to_string(),
            target: "sharedStrings.xml".to_string(),
            target_mode: None,
        });
    }
    if merged_metadata_xml.is_some() && !has_meta_rel {
        final_wb_rels.push(OpcRelationship {
            id: alloc_next_rel_id(&mut used_rel_ids),
            rel_type: REL_TYPE_SHEET_METADATA.to_string(),
            target: "metadata.xml".to_string(),
            target_mode: None,
        });
    }

    let wb_rels_xml = write_rels_xml(&final_wb_rels)?;

    // 7. Interleave surviving/added worksheets with any preserved non-worksheet tabs (Chartsheets,
    //    Dialogsheets, Macrosheets) and build `xl/workbook.xml`.
    let final_tabs = build_final_workbook_tabs(wb, &planned_sheets, &sidecar.tabs, &orig_ws_by_sheet_id);
    let live_wb_rel_ids: HashSet<&str> = final_wb_rels.iter().map(|r| r.id.as_str()).collect();
    let live_ext_ref_rids: Vec<&str> = sidecar
        .external_ref_rids
        .iter()
        .map(String::as_str)
        .filter(|rid| live_wb_rel_ids.contains(rid))
        .collect();
    let workbook_xml = write_workbook_xml(wb, &final_tabs, &live_ext_ref_rids)?;

    // 8. Build or merge `[Content_Types].xml` preserving 100% of unknown `<Default>` and `<Override>` entries!
    let has_vba_project =
        find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "xl/vbaProject.bin").is_some();
    let has_metadata_part = merged_metadata_xml.is_some() || existing_meta_raw.is_some();
    let preserved_ct = if !wb.unknown_parts.preserved_content_types.is_empty() {
        Some(wb.unknown_parts.preserved_content_types.as_slice())
    } else {
        find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "[Content_Types].xml")
    };
    let live_ws_zip_paths: Vec<&str> = planned_sheets.iter().map(|p| p.zip_path.as_str()).collect();
    let content_types_xml = build_or_merge_content_types_xml(
        preserved_ct,
        &live_ws_zip_paths,
        &deleted_part_paths_lower,
        comment_parts.keys(),
        sidecar.orig_wb_path.as_deref(),
        has_metadata_part,
        has_vba_project,
    )?;

    // 9. Build or preserve `_rels/.rels` (normalizing `officeDocument` target to `xl/workbook.xml` if needed).
    let root_rels_xml = match find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "_rels/.rels") {
        Some(raw) if sidecar.orig_wb_path.as_deref().is_none_or(|p| p.eq_ignore_ascii_case("xl/workbook.xml")) => {
            raw.to_vec()
        }
        Some(raw) => {
            let mut rrels = parse_rels_xml(raw)?;
            for r in &mut rrels {
                if r.rel_type == REL_TYPE_OFFICE_DOCUMENT {
                    r.target = "xl/workbook.xml".to_string();
                }
            }
            write_rels_xml(&rrels)?
        }
        None => write_rels_xml(&[OpcRelationship {
            id: "rId1".to_string(),
            rel_type: REL_TYPE_OFFICE_DOCUMENT.to_string(),
            target: "xl/workbook.xml".to_string(),
            target_mode: None,
        }])?,
    };

    // 10. Assemble the OPC ZIP package deterministically.
    let mut opc = OpcWriter::new();
    let mut written_paths_lower: HashSet<String> = HashSet::new();

    write_opc_part(
        &mut opc,
        &mut written_paths_lower,
        "[Content_Types].xml",
        &content_types_xml,
    )?;
    write_opc_part(&mut opc, &mut written_paths_lower, "_rels/.rels", &root_rels_xml)?;
    write_opc_part(
        &mut opc,
        &mut written_paths_lower,
        "xl/workbook.xml",
        &workbook_xml,
    )?;
    write_opc_part(
        &mut opc,
        &mut written_paths_lower,
        "xl/_rels/workbook.xml.rels",
        &wb_rels_xml,
    )?;
    write_opc_part(&mut opc, &mut written_paths_lower, "xl/styles.xml", &styles_xml)?;
    drop(styles_xml);

    if let Some(ref meta_bytes) = merged_metadata_xml {
        write_opc_part(&mut opc, &mut written_paths_lower, "xl/metadata.xml", meta_bytes)?;
    }

    // Stream each worksheet directly into the ZIP DEFLATE writer without materializing uncompressed
    // multi-hundred-megabyte XML buffers in RAM, collecting shared strings & updated `.rels` on the fly.
    let mut sst_builder = SharedStringsBuilder::default();
    let mut updated_sheet_rels: BTreeMap<String, Vec<u8>> = BTreeMap::new();

    for (idx, sh) in wb.sheets.iter().enumerate() {
        let plan = &planned_sheets[idx];
        let (ref sh_rels_path, ref existing_sh_rels, comment_rels_changed) =
            planned_sheet_rels[idx];
        let sh_cell_meta = cell_meta_by_sheet.get(&sh.id);
        let sh_protection = sheet_protections_by_sheet.get(&sh.id).copied();

        let entry_writer = opc.begin_stream_entry(&plan.zip_path, ZipCompression::Deflate)?;
        let mut buf_writer = BufWriter::with_capacity(64 * 1024, entry_writer);
        let rels_update = write_worksheet_xml_to(
            &mut buf_writer,
            wb,
            sh,
            existing_sh_rels,
            &style_to_xf,
            &dxf_index_map,
            &filter_color_dxf_map,
            &resolved_formulas,
            xldapr_cm_idx,
            sh_cell_meta,
            sh_protection,
            &mut sst_builder,
        )?;
        let entry_writer = buf_writer
            .into_inner()
            .map_err(|e| IoError::Xml(e.error().to_string()))?;
        entry_writer.finish()?;
        written_paths_lower.insert(plan.zip_path.to_ascii_lowercase());

        match rels_update {
            SheetRelsUpdate::Unchanged if !comment_rels_changed => {}
            SheetRelsUpdate::Unchanged if existing_sh_rels.is_empty() => {
                deleted_part_paths_lower.insert(sh_rels_path.to_ascii_lowercase());
            }
            SheetRelsUpdate::Unchanged => {
                updated_sheet_rels.insert(sh_rels_path.clone(), write_rels_xml(existing_sh_rels)?);
            }
            SheetRelsUpdate::Updated(sh_rels_bytes) => {
                updated_sheet_rels.insert(sh_rels_path.clone(), sh_rels_bytes);
            }
            SheetRelsUpdate::RemoveEmpty => {
                deleted_part_paths_lower.insert(sh_rels_path.to_ascii_lowercase());
            }
        }
    }

    // Stream `xl/sharedStrings.xml` directly into the ZIP DEFLATE writer as well.
    {
        let sst_writer = opc.begin_stream_entry("xl/sharedStrings.xml", ZipCompression::Deflate)?;
        let buf_writer = BufWriter::with_capacity(64 * 1024, sst_writer);
        let buf_writer = sst_builder.write_xml_to(wb, buf_writer)?;
        let sst_writer = buf_writer
            .into_inner()
            .map_err(|e| IoError::Xml(e.error().to_string()))?;
        sst_writer.finish()?;
        written_paths_lower.insert("xl/sharedstrings.xml".to_string());
    }

    for (path, bytes) in &comment_parts {
        write_opc_part(&mut opc, &mut written_paths_lower, path, bytes)?;
    }
    for (rels_path, rels_bytes) in &updated_sheet_rels {
        write_opc_part(&mut opc, &mut written_paths_lower, rels_path, rels_bytes)?;
    }

    // Patch any preserved `xl/drawings/drawing*.xml` whose anchored rows/columns shifted due to
    // insert/delete rows or columns (unshifted drawings stay 100% untouched byte-for-byte!).
    for sh in &wb.sheets {
        if sh.drawings.is_empty() {
            continue;
        }
        let shifted_parts = collect_shifted_drawing_parts(sh);
        for (part_path, updates) in shifted_parts {
            let lower = part_path.to_ascii_lowercase();
            if written_paths_lower.contains(&lower) || deleted_part_paths_lower.contains(&lower) {
                continue;
            }
            if let Some(orig_xml) =
                find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &part_path)
            {
                let patched = rewrite_drawing_xml_anchors(orig_xml, &updates)?;
                write_opc_part(&mut opc, &mut written_paths_lower, &part_path, &patched)?;
            }
        }
    }

    // Write back all embedded media parts from `wb.media`, passing pre-compressed DEFLATE streams
    // directly through to the ZIP archive without decompression or recompression!
    for (_, asset) in wb.media.iter() {
        let lower = asset.path.to_ascii_lowercase();
        if written_paths_lower.contains(&lower) || deleted_part_paths_lower.contains(&lower) {
            continue;
        }
        match &asset.payload {
            rspreadsheet_model::MediaPayload::Raw(bytes) => {
                write_opc_part(&mut opc, &mut written_paths_lower, &asset.path, bytes)?;
            }
            rspreadsheet_model::MediaPayload::Deflated {
                compressed,
                uncompressed_len,
                crc32,
            } => {
                opc.add_precompressed_deflate(
                    &asset.path,
                    compressed,
                    *uncompressed_len as u64,
                    *crc32,
                )?;
                written_paths_lower.insert(lower);
            }
        }
    }

    // Write back 100% of untouched unknown parts (`xl/charts/*`, `xl/chartsheets/*`, `xl/pivotTables/*`,
    // `xl/vbaProject.bin`, `xl/drawings/*`, `xl/media/*`, `xl/slicers/*`, `docProps/*`, `customXml/*`,
    // untouched `.rels`, etc.), skipping internal round-trip sidecars and deleted parts!
    for (path, raw_bytes) in &wb.unknown_parts.raw_zip_entries {
        if is_internal_sidecar_path(path) {
            continue;
        }
        let lower = path.to_ascii_lowercase();
        if written_paths_lower.contains(&lower) {
            continue;
        }
        if deleted_part_paths_lower.contains(&lower) {
            continue;
        }
        write_opc_part(&mut opc, &mut written_paths_lower, path, raw_bytes)?;
    }

    Ok(opc.finish())
}

fn build_final_workbook_tabs(
    wb: &Workbook,
    planned_sheets: &[PlannedSheet],
    sidecar_tabs: &[PreservedWorkbookTab],
    orig_ws_by_sheet_id: &HashMap<SheetId, (u32, String, String, String)>,
) -> Vec<FinalWorkbookTab> {
    let live_sheet_ids: HashSet<SheetId> = wb.sheets.iter().map(|s| s.id).collect();
    let mut before_ws: HashMap<SheetId, Vec<FinalWorkbookTab>> = HashMap::new();
    let mut after_last_orig_ws: Vec<FinalWorkbookTab> = Vec::new();

    for (t_idx, tab) in sidecar_tabs.iter().enumerate() {
        if let PreservedWorkbookTab::NonWorksheet {
            name,
            xml_sheet_id,
            state,
            rel_id,
        } = tab
        {
            let non_ws = FinalWorkbookTab::NonWorksheet {
                name: name.clone(),
                xml_sheet_id: *xml_sheet_id,
                state: state.clone(),
                rel_id: rel_id.clone(),
            };
            let next_surviving_ws = sidecar_tabs[t_idx + 1..].iter().find_map(|later| match later {
                PreservedWorkbookTab::Worksheet { model_sheet_id, .. }
                    if live_sheet_ids.contains(model_sheet_id) =>
                {
                    Some(*model_sheet_id)
                }
                _ => None,
            });
            match next_surviving_ws {
                Some(anchor_sid) => before_ws.entry(anchor_sid).or_default().push(non_ws),
                None => after_last_orig_ws.push(non_ws),
            }
        }
    }

    let last_surviving_orig_sid = wb
        .sheets
        .iter()
        .rev()
        .find(|s| orig_ws_by_sheet_id.contains_key(&s.id))
        .map(|s| s.id);

    let mut final_tabs = Vec::with_capacity(wb.sheets.len() + sidecar_tabs.len());
    if last_surviving_orig_sid.is_none() {
        final_tabs.append(&mut after_last_orig_ws);
    }

    for (idx, sh) in wb.sheets.iter().enumerate() {
        if let Some(mut preceding_non_ws) = before_ws.remove(&sh.id) {
            final_tabs.append(&mut preceding_non_ws);
        }
        final_tabs.push(FinalWorkbookTab::Worksheet {
            sheet_idx: idx,
            xml_sheet_id: planned_sheets[idx].xml_sheet_id,
            rel_id: planned_sheets[idx].rel_id.clone(),
        });
        if Some(sh.id) == last_surviving_orig_sid {
            final_tabs.append(&mut after_last_orig_ws);
        }
    }

    final_tabs
}

fn write_opc_part(
    opc: &mut OpcWriter,
    written_paths_lower: &mut HashSet<String>,
    path: &str,
    data: &[u8],
) -> Result<(), IoError> {
    opc.add_auto(path, data)?;
    written_paths_lower.insert(path.to_ascii_lowercase());
    Ok(())
}

fn find_raw_entry_ci<'a>(
    map: &'a BTreeMap<String, Arc<[u8]>>,
    target: &str,
) -> Option<&'a [u8]> {
    if let Some(v) = map.get(target) {
        return Some(v.as_ref());
    }
    map.iter()
        .find(|(k, _)| k.eq_ignore_ascii_case(target))
        .map(|(_, v)| v.as_ref())
}

fn alloc_next_rel_id(used: &mut HashSet<String>) -> String {
    let mut n = 1u32;
    loop {
        let cand = format!("rId{n}");
        if !used.contains(&cand) {
            used.insert(cand.clone());
            return cand;
        }
        n += 1;
    }
}

fn alloc_next_xml_sheet_id(used: &mut HashSet<u32>) -> u32 {
    let mut n = 1u32;
    loop {
        if !used.contains(&n) {
            used.insert(n);
            return n;
        }
        n = n.saturating_add(1);
    }
}

type CollectedWorkbookDxfs = (
    Vec<ExportDxf>,
    HashMap<usize, u32>,
    HashMap<(usize, ColId), u32>,
);

fn collect_workbook_dxfs(wb: &Workbook) -> CollectedWorkbookDxfs {
    // Maps `(sheet_idx << 20 | rule_idx)` to `dxfId` for CF rules, and `(sheet_idx, col_id)` to
    // `dxfId` for AutoFilter `<colorFilter>` entries (always emitting a `dxfId` for every color
    // filter mode — Cell Color, No Fill, Font Color, and Automatic Font Color — as Excel requires).
    let mut dxfs: Vec<ExportDxf> = Vec::new();
    let mut rule_to_dxf: HashMap<usize, u32> = HashMap::new();
    let mut filter_to_dxf: HashMap<(usize, ColId), u32> = HashMap::new();

    let mut intern_dxf = |entry: ExportDxf| -> u32 {
        match dxfs.iter().position(|existing| *existing == entry) {
            Some(pos) => pos as u32,
            None => {
                let id = dxfs.len() as u32;
                dxfs.push(entry);
                id
            }
        }
    };

    for (s_idx, sh) in wb.sheets.iter().enumerate() {
        for (r_idx, rule) in sh.conditional_formats.iter().enumerate() {
            if let Some(st) = rule.kind.style() {
                let dxf_id = intern_dxf(ExportDxf::ConditionalFormat(st.clone()));
                rule_to_dxf.insert((s_idx << 20) | r_idx, dxf_id);
            }
        }
        if let Some(ref af) = sh.auto_filter {
            for cf in &af.column_filters {
                if let ColumnFilterKind::Color {
                    cell_color,
                    color_argb,
                } = cf.kind
                {
                    let entry = match color_argb {
                        Some(argb) => ExportDxf::ColorFilterSolid(0xFF00_0000 | (argb & 0x00FF_FFFF)),
                        None if cell_color => ExportDxf::ColorFilterNoFill,
                        None => ExportDxf::ColorFilterAutoFont,
                    };
                    let dxf_id = intern_dxf(entry);
                    filter_to_dxf.insert((s_idx, cf.col), dxf_id);
                }
            }
        }
    }
    (dxfs, rule_to_dxf, filter_to_dxf)
}

fn write_workbook_xml(
    wb: &Workbook,
    final_tabs: &[FinalWorkbookTab],
    external_ref_rids: &[&str],
) -> Result<Vec<u8>, IoError> {
    let mut sheet_id_to_tab_idx: HashMap<SheetId, usize> = HashMap::with_capacity(wb.sheets.len());
    for (tab_idx, tab) in final_tabs.iter().enumerate() {
        if let FinalWorkbookTab::Worksheet { sheet_idx, .. } = tab {
            sheet_id_to_tab_idx.insert(wb.sheets[*sheet_idx].id, tab_idx);
        }
    }

    let mut writer = Writer::new(Vec::with_capacity(1024));
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("workbook");
    root.extend_attributes([
        (
            "xmlns",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        ),
        (
            "xmlns:r",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ),
    ]);
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // `<workbookPr>`
    let mut wb_pr = BytesStart::new("workbookPr");
    if wb.date_system_1904 {
        wb_pr.push_attribute(("date1904", "1"));
    }
    writer
        .write_event(Event::Empty(wb_pr))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // `<bookViews><workbookView activeTab="..."/></bookViews>`
    let active_tab_idx = sheet_id_to_tab_idx
        .get(&wb.active_sheet)
        .copied()
        .or_else(|| {
            wb.sheets
                .first()
                .and_then(|s| sheet_id_to_tab_idx.get(&s.id).copied())
        })
        .unwrap_or(0);
    writer
        .write_event(Event::Start(BytesStart::new("bookViews")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut wv = BytesStart::new("workbookView");
    let at_s = active_tab_idx.to_string();
    wv.push_attribute(("activeTab", at_s.as_str()));
    writer
        .write_event(Event::Empty(wv))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("bookViews")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // `<sheets>` (both live worksheets and preserved non-worksheet tabs like Chartsheets!)
    writer
        .write_event(Event::Start(BytesStart::new("sheets")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    for tab in final_tabs {
        match tab {
            FinalWorkbookTab::Worksheet {
                sheet_idx,
                xml_sheet_id,
                rel_id,
            } => {
                let sh = &wb.sheets[*sheet_idx];
                let mut s_elem = BytesStart::new("sheet");
                let sheet_id_s = xml_sheet_id.to_string();
                s_elem.extend_attributes([
                    ("name", sh.name.as_str()),
                    ("sheetId", sheet_id_s.as_str()),
                ]);
                match sh.visible {
                    SheetVisibility::Visible => {}
                    SheetVisibility::Hidden => s_elem.push_attribute(("state", "hidden")),
                    SheetVisibility::VeryHidden => s_elem.push_attribute(("state", "veryHidden")),
                }
                s_elem.push_attribute(("r:id", rel_id.as_str()));
                writer
                    .write_event(Event::Empty(s_elem))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            FinalWorkbookTab::NonWorksheet {
                name,
                xml_sheet_id,
                state,
                rel_id,
            } => {
                let mut s_elem = BytesStart::new("sheet");
                let sheet_id_s = xml_sheet_id.to_string();
                s_elem.extend_attributes([("name", name.as_str()), ("sheetId", sheet_id_s.as_str())]);
                if let Some(ref st) = state {
                    s_elem.push_attribute(("state", st.as_str()));
                }
                s_elem.push_attribute(("r:id", rel_id.as_str()));
                writer
                    .write_event(Event::Empty(s_elem))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
        }
    }
    writer
        .write_event(Event::End(BytesEnd::new("sheets")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // `<externalReferences>` (strict ECMA-376 position: immediately after `</sheets>`, before `<definedNames>`!)
    if !external_ref_rids.is_empty() {
        writer
            .write_event(Event::Start(BytesStart::new("externalReferences")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for rid in external_ref_rids {
            let mut ext_ref = BytesStart::new("externalReference");
            ext_ref.push_attribute(("r:id", *rid));
            writer
                .write_event(Event::Empty(ext_ref))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("externalReferences")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // `<definedNames>`
    let all_dns = collect_export_defined_names(wb, &sheet_id_to_tab_idx);
    if !all_dns.is_empty() {
        writer
            .write_event(Event::Start(BytesStart::new("definedNames")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for dn in &all_dns {
            let mut elem = BytesStart::new("definedName");
            elem.push_attribute(("name", dn.name.as_str()));
            if let Some(local_idx) = dn.local_sheet_idx {
                let ls_s = local_idx.to_string();
                elem.push_attribute(("localSheetId", ls_s.as_str()));
            }
            if dn.hidden {
                elem.push_attribute(("hidden", "1"));
            }
            if let Some(ref comment) = dn.comment {
                elem.push_attribute(("comment", comment.as_str()));
            }
            writer
                .write_event(Event::Start(elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let xml_f = ensure_openxml_formula_prefixes(&dn.formula);
            writer
                .write_event(Event::Text(BytesText::new(&xml_f)))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("definedName")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("definedNames")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // Preserved workbook-level `<extLst>` (guaranteed W3C XML Namespace complete!).
    if let Some(ref raw_ext) = wb.unknown_parts.workbook_ext_lst {
        use std::io::Write;
        let ns_safe = ensure_ext_lst_namespaces(raw_ext, &[], &["r"])?;
        writer
            .get_mut()
            .write_all(&ns_safe)
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("workbook")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(writer.into_inner())
}

struct ExportDefinedName {
    name: String,
    local_sheet_idx: Option<usize>,
    formula: String,
    comment: Option<String>,
    hidden: bool,
}

fn collect_export_defined_names(
    wb: &Workbook,
    sheet_id_to_tab_idx: &HashMap<SheetId, usize>,
) -> Vec<ExportDefinedName> {
    let mut out = Vec::new();
    for dn in &wb.defined_names {
        let local_sheet_idx = match dn.scope {
            Some(sid) => {
                // If `sid` was deleted from `wb.sheets`, DROP this local defined name instead of
                // leaking it into workbook-global scope (`localSheetId = None`)!
                let Some(&tab_idx) = sheet_id_to_tab_idx.get(&sid) else {
                    continue;
                };
                if let Some(sh) = wb.sheet(sid) {
                    if excel_names_eq_ignore_case(&dn.name, "_xlnm.Print_Area")
                        && sh.page_setup.print_area.is_some()
                    {
                        // Authoritative `sh.page_setup.print_area` is synthesized below with the
                        // current sheet name & current range!
                        continue;
                    }
                    if excel_names_eq_ignore_case(&dn.name, "_xlnm.Print_Titles")
                        && (sh.page_setup.print_title_rows.is_some()
                            || sh.page_setup.print_title_cols.is_some())
                    {
                        continue;
                    }
                }
                Some(tab_idx)
            }
            None => None,
        };
        out.push(ExportDefinedName {
            name: dn.name.clone(),
            local_sheet_idx,
            formula: dn.formula.clone(),
            comment: dn.comment.clone(),
            hidden: dn.hidden,
        });
    }

    // Synthesize `_xlnm.Print_Area` and `_xlnm.Print_Titles` from `sheet.page_setup` using the
    // worksheet's current name, current `StableRange`, and exact `<sheets>` tab index.
    for sh in &wb.sheets {
        let Some(&tab_idx) = sheet_id_to_tab_idx.get(&sh.id) else {
            continue;
        };
        let quoted_sh = quote_sheet_name(&sh.name);
        if let Some(ref pa) = sh.page_setup.print_area {
            let already = out.iter().any(|d| {
                d.local_sheet_idx == Some(tab_idx)
                    && excel_names_eq_ignore_case(&d.name, "_xlnm.Print_Area")
            });
            if !already {
                if let Some(rect) = resolve_stable_range(pa, &sh.rows, &sh.cols) {
                    let formula = format!(
                        "{}!{}:{}",
                        quoted_sh,
                        format_a1(rect.top_row, rect.left_col, true, true),
                        format_a1(rect.bottom_row, rect.right_col, true, true)
                    );
                    out.push(ExportDefinedName {
                        name: "_xlnm.Print_Area".to_string(),
                        local_sheet_idx: Some(tab_idx),
                        formula,
                        comment: None,
                        hidden: false,
                    });
                }
            }
        }

        let has_title_rows = sh.page_setup.print_title_rows.is_some();
        let has_title_cols = sh.page_setup.print_title_cols.is_some();
        if has_title_rows || has_title_cols {
            let already = out.iter().any(|d| {
                d.local_sheet_idx == Some(tab_idx)
                    && excel_names_eq_ignore_case(&d.name, "_xlnm.Print_Titles")
            });
            if !already {
                let mut parts = Vec::new();
                if let Some((c1, c2)) = sh.page_setup.print_title_cols {
                    if let (Some(vc1), Some(vc2)) = (sh.cols.index_of(c1), sh.cols.index_of(c2)) {
                        let lo = vc1.min(vc2);
                        let hi = vc1.max(vc2);
                        parts.push(format!(
                            "{}!${}:${}",
                            quoted_sh,
                            col_index_to_letters(lo),
                            col_index_to_letters(hi)
                        ));
                    }
                }
                if let Some((r1, r2)) = sh.page_setup.print_title_rows {
                    if let (Some(vr1), Some(vr2)) = (sh.rows.index_of(r1), sh.rows.index_of(r2)) {
                        let lo = vr1.min(vr2) + 1;
                        let hi = vr1.max(vr2) + 1;
                        parts.push(format!("{}!${lo}:${hi}", quoted_sh));
                    }
                }
                if !parts.is_empty() {
                    out.push(ExportDefinedName {
                        name: "_xlnm.Print_Titles".to_string(),
                        local_sheet_idx: Some(tab_idx),
                        formula: parts.join(","),
                        comment: None,
                        hidden: false,
                    });
                }
            }
        }
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn write_worksheet_xml_to<W: Write>(
    out: W,
    wb: &Workbook,
    sh: &SheetStore,
    existing_sh_rels: &[OpcRelationship],
    style_to_xf: &[u32],
    dxf_index_map: &HashMap<usize, u32>,
    filter_color_dxf_map: &HashMap<(usize, ColId), u32>,
    resolved_formulas: &HashMap<CellCoord, FormulaExport>,
    xldapr_cm_idx: Option<u32>,
    sh_cell_meta: Option<&HashMap<(RowId, ColId), PreservedCellMeta>>,
    sheet_protection_xml: Option<&str>,
    sst_builder: &mut SharedStringsBuilder,
) -> Result<SheetRelsUpdate, IoError> {
    let sheet_idx = wb
        .sheets
        .iter()
        .position(|s| s.id == sh.id)
        .unwrap_or(0);

    let mut writer = Writer::new(out);
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("worksheet");
    root.extend_attributes([
        (
            "xmlns",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        ),
        (
            "xmlns:r",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ),
    ]);
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 1. `<sheetPr>` (strict ECMA-376 position #1)
    if sh.tab_color_argb.is_some() || sh.page_setup.use_fit_to_page {
        writer
            .write_event(Event::Start(BytesStart::new("sheetPr")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        if let Some(argb) = sh.tab_color_argb {
            let mut tc = BytesStart::new("tabColor");
            let hex = format!("{argb:08X}");
            tc.push_attribute(("rgb", hex.as_str()));
            writer
                .write_event(Event::Empty(tc))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        if sh.page_setup.use_fit_to_page {
            let mut psp = BytesStart::new("pageSetUpPr");
            psp.push_attribute(("fitToPage", "1"));
            writer
                .write_event(Event::Empty(psp))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("sheetPr")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 2. `<dimension ref="..."/>`
    let dim_ref = match sh.used_visual_bounds() {
        Some(rect) => format_visual_rect_a1(rect),
        None => "A1".to_string(),
    };
    let mut dim_elem = BytesStart::new("dimension");
    dim_elem.push_attribute(("ref", dim_ref.as_str()));
    writer
        .write_event(Event::Empty(dim_elem))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 3. `<sheetViews>` (with optional Freeze Panes `<pane>`)
    writer
        .write_event(Event::Start(BytesStart::new("sheetViews")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut sv = BytesStart::new("sheetView");
    if !sh.show_gridlines {
        sv.push_attribute(("showGridLines", "0"));
    }
    if sh.show_formulas {
        sv.push_attribute(("showFormulas", "1"));
    }
    sv.push_attribute(("workbookViewId", "0"));
    if sh.id == wb.active_sheet {
        sv.push_attribute(("tabSelected", "1"));
    }
    if sh.frozen_rows > 0 || sh.frozen_cols > 0 {
        writer
            .write_event(Event::Start(sv))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let mut pane = BytesStart::new("pane");
        if sh.frozen_cols > 0 {
            let xs = sh.frozen_cols.to_string();
            pane.push_attribute(("xSplit", xs.as_str()));
        }
        if sh.frozen_rows > 0 {
            let ys = sh.frozen_rows.to_string();
            pane.push_attribute(("ySplit", ys.as_str()));
        }
        let top_left = format_a1(sh.frozen_rows, sh.frozen_cols, false, false);
        let active_pane = match (sh.frozen_rows > 0, sh.frozen_cols > 0) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            (false, true) => "topRight",
            (false, false) => "topLeft",
        };
        pane.extend_attributes([
            ("topLeftCell", top_left.as_str()),
            ("activePane", active_pane),
            ("state", "frozen"),
        ]);
        writer
            .write_event(Event::Empty(pane))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new("sheetView")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    } else {
        writer
            .write_event(Event::Empty(sv))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("sheetViews")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 4. `<sheetFormatPr>`
    let mut sfp = BytesStart::new("sheetFormatPr");
    let def_row_pt = format!("{}", px_to_points(sh.rows.default_size_px()));
    let def_col_w = format!("{:.4}", px_to_excel_col_width(sh.cols.default_size_px()));
    sfp.extend_attributes([
        ("defaultRowHeight", def_row_pt.as_str()),
        ("defaultColWidth", def_col_w.as_str()),
    ]);
    writer
        .write_event(Event::Empty(sfp))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 5. `<cols>` (ONLY emitted when at least one column has custom width / hidden / outline!)
    let col_runs = collect_custom_col_runs(sh);
    if !col_runs.is_empty() {
        writer
            .write_event(Event::Start(BytesStart::new("cols")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for (min_1b, max_1b, m) in col_runs {
            let mut c_elem = BytesStart::new("col");
            let min_s = min_1b.to_string();
            let max_s = max_1b.to_string();
            let w_s = format!("{:.6}", px_to_excel_col_width(m.size_px));
            c_elem.extend_attributes([
                ("min", min_s.as_str()),
                ("max", max_s.as_str()),
                ("width", w_s.as_str()),
            ]);
            if m.explicitly_sized {
                c_elem.push_attribute(("customWidth", "1"));
            }
            if m.hidden {
                c_elem.push_attribute(("hidden", "1"));
            }
            if m.outline_level > 0 {
                let ol_s = m.outline_level.to_string();
                c_elem.push_attribute(("outlineLevel", ol_s.as_str()));
            }
            writer
                .write_event(Event::Empty(c_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("cols")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 6. `<sheetData>`
    let mut hyperlinks_to_write: Vec<(u32, u32, Hyperlink)> = Vec::new();
    write_sheet_data_section(
        &mut writer,
        wb,
        sh,
        style_to_xf,
        resolved_formulas,
        xldapr_cm_idx,
        sh_cell_meta,
        sst_builder,
        &mut hyperlinks_to_write,
    )?;

    // 6b. `<sheetProtection>` (strict ECMA-376 position: immediately after `</sheetData>`, before `<autoFilter>`!)
    if let Some(raw_prot) = sheet_protection_xml {
        writer
            .get_mut()
            .write_all(raw_prot.as_bytes())
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 7. `<autoFilter>`
    if let Some(ref af) = sh.auto_filter {
        if let Some(rect) = resolve_stable_range(&af.range, &sh.rows, &sh.cols) {
            write_auto_filter_section(&mut writer, sh, sheet_idx, af, rect, filter_color_dxf_map)?;
        }
    }

    // 8. `<mergeCells>`
    let active_merges = sh.active_merges_shared();
    if !active_merges.is_empty() {
        let mut mc_root = BytesStart::new("mergeCells");
        let cnt_s = active_merges.len().to_string();
        mc_root.push_attribute(("count", cnt_s.as_str()));
        writer
            .write_event(Event::Start(mc_root))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for (_, rect) in active_merges.iter() {
            let mut mc = BytesStart::new("mergeCell");
            let r_str = format_visual_rect_a1(*rect);
            mc.push_attribute(("ref", r_str.as_str()));
            writer
                .write_event(Event::Empty(mc))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("mergeCells")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 9. `<conditionalFormatting>`, with strictly unique positive priorities as Excel requires.
    let lowest = sh.conditional_formats.iter().map(|r| r.priority).min();
    let raise = lowest.map_or(0, |p| 1i32.saturating_sub(p).max(0));
    let mut order: Vec<usize> = (0..sh.conditional_formats.len()).collect();
    order.sort_by_key(|&i| (sh.conditional_formats[i].priority, sh.conditional_formats[i].id, i));
    let mut unique_priorities = vec![0i32; sh.conditional_formats.len()];
    let mut next_prio = 1i32;
    for idx in order {
        let desired = sh.conditional_formats[idx]
            .priority
            .saturating_add(raise)
            .max(next_prio);
        unique_priorities[idx] = desired;
        next_prio = desired.saturating_add(1);
    }
    for (r_idx, rule) in sh.conditional_formats.iter().enumerate() {
        if let Some(sqref) = format_sqref(&rule.ranges, sh) {
            let dxf_id = dxf_index_map.get(&((sheet_idx << 20) | r_idx)).copied();
            let priority = unique_priorities[r_idx];
            let (row, col) = rule_base_cell(&rule.ranges, sh).unwrap_or_default();
            let first_cell = format_a1(row, col, false, false);
            write_conditional_format_rule(&mut writer, rule, priority, &sqref, &first_cell, dxf_id)?;
        }
    }

    // 10. `<dataValidations>`
    let valid_dvs: Vec<(&rspreadsheet_model::DataValidationRule, String)> = sh
        .data_validations
        .iter()
        .filter_map(|dv| format_sqref(&dv.ranges, sh).map(|sq| (dv, sq)))
        .collect();
    if !valid_dvs.is_empty() {
        let mut dv_root = BytesStart::new("dataValidations");
        let cnt_s = valid_dvs.len().to_string();
        dv_root.push_attribute(("count", cnt_s.as_str()));
        writer
            .write_event(Event::Start(dv_root))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for (dv, sqref) in valid_dvs {
            write_data_validation_rule(&mut writer, dv, &sqref)?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("dataValidations")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 11. `<hyperlinks>` (preserving existing sheet `.rels` and pruning orphan `.rels` when the
    //     last external hyperlink on a sheet is deleted!)
    let mut final_sh_rels: Vec<OpcRelationship> = existing_sh_rels
        .iter()
        .filter(|r| r.rel_type != REL_TYPE_HYPERLINK)
        .cloned()
        .collect();
    let mut sh_rel_ids: HashSet<String> = final_sh_rels.iter().map(|r| r.id.clone()).collect();
    let had_old_hlink_rels = existing_sh_rels
        .iter()
        .any(|r| r.rel_type == REL_TYPE_HYPERLINK);
    let mut added_hlink_rels = false;

    if !hyperlinks_to_write.is_empty() {
        writer
            .write_event(Event::Start(BytesStart::new("hyperlinks")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for (vr, vc, hl) in &hyperlinks_to_write {
            let mut h_elem = BytesStart::new("hyperlink");
            let a1 = format_a1(*vr, *vc, false, false);
            h_elem.push_attribute(("ref", a1.as_str()));

            let is_external = !hl.target.is_empty()
                && (hl.target.contains("://")
                    || hl.target.starts_with("mailto:")
                    || hl.location.as_deref() != Some(hl.target.as_str()));
            if is_external {
                let rid = alloc_next_rel_id(&mut sh_rel_ids);
                h_elem.push_attribute(("r:id", rid.as_str()));
                final_sh_rels.push(OpcRelationship {
                    id: rid,
                    rel_type: REL_TYPE_HYPERLINK.to_string(),
                    target: hl.target.clone(),
                    target_mode: Some("External".to_string()),
                });
                added_hlink_rels = true;
            }
            if let Some(ref loc) = hl.location {
                h_elem.push_attribute(("location", loc.as_str()));
            } else if !is_external && !hl.target.is_empty() {
                h_elem.push_attribute(("location", hl.target.as_str()));
            }
            if let Some(ref tip) = hl.tooltip {
                h_elem.push_attribute(("tooltip", tip.as_str()));
            }
            if let Some(ref disp) = hl.display {
                h_elem.push_attribute(("display", disp.as_str()));
            }
            writer
                .write_event(Event::Empty(h_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("hyperlinks")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 12. `<printOptions>`
    let ps = &sh.page_setup;
    if ps.print_gridlines
        || ps.print_headings
        || ps.center_horizontally
        || ps.center_vertically
    {
        let mut po = BytesStart::new("printOptions");
        if ps.print_gridlines {
            po.extend_attributes([("gridLines", "1"), ("gridLinesSet", "1")]);
        }
        if ps.print_headings {
            po.push_attribute(("headings", "1"));
        }
        if ps.center_horizontally {
            po.push_attribute(("horizontalCentered", "1"));
        }
        if ps.center_vertically {
            po.push_attribute(("verticalCentered", "1"));
        }
        writer
            .write_event(Event::Empty(po))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 13. `<pageMargins>`
    {
        let m = &ps.margins;
        let mut pm = BytesStart::new("pageMargins");
        let l = format!("{}", m.left_in);
        let r = format!("{}", m.right_in);
        let t = format!("{}", m.top_in);
        let b = format!("{}", m.bottom_in);
        let h = format!("{}", m.header_in);
        let f = format!("{}", m.footer_in);
        pm.extend_attributes([
            ("left", l.as_str()),
            ("right", r.as_str()),
            ("top", t.as_str()),
            ("bottom", b.as_str()),
            ("header", h.as_str()),
            ("footer", f.as_str()),
        ]);
        writer
            .write_event(Event::Empty(pm))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 14. `<pageSetup>`
    {
        let mut p_elem = BytesStart::new("pageSetup");
        if let Some(code) = ps.paper_size.openxml_code() {
            let cs = code.to_string();
            p_elem.push_attribute(("paperSize", cs.as_str()));
        }
        let orient = match ps.orientation {
            PageOrientation::Portrait => "portrait",
            PageOrientation::Landscape => "landscape",
        };
        p_elem.push_attribute(("orientation", orient));
        if !ps.use_fit_to_page && ps.scale_percent != 100 {
            let sc = ps.scale_percent.to_string();
            p_elem.push_attribute(("scale", sc.as_str()));
        }
        if ps.use_fit_to_page {
            let ftw = ps.fit_to_width.unwrap_or(0).to_string();
            let fth = ps.fit_to_height.unwrap_or(0).to_string();
            p_elem.extend_attributes([
                ("fitToWidth", ftw.as_str()),
                ("fitToHeight", fth.as_str()),
            ]);
        }
        if ps.page_order == PageOrder::OverThenDown {
            p_elem.push_attribute(("pageOrder", "overThenDown"));
        }
        if ps.black_and_white {
            p_elem.push_attribute(("blackAndWhite", "1"));
        }
        writer
            .write_event(Event::Empty(p_elem))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 15. `<headerFooter>`
    let hf = &ps.header_footer;
    if hf.odd_header.is_some()
        || hf.odd_footer.is_some()
        || hf.even_header.is_some()
        || hf.even_footer.is_some()
        || hf.first_header.is_some()
        || hf.first_footer.is_some()
    {
        let mut hf_elem = BytesStart::new("headerFooter");
        if hf.different_odd_even {
            hf_elem.push_attribute(("differentOddEven", "1"));
        }
        if hf.different_first {
            hf_elem.push_attribute(("differentFirst", "1"));
        }
        writer
            .write_event(Event::Start(hf_elem))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for (tag, val_opt) in [
            ("oddHeader", &hf.odd_header),
            ("oddFooter", &hf.odd_footer),
            ("evenHeader", &hf.even_header),
            ("evenFooter", &hf.even_footer),
            ("firstHeader", &hf.first_header),
            ("firstFooter", &hf.first_footer),
        ] {
            if let Some(txt) = val_opt {
                writer
                    .write_event(Event::Start(BytesStart::new(tag)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::Text(BytesText::new(txt)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::End(BytesEnd::new(tag)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
        }
        writer
            .write_event(Event::End(BytesEnd::new("headerFooter")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 16 & 17. `<rowBreaks>` and `<colBreaks>`
    let mut r_breaks: Vec<u32> = ps
        .manual_row_breaks
        .iter()
        .filter_map(|&rid| sh.rows.index_of(rid))
        .collect();
    r_breaks.sort_unstable();
    r_breaks.dedup();
    if !r_breaks.is_empty() {
        write_breaks_section(&mut writer, "rowBreaks", &r_breaks, 16_383)?;
    }

    let mut c_breaks: Vec<u32> = ps
        .manual_col_breaks
        .iter()
        .filter_map(|&cid| sh.cols.index_of(cid))
        .collect();
    c_breaks.sort_unstable();
    c_breaks.dedup();
    if !c_breaks.is_empty() {
        write_breaks_section(&mut writer, "colBreaks", &c_breaks, 1_048_575)?;
    }

    // 18–20. Preserved worksheet relationship references (`<drawing>`, `<legacyDrawing>`, `<tableParts>`)
    // in exact ECMA-376 `CT_Worksheet` order so Charts, Drawings, Comments/VML, and Tables remain 100% linked!
    for r in existing_sh_rels {
        if r.rel_type == REL_TYPE_DRAWING || r.rel_type == REL_TYPE_DRAWING_STRICT {
            let mut d = BytesStart::new("drawing");
            d.push_attribute(("r:id", r.id.as_str()));
            writer
                .write_event(Event::Empty(d))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
    }
    for r in existing_sh_rels {
        if r.rel_type == REL_TYPE_VML_DRAWING {
            let mut ld = BytesStart::new("legacyDrawing");
            ld.push_attribute(("r:id", r.id.as_str()));
            writer
                .write_event(Event::Empty(ld))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
    }
    let table_rels: Vec<&OpcRelationship> = existing_sh_rels
        .iter()
        .filter(|r| r.rel_type == REL_TYPE_TABLE)
        .collect();
    if !table_rels.is_empty() {
        let mut tp_root = BytesStart::new("tableParts");
        let cnt = table_rels.len().to_string();
        tp_root.push_attribute(("count", cnt.as_str()));
        writer
            .write_event(Event::Start(tp_root))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for tr in table_rels {
            let mut tp = BytesStart::new("tablePart");
            tp.push_attribute(("r:id", tr.id.as_str()));
            writer
                .write_event(Event::Empty(tp))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("tableParts")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    // 21. Preserved worksheet-level `<extLst>` (guaranteed W3C XML Namespace complete!).
    if let Some(ref raw_ext) = sh.raw_ext_lst {
        let ns_safe = ensure_ext_lst_namespaces(raw_ext, &[], &["r"])?;
        writer
            .get_mut()
            .write_all(&ns_safe)
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("worksheet")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let rels_update = if added_hlink_rels || had_old_hlink_rels {
        if final_sh_rels.is_empty() {
            SheetRelsUpdate::RemoveEmpty
        } else {
            SheetRelsUpdate::Updated(write_rels_xml(&final_sh_rels)?)
        }
    } else {
        SheetRelsUpdate::Unchanged
    };

    Ok(rels_update)
}

fn collect_custom_col_runs(sh: &SheetStore) -> Vec<(u32, u32, rspreadsheet_model::AxisMetric)> {
    if sh.cols.custom_metric_count() == 0 {
        return Vec::new();
    }
    let mut runs: Vec<(u32, u32, rspreadsheet_model::AxisMetric)> = Vec::new();
    for (v_col, cid) in sh.cols.iter() {
        let m = sh.cols.metric_of(cid);
        if !m.explicitly_sized && !m.hidden && m.outline_level == 0 {
            continue;
        }
        let col_1b = v_col + 1;
        if let Some(last) = runs.last_mut() {
            if last.1 + 1 == col_1b && last.2 == m {
                last.1 = col_1b;
                continue;
            }
        }
        runs.push((col_1b, col_1b, m));
    }
    runs
}

#[inline]
fn format_a1_into(buf: &mut String, row_0: u32, col_0: u32) {
    use std::fmt::Write as _;
    buf.clear();
    let mut c = col_0 + 1;
    let mut letters = [0u8; 4];
    let mut len = 0usize;
    while c > 0 {
        let rem = ((c - 1) % 26) as u8;
        letters[len] = b'A' + rem;
        len += 1;
        c = (c - 1) / 26;
    }
    for i in (0..len).rev() {
        buf.push(letters[i] as char);
    }
    let _ = write!(buf, "{}", row_0 + 1);
}

#[allow(clippy::too_many_arguments)]
fn write_sheet_data_section<W: Write>(
    writer: &mut Writer<W>,
    wb: &Workbook,
    sh: &SheetStore,
    style_to_xf: &[u32],
    resolved_formulas: &HashMap<CellCoord, FormulaExport>,
    xldapr_cm_idx: Option<u32>,
    sh_cell_meta: Option<&HashMap<(RowId, ColId), PreservedCellMeta>>,
    sst_builder: &mut SharedStringsBuilder,
    hyperlinks_out: &mut Vec<(u32, u32, Hyperlink)>,
) -> Result<(), IoError> {
    use std::fmt::Write as _;

    // Index rare extras-only cells and empty-on-import preserved metadata cells by `RowId`
    // so we stream row-by-row with O(cols_in_row) temporary RAM instead of materializing all
    // populated cells across the entire worksheet into a single giant `Vec`.
    let mut extras_only_by_row: HashMap<RowId, Vec<(u32, ColId)>> = HashMap::new();
    sh.for_each_extras_only_cell(|_, vc, rid, cid| {
        extras_only_by_row.entry(rid).or_default().push((vc, cid));
    });

    let mut empty_meta_by_row: HashMap<RowId, Vec<(u32, ColId)>> = HashMap::new();
    if let Some(meta_map) = sh_cell_meta {
        for (&(rid, cid), m) in meta_map {
            if m.was_empty_on_import {
                if let (Some(_), Some(vc)) = (sh.rows.index_of(rid), sh.cols.index_of(cid)) {
                    empty_meta_by_row.entry(rid).or_default().push((vc, cid));
                }
            }
        }
    }

    // Collect active array/spill rectangles on this sheet so non-anchor spilled text cells are
    // written as inline formula strings (`t="str"`) rather than Shared Strings (`t="s"`), matching
    // Excel's cached spill representation and avoiding `#VALUE!` in manual calculation mode.
    let mut spill_rects: Vec<VisualRect> = Vec::new();
    for (coord, fe) in resolved_formulas {
        if coord.sheet == sh.id && (fe.is_dynamic_array || fe.spill_ref.is_some()) {
            if let Some(ref sref) = fe.spill_ref {
                if let Some(rect) = parse_a1_range_or_cell(sref) {
                    if !rect.is_single_cell() {
                        spill_rects.push(rect);
                    }
                }
            }
        }
    }

    writer
        .write_event(Event::Start(BytesStart::new("sheetData")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // Visit ONLY populated / custom-metric / preserved-metadata rows (`O(pop log pop)` instead of
    // iterating `1,048,576` empty rows on sparse workbooks!).
    let mut rows_to_visit = sh.populated_or_custom_metric_rows();
    if !empty_meta_by_row.is_empty() {
        let mut seen: HashSet<RowId> = rows_to_visit.iter().map(|&(_, rid)| rid).collect();
        let mut added = false;
        for &rid in empty_meta_by_row.keys() {
            if seen.insert(rid) {
                if let Some(vr) = sh.rows.index_of(rid) {
                    rows_to_visit.push((vr, rid));
                    added = true;
                }
            }
        }
        if added {
            rows_to_visit.sort_unstable_by_key(|&(vr, _)| vr);
        }
    }

    let mut row_cells: Vec<(u32, ColId, CellView)> = Vec::new();
    let mut r_buf = String::with_capacity(16);
    let mut ht_buf = String::with_capacity(24);
    let mut ol_buf = String::with_capacity(8);
    let mut a1_buf = String::with_capacity(16);
    let mut attr_buf = String::with_capacity(16);
    let mut cm_buf = String::with_capacity(16);
    let mut vm_buf = String::with_capacity(16);
    let mut v_buf = String::with_capacity(32);

    for (v_row, rid) in rows_to_visit {
        let row_metric = sh.rows.metric_of(rid);
        let has_custom_metric =
            row_metric.explicitly_sized || row_metric.hidden || row_metric.outline_level > 0;

        row_cells.clear();
        sh.for_each_stored_cell_in_row(rid, |vc, cid, view| {
            row_cells.push((vc, cid, view));
        });
        if let Some(extra_cols) = extras_only_by_row.get(&rid) {
            for &(vc, cid) in extra_cols {
                row_cells.push((
                    vc,
                    cid,
                    CellView {
                        value: CellValue::Empty,
                        formula: None,
                        style: StyleId::DEFAULT,
                        has_extra: true,
                    },
                ));
            }
        }
        if let Some(meta_cols) = empty_meta_by_row.get(&rid) {
            for &(vc, cid) in meta_cols {
                if !row_cells.iter().any(|&(_, existing_cid, _)| existing_cid == cid) {
                    row_cells.push((vc, cid, CellView::default()));
                }
            }
        }

        if !has_custom_metric && row_cells.is_empty() {
            continue;
        }

        if row_cells.len() > 1 && row_cells.windows(2).any(|w| w[0].0 > w[1].0) {
            row_cells.sort_unstable_by_key(|&(vc, _, _)| vc);
        }

        let mut r_elem = BytesStart::new("row");
        r_buf.clear();
        let _ = write!(r_buf, "{}", v_row + 1);
        r_elem.push_attribute(("r", r_buf.as_str()));
        if row_metric.explicitly_sized {
            ht_buf.clear();
            let _ = write!(ht_buf, "{}", px_to_points(row_metric.size_px));
            r_elem.extend_attributes([("ht", ht_buf.as_str()), ("customHeight", "1")]);
        }
        if row_metric.hidden {
            r_elem.push_attribute(("hidden", "1"));
        }
        if row_metric.outline_level > 0 {
            ol_buf.clear();
            let _ = write!(ol_buf, "{}", row_metric.outline_level);
            r_elem.push_attribute(("outlineLevel", ol_buf.as_str()));
        }

        if row_cells.is_empty() {
            writer
                .write_event(Event::Empty(r_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            continue;
        }

        writer
            .write_event(Event::Start(r_elem))
            .map_err(|e| IoError::Xml(e.to_string()))?;

        for &(vc, ccid, ref cell_view) in &row_cells {
            let vr = v_row;
            let crid = rid;
            if cell_view.has_extra {
                if let Some(hl) = sh.get_hyperlink(crid, ccid) {
                    hyperlinks_out.push((vr, vc, hl.clone()));
                }
            }

            let coord = CellCoord::new(sh.id, crid, ccid);
            let f_export = resolved_formulas.get(&coord);
            let xf_idx = style_to_xf
                .get(cell_view.style.0 as usize)
                .copied()
                .unwrap_or(0);

            format_a1_into(&mut a1_buf, vr, vc);

            let preserved_cm_vm = sh_cell_meta.and_then(|m| m.get(&(crid, ccid))).filter(|m| {
                !matches!(cell_view.value, CellValue::Empty)
                    || f_export.is_some()
                    || m.was_empty_on_import
            });
            let is_dyn = f_export.is_some_and(|fe| fe.is_dynamic_array);
            let cm_val = if is_dyn {
                xldapr_cm_idx
            } else {
                preserved_cm_vm.and_then(|m| m.non_xldapr_cm)
            };
            let vm_val = preserved_cm_vm.and_then(|m| m.vm);
            let has_cm_or_vm = cm_val.is_some() || vm_val.is_some();

            // Zero-allocation fast XML path for plain non-formula cells without `cm`/`vm` metadata
            // (covers >95% of cells in large workbooks with byte-for-byte identical OpenXML!).
            if f_export.is_none() && !has_cm_or_vm {
                let in_spill_rect = !spill_rects.is_empty()
                    && matches!(cell_view.value, CellValue::Text(_))
                    && spill_rects.iter().any(|r| r.contains(vr, vc));
                if !in_spill_rect {
                    let out_w = writer.get_mut();
                    match &cell_view.value {
                        CellValue::Empty => {
                            if xf_idx > 0 {
                                write!(out_w, "<c r=\"{}\" s=\"{}\"/>", a1_buf, xf_idx)
                                    .map_err(|e| IoError::Xml(e.to_string()))?;
                            }
                            continue;
                        }
                        CellValue::Number(n) => {
                            if n.is_finite() {
                                let clean = round_15_significant(*n);
                                if xf_idx > 0 {
                                    if clean == 0.0 {
                                        write!(out_w, "<c r=\"{}\" s=\"{}\"><v>0</v></c>", a1_buf, xf_idx)
                                    } else {
                                        write!(out_w, "<c r=\"{}\" s=\"{}\"><v>{}</v></c>", a1_buf, xf_idx, clean)
                                    }
                                } else if clean == 0.0 {
                                    write!(out_w, "<c r=\"{}\"><v>0</v></c>", a1_buf)
                                } else {
                                    write!(out_w, "<c r=\"{}\"><v>{}</v></c>", a1_buf, clean)
                                }
                                .map_err(|e| IoError::Xml(e.to_string()))?;
                            } else if xf_idx > 0 {
                                write!(
                                    out_w,
                                    "<c r=\"{}\" s=\"{}\" t=\"e\"><v>{}</v></c>",
                                    a1_buf,
                                    xf_idx,
                                    CellError::Num.as_str()
                                )
                                .map_err(|e| IoError::Xml(e.to_string()))?;
                            } else {
                                write!(
                                    out_w,
                                    "<c r=\"{}\" t=\"e\"><v>{}</v></c>",
                                    a1_buf,
                                    CellError::Num.as_str()
                                )
                                .map_err(|e| IoError::Xml(e.to_string()))?;
                            }
                            continue;
                        }
                        CellValue::Bool(b) => {
                            let bv = if *b { "1" } else { "0" };
                            if xf_idx > 0 {
                                write!(out_w, "<c r=\"{}\" s=\"{}\" t=\"b\"><v>{}</v></c>", a1_buf, xf_idx, bv)
                            } else {
                                write!(out_w, "<c r=\"{}\" t=\"b\"><v>{}</v></c>", a1_buf, bv)
                            }
                            .map_err(|e| IoError::Xml(e.to_string()))?;
                            continue;
                        }
                        CellValue::Error(err) => {
                            if xf_idx > 0 {
                                write!(
                                    out_w,
                                    "<c r=\"{}\" s=\"{}\" t=\"e\"><v>{}</v></c>",
                                    a1_buf,
                                    xf_idx,
                                    err.as_str()
                                )
                            } else {
                                write!(out_w, "<c r=\"{}\" t=\"e\"><v>{}</v></c>", a1_buf, err.as_str())
                            }
                            .map_err(|e| IoError::Xml(e.to_string()))?;
                            continue;
                        }
                        CellValue::Text(sid) => {
                            let sst_idx = if cell_view.has_extra {
                                if let Some(runs) = sh.get_rich_text(crid, ccid) {
                                    sst_builder.intern_rich(runs)
                                } else {
                                    sst_builder.intern_plain_id(*sid)
                                }
                            } else {
                                sst_builder.intern_plain_id(*sid)
                            };
                            if xf_idx > 0 {
                                write!(
                                    out_w,
                                    "<c r=\"{}\" s=\"{}\" t=\"s\"><v>{}</v></c>",
                                    a1_buf, xf_idx, sst_idx
                                )
                            } else {
                                write!(out_w, "<c r=\"{}\" t=\"s\"><v>{}</v></c>", a1_buf, sst_idx)
                            }
                            .map_err(|e| IoError::Xml(e.to_string()))?;
                            continue;
                        }
                    }
                }
            }

            let mut c_elem = BytesStart::new("c");
            c_elem.push_attribute(("r", a1_buf.as_str()));
            if xf_idx > 0 {
                attr_buf.clear();
                let _ = write!(attr_buf, "{xf_idx}");
                c_elem.push_attribute(("s", attr_buf.as_str()));
            }
            if let Some(cm) = cm_val {
                cm_buf.clear();
                let _ = write!(cm_buf, "{cm}");
                c_elem.push_attribute(("cm", cm_buf.as_str()));
            }
            if let Some(vm) = vm_val {
                vm_buf.clear();
                let _ = write!(vm_buf, "{vm}");
                c_elem.push_attribute(("vm", vm_buf.as_str()));
            }

            // Determine `t` attribute and `<v>` string representation using reusable `v_buf`.
            let has_formula = f_export.is_some();
            let mut has_v = false;
            v_buf.clear();

            match &cell_view.value {
                CellValue::Empty => {}
                CellValue::Number(n) => {
                    has_v = true;
                    if n.is_finite() {
                        let clean = round_15_significant(*n);
                        if clean == 0.0 {
                            v_buf.push('0');
                        } else {
                            let _ = write!(v_buf, "{clean}");
                        }
                    } else {
                        c_elem.push_attribute(("t", "e"));
                        v_buf.push_str(CellError::Num.as_str());
                    }
                }
                CellValue::Bool(b) => {
                    has_v = true;
                    c_elem.push_attribute(("t", "b"));
                    v_buf.push(if *b { '1' } else { '0' });
                }
                CellValue::Error(err) => {
                    has_v = true;
                    c_elem.push_attribute(("t", "e"));
                    v_buf.push_str(err.as_str());
                }
                CellValue::Text(sid) => {
                    has_v = true;
                    let in_spill_rect = !spill_rects.is_empty()
                        && spill_rects.iter().any(|r| r.contains(vr, vc));
                    if has_formula || in_spill_rect {
                        // OpenXML rule: formula cells and spilled dynamic-array cells returning
                        // text use `t="str"` with inline `<v>` (preserving leading zeros and
                        // preventing `#VALUE!` in Excel!).
                        let plain_str = wb.strings.get(*sid);
                        c_elem.push_attribute(("t", "str"));
                        v_buf.push_str(&escape_openxml_xstring(plain_str));
                    } else {
                        c_elem.push_attribute(("t", "s"));
                        let sst_idx = if cell_view.has_extra {
                            if let Some(runs) = sh.get_rich_text(crid, ccid) {
                                sst_builder.intern_rich(runs)
                            } else {
                                sst_builder.intern_plain_id(*sid)
                            }
                        } else {
                            sst_builder.intern_plain_id(*sid)
                        };
                        let _ = write!(v_buf, "{sst_idx}");
                    }
                }
            }

            if f_export.is_none() && !has_v {
                // Styled or metadata-carrying empty cell
                if xf_idx > 0 || has_cm_or_vm {
                    writer
                        .write_event(Event::Empty(c_elem))
                        .map_err(|e| IoError::Xml(e.to_string()))?;
                }
                continue;
            }

            writer
                .write_event(Event::Start(c_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;

            if let Some(fe) = f_export {
                let mut f_elem = BytesStart::new("f");
                if fe.is_dynamic_array || fe.spill_ref.is_some() {
                    f_elem.push_attribute(("t", "array"));
                    let ref_val = fe.spill_ref.as_deref().unwrap_or(a1_buf.as_str());
                    f_elem.push_attribute(("ref", ref_val));
                }
                writer
                    .write_event(Event::Start(f_elem))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::Text(BytesText::new(&fe.xml_formula)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::End(BytesEnd::new("f")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }

            if has_v {
                writer
                    .write_event(Event::Start(BytesStart::new("v")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::Text(BytesText::new(&v_buf)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::End(BytesEnd::new("v")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }

            writer
                .write_event(Event::End(BytesEnd::new("c")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }

        writer
            .write_event(Event::End(BytesEnd::new("row")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("sheetData")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let _ = StyleId::DEFAULT;
    Ok(())
}

fn format_visual_rect_a1(rect: VisualRect) -> String {
    if rect.is_single_cell() {
        format_a1(rect.top_row, rect.left_col, false, false)
    } else {
        format!(
            "{}:{}",
            format_a1(rect.top_row, rect.left_col, false, false),
            format_a1(rect.bottom_row, rect.right_col, false, false)
        )
    }
}

fn format_sqref(ranges: &[StableRange], sh: &SheetStore) -> Option<String> {
    let mut parts = Vec::with_capacity(ranges.len());
    for r in ranges {
        if let Some(rect) = resolve_stable_range(r, &sh.rows, &sh.cols) {
            parts.push(format_visual_rect_a1(rect));
        }
    }
    if parts.is_empty() {
        None
    } else {
        Some(parts.join(" "))
    }
}

fn write_auto_filter_section<W: Write>(
    writer: &mut Writer<W>,
    sh: &SheetStore,
    sheet_idx: usize,
    af: &rspreadsheet_model::AutoFilterState,
    rect: VisualRect,
    filter_color_dxf_map: &HashMap<(usize, ColId), u32>,
) -> Result<(), IoError> {
    let mut af_elem = BytesStart::new("autoFilter");
    let ref_s = format_visual_rect_a1(rect);
    af_elem.push_attribute(("ref", ref_s.as_str()));

    if af.column_filters.is_empty() && af.sort_specs.is_empty() {
        return writer
            .write_event(Event::Empty(af_elem))
            .map_err(|e| IoError::Xml(e.to_string()));
    }

    writer
        .write_event(Event::Start(af_elem))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    for cf in &af.column_filters {
        let Some(vcol) = sh.cols.index_of(cf.col) else {
            continue;
        };
        if vcol < rect.left_col || vcol > rect.right_col {
            continue;
        }
        let rel_col = (vcol - rect.left_col).to_string();
        let mut fc = BytesStart::new("filterColumn");
        fc.push_attribute(("colId", rel_col.as_str()));
        writer
            .write_event(Event::Start(fc))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let color_dxf_id = filter_color_dxf_map.get(&(sheet_idx, cf.col)).copied();
        write_column_filter(writer, &cf.kind, color_dxf_id)?;
        writer
            .write_event(Event::End(BytesEnd::new("filterColumn")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    if !af.sort_specs.is_empty() {
        let mut ss = BytesStart::new("sortState");
        ss.push_attribute(("ref", ref_s.as_str()));
        writer
            .write_event(Event::Start(ss))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        for sp in &af.sort_specs {
            if let Some(vcol) = sh.cols.index_of(sp.col) {
                let col_rect = VisualRect::normalized(rect.top_row, vcol, rect.bottom_row, vcol);
                let col_ref = format_visual_rect_a1(col_rect);
                let mut sc = BytesStart::new("sortCondition");
                if sp.order == SortOrder::Descending {
                    sc.push_attribute(("descending", "1"));
                }
                sc.push_attribute(("ref", col_ref.as_str()));
                writer
                    .write_event(Event::Empty(sc))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
        }
        writer
            .write_event(Event::End(BytesEnd::new("sortState")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("autoFilter")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_column_filter<W: Write>(
    writer: &mut Writer<W>,
    kind: &ColumnFilterKind,
    color_dxf_id: Option<u32>,
) -> Result<(), IoError> {
    let flag = |on: bool| if on { "1" } else { "0" };
    let (list, items) = match kind {
        ColumnFilterKind::Values {
            allowed,
            include_blanks,
            dates,
        } => {
            let mut list = BytesStart::new("filters");
            if *include_blanks {
                list.push_attribute(("blank", "1"));
            }
            let mut sorted_vals: Vec<&str> = allowed.iter().map(String::as_str).collect();
            sorted_vals.sort_unstable();
            let mut items = Vec::new();
            for val in sorted_vals {
                let mut item = BytesStart::new("filter");
                item.push_attribute(("val", val));
                items.push(item);
            }
            for parts in dates {
                const NAMES: [&str; 6] = ["year", "month", "day", "hour", "minute", "second"];
                let mut item = BytesStart::new("dateGroupItem");
                for (name, part) in NAMES.iter().zip(parts) {
                    item.push_attribute((*name, part.to_string().as_str()));
                }
                let grouping = NAMES[parts.len().clamp(1, NAMES.len()) - 1];
                item.push_attribute(("dateTimeGrouping", grouping));
                items.push(item);
            }
            (list, items)
        }
        ColumnFilterKind::Custom { conditions, any } => {
            let mut list = BytesStart::new("customFilters");
            if !any {
                list.push_attribute(("and", "1"));
            }
            let mut items = Vec::new();
            for condition in conditions {
                let mut item = BytesStart::new("customFilter");
                if condition.operator != ComparisonOperator::Equal {
                    let operator = format_comparison_operator(condition.operator);
                    item.push_attribute(("operator", operator));
                }
                item.push_attribute(("val", condition.value.as_str()));
                items.push(item);
            }
            (list, items)
        }
        ColumnFilterKind::Top {
            count,
            percent,
            bottom,
        } => {
            let mut item = BytesStart::new("top10");
            item.push_attribute(("top", flag(!bottom)));
            item.push_attribute(("percent", flag(*percent)));
            item.push_attribute(("val", count.to_string().as_str()));
            return writer
                .write_event(Event::Empty(item))
                .map_err(|e| IoError::Xml(e.to_string()));
        }
        ColumnFilterKind::Average { above } => {
            let mut item = BytesStart::new("dynamicFilter");
            item.push_attribute(("type", if *above { "aboveAverage" } else { "belowAverage" }));
            return writer
                .write_event(Event::Empty(item))
                .map_err(|e| IoError::Xml(e.to_string()));
        }
        ColumnFilterKind::Color { cell_color, .. } => {
            let mut item = BytesStart::new("colorFilter");
            if let Some(dxf_id) = color_dxf_id {
                item.push_attribute(("dxfId", dxf_id.to_string().as_str()));
            }
            if !*cell_color {
                item.push_attribute(("cellColor", "0"));
            }
            return writer
                .write_event(Event::Empty(item))
                .map_err(|e| IoError::Xml(e.to_string()));
        }
    };
    let end = list.to_end().into_owned();
    let events = std::iter::once(Event::Start(list.clone()))
        .chain(items.into_iter().map(Event::Empty))
        .chain(std::iter::once(Event::End(end)));
    for event in events {
        writer
            .write_event(event)
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    Ok(())
}

fn format_comparison_operator(op: ComparisonOperator) -> &'static str {
    match op {
        ComparisonOperator::Between => "between",
        ComparisonOperator::NotBetween => "notBetween",
        ComparisonOperator::Equal => "equal",
        ComparisonOperator::NotEqual => "notEqual",
        ComparisonOperator::GreaterThan => "greaterThan",
        ComparisonOperator::LessThan => "lessThan",
        ComparisonOperator::GreaterOrEqual => "greaterThanOrEqual",
        ComparisonOperator::LessOrEqual => "lessThanOrEqual",
    }
}

fn write_data_validation_rule<W: Write>(
    writer: &mut Writer<W>,
    dv: &rspreadsheet_model::DataValidationRule,
    sqref: &str,
) -> Result<(), IoError> {
    let mut elem = BytesStart::new("dataValidation");
    let (v_type, op_opt, f1, f2, hide_dropdown) = match &dv.kind {
        DataValidationKind::Any => ("none", None, "", None, false),
        DataValidationKind::List {
            source,
            show_dropdown,
        } => ("list", None, source.as_str(), None, !*show_dropdown),
        DataValidationKind::Whole {
            operator,
            formula1,
            formula2,
        } => (
            "whole",
            Some(*operator),
            formula1.as_str(),
            formula2.as_deref(),
            false,
        ),
        DataValidationKind::Decimal {
            operator,
            formula1,
            formula2,
        } => (
            "decimal",
            Some(*operator),
            formula1.as_str(),
            formula2.as_deref(),
            false,
        ),
        DataValidationKind::Date {
            operator,
            formula1,
            formula2,
        } => (
            "date",
            Some(*operator),
            formula1.as_str(),
            formula2.as_deref(),
            false,
        ),
        DataValidationKind::Time {
            operator,
            formula1,
            formula2,
        } => (
            "time",
            Some(*operator),
            formula1.as_str(),
            formula2.as_deref(),
            false,
        ),
        DataValidationKind::TextLength {
            operator,
            formula1,
            formula2,
        } => (
            "textLength",
            Some(*operator),
            formula1.as_str(),
            formula2.as_deref(),
            false,
        ),
        DataValidationKind::Custom { formula } => ("custom", None, formula.as_str(), None, false),
    };

    elem.push_attribute(("type", v_type));
    if let Some(op) = op_opt {
        elem.push_attribute(("operator", format_comparison_operator(op)));
    }
    match dv.error_style {
        ValidationErrorStyle::Stop => {}
        ValidationErrorStyle::Warning => elem.push_attribute(("errorStyle", "warning")),
        ValidationErrorStyle::Information => elem.push_attribute(("errorStyle", "information")),
    }
    if dv.allow_blank {
        elem.push_attribute(("allowBlank", "1"));
    }
    if hide_dropdown {
        elem.push_attribute(("showDropDown", "1"));
    }
    if dv.show_input_message {
        elem.push_attribute(("showInputMessage", "1"));
    }
    if dv.show_error_message {
        elem.push_attribute(("showErrorMessage", "1"));
    }
    if let Some(ref pt) = dv.prompt_title {
        elem.push_attribute(("promptTitle", pt.as_str()));
    }
    if let Some(ref pm) = dv.prompt_message {
        elem.push_attribute(("prompt", pm.as_str()));
    }
    if let Some(ref et) = dv.error_title {
        elem.push_attribute(("errorTitle", et.as_str()));
    }
    if let Some(ref em) = dv.error_message {
        elem.push_attribute(("error", em.as_str()));
    }
    elem.push_attribute(("sqref", sqref));

    if matches!(dv.kind, DataValidationKind::Any) {
        return writer
            .write_event(Event::Empty(elem))
            .map_err(|e| IoError::Xml(e.to_string()));
    }

    writer
        .write_event(Event::Start(elem))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::Start(BytesStart::new("formula1")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let f1_xml = ensure_openxml_formula_prefixes(f1);
    writer
        .write_event(Event::Text(BytesText::new(&f1_xml)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("formula1")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    if let Some(f2_raw) = f2 {
        writer
            .write_event(Event::Start(BytesStart::new("formula2")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let f2_xml = ensure_openxml_formula_prefixes(f2_raw);
        writer
            .write_event(Event::Text(BytesText::new(&f2_xml)))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new("formula2")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("dataValidation")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_conditional_format_rule<W: Write>(
    writer: &mut Writer<W>,
    rule: &rspreadsheet_model::ConditionalFormatRule,
    priority: i32,
    sqref: &str,
    first_cell: &str,
    dxf_id: Option<u32>,
) -> Result<(), IoError> {
    let mut cf_root = BytesStart::new("conditionalFormatting");
    cf_root.push_attribute(("sqref", sqref));
    writer
        .write_event(Event::Start(cf_root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut r_elem = BytesStart::new("cfRule");
    let prio_s = priority.to_string();

    match &rule.kind {
        ConditionalFormatKind::CellValue { .. }
        | ConditionalFormatKind::Formula { .. }
        | ConditionalFormatKind::Text { .. }
        | ConditionalFormatKind::Blanks { .. }
        | ConditionalFormatKind::Errors { .. }
        | ConditionalFormatKind::Duplicates { .. }
        | ConditionalFormatKind::Top { .. }
        | ConditionalFormatKind::Average { .. }
        | ConditionalFormatKind::TimePeriod { .. } => {
            let (rule_type, attributes) = highlight_rule_attributes(&rule.kind);
            r_elem.push_attribute(("type", rule_type));
            if let Some(id) = dxf_id {
                r_elem.push_attribute(("dxfId", id.to_string().as_str()));
            }
            r_elem.push_attribute(("priority", prio_s.as_str()));
            if rule.stop_if_true {
                r_elem.push_attribute(("stopIfTrue", "1"));
            }
            for (name, value) in &attributes {
                r_elem.push_attribute((*name, value.as_str()));
            }
            writer
                .write_event(Event::Start(r_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            match &rule.kind {
                ConditionalFormatKind::CellValue {
                    formula1, formula2, ..
                } => {
                    write_cf_formula_child(writer, formula1)?;
                    if let Some(f2) = formula2 {
                        write_cf_formula_child(writer, f2)?;
                    }
                }
                kind => {
                    if let Some(formula) = kind.cell_formula(first_cell) {
                        write_cf_formula_child(writer, &formula)?;
                    }
                }
            }
            writer
                .write_event(Event::End(BytesEnd::new("cfRule")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        ConditionalFormatKind::ColorScale { min, mid, max } => {
            r_elem.extend_attributes([("type", "colorScale"), ("priority", prio_s.as_str())]);
            writer
                .write_event(Event::Start(r_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::Start(BytesStart::new("colorScale")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            write_cfvo_tag(writer, &min.0, None)?;
            if let Some(m) = mid {
                write_cfvo_tag(writer, &m.0, None)?;
            }
            write_cfvo_tag(writer, &max.0, None)?;

            for argb in [Some(min.1), mid.as_ref().map(|m| m.1), Some(max.1)]
                .into_iter()
                .flatten()
            {
                let mut col = BytesStart::new("color");
                let hex = format!("{argb:08X}");
                col.push_attribute(("rgb", hex.as_str()));
                writer
                    .write_event(Event::Empty(col))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            writer
                .write_event(Event::End(BytesEnd::new("colorScale")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("cfRule")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        ConditionalFormatKind::DataBar {
            min,
            max,
            fill_argb,
            show_value,
            ..
        } => {
            r_elem.extend_attributes([("type", "dataBar"), ("priority", prio_s.as_str())]);
            writer
                .write_event(Event::Start(r_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut db = BytesStart::new("dataBar");
            if !*show_value {
                db.push_attribute(("showValue", "0"));
            }
            writer
                .write_event(Event::Start(db))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            write_cfvo_tag(writer, min, None)?;
            write_cfvo_tag(writer, max, None)?;
            let mut col = BytesStart::new("color");
            let hex = format!("{fill_argb:08X}");
            col.push_attribute(("rgb", hex.as_str()));
            writer
                .write_event(Event::Empty(col))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("dataBar")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("cfRule")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        ConditionalFormatKind::IconSet {
            kind,
            thresholds,
            reverse,
            show_value,
        } => {
            r_elem.extend_attributes([("type", "iconSet"), ("priority", prio_s.as_str())]);
            writer
                .write_event(Event::Start(r_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let mut is_elem = BytesStart::new("iconSet");
            let name = match kind {
                IconSetKind::Arrows3 => "3Arrows",
                IconSetKind::TrafficLights3 => "3TrafficLights1",
                IconSetKind::Flags3 => "3Flags",
                IconSetKind::Symbols3 => "3Symbols",
                IconSetKind::Arrows4 => "4Arrows",
                IconSetKind::Ratings4 => "4Rating",
                IconSetKind::TrafficLights4 => "4TrafficLights",
                IconSetKind::Arrows5 => "5Arrows",
                IconSetKind::Quarters5 => "5Quarters",
                IconSetKind::Ratings5 => "5Rating",
            };
            is_elem.push_attribute(("iconSet", name));
            if !*show_value {
                is_elem.push_attribute(("showValue", "0"));
            }
            if *reverse {
                is_elem.push_attribute(("reverse", "1"));
            }
            writer
                .write_event(Event::Start(is_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let required_count = match kind {
                IconSetKind::Arrows3
                | IconSetKind::TrafficLights3
                | IconSetKind::Flags3
                | IconSetKind::Symbols3 => 3usize,
                IconSetKind::Arrows4 | IconSetKind::Ratings4 | IconSetKind::TrafficLights4 => {
                    4usize
                }
                IconSetKind::Arrows5 | IconSetKind::Quarters5 | IconSetKind::Ratings5 => 5usize,
            };
            if thresholds.len() >= required_count {
                for (cfvo, gte) in thresholds.iter().take(required_count) {
                    write_cfvo_tag(writer, cfvo, Some(*gte))?;
                }
            } else {
                for i in 0..required_count {
                    if let Some((cfvo, gte)) = thresholds.get(i) {
                        write_cfvo_tag(writer, cfvo, Some(*gte))?;
                    } else {
                        let pct = ((i * 100) + required_count / 2) / required_count;
                        write_cfvo_tag(writer, &CfValueObject::Percent(pct as f64), Some(true))?;
                    }
                }
            }
            writer
                .write_event(Event::End(BytesEnd::new("iconSet")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("cfRule")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
    }

    writer
        .write_event(Event::End(BytesEnd::new("conditionalFormatting")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

/// `type` of a rule that gives its cells a format, and the attributes only that type has.
fn highlight_rule_attributes(
    kind: &ConditionalFormatKind,
) -> (&'static str, Vec<(&'static str, String)>) {
    match kind {
        ConditionalFormatKind::CellValue { operator, .. } => (
            "cellIs",
            vec![("operator", format_comparison_operator(*operator).to_string())],
        ),
        ConditionalFormatKind::Text { operator, text, .. } => {
            let (rule_type, operator) = match operator {
                TextOperator::Contains => ("containsText", "containsText"),
                TextOperator::NotContains => ("notContainsText", "notContains"),
                TextOperator::BeginsWith => ("beginsWith", "beginsWith"),
                TextOperator::EndsWith => ("endsWith", "endsWith"),
            };
            (
                rule_type,
                vec![("operator", operator.to_string()), ("text", text.clone())],
            )
        }
        ConditionalFormatKind::Blanks { blank: true, .. } => ("containsBlanks", vec![]),
        ConditionalFormatKind::Blanks { .. } => ("notContainsBlanks", vec![]),
        ConditionalFormatKind::Errors { error: true, .. } => ("containsErrors", vec![]),
        ConditionalFormatKind::Errors { .. } => ("notContainsErrors", vec![]),
        ConditionalFormatKind::Duplicates { unique: true, .. } => ("uniqueValues", vec![]),
        ConditionalFormatKind::Duplicates { .. } => ("duplicateValues", vec![]),
        ConditionalFormatKind::Top {
            rank,
            percent,
            bottom,
            ..
        } => {
            let mut attributes = Vec::new();
            if *percent {
                attributes.push(("percent", "1".to_string()));
            }
            if *bottom {
                attributes.push(("bottom", "1".to_string()));
            }
            attributes.push(("rank", rank.to_string()));
            ("top10", attributes)
        }
        ConditionalFormatKind::Average {
            below,
            or_equal,
            std_dev,
            ..
        } => {
            let mut attributes = Vec::new();
            if *below {
                attributes.push(("aboveAverage", "0".to_string()));
            }
            if *or_equal {
                attributes.push(("equalAverage", "1".to_string()));
            }
            if *std_dev > 0 {
                attributes.push(("stdDev", std_dev.to_string()));
            }
            ("aboveAverage", attributes)
        }
        ConditionalFormatKind::TimePeriod { period, .. } => {
            ("timePeriod", vec![("timePeriod", period.name().to_string())])
        }
        _ => ("expression", vec![]),
    }
}

fn write_cf_formula_child<W: Write>(writer: &mut Writer<W>, f: &str) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("formula")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let xml_f = ensure_openxml_formula_prefixes(f);
    writer
        .write_event(Event::Text(BytesText::new(&xml_f)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("formula")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_cfvo_tag<W: Write>(
    writer: &mut Writer<W>,
    cfvo: &CfValueObject,
    gte: Option<bool>,
) -> Result<(), IoError> {
    let mut elem = BytesStart::new("cfvo");
    match cfvo {
        CfValueObject::Min => elem.push_attribute(("type", "min")),
        CfValueObject::Max => elem.push_attribute(("type", "max")),
        CfValueObject::Number(n) => {
            let ns = n.to_string();
            elem.extend_attributes([("type", "num"), ("val", ns.as_str())]);
        }
        CfValueObject::Percent(n) => {
            let ns = n.to_string();
            elem.extend_attributes([("type", "percent"), ("val", ns.as_str())]);
        }
        CfValueObject::Percentile(n) => {
            let ns = n.to_string();
            elem.extend_attributes([("type", "percentile"), ("val", ns.as_str())]);
        }
        CfValueObject::Formula(f) => {
            let xf = ensure_openxml_formula_prefixes(f);
            elem.extend_attributes([("type", "formula"), ("val", xf.as_str())]);
        }
    }
    if gte == Some(false) {
        elem.push_attribute(("gte", "0"));
    }
    writer
        .write_event(Event::Empty(elem))
        .map_err(|e| IoError::Xml(e.to_string()))
}

fn write_breaks_section<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    breaks_1based: &[u32],
    max_orth: u32,
) -> Result<(), IoError> {
    let mut root = BytesStart::new(tag);
    let cnt = breaks_1based.len().to_string();
    root.extend_attributes([
        ("count", cnt.as_str()),
        ("manualBreakCount", cnt.as_str()),
    ]);
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let max_s = max_orth.to_string();
    for &b in breaks_1based {
        let mut brk = BytesStart::new("brk");
        let id_s = b.to_string();
        brk.extend_attributes([
            ("id", id_s.as_str()),
            ("max", max_s.as_str()),
            ("man", "1"),
        ]);
        writer
            .write_event(Event::Empty(brk))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    writer
        .write_event(Event::End(BytesEnd::new(tag)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

/// Non-destructively merges required SpreadsheetML content types into `[Content_Types].xml`,
/// keeping 100% of existing `<Default>` and `<Override>` entries for Charts, Chartsheets, Pivots,
/// Drawings, Slicers, CustomXML, and VBA Macro `vbaProject.bin`!
fn build_or_merge_content_types_xml<'a>(
    preserved_ct: Option<&[u8]>,
    live_ws_zip_paths: &[&str],
    deleted_part_paths_lower: &HashSet<String>,
    comment_part_paths: impl Iterator<Item = &'a String>,
    orig_wb_path: Option<&str>,
    has_metadata_part: bool,
    has_vba_project: bool,
) -> Result<Vec<u8>, IoError> {
    let mut defaults: Vec<(String, String)> = Vec::new();
    let mut overrides: Vec<(String, String)> = Vec::new();

    if let Some(raw) = preserved_ct.filter(|b| !b.is_empty()) {
        let mut reader = Reader::from_reader(raw);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader
                .read_event_into(&mut buf)
                .map_err(|e| IoError::Xml(e.to_string()))?
            {
                Event::Start(e) => {
                    if e.local_name().as_ref() != "Types" {
                        collect_ct_tag(&e, &mut defaults, &mut overrides)?;
                        skip_element(&mut reader, &e)?;
                    }
                }
                Event::Empty(e) => {
                    collect_ct_tag(&e, &mut defaults, &mut overrides)?;
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }

    // Ensure mandatory `rels` and `xml` defaults exist.
    ensure_ct_default(&mut defaults, "rels", CT_RELS);
    ensure_ct_default(&mut defaults, "xml", CT_XML);
    if has_vba_project
        && !overrides
            .iter()
            .any(|(p, _)| p.trim_start_matches('/').eq_ignore_ascii_case("xl/vbaProject.bin"))
    {
        ensure_ct_default(&mut defaults, "bin", CT_VBA_PROJECT);
    }

    // Capture any existing workbook content type (even from non-standard `xl/book.xml`) before
    // pruning deleted part overrides.
    let orig_wb_clean = orig_wb_path.map(|p| p.trim_start_matches('/'));
    let existing_wb_ct = overrides
        .iter()
        .find(|(p, _)| {
            let clean = p.trim_start_matches('/');
            clean.eq_ignore_ascii_case("xl/workbook.xml")
                || orig_wb_clean.is_some_and(|owb| clean.eq_ignore_ascii_case(owb))
        })
        .map(|(_, ct)| ct.clone());

    // Remove deleted parts (deleted worksheets, non-standard relocated `xl/book.xml`, etc.) from overrides.
    overrides.retain(|(part, _)| {
        let clean = part.trim_start_matches('/').to_ascii_lowercase();
        !deleted_part_paths_lower.contains(&clean)
    });

    // Ensure `/xl/workbook.xml` override (preserving `.xlsm` macro content type if VBA is present!).
    let target_wb_ct = match existing_wb_ct {
        Some(ct) => ct,
        None if has_vba_project => CT_WORKBOOK_XLSM.to_string(),
        None => CT_WORKBOOK_XLSX.to_string(),
    };
    upsert_ct_override(&mut overrides, "/xl/workbook.xml", &target_wb_ct);

    for ws_zip in live_ws_zip_paths {
        let part_name = format!("/{}", ws_zip.trim_start_matches('/'));
        upsert_ct_override(&mut overrides, &part_name, CT_WORKSHEET);
    }
    for path in comment_part_paths {
        let content_type = if path.ends_with(".vml") {
            CT_VML_DRAWING
        } else {
            CT_COMMENTS
        };
        upsert_ct_override(&mut overrides, &format!("/{path}"), content_type);
    }
    upsert_ct_override(&mut overrides, "/xl/styles.xml", CT_STYLES);
    upsert_ct_override(&mut overrides, "/xl/sharedStrings.xml", CT_SHARED_STRINGS);
    if has_metadata_part {
        upsert_ct_override(
            &mut overrides,
            "/xl/metadata.xml",
            CONTENT_TYPE_SHEET_METADATA,
        );
    }

    let mut writer = Writer::new(Vec::with_capacity(
        256 + (defaults.len() + overrides.len()) * 110,
    ));
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("Types");
    root.push_attribute((
        "xmlns",
        "http://schemas.openxmlformats.org/package/2006/content-types",
    ));
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    for (ext, ct) in &defaults {
        let mut d = BytesStart::new("Default");
        d.extend_attributes([("Extension", ext.as_str()), ("ContentType", ct.as_str())]);
        writer
            .write_event(Event::Empty(d))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }
    for (part, ct) in &overrides {
        let mut ov = BytesStart::new("Override");
        ov.extend_attributes([("PartName", part.as_str()), ("ContentType", ct.as_str())]);
        writer
            .write_event(Event::Empty(ov))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("Types")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(writer.into_inner())
}

fn collect_ct_tag(
    e: &BytesStart<'_>,
    defaults: &mut Vec<(String, String)>,
    overrides: &mut Vec<(String, String)>,
) -> Result<(), IoError> {
    match e.local_name().as_ref() {
        "Default" => {
            if let (Some(ext), Some(ct)) =
                (attr_local(e, "Extension")?, attr_local(e, "ContentType")?)
            {
                defaults.push((ext, ct));
            }
        }
        "Override" => {
            if let (Some(part), Some(ct)) =
                (attr_local(e, "PartName")?, attr_local(e, "ContentType")?)
            {
                overrides.push((part, ct));
            }
        }
        _ => {}
    }
    Ok(())
}

fn ensure_ct_default(defaults: &mut Vec<(String, String)>, ext: &str, ct: &str) {
    if !defaults.iter().any(|(e, _)| e.eq_ignore_ascii_case(ext)) {
        defaults.push((ext.to_string(), ct.to_string()));
    }
}

fn upsert_ct_override(overrides: &mut Vec<(String, String)>, part_name: &str, ct: &str) {
    let target_clean = part_name.trim_start_matches('/');
    if let Some((_, existing_ct)) = overrides
        .iter_mut()
        .find(|(p, _)| p.trim_start_matches('/').eq_ignore_ascii_case(target_clean))
    {
        *existing_ct = ct.to_string();
    } else {
        overrides.push((part_name.to_string(), ct.to_string()));
    }
}
