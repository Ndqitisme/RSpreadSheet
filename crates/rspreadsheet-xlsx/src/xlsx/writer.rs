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
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    CellCoord, CellError, CellStyle, CellValue, CellView, CfValueObject, ColId, ColumnFilterKind,
    ComparisonOperator, ConditionalFormatKind, CoordHashMap, DataValidationKind, DrawingEdit, Hyperlink, IconSetKind,
    OUTLINE_APPLY_STYLES, OUTLINE_SUMMARY_ABOVE, OUTLINE_SUMMARY_LEFT, OutlineGroup, PageOrder,
    PageOrientation, RichTextRun, RowId, SheetDrawing, SheetId, SheetStore, SheetVisibility,
    SortOrder, StableRange, StringId, StyleId, TextOperator, ValidationErrorStyle, VisualRect,
    UnknownPartsStore, Workbook, col_index_to_letters, excel_names_eq_ignore_case, format_a1, quote_sheet_name,
    outline_groups, resolve_stable_range, rule_base_cell,
};

use crate::opc::{OpcWriter, ZipCompression};
use crate::xlsx::comments::{
    CT_COMMENTS, CT_VML_DRAWING, REL_TYPE_VML_DRAWING, plan_sheet_comments,
};
use crate::xlsx::chart::{OFFICE_THEME, append_anchors, changed_chart_xml, chart_anchor_xml};
use crate::xlsx::drawing::{
    REL_TYPE_CHART, REL_TYPE_CHART_STRICT, REL_TYPE_DRAWING_STRICT, REL_TYPE_THEME,
    collect_changed_anchors_for_part, drop_unused_rels, rewrite_drawing_xml_anchors,
};
use crate::xlsx::metadata::{
    CONTENT_TYPE_CHART, CONTENT_TYPE_DRAWING, CONTENT_TYPE_SHEET_METADATA, CONTENT_TYPE_TABLE, CONTENT_TYPE_THEME,
    INTERNAL_ROUNDTRIP_SIDECAR_PATH, OpcRelationship, PreservedCellMeta, PreservedTableAnchor,
    PreservedWorkbookTab, REL_TYPE_SHEET_METADATA, REL_TYPE_TABLE_STRICT, RoundtripSidecar,
    UnsupportedContentReport, build_or_merge_xldapr_metadata, decode_roundtrip_sidecar,
    encode_roundtrip_sidecar, is_internal_sidecar_path, parse_rels_xml, resolve_opc_target,
    write_rels_xml,
};
use crate::xlsx::prefix::ensure_openxml_formula_prefixes;
use crate::xlsx::reader::{
    parse_a1_range_or_cell, parse_workbook_sheet_decls_and_ext_refs, px_to_excel_col_width,
    px_to_points, rels_path_for,
};
use crate::xlsx::rich_data::{
    DEFAULT_RD_RICH_VALUE_PATH, DEFAULT_RD_RICH_VALUE_STRUCTURE_PATH,
    DEFAULT_RD_RICH_VALUE_TYPES_PATH, RichErrorVmIndices, find_rel_target_by_suffix,
    has_rel_with_suffix, plan_rich_error_export,
};
use crate::xlsx::styles::{ExportDxf, write_styles_xml_with_export_dxfs, write_underline_tag};
use crate::xlsx::xml_util::{
    attr_local, ensure_ext_lst_namespaces, escape_openxml_xstring, needs_xml_space_preserve,
    read_element_text, skip_element, strip_illegal_xml10_chars,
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
    Owned(String),
    Rich(Vec<RichTextRun>),
}

#[derive(Default)]
struct SharedStringsBuilder {
    entries: Vec<SstItem>,
    /// Direct `StringId -> sst_idx` lookup (`u32::MAX` = not yet emitted), avoiding cloning every
    /// unique workbook string twice during export.
    sid_to_sst: Vec<u32>,
    owned_index: HashMap<String, u32>,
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

    fn intern_owned_text(&mut self, text: &str) -> u32 {
        self.total_refs = self.total_refs.saturating_add(1);
        if let Some(&idx) = self.owned_index.get(text) {
            return idx;
        }
        let idx = self.entries.len() as u32;
        self.entries.push(SstItem::Owned(text.to_owned()));
        self.owned_index.insert(text.to_owned(), idx);
        idx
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
            owned_index,
            rich_index,
            total_refs,
        } = self;
        drop(sid_to_sst);
        drop(owned_index);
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

        let mut line = String::with_capacity(256);
        for item in &entries {
            line.clear();
            line.push_str("<si>");
            match item {
                SstItem::Plain(sid) => push_t_tag(&mut line, wb.strings.get(*sid)),
                SstItem::Owned(text) => push_t_tag(&mut line, text),
                SstItem::Rich(runs) => {
                    writer
                        .get_mut()
                        .write_all(line.as_bytes())
                        .map_err(|e| IoError::Xml(e.to_string()))?;
                    line.clear();
                    for run in runs {
                        write_rich_run(&mut writer, run)?;
                    }
                }
            }
            line.push_str("</si>");
            writer
                .get_mut()
                .write_all(line.as_bytes())
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }

        writer
            .write_event(Event::End(BytesEnd::new("sst")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        Ok(writer.into_inner())
    }
}

fn write_t_tag<W: Write>(writer: &mut Writer<W>, text: &str) -> Result<(), IoError> {
    let mut line = String::with_capacity(text.len() + 16);
    push_t_tag(&mut line, text);
    writer
        .get_mut()
        .write_all(line.as_bytes())
        .map_err(|e| IoError::Xml(e.to_string()))
}

fn push_t_tag(out: &mut String, text: &str) {
    let escaped_x = escape_openxml_xstring(text);
    out.push_str(if needs_xml_space_preserve(&escaped_x) {
        "<t xml:space=\"preserve\">"
    } else {
        "<t>"
    });
    push_escaped(out, &escaped_x);
    out.push_str("</t>");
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
        tables: Vec::new(),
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

/// Copies the outline flags and any preserved `<sheetProtection>` XML from `from_sheet` to `to_sheet` inside `wb`'s
/// internal round-trip metadata sidecar (used when duplicating a protected worksheet so the
/// duplicated sheet retains `<sheetProtection>` on `.xlsx` export).
pub fn copy_preserved_sheet_protection(wb: &mut Workbook, from_sheet: SheetId, to_sheet: SheetId) {
    let outline_flags = wb.unknown_parts.outline_flags(from_sheet);
    wb.unknown_parts.set_outline_flags(to_sheet, outline_flags);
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
    let Some(prot_xml) = sidecar
        .sheet_protections
        .iter()
        .find(|(sid, _)| *sid == from_sheet)
        .map(|(_, xml)| xml.clone())
    else {
        return;
    };
    sidecar
        .sheet_protections
        .retain(|(sid, _)| *sid != to_sheet);
    sidecar.sheet_protections.push((to_sheet, prot_xml));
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
    let mut resolved_formulas: Vec<Vec<(CellCoord, FormulaExport)>> =
        Vec::with_capacity(wb.sheets.len());
    let mut any_dynamic_array = false;
    let mut any_spill_error = false;
    let mut any_calc_error = false;

    for sh in &wb.sheets {
        let mut sheet_formulas = Vec::new();
        sh.for_each_populated_cell(|_, _, rid, cid, cell| {
            match cell.value {
                CellValue::Error(CellError::Spill) => any_spill_error = true,
                CellValue::Error(CellError::Calc) => any_calc_error = true,
                _ => {}
            }
            if let Some(fid) = cell.formula {
                let coord = CellCoord::new(sh.id, rid, cid);
                if let Some(mut fe) = formulas.formula_for_cell(coord, fid) {
                    fe.xml_formula = ensure_openxml_formula_prefixes(&fe.xml_formula);
                    if fe.is_dynamic_array {
                        any_dynamic_array = true;
                    }
                    sheet_formulas.push((coord, fe));
                }
            }
        });
        resolved_formulas.push(sheet_formulas);
    }

    // 3. Build or non-destructively merge `xl/metadata.xml` (`XLDAPR` + `XLRICHVALUE`) and
    //    `xl/richData/*` when dynamic arrays or `#SPILL!`/`#CALC!` errors are present.
    let existing_meta_raw = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "xl/metadata.xml");
    let (mut merged_metadata_xml, xldapr_cm_idx) = if any_dynamic_array {
        let (xml, cm_idx) = build_or_merge_xldapr_metadata(existing_meta_raw)?;
        (Some(xml), Some(cm_idx))
    } else {
        (None, None)
    };

    let existing_rv_path =
        find_rel_target_by_suffix(&preserved_wb_rels, "xl", "/rdRichValue");
    let existing_rv_xml = find_raw_entry_ci(
        &wb.unknown_parts.raw_zip_entries,
        existing_rv_path
            .as_deref()
            .unwrap_or(DEFAULT_RD_RICH_VALUE_PATH),
    );
    let existing_struct_path =
        find_rel_target_by_suffix(&preserved_wb_rels, "xl", "/rdRichValueStructure");
    let existing_struct_xml = find_raw_entry_ci(
        &wb.unknown_parts.raw_zip_entries,
        existing_struct_path
            .as_deref()
            .unwrap_or(DEFAULT_RD_RICH_VALUE_STRUCTURE_PATH),
    );
    let has_existing_types_part = has_rel_with_suffix(&preserved_wb_rels, "/rdRichValueTypes")
        || find_raw_entry_ci(
            &wb.unknown_parts.raw_zip_entries,
            DEFAULT_RD_RICH_VALUE_TYPES_PATH,
        )
        .is_some();

    let rich_error_plan = plan_rich_error_export(
        merged_metadata_xml.as_deref().or(existing_meta_raw),
        existing_rv_path.as_deref(),
        existing_rv_xml,
        existing_struct_path.as_deref(),
        existing_struct_xml,
        has_existing_types_part,
        any_spill_error,
        any_calc_error,
    )?;
    if let Some(meta_with_rich) = rich_error_plan.metadata_xml {
        merged_metadata_xml = Some(meta_with_rich);
    }
    let rich_error_vms = rich_error_plan.vm_indices;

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

    // 5. Plan comments, tables, drawings & worksheet `.rels` ahead of time so
    //    `[Content_Types].xml` can be built before streaming multi-megabyte worksheet XML directly
    //    into the ZIP DEFLATE writer.
    let mut comment_parts: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut table_parts_to_write: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut table_header_overrides_by_sheet: HashMap<SheetId, HashMap<(u32, u32), String>> =
        HashMap::new();
    let mut next_synth_table_id: u32 = wb
        .sheets
        .iter()
        .flat_map(|s| &s.tables)
        .map(|t| t.id)
        .max()
        .unwrap_or(0)
        .saturating_add(1);
    let mut used_table_ids: HashSet<u32> = HashSet::new();
    let mut used_table_names_lower: Vec<String> = Vec::new();
    for anchor in &sidecar.tables {
        if let Some(raw) = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &anchor.zip_path) {
            if let Ok(meta) = scan_orig_table_meta(raw) {
                if let Some(tid) = meta.table_id {
                    used_table_ids.insert(tid);
                    next_synth_table_id = next_synth_table_id.max(tid.saturating_add(1));
                }
                if !meta.table_name.is_empty() {
                    let lower = meta.table_name.to_ascii_lowercase();
                    if !used_table_names_lower.iter().any(|u| u == &lower) {
                        used_table_names_lower.push(lower);
                    }
                }
            }
        }
    }
    let mut drawing_parts_to_write: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut pictures_dropped = false;
    let mut extra_ct_overrides: Vec<(String, &'static str)> = Vec::new();
    let mut wants_theme = false;
    for (zip_path, _, content_type) in &rich_error_plan.rich_parts_to_write {
        extra_ct_overrides.push((format!("/{zip_path}"), *content_type));
    }
    let mut taken_paths: HashSet<String> = wb
        .unknown_parts
        .raw_zip_entries
        .keys()
        .map(|p| p.to_ascii_lowercase())
        .collect();

    // First pre-load each worksheet's existing `.rels` and record which drawing OPC parts are
    // originally owned by which surviving worksheet (so duplicated sheets never overwrite an
    // original worksheet's `xl/drawings/drawing*.xml` even if reordered via `MoveSheet`).
    let mut raw_sheet_rels_per_sheet: Vec<(String, Vec<OpcRelationship>)> =
        Vec::with_capacity(wb.sheets.len());
    let mut owned_drawing_parts_per_sheet: Vec<HashSet<String>> =
        Vec::with_capacity(wb.sheets.len());
    let mut globally_claimed_drawings_lower: HashSet<String> = HashSet::new();

    for (idx, _sh) in wb.sheets.iter().enumerate() {
        let plan = &planned_sheets[idx];
        let sh_rels_path = rels_path_for(&plan.zip_path);
        let existing_sh_rels =
            match find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &sh_rels_path) {
                Some(raw) => parse_rels_xml(raw)?,
                None => Vec::new(),
            };
        let sheet_dir = plan.zip_path.rsplit_once('/').map_or("", |(dir, _)| dir);
        let mut owned_drawings = HashSet::new();
        for r in &existing_sh_rels {
            if (r.rel_type == REL_TYPE_DRAWING || r.rel_type == REL_TYPE_DRAWING_STRICT)
                && !r
                    .target_mode
                    .as_deref()
                    .is_some_and(|m| m.eq_ignore_ascii_case("External"))
            {
                let dpath_lower = resolve_opc_target(sheet_dir, &r.target).to_ascii_lowercase();
                if globally_claimed_drawings_lower.insert(dpath_lower.clone()) {
                    owned_drawings.insert(dpath_lower);
                }
            }
        }
        owned_drawing_parts_per_sheet.push(owned_drawings);
        raw_sheet_rels_per_sheet.push((sh_rels_path, existing_sh_rels));
    }

    let mut live_table_paths_lower: HashSet<String> = HashSet::new();
    let mut detached_table_paths_lower: HashSet<String> = HashSet::new();
    let mut planned_sheet_rels: Vec<(String, Vec<OpcRelationship>, bool)> =
        Vec::with_capacity(wb.sheets.len());

    for (idx, sh) in wb.sheets.iter().enumerate() {
        let plan = &planned_sheets[idx];
        let (sh_rels_path, existing_sh_rels) =
            std::mem::take(&mut raw_sheet_rels_per_sheet[idx]);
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
        let mut rels_changed = comments.rels.is_some();
        let mut cur_sh_rels = comments.rels.unwrap_or(existing_sh_rels);

        // 5b. Shift / sync preserved `xl/tables/table*.xml` ranges & `<tableColumns>`, cleanly
        // detach invalidated tables, and synthesize fresh `xl/tables/table{N}.xml` parts (+ `.rels`
        // + `[Content_Types].xml` overrides) for duplicated or newly added `SheetStore::tables`.
        let mut kept_sh_rels: Vec<OpcRelationship> = Vec::with_capacity(cur_sh_rels.len());
        let mut handled_table_ids: HashSet<u32> = HashSet::new();
        for r in cur_sh_rels {
            if (r.rel_type == REL_TYPE_TABLE || r.rel_type == REL_TYPE_TABLE_STRICT)
                && !r
                    .target_mode
                    .as_deref()
                    .is_some_and(|m| m.eq_ignore_ascii_case("External"))
            {
                let tpath = resolve_opc_target(sheet_dir, &r.target);
                let tpath_lower = tpath.to_ascii_lowercase();
                let anchor_opt = sidecar.tables.iter().find(|a| {
                    a.sheet_id == sh.id
                        && (a.rel_id == r.id || a.zip_path.eq_ignore_ascii_case(&tpath))
                });
                if let (Some(anchor), Some(orig_txml)) = (
                    anchor_opt,
                    find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &tpath),
                ) {
                    if let Ok(meta) = scan_orig_table_meta(orig_txml) {
                        if let Some(tid) = meta.table_id {
                            handled_table_ids.insert(tid);
                        }
                    }
                    let (decision, hdr_overrides) =
                        plan_preserved_table_export(wb, sh, anchor, orig_txml)?;
                    match decision {
                        TableExportDecision::Unchanged => {
                            if !hdr_overrides.is_empty() {
                                table_header_overrides_by_sheet
                                    .entry(sh.id)
                                    .or_default()
                                    .extend(hdr_overrides);
                            }
                            live_table_paths_lower.insert(tpath_lower);
                            kept_sh_rels.push(r);
                        }
                        TableExportDecision::Rewritten(patched) => {
                            if !hdr_overrides.is_empty() {
                                table_header_overrides_by_sheet
                                    .entry(sh.id)
                                    .or_default()
                                    .extend(hdr_overrides);
                            }
                            let canon_path = anchor.zip_path.clone();
                            live_table_paths_lower.insert(canon_path.to_ascii_lowercase());
                            table_parts_to_write.insert(canon_path, patched);
                            kept_sh_rels.push(r);
                        }
                        TableExportDecision::Detach => {
                            detached_table_paths_lower.insert(tpath_lower);
                            rels_changed = true;
                        }
                    }
                } else {
                    live_table_paths_lower.insert(tpath_lower);
                    kept_sh_rels.push(r);
                }
            } else {
                kept_sh_rels.push(r);
            }
        }
        cur_sh_rels = kept_sh_rels;

        if !sh.tables.is_empty() {
            let mut sh_rel_ids: HashSet<String> =
                cur_sh_rels.iter().map(|r| r.id.clone()).collect();
            for tbl in &sh.tables {
                if handled_table_ids.contains(&tbl.id) {
                    continue;
                }
                let Some(rect) = resolve_stable_range(&tbl.range, &sh.rows, &sh.cols) else {
                    continue;
                };
                let min_rows = tbl
                    .header_row_count
                    .saturating_add(tbl.totals_row_count)
                    .saturating_add(1)
                    .max(1);
                if rect.row_span() < min_rows {
                    continue;
                }

                let xml_table_id = if tbl.id > 0 && used_table_ids.insert(tbl.id) {
                    tbl.id
                } else {
                    while used_table_ids.contains(&next_synth_table_id) {
                        next_synth_table_id = next_synth_table_id.saturating_add(1);
                    }
                    let id = next_synth_table_id;
                    used_table_ids.insert(id);
                    next_synth_table_id = next_synth_table_id.saturating_add(1);
                    id
                };
                let table_name = if !tbl.name.is_empty()
                    && !used_table_names_lower
                        .iter()
                        .any(|u| excel_names_eq_ignore_case(u, &tbl.name))
                {
                    used_table_names_lower.push(tbl.name.to_ascii_lowercase());
                    tbl.name.clone()
                } else {
                    let base = if tbl.name.is_empty() { "Table" } else { &tbl.name };
                    rspreadsheet_model::allocate_unique_table_name(
                        base,
                        xml_table_id,
                        &mut used_table_names_lower,
                    )
                };

                let (xml_bytes, hdr_overrides) =
                    synthesize_table_xml(wb, sh, tbl, rect, xml_table_id, &table_name)?;
                if !hdr_overrides.is_empty() {
                    table_header_overrides_by_sheet
                        .entry(sh.id)
                        .or_default()
                        .extend(hdr_overrides);
                }

                let new_tpath = alloc_unique_opc_part("xl/tables/table", ".xml", &mut taken_paths);
                live_table_paths_lower.insert(new_tpath.to_ascii_lowercase());
                table_parts_to_write.insert(new_tpath.clone(), xml_bytes);
                extra_ct_overrides.push((format!("/{new_tpath}"), CONTENT_TYPE_TABLE));
                let new_rid = alloc_next_rel_id(&mut sh_rel_ids);
                cur_sh_rels.push(OpcRelationship {
                    id: new_rid,
                    rel_type: REL_TYPE_TABLE.to_string(),
                    target: relative_opc_target(sheet_dir, &new_tpath),
                    target_mode: None,
                });
                rels_changed = true;
            }
        }

        // 5c. Patch shifted drawing parts strictly for their owning sheet, and synthesize
        // distinct `xl/drawings/drawing{N}.xml` (+ `.rels` + `[Content_Types].xml` override) for
        // duplicated worksheets containing drawings.
        if !sh.drawings.is_empty() {
            let owned_set = &owned_drawing_parts_per_sheet[idx];
            let mut sh_rel_ids: HashSet<String> =
                cur_sh_rels.iter().map(|r| r.id.clone()).collect();
            let mut distinct_src_parts: Vec<String> = Vec::new();
            for d in &sh.drawings {
                if let Some(ref sp) = d.source_part {
                    if !distinct_src_parts
                        .iter()
                        .any(|existing| existing.eq_ignore_ascii_case(sp))
                    {
                        distinct_src_parts.push(sp.clone());
                    }
                }
            }

            for src_part in distinct_src_parts {
                let src_lower = src_part.to_ascii_lowercase();
                if owned_set.contains(&src_lower) {
                    for d in sh.drawings.iter().filter(|d| d.source_part.as_deref() == Some(&src_part)) {
                        if let (Some(part), true) = (chart_part_of(d), d.edit != DrawingEdit::Deleted) {
                            if let Some(xml) = changed_chart_xml(d, &wb.unknown_parts) {
                                drawing_parts_to_write.insert(part.to_string(), xml.into_bytes());
                            }
                        }
                    }
                    if let Some(updates) = collect_changed_anchors_for_part(sh, &src_part) {
                        if let Some(orig_xml) =
                            find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &src_part)
                        {
                            let patched = rewrite_drawing_xml_anchors(orig_xml, &updates)?;
                            let rels_path = rels_path_for(&src_part);
                            if let Some(raw) =
                                find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &rels_path)
                            {
                                let mut rels = parse_rels_xml(raw)?;
                                let before = rels.len();
                                drop_unused_rels(&mut rels, &patched);
                                if rels.len() != before {
                                    pictures_dropped = true;
                                    drawing_parts_to_write.insert(rels_path, write_rels_xml(&rels)?);
                                }
                            }
                            drawing_parts_to_write.insert(src_part, patched);
                        }
                    }
                } else if let Some(orig_xml) =
                    find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &src_part)
                {
                    let new_dpath =
                        alloc_unique_opc_part("xl/drawings/drawing", ".xml", &mut taken_paths);
                    let new_dxml = match collect_changed_anchors_for_part(sh, &src_part) {
                        Some(updates) => rewrite_drawing_xml_anchors(orig_xml, &updates)?,
                        None => orig_xml.to_vec(),
                    };
                    drawing_parts_to_write.insert(new_dpath.clone(), new_dxml);
                    extra_ct_overrides.push((format!("/{new_dpath}"), CONTENT_TYPE_DRAWING));

                    let orig_drels_path = rels_path_for(&src_part);
                    if let Some(orig_drels_raw) =
                        find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &orig_drels_path)
                    {
                        let mut drels = parse_rels_xml(orig_drels_raw)?;
                        let before = drels.len();
                        drop_unused_rels(&mut drels, &drawing_parts_to_write[&new_dpath]);
                        pictures_dropped |= drels.len() != before;
                        let src_drawing_dir =
                            src_part.rsplit_once('/').map_or("", |(dir, _)| dir);
                        let new_drawing_dir =
                            new_dpath.rsplit_once('/').map_or("", |(dir, _)| dir);
                        for dr in &mut drels {
                            if (dr.rel_type == REL_TYPE_CHART
                                || dr.rel_type == REL_TYPE_CHART_STRICT)
                                && !dr
                                    .target_mode
                                    .as_deref()
                                    .is_some_and(|m| m.eq_ignore_ascii_case("External"))
                            {
                                let orig_cpath = resolve_opc_target(src_drawing_dir, &dr.target);
                                let changed = sh
                                    .drawings
                                    .iter()
                                    .find(|d| chart_part_of(d).is_some_and(|p| p.eq_ignore_ascii_case(&orig_cpath)))
                                    .and_then(|d| changed_chart_xml(d, &wb.unknown_parts));
                                if let Some(orig_cxml) = changed.as_ref().map(String::as_bytes).or_else(|| {
                                    find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &orig_cpath)
                                }) {
                                    let new_cpath = alloc_unique_opc_part(
                                        "xl/charts/chart",
                                        ".xml",
                                        &mut taken_paths,
                                    );
                                    let clean_cxml =
                                        crate::xlsx::xml_util::sanitize_raw_xml10_bytes(orig_cxml)
                                            .into_owned();
                                    drawing_parts_to_write
                                        .insert(new_cpath.clone(), clean_cxml);
                                    extra_ct_overrides
                                        .push((format!("/{new_cpath}"), CONTENT_TYPE_CHART));
                                    let orig_crels_path = rels_path_for(&orig_cpath);
                                    if let Some(orig_crels) = find_raw_entry_ci(
                                        &wb.unknown_parts.raw_zip_entries,
                                        &orig_crels_path,
                                    ) {
                                        let new_crels_path = rels_path_for(&new_cpath);
                                        taken_paths.insert(new_crels_path.to_ascii_lowercase());
                                        drawing_parts_to_write.insert(
                                            new_crels_path,
                                            crate::xlsx::xml_util::sanitize_raw_xml10_bytes(
                                                orig_crels,
                                            )
                                            .into_owned(),
                                        );
                                    }
                                    dr.target = relative_opc_target(new_drawing_dir, &new_cpath);
                                }
                            }
                        }
                        let new_drels_path = rels_path_for(&new_dpath);
                        taken_paths.insert(new_drels_path.to_ascii_lowercase());
                        drawing_parts_to_write.insert(new_drels_path, write_rels_xml(&drels)?);
                    }

                    let new_rid = alloc_next_rel_id(&mut sh_rel_ids);
                    cur_sh_rels.push(OpcRelationship {
                        id: new_rid,
                        rel_type: REL_TYPE_DRAWING.to_string(),
                        target: relative_opc_target(sheet_dir, &new_dpath),
                        target_mode: None,
                    });
                    rels_changed = true;
                }
            }
        }

        // 5d. Charts that no opened file has go at the end of the sheet's drawing.
        let had = cur_sh_rels.len();
        wants_theme |= add_new_charts(
            sh,
            &wb.unknown_parts,
            sheet_dir,
            &mut cur_sh_rels,
            &mut taken_paths,
            &mut extra_ct_overrides,
            &mut drawing_parts_to_write,
        )?;
        rels_changed |= cur_sh_rels.len() > had;

        planned_sheet_rels.push((sh_rels_path, cur_sh_rels, rels_changed));
    }

    // A deleted picture or chart must not stay behind in the file: leave out what nothing refers to
    // now.
    if pictures_dropped {
        // Nor may the drawings of deleted worksheets hold on to it.
        for ws in all_orig_ws_zip_paths_lower.difference(&used_ws_targets_lower) {
            let raw = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &rels_path_for(ws));
            let dir = ws.rsplit_once('/').map_or("", |(dir, _)| dir);
            for rel in raw.map(parse_rels_xml).transpose()?.unwrap_or_default() {
                let part = resolve_opc_target(dir, &rel.target).to_ascii_lowercase();
                if matches!(rel.rel_type.as_str(), REL_TYPE_DRAWING | REL_TYPE_DRAWING_STRICT)
                    && !globally_claimed_drawings_lower.contains(&part)
                {
                    deleted_part_paths_lower.insert(rels_path_for(&part).to_ascii_lowercase());
                    deleted_part_paths_lower.insert(part);
                }
            }
        }
        // A chart keeps its style, colours and data in parts of its own.
        let mut dropped_charts: Vec<(String, Vec<String>)> = Vec::new();
        let deleted = |d: &&SheetDrawing| d.edit == DrawingEdit::Deleted;
        for part in wb.sheets.iter().flat_map(|s| &s.drawings).filter(deleted).filter_map(chart_part_of) {
            let rels_path = rels_path_for(part);
            let raw = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &rels_path);
            let dir = part.rsplit_once('/').map_or("", |(dir, _)| dir);
            let rels = raw.map(parse_rels_xml).transpose()?.unwrap_or_default();
            let of_chart = rels.iter().map(|r| resolve_opc_target(dir, &r.target).to_ascii_lowercase());
            dropped_charts.push((part.to_ascii_lowercase(), of_chart.collect()));
            deleted_part_paths_lower.insert(rels_path.to_ascii_lowercase());
        }
        let mut used: HashSet<String> = HashSet::new();
        // What an unreadable part refers to is unknown: then all media stays.
        let mut all_read = true;
        let kept = wb
            .unknown_parts
            .raw_zip_entries
            .iter()
            .filter(|(path, _)| {
                !drawing_parts_to_write.contains_key(*path)
                    && !deleted_part_paths_lower.contains(&path.to_ascii_lowercase())
            })
            .map(|(path, raw)| (path, raw.as_ref()));
        let written = drawing_parts_to_write.iter().map(|(path, raw)| (path, raw.as_slice()));
        for (path, raw) in kept.chain(written).filter(|(path, _)| path.ends_with(".rels")) {
            // `xl/drawings/_rels/drawing1.xml.rels` holds the targets of `xl/drawings/drawing1.xml`.
            let dir = path.rsplit_once("_rels/").map_or("", |(dir, _)| dir.trim_end_matches('/'));
            let Ok(rels) = parse_rels_xml(raw) else {
                all_read = false;
                break;
            };
            for rel in rels {
                used.insert(resolve_opc_target(dir, &rel.target).to_ascii_lowercase());
            }
        }
        for (chart, of_chart) in dropped_charts {
            if !all_read || used.contains(&chart) {
                deleted_part_paths_lower.remove(&rels_path_for(&chart).to_ascii_lowercase());
                used.extend(of_chart);
            } else {
                deleted_part_paths_lower.extend(of_chart.into_iter().filter(|p| !used.contains(p)));
                deleted_part_paths_lower.insert(chart);
            }
        }
        for (_, asset) in wb.media.iter() {
            let lower = asset.path.to_ascii_lowercase();
            if all_read && !used.contains(&lower) {
                deleted_part_paths_lower.insert(lower);
            }
        }
    }

    for detached_lower in detached_table_paths_lower {
        if !live_table_paths_lower.contains(&detached_lower) {
            deleted_part_paths_lower.insert(rels_path_for(&detached_lower).to_ascii_lowercase());
            deleted_part_paths_lower.insert(detached_lower);
        }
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
    for (rel_type, target) in &rich_error_plan.needed_wb_rels {
        let suffix = rel_type.rsplit_once('/').map_or(*rel_type, |(_, tail)| tail);
        let suffix_with_slash = format!("/{suffix}");
        if !has_rel_with_suffix(&final_wb_rels, &suffix_with_slash) {
            final_wb_rels.push(OpcRelationship {
                id: alloc_next_rel_id(&mut used_rel_ids),
                rel_type: (*rel_type).to_string(),
                target: target.clone(),
                target_mode: None,
            });
        }
    }
    // Without a theme the colours of a chart have nothing to stand for.
    if wants_theme && !has_rel_with_suffix(&final_wb_rels, "/theme") {
        final_wb_rels.push(OpcRelationship {
            id: alloc_next_rel_id(&mut used_rel_ids),
            rel_type: REL_TYPE_THEME.to_string(),
            target: "theme/theme1.xml".to_string(),
            target_mode: None,
        });
        extra_ct_overrides.push(("/xl/theme/theme1.xml".to_string(), CONTENT_TYPE_THEME));
        drawing_parts_to_write.insert("xl/theme/theme1.xml".to_string(), OFFICE_THEME.into());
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
        &extra_ct_overrides,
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
    for (zip_path, bytes, _) in &rich_error_plan.rich_parts_to_write {
        write_opc_part(&mut opc, &mut written_paths_lower, zip_path, bytes)?;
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
        let sh_header_overrides = table_header_overrides_by_sheet.get(&sh.id);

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
            &resolved_formulas[idx],
            xldapr_cm_idx,
            rich_error_vms,
            sh_cell_meta,
            sh_protection,
            sh_header_overrides,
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
    for (path, bytes) in &table_parts_to_write {
        write_opc_part(&mut opc, &mut written_paths_lower, path, bytes)?;
    }
    for (path, bytes) in &drawing_parts_to_write {
        write_opc_part(&mut opc, &mut written_paths_lower, path, bytes)?;
    }
    for (rels_path, rels_bytes) in &updated_sheet_rels {
        write_opc_part(&mut opc, &mut written_paths_lower, rels_path, rels_bytes)?;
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
        if lower.ends_with(".xml") || lower.ends_with(".rels") {
            let clean = crate::xlsx::xml_util::sanitize_raw_xml10_bytes(raw_bytes);
            write_opc_part(&mut opc, &mut written_paths_lower, path, &clean)?;
        } else {
            write_opc_part(&mut opc, &mut written_paths_lower, path, raw_bytes)?;
        }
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

/// The chart part of the opened file that a drawing shows.
fn chart_part_of(drawing: &SheetDrawing) -> Option<&str> {
    drawing.chart.as_ref()?.part.as_deref()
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

/// Writes the charts of `sheet` that were made here. Says whether there were any.
#[cold]
#[inline(never)]
fn add_new_charts(
    sheet: &SheetStore,
    parts: &UnknownPartsStore,
    sheet_dir: &str,
    sheet_rels: &mut Vec<OpcRelationship>,
    taken_paths: &mut HashSet<String>,
    types: &mut Vec<(String, &'static str)>,
    written: &mut BTreeMap<String, Vec<u8>>,
) -> Result<bool, IoError> {
    let mut link: Option<(String, String, Vec<OpcRelationship>, HashSet<String>)> = None;
    let mut anchors = String::new();
    for drawing in &sheet.drawings {
        if drawing.source_part.is_some() || drawing.edit == DrawingEdit::Deleted {
            continue;
        }
        let Some(xml) = changed_chart_xml(drawing, parts) else {
            continue;
        };
        if link.is_none() {
            let is_drawing = |r: &&OpcRelationship| {
                matches!(r.rel_type.as_str(), REL_TYPE_DRAWING | REL_TYPE_DRAWING_STRICT)
            };
            let path = match sheet_rels.iter().rfind(is_drawing) {
                Some(rel) => {
                    let path = resolve_opc_target(sheet_dir, &rel.target);
                    let known = parts.raw_zip_entries.keys().find(|p| p.eq_ignore_ascii_case(&path));
                    known.cloned().unwrap_or(path)
                }
                None => {
                    let path = alloc_unique_opc_part("xl/drawings/drawing", ".xml", taken_paths);
                    types.push((format!("/{path}"), CONTENT_TYPE_DRAWING));
                    let mut ids = sheet_rels.iter().map(|r| r.id.clone()).collect();
                    add_rel(sheet_rels, &mut ids, REL_TYPE_DRAWING, relative_opc_target(sheet_dir, &path));
                    path
                }
            };
            let rels_path = rels_path_for(&path);
            let rels = match now_in(parts, written, &rels_path) {
                Some(raw) => parse_rels_xml(raw)?,
                None => Vec::new(),
            };
            let ids = rels.iter().map(|r| r.id.clone()).collect();
            link = Some((path, rels_path, rels, ids));
        }
        let Some((path, _, rels, ids)) = &mut link else {
            continue;
        };
        let chart = alloc_unique_opc_part("xl/charts/chart", ".xml", taken_paths);
        types.push((format!("/{chart}"), CONTENT_TYPE_CHART));
        let dir = path.rsplit_once('/').map_or("", |(dir, _)| dir);
        let rel_id = add_rel(rels, ids, REL_TYPE_CHART, relative_opc_target(dir, &chart));
        // The ids of charts made here are far above those that programs give the objects of a file.
        let mut object_id = drawing.id;
        while now_in(parts, written, path).is_some_and(|raw| {
            String::from_utf8_lossy(raw).contains(&format!("id=\"{object_id}\""))
        }) {
            object_id += 1;
        }
        anchors.push_str(&chart_anchor_xml(sheet, drawing, object_id, &rel_id));
        written.insert(chart, xml.into_bytes());
    }
    let Some((path, rels_path, rels, _)) = link else {
        return Ok(false);
    };
    let before = now_in(parts, written, &path).map(String::from_utf8_lossy);
    let drawing = append_anchors(before.as_deref(), &anchors);
    written.insert(rels_path, write_rels_xml(&rels)?);
    written.insert(path, drawing.into_bytes());
    Ok(true)
}

/// A part as this save has it so far.
fn now_in<'a>(parts: &'a UnknownPartsStore, written: &'a BTreeMap<String, Vec<u8>>, path: &str) -> Option<&'a [u8]> {
    match written.get(path) {
        Some(raw) => Some(raw),
        None => find_raw_entry_ci(&parts.raw_zip_entries, path),
    }
}

fn add_rel(rels: &mut Vec<OpcRelationship>, ids: &mut HashSet<String>, rel_type: &str, target: String) -> String {
    let id = alloc_next_rel_id(ids);
    rels.push(OpcRelationship {
        id: id.clone(),
        rel_type: rel_type.to_string(),
        target,
        target_mode: None,
    });
    id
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

/// Scans preserved table/pivot/slicer Unknown Parts for referenced 0-based `<dxf>` indices
/// (`dataDxfId`, `headerRowDxfId`, `totalsRowDxfId`, `*BorderDxfId`, `dxfId`) and returns the
/// minimum number of `<dxfs>` slots required so Excel never fails `Workbooks.Open` on out-of-range
/// `dxfId` references.
fn reserved_dxf_count_for_unknown_parts(wb: &Workbook) -> usize {
    const MAX_RESERVED_DXFS: usize = 4_096;
    let mut max_id: Option<usize> = None;
    for (path, bytes) in &wb.unknown_parts.raw_zip_entries {
        let lower = path.to_ascii_lowercase();
        let is_dxf_consumer = (lower.starts_with("xl/tables/")
            || lower.starts_with("xl/pivottables/")
            || lower.starts_with("xl/slicers/"))
            && lower.ends_with(".xml");
        if !is_dxf_consumer {
            continue;
        }
        let mut reader = Reader::from_reader(bytes.as_ref());
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e) | Event::Empty(e)) => {
                    for attr in e.attributes().with_checks(false).flatten() {
                        let key = attr.key.local_name();
                        let name = key.as_ref();
                        if name == "dxfId" || name.ends_with("DxfId") {
                            if let Ok(id) = attr.value.trim().parse::<usize>() {
                                if id < MAX_RESERVED_DXFS {
                                    max_id = Some(max_id.map_or(id, |cur| cur.max(id)));
                                }
                            }
                        }
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    max_id.map_or(0, |m| m + 1)
}

fn collect_workbook_dxfs(wb: &Workbook) -> CollectedWorkbookDxfs {
    // Maps `(sheet_idx << 20 | rule_idx)` to `dxfId` for CF rules, and `(sheet_idx, col_id)` to
    // `dxfId` for AutoFilter `<colorFilter>` entries (always emitting a `dxfId` for every color
    // filter mode — Cell Color, No Fill, Font Color, and Automatic Font Color — as Excel requires).
    let reserved = reserved_dxf_count_for_unknown_parts(wb);
    let mut dxfs: Vec<ExportDxf> = vec![ExportDxf::EmptyPlaceholder; reserved];
    let mut rule_to_dxf: HashMap<usize, u32> = HashMap::new();
    let mut filter_to_dxf: HashMap<(usize, ColId), u32> = HashMap::new();

    let mut intern_dxf = |entry: ExportDxf| -> u32 {
        match dxfs
            .iter()
            .skip(reserved)
            .position(|existing| *existing == entry)
        {
            Some(pos) => (reserved + pos) as u32,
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
                let clean_sh_name = crate::xlsx::xml_util::strip_illegal_xml10_chars(&sh.name);
                s_elem.extend_attributes([
                    ("name", clean_sh_name.as_ref()),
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
                let clean_tab_name = crate::xlsx::xml_util::strip_illegal_xml10_chars(name);
                s_elem.extend_attributes([
                    ("name", clean_tab_name.as_ref()),
                    ("sheetId", sheet_id_s.as_str()),
                ]);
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
            let clean_dn_name = crate::xlsx::xml_util::strip_illegal_xml10_chars(&dn.name);
            elem.push_attribute(("name", clean_dn_name.as_ref()));
            if let Some(local_idx) = dn.local_sheet_idx {
                let ls_s = local_idx.to_string();
                elem.push_attribute(("localSheetId", ls_s.as_str()));
            }
            if dn.hidden {
                elem.push_attribute(("hidden", "1"));
            }
            if let Some(ref comment) = dn.comment {
                let clean_comment = crate::xlsx::xml_util::strip_illegal_xml10_chars(comment);
                elem.push_attribute(("comment", clean_comment.as_ref()));
            }
            writer
                .write_event(Event::Start(elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let xml_f = ensure_openxml_formula_prefixes(&dn.formula);
            let clean_xml_f = crate::xlsx::xml_util::strip_illegal_xml10_chars(&xml_f);
            writer
                .write_event(Event::Text(BytesText::new(&clean_xml_f)))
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
        let clean_name = crate::xlsx::xml_util::strip_illegal_xml10_chars(&dn.name);
        let clean_formula = crate::xlsx::xml_util::strip_illegal_xml10_chars(&dn.formula);
        let trimmed_formula = clean_formula.trim();
        if clean_name.is_empty()
            || clean_name.chars().any(|c| c.is_control() || c.is_whitespace())
            || trimmed_formula.is_empty()
            || trimmed_formula.starts_with("Unsupported ptg:")
            || trimmed_formula.contains("Unsupported ptg:")
            || trimmed_formula.starts_with("Unrecognised formula")
            || trimmed_formula.starts_with("Unrecognized formula")
            || trimmed_formula.eq_ignore_ascii_case("empty rgce")
        {
            continue;
        }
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
    resolved_formulas: &[(CellCoord, FormulaExport)],
    xldapr_cm_idx: Option<u32>,
    rich_error_vms: RichErrorVmIndices,
    sh_cell_meta: Option<&HashMap<(RowId, ColId), PreservedCellMeta>>,
    sheet_protection_xml: Option<&str>,
    table_header_overrides: Option<&HashMap<(u32, u32), String>>,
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
    let outline_flags = wb.unknown_parts.outline_flags(sh.id);
    if sh.tab_color_argb.is_some() || sh.page_setup.use_fit_to_page || outline_flags != 0 {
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
        if outline_flags != 0 {
            let mut outline = BytesStart::new("outlinePr");
            for (name, value, bit) in [
                ("applyStyles", "1", OUTLINE_APPLY_STYLES),
                ("summaryBelow", "0", OUTLINE_SUMMARY_ABOVE),
                ("summaryRight", "0", OUTLINE_SUMMARY_LEFT),
            ] {
                if outline_flags & bit != 0 {
                    outline.push_attribute((name, value));
                }
            }
            writer
                .write_event(Event::Empty(outline))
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
    let row_groups = outline_groups(&sh.rows, outline_flags & OUTLINE_SUMMARY_ABOVE != 0);
    let col_groups = outline_groups(&sh.cols, outline_flags & OUTLINE_SUMMARY_LEFT != 0);
    // Excel reserves the space for its buttons by these two.
    for (name, groups) in [("outlineLevelRow", &row_groups), ("outlineLevelCol", &col_groups)] {
        if let Some(deepest) = groups.iter().map(|g| g.level).max() {
            sfp.push_attribute((name, deepest.to_string().as_str()));
        }
    }
    writer
        .write_event(Event::Empty(sfp))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    // 5. `<cols>` (ONLY emitted when at least one column has custom width / hidden / outline!)
    let col_runs = collect_custom_col_runs(sh, &shut_summaries(&col_groups));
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
            if m.collapsed {
                c_elem.push_attribute(("collapsed", "1"));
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
        rich_error_vms,
        sh_cell_meta,
        table_header_overrides,
        &shut_summaries(&row_groups),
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
    order.compact_sort_by_key(|&i| (sh.conditional_formats[i].priority, sh.conditional_formats[i].id, i));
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
    let mut x14_cf_fragments: Vec<String> = Vec::new();
    for (r_idx, rule) in sh.conditional_formats.iter().enumerate() {
        if let Some(sqref) = format_sqref(&rule.ranges, sh) {
            let dxf_id = dxf_index_map.get(&((sheet_idx << 20) | r_idx)).copied();
            let priority = unique_priorities[r_idx];
            let (row, col) = rule_base_cell(&rule.ranges, sh).unwrap_or_default();
            let first_cell = format_a1(row, col, false, false);
            let db_ext = sh.data_bar_ext(rule.id);
            write_conditional_format_rule(
                &mut writer,
                rule,
                sheet_idx,
                priority,
                &sqref,
                &first_cell,
                dxf_id,
                db_ext,
                &mut x14_cf_fragments,
            )?;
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
                    target: crate::xlsx::xml_util::strip_illegal_xml10_chars(&hl.target)
                        .into_owned(),
                    target_mode: Some("External".to_string()),
                });
                added_hlink_rels = true;
            }
            if let Some(ref loc) = hl.location {
                let clean_loc = crate::xlsx::xml_util::strip_illegal_xml10_chars(loc);
                h_elem.push_attribute(("location", clean_loc.as_ref()));
            } else if !is_external && !hl.target.is_empty() {
                let clean_tgt = crate::xlsx::xml_util::strip_illegal_xml10_chars(&hl.target);
                h_elem.push_attribute(("location", clean_tgt.as_ref()));
            }
            if let Some(ref tip) = hl.tooltip {
                let clean_tip = crate::xlsx::xml_util::strip_illegal_xml10_chars(tip);
                h_elem.push_attribute(("tooltip", clean_tip.as_ref()));
            }
            if let Some(ref disp) = hl.display {
                let clean_disp = crate::xlsx::xml_util::strip_illegal_xml10_chars(disp);
                h_elem.push_attribute(("display", clean_disp.as_ref()));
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
                let clean_txt = crate::xlsx::xml_util::strip_illegal_xml10_chars(txt);
                writer
                    .write_event(Event::Text(BytesText::new(&clean_txt)))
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
    r_breaks.compact_sort();
    r_breaks.dedup();
    if !r_breaks.is_empty() {
        write_breaks_section(&mut writer, "rowBreaks", &r_breaks, 16_383)?;
    }

    let mut c_breaks: Vec<u32> = ps
        .manual_col_breaks
        .iter()
        .filter_map(|&cid| sh.cols.index_of(cid))
        .collect();
    c_breaks.compact_sort();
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

    // 21. Worksheet-level `<extLst>` (merges generated x14:conditionalFormattings DataBars with
    //     any preserved `<extLst>` while guaranteeing W3C XML Namespace completeness).
    if let Some(merged_ext) = crate::xlsx::x14_cf::merge_worksheet_ext_lst(
        sh.raw_ext_lst.as_deref(),
        &x14_cf_fragments,
    )? {
        writer
            .get_mut()
            .write_all(&merged_ext)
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

/// Lines that `collapsed="1"` goes on.
fn shut_summaries(groups: &[OutlineGroup]) -> HashSet<u32> {
    groups
        .iter()
        .filter(|group| group.collapsed)
        .filter_map(|group| group.summary)
        .collect()
}

fn collect_custom_col_runs(
    sh: &SheetStore,
    shut: &HashSet<u32>,
) -> Vec<(u32, u32, rspreadsheet_model::AxisMetric)> {
    if sh.cols.custom_metric_count() == 0 {
        return Vec::new();
    }
    let mut runs: Vec<(u32, u32, rspreadsheet_model::AxisMetric)> = Vec::new();
    for (v_col, cid) in sh.cols.iter() {
        let mut m = sh.cols.metric_of(cid);
        m.collapsed = shut.contains(&v_col);
        if !m.explicitly_sized && !m.hidden && m.outline_level == 0 && !m.collapsed {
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

/// Finds the formulas of a sheet, which are asked for in the order they are listed in. An index is
/// only built once a cell is out of that order.
struct FormulaCursor<'a> {
    list: &'a [(CellCoord, FormulaExport)],
    next: usize,
    index: Option<CoordHashMap<CellCoord, usize>>,
}

impl<'a> FormulaCursor<'a> {
    fn new(list: &'a [(CellCoord, FormulaExport)]) -> Self {
        Self {
            list,
            next: 0,
            index: None,
        }
    }

    fn find(&mut self, coord: CellCoord) -> Option<&'a FormulaExport> {
        let list = self.list;
        if !list.get(self.next).is_some_and(|(c, _)| *c == coord) {
            let index = self.index.get_or_insert_with(|| {
                list.iter().enumerate().map(|(i, (c, _))| (*c, i)).collect()
            });
            self.next = *index.get(&coord)?;
        }
        let (_, export) = list.get(self.next)?;
        self.next += 1;
        Some(export)
    }
}

fn push_uint(out: &mut String, mut n: u64) {
    let mut digits = [0u8; 20];
    let mut at = digits.len();
    loop {
        at -= 1;
        digits[at] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    for &d in &digits[at..] {
        out.push(d as char);
    }
}

/// A finite number as `<v>` holds it: at most 15 significant digits, no exponent.
fn push_number(out: &mut String, n: f64) {
    use std::fmt::Write as _;
    let clean = round_15_significant(n);
    if clean.fract() == 0.0 && clean.abs() < 1e15 {
        if clean < 0.0 {
            out.push('-');
        }
        push_uint(out, clean.abs() as u64);
    } else {
        let _ = write!(out, "{clean}");
    }
}

fn push_col_letters(out: &mut String, col_0: u32) {
    let mut c = col_0 + 1;
    let mut letters = [0u8; 7];
    let mut at = letters.len();
    while c > 0 {
        at -= 1;
        letters[at] = b'A' + ((c - 1) % 26) as u8;
        c = (c - 1) / 26;
    }
    for &l in &letters[at..] {
        out.push(l as char);
    }
}

/// Appends `text` as element content, with the same escapes as [`BytesText::new`].
fn push_escaped(out: &mut String, text: &str) {
    let mut from = 0;
    for (i, b) in text.bytes().enumerate() {
        let entity = match b {
            b'<' => "&lt;",
            b'>' => "&gt;",
            b'&' => "&amp;",
            b'\'' => "&apos;",
            b'"' => "&quot;",
            b'\r' => "&#13;",
            _ => continue,
        };
        out.push_str(&text[from..i]);
        out.push_str(entity);
        from = i + 1;
    }
    out.push_str(&text[from..]);
}

fn push_uint_attribute(out: &mut String, name: &str, value: u32) {
    out.push(' ');
    out.push_str(name);
    out.push_str("=\"");
    push_uint(out, u64::from(value));
    out.push('"');
}

#[allow(clippy::too_many_arguments)]
fn write_sheet_data_section<W: Write>(
    writer: &mut Writer<W>,
    wb: &Workbook,
    sh: &SheetStore,
    style_to_xf: &[u32],
    resolved_formulas: &[(CellCoord, FormulaExport)],
    xldapr_cm_idx: Option<u32>,
    rich_error_vms: RichErrorVmIndices,
    sh_cell_meta: Option<&HashMap<(RowId, ColId), PreservedCellMeta>>,
    table_header_overrides: Option<&HashMap<(u32, u32), String>>,
    shut_rows: &HashSet<u32>,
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
    for (_, fe) in resolved_formulas {
        if fe.is_dynamic_array || fe.spill_ref.is_some() {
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
    if !empty_meta_by_row.is_empty()
        || table_header_overrides.is_some_and(|m| !m.is_empty())
        || !shut_rows.is_empty()
    {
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
        if let Some(overrides) = table_header_overrides {
            for &(vr, _) in overrides.keys() {
                if let Some(rid) = sh.rows.id_at(vr) {
                    if seen.insert(rid) {
                        rows_to_visit.push((vr, rid));
                        added = true;
                    }
                }
            }
        }
        for &vr in shut_rows {
            if let Some(rid) = sh.rows.id_at(vr) {
                if seen.insert(rid) {
                    rows_to_visit.push((vr, rid));
                    added = true;
                }
            }
        }
        if added {
            rows_to_visit.compact_sort_by_key(|&(vr, _)| vr);
        }
    }

    let mut row_cells: Vec<(u32, ColId, CellView)> = Vec::new();
    let mut formulas = FormulaCursor::new(resolved_formulas);
    // Each row is put together here and handed over whole: a cell holds only names, digits and
    // escaped text, which needs neither the XML writer nor `write!`.
    let mut line = String::with_capacity(4096);
    let mut row_number = String::with_capacity(8);

    for (v_row, rid) in rows_to_visit {
        let row_metric = sh.rows.metric_of(rid);
        let collapsed = shut_rows.contains(&v_row);
        let has_custom_metric = row_metric.explicitly_sized
            || row_metric.hidden
            || row_metric.outline_level > 0
            || collapsed;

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
        if let Some(overrides) = table_header_overrides {
            for &(ovr_vr, ovr_vc) in overrides.keys() {
                if ovr_vr == v_row {
                    if let Some(cid) = sh.cols.id_at(ovr_vc) {
                        if !row_cells.iter().any(|&(_, existing_cid, _)| existing_cid == cid) {
                            row_cells.push((ovr_vc, cid, CellView::default()));
                        }
                    }
                }
            }
        }

        if !has_custom_metric && row_cells.is_empty() {
            continue;
        }

        if row_cells.len() > 1 && row_cells.windows(2).any(|w| w[0].0 > w[1].0) {
            row_cells.compact_sort_by_key(|&(vc, _, _)| vc);
        }

        row_number.clear();
        push_uint(&mut row_number, u64::from(v_row) + 1);
        line.clear();
        line.push_str("<row r=\"");
        line.push_str(&row_number);
        line.push('"');
        if row_metric.explicitly_sized {
            let _ = write!(
                line,
                " ht=\"{}\" customHeight=\"1\"",
                px_to_points(row_metric.size_px)
            );
        }
        if row_metric.hidden {
            line.push_str(" hidden=\"1\"");
        }
        if row_metric.outline_level > 0 {
            push_uint_attribute(&mut line, "outlineLevel", u32::from(row_metric.outline_level));
        }
        if collapsed {
            line.push_str(" collapsed=\"1\"");
        }
        if row_cells.is_empty() {
            line.push_str("/>");
            writer
                .get_mut()
                .write_all(line.as_bytes())
                .map_err(|e| IoError::Xml(e.to_string()))?;
            continue;
        }
        line.push('>');

        for &(vc, ccid, ref cell_view) in &row_cells {
            let vr = v_row;
            let crid = rid;
            if cell_view.has_extra {
                if let Some(hl) = sh.get_hyperlink(crid, ccid) {
                    hyperlinks_out.push((vr, vc, hl.clone()));
                }
            }

            let coord = CellCoord::new(sh.id, crid, ccid);
            let f_export = cell_view.formula.and_then(|_| formulas.find(coord));
            let header_override = table_header_overrides
                .and_then(|m| m.get(&(vr, vc)))
                .filter(|_| f_export.is_none());
            let xf_idx = style_to_xf
                .get(cell_view.style.0 as usize)
                .copied()
                .unwrap_or(0);

            let preserved_cm_vm = sh_cell_meta.and_then(|m| m.get(&(crid, ccid))).filter(|m| {
                !matches!(cell_view.value, CellValue::Empty)
                    || f_export.is_some()
                    || header_override.is_some()
                    || m.was_empty_on_import
            });
            let is_dyn = f_export.is_some_and(|fe| fe.is_dynamic_array);
            let cm_val = if is_dyn {
                xldapr_cm_idx
            } else {
                preserved_cm_vm.and_then(|m| m.non_xldapr_cm)
            };
            let error_rich_vm = match &cell_view.value {
                CellValue::Error(CellError::Spill) => rich_error_vms.spill_vm,
                CellValue::Error(CellError::Calc) => rich_error_vms.calc_vm,
                _ => None,
            };
            let vm_val = error_rich_vm.or_else(|| preserved_cm_vm.and_then(|m| m.vm));
            let has_cm_or_vm = cm_val.is_some() || vm_val.is_some();

            let has_formula = f_export.is_some();
            if matches!(cell_view.value, CellValue::Empty)
                && !has_formula
                && header_override.is_none()
                && xf_idx == 0
                && !has_cm_or_vm
            {
                continue;
            }

            line.push_str("<c r=\"");
            push_col_letters(&mut line, vc);
            line.push_str(&row_number);
            line.push('"');
            if xf_idx > 0 {
                push_uint_attribute(&mut line, "s", xf_idx);
            }
            if let Some(cm) = cm_val {
                push_uint_attribute(&mut line, "cm", cm);
            }
            if let Some(vm) = vm_val {
                push_uint_attribute(&mut line, "vm", vm);
            }

            // A formula or spilled cell with a text result keeps the text itself (`t="str"`), which
            // Excel needs to read it as text; every other text goes to the shared strings.
            let is_inline_text = header_override.is_none()
                && matches!(cell_view.value, CellValue::Text(_))
                && (has_formula || spill_rects.iter().any(|r| r.contains(vr, vc)));
            let cell_type = if header_override.is_some() {
                "s"
            } else {
                match &cell_view.value {
                    CellValue::Empty => "",
                    CellValue::Number(n) if n.is_finite() => "",
                    CellValue::Number(_) | CellValue::Error(_) => "e",
                    CellValue::Bool(_) => "b",
                    CellValue::Text(_) if is_inline_text => "str",
                    CellValue::Text(_) => "s",
                }
            };
            if !cell_type.is_empty() {
                line.push_str(" t=\"");
                line.push_str(cell_type);
                line.push('"');
            }
            let has_v = header_override.is_some() || !matches!(cell_view.value, CellValue::Empty);
            if !has_formula && !has_v {
                line.push_str("/>");
                continue;
            }
            line.push('>');

            if let Some(fe) = f_export {
                line.push_str("<f");
                if fe.is_dynamic_array || fe.spill_ref.is_some() {
                    line.push_str(" t=\"array\" ref=\"");
                    if let Some(spill_ref) = &fe.spill_ref {
                        push_escaped(&mut line, spill_ref);
                    } else {
                        push_col_letters(&mut line, vc);
                        line.push_str(&row_number);
                    }
                    line.push('"');
                }
                line.push('>');
                push_escaped(&mut line, &strip_illegal_xml10_chars(&fe.xml_formula));
                line.push_str("</f>");
            }

            if has_v {
                line.push_str("<v>");
                if let Some(ovr_text) = header_override {
                    push_uint(&mut line, u64::from(sst_builder.intern_owned_text(ovr_text)));
                } else {
                    match &cell_view.value {
                        CellValue::Empty => {}
                        CellValue::Number(n) if n.is_finite() => push_number(&mut line, *n),
                        CellValue::Number(_) => line.push_str(CellError::Num.as_str()),
                        CellValue::Bool(b) => line.push(if *b { '1' } else { '0' }),
                        // Files before Excel 365 know no `#SPILL!` or `#CALC!`: Excel writes
                        // `#VALUE!` with a `vm` that points to the real error.
                        CellValue::Error(CellError::Spill | CellError::Calc)
                            if has_formula || has_cm_or_vm =>
                        {
                            line.push_str(CellError::Value.as_str());
                        }
                        CellValue::Error(err) => line.push_str(err.as_str()),
                        CellValue::Text(sid) if is_inline_text => {
                            push_escaped(&mut line, &escape_openxml_xstring(wb.strings.get(*sid)));
                        }
                        CellValue::Text(sid) => {
                            let rich = if cell_view.has_extra {
                                sh.get_rich_text(crid, ccid)
                            } else {
                                None
                            };
                            let sst_idx = match rich {
                                Some(runs) => sst_builder.intern_rich(runs),
                                None => sst_builder.intern_plain_id(*sid),
                            };
                            push_uint(&mut line, u64::from(sst_idx));
                        }
                    }
                }
                line.push_str("</v>");
            }
            line.push_str("</c>");
        }

        line.push_str("</row>");
        writer
            .get_mut()
            .write_all(line.as_bytes())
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
            sorted_vals.compact_sort();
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
        ColumnFilterKind::Period { period, window } => {
            let mut item = BytesStart::new("dynamicFilter");
            item.push_attribute(("type", period.name()));
            if let Some((first, end)) = window {
                item.push_attribute(("val", first.to_string().as_str()));
                item.push_attribute(("maxVal", end.to_string().as_str()));
            }
            return writer
                .write_event(Event::Empty(item))
                .map_err(|e| IoError::Xml(e.to_string()));
        }
        ColumnFilterKind::Icon { set, icon } => {
            let mut item = BytesStart::new("iconFilter");
            item.push_attribute(("iconSet", set.name()));
            if let Some(icon) = icon {
                item.push_attribute(("iconId", icon.to_string().as_str()));
            }
            return writer
                .write_event(Event::Empty(item))
                .map_err(|e| IoError::Xml(e.to_string()));
        }
        // Only the namespace of Excel 2010 knows these sets.
        ColumnFilterKind::ForeignIcon { set, icon } => {
            let mut outer = BytesStart::new("mc:AlternateContent");
            outer.push_attribute(("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"));
            outer.push_attribute(("xmlns:x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"));
            let mut choice = BytesStart::new("mc:Choice");
            choice.push_attribute(("Requires", "x14"));
            let mut item = BytesStart::new("x14:iconFilter");
            item.push_attribute(("iconSet", set.as_str()));
            if let Some(icon) = icon {
                item.push_attribute(("iconId", icon.to_string().as_str()));
            }
            for event in [
                Event::Start(outer),
                Event::Start(choice),
                Event::Empty(item),
                Event::End(BytesEnd::new("mc:Choice")),
                Event::End(BytesEnd::new("mc:AlternateContent")),
            ] {
                writer
                    .write_event(event)
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            return Ok(());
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
        let clean = crate::xlsx::xml_util::strip_illegal_xml10_chars(pt);
        elem.push_attribute(("promptTitle", clean.as_ref()));
    }
    if let Some(ref pm) = dv.prompt_message {
        let clean = crate::xlsx::xml_util::strip_illegal_xml10_chars(pm);
        elem.push_attribute(("prompt", clean.as_ref()));
    }
    if let Some(ref et) = dv.error_title {
        let clean = crate::xlsx::xml_util::strip_illegal_xml10_chars(et);
        elem.push_attribute(("errorTitle", clean.as_ref()));
    }
    if let Some(ref em) = dv.error_message {
        let clean = crate::xlsx::xml_util::strip_illegal_xml10_chars(em);
        elem.push_attribute(("error", clean.as_ref()));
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
    let clean_f1 = crate::xlsx::xml_util::strip_illegal_xml10_chars(&f1_xml);
    writer
        .write_event(Event::Text(BytesText::new(&clean_f1)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("formula1")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    if let Some(f2_raw) = f2 {
        writer
            .write_event(Event::Start(BytesStart::new("formula2")))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let f2_xml = ensure_openxml_formula_prefixes(f2_raw);
        let clean_f2 = crate::xlsx::xml_util::strip_illegal_xml10_chars(&f2_xml);
        writer
            .write_event(Event::Text(BytesText::new(&clean_f2)))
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

#[allow(clippy::too_many_arguments)]
fn write_conditional_format_rule<W: Write>(
    writer: &mut Writer<W>,
    rule: &rspreadsheet_model::ConditionalFormatRule,
    sheet_idx: usize,
    priority: i32,
    sqref: &str,
    first_cell: &str,
    dxf_id: Option<u32>,
    data_bar_ext: Option<&rspreadsheet_model::DataBarExt>,
    x14_cf_fragments: &mut Vec<String>,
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
                let clean_v = crate::xlsx::xml_util::strip_illegal_xml10_chars(value);
                r_elem.push_attribute((*name, clean_v.as_ref()));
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
            border_argb,
            negative_fill_argb,
            show_value,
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
            if crate::xlsx::x14_cf::databar_needs_x14(
                *border_argb,
                *negative_fill_argb,
                data_bar_ext,
            ) {
                let guid =
                    crate::xlsx::x14_cf::resolve_databar_guid(sheet_idx, rule.id, data_bar_ext);
                crate::xlsx::x14_cf::write_cf_rule_x14_id_ext(writer, &guid)?;
                let default_ext = rspreadsheet_model::DataBarExt::default();
                let eff_ext = data_bar_ext.unwrap_or(&default_ext);
                let frag = crate::xlsx::x14_cf::build_x14_databar_fragment(
                    &guid,
                    sqref,
                    min,
                    max,
                    *border_argb,
                    *negative_fill_argb,
                    eff_ext,
                )?;
                x14_cf_fragments.push(frag);
            }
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
            is_elem.push_attribute(("iconSet", kind.name()));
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
    let clean_f = crate::xlsx::xml_util::strip_illegal_xml10_chars(&xml_f);
    writer
        .write_event(Event::Text(BytesText::new(&clean_f)))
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
            let clean_xf = crate::xlsx::xml_util::strip_illegal_xml10_chars(&xf);
            elem.extend_attributes([("type", "formula"), ("val", clean_xf.as_ref())]);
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
#[allow(clippy::too_many_arguments)]
fn build_or_merge_content_types_xml<'a>(
    preserved_ct: Option<&[u8]>,
    live_ws_zip_paths: &[&str],
    deleted_part_paths_lower: &HashSet<String>,
    comment_part_paths: impl Iterator<Item = &'a String>,
    extra_overrides: &[(String, &'static str)],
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
    for (part_name, content_type) in extra_overrides {
        upsert_ct_override(&mut overrides, part_name, content_type);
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

fn alloc_unique_opc_part(prefix: &str, suffix: &str, taken_lower: &mut HashSet<String>) -> String {
    let mut n = 1u32;
    loop {
        let cand = format!("{prefix}{n}{suffix}");
        let lower = cand.to_ascii_lowercase();
        if taken_lower.insert(lower) {
            return cand;
        }
        n = n.saturating_add(1);
    }
}

fn relative_opc_target(from_dir: &str, to_path: &str) -> String {
    let from_segs: Vec<&str> = from_dir
        .split('/')
        .filter(|s| !s.is_empty() && *s != ".")
        .collect();
    let to_segs: Vec<&str> = to_path
        .split('/')
        .filter(|s| !s.is_empty() && *s != ".")
        .collect();
    if to_segs.is_empty() {
        return String::new();
    }
    let mut common = 0usize;
    while common < from_segs.len()
        && common + 1 < to_segs.len()
        && from_segs[common].eq_ignore_ascii_case(to_segs[common])
    {
        common += 1;
    }
    let mut rel = String::new();
    for _ in common..from_segs.len() {
        rel.push_str("../");
    }
    rel.push_str(&to_segs[common..].join("/"));
    rel
}

enum TableExportDecision {
    Unchanged,
    Rewritten(Vec<u8>),
    Detach,
}

#[derive(Clone, Debug)]
enum PlannedTableCol {
    KeepOrig {
        orig_idx: usize,
        synced_name: Option<String>,
    },
    Inserted {
        header_name: String,
    },
}

struct OrigTableMeta {
    table_id: Option<u32>,
    table_name: String,
    col_names: Vec<String>,
}

fn scan_orig_table_meta(orig_xml: &[u8]) -> Result<OrigTableMeta, IoError> {
    let mut scan = Reader::from_reader(orig_xml);
    scan.config_mut().trim_text(false);
    let mut sbuf = Vec::new();
    let mut in_cols = false;
    let mut table_id: Option<u32> = None;
    let mut table_name = String::new();
    let mut col_names = Vec::new();
    loop {
        sbuf.clear();
        match scan
            .read_event_into(&mut sbuf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                let local = e.local_name();
                if local.as_ref() == "table" && table_id.is_none() {
                    table_id = attr_local(&e, "id")?.and_then(|s| s.trim().parse::<u32>().ok());
                    table_name = attr_local(&e, "name")?
                        .or(attr_local(&e, "displayName")?)
                        .unwrap_or_default();
                } else if local.as_ref() == "tableColumns" {
                    in_cols = true;
                } else if in_cols && local.as_ref() == "tableColumn" {
                    col_names.push(attr_local(&e, "name")?.unwrap_or_default());
                }
            }
            Event::Empty(e) => {
                let local = e.local_name();
                if local.as_ref() == "table" && table_id.is_none() {
                    table_id = attr_local(&e, "id")?.and_then(|s| s.trim().parse::<u32>().ok());
                    table_name = attr_local(&e, "name")?
                        .or(attr_local(&e, "displayName")?)
                        .unwrap_or_default();
                } else if in_cols && local.as_ref() == "tableColumn" {
                    col_names.push(attr_local(&e, "name")?.unwrap_or_default());
                }
            }
            Event::End(e) if e.local_name().as_ref() == "tableColumns" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(OrigTableMeta {
        table_id,
        table_name,
        col_names,
    })
}

fn dedupe_table_col_name(desired: &str, reserved: &[String]) -> String {
    rspreadsheet_model::dedupe_table_col_name(desired, reserved)
}

fn unescape_table_col_token(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut chars = raw.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '\'' {
            if let Some(&next) = chars.peek() {
                if matches!(next, '\'' | '[' | ']' | '#' | '@') {
                    out.push(next);
                    chars.next();
                    continue;
                }
            }
        }
        out.push(ch);
    }
    out
}

fn escape_table_col_token(name: &str) -> String {
    let mut out = String::with_capacity(name.len() + 4);
    for ch in name.chars() {
        if matches!(ch, '\'' | '[' | ']' | '#' | '@') {
            out.push('\'');
        }
        out.push(ch);
    }
    out
}

fn col_name_needs_inner_brackets_after_at(name: &str) -> bool {
    rspreadsheet_model::table_col_needs_inner_brackets_after_at(name)
}

fn is_followed_by_sheet_bang(rest: &str) -> bool {
    let mut saw_char = false;
    for ch in rest.chars() {
        if ch == '!' {
            return saw_char;
        }
        if ch.is_whitespace()
            || matches!(
                ch,
                '+' | '-'
                    | '*'
                    | '/'
                    | '^'
                    | '&'
                    | '='
                    | '<'
                    | '>'
                    | ','
                    | ';'
                    | '('
                    | ')'
                    | '{'
                    | '}'
                    | '['
                    | ']'
                    | '"'
                    | '\''
                    | ':'
            )
        {
            return false;
        }
        saw_char = true;
    }
    false
}

fn is_excel_table_ident_char(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\')
}

fn find_matching_structured_bracket_end(bytes: &[u8], open_pos: usize) -> Option<usize> {
    let mut depth = 0usize;
    let mut i = open_pos;
    while i < bytes.len() {
        match bytes[i] {
            b'\'' if i + 1 < bytes.len()
                && matches!(bytes[i + 1], b'\'' | b'[' | b']' | b'#' | b'@') =>
            {
                i += 2;
            }
            b'[' => {
                depth += 1;
                i += 1;
            }
            b']' => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Some(i);
                }
                i += 1;
            }
            _ => i += 1,
        }
    }
    None
}

fn lookup_renamed_col<'a>(raw_token: &str, renames: &'a [(String, String)]) -> Option<&'a str> {
    let unescaped = unescape_table_col_token(raw_token);
    renames
        .iter()
        .find(|(old_nm, _)| excel_names_eq_ignore_case(old_nm, &unescaped))
        .map(|(_, new_nm)| new_nm.as_str())
}

/// Rewrites renamed column references of `table_name` inside `<calculatedColumnFormula>` or
/// `<totalsRowFormula>` in a single pass while leaving string literals and other tables intact.
fn rewrite_structured_formula_column_names(
    formula: &str,
    table_name: &str,
    renames: &[(String, String)],
) -> String {
    if renames.is_empty() || !formula.contains('[') {
        return formula.to_string();
    }
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 16);
    let mut i = 0usize;

    while i < bytes.len() {
        if bytes[i] == b'"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i]);
            continue;
        }

        // Single-quoted worksheet / external-workbook names (`'Report [Gia]'!A1`): copy verbatim.
        if bytes[i] == b'\'' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i]);
            continue;
        }

        if bytes[i] == b'[' {
            let Some(close_pos) = find_matching_structured_bracket_end(bytes, i) else {
                out.push_str(&formula[i..]);
                break;
            };

            // Determine whether this `[` is qualified by a preceding table identifier.
            let prefix_ident: &str = {
                let before = &formula[..i];
                let ident_start = before
                    .char_indices()
                    .rev()
                    .take_while(|&(_, ch)| is_excel_table_ident_char(ch))
                    .last()
                    .map(|(idx, _)| idx)
                    .unwrap_or(i);
                &formula[ident_start..i]
            };

            // Skip unquoted external workbook prefixes (`[1]Sheet1!A1`) without misidentifying `[1]`
            // as a table column reference.
            let inner = &formula[i + 1..close_pos];
            if prefix_ident.is_empty()
                && !inner.is_empty()
                && inner.bytes().all(|b| b.is_ascii_digit())
                && is_followed_by_sheet_bang(&formula[close_pos + 1..])
            {
                out.push_str(&formula[i..=close_pos]);
                i = close_pos + 1;
                continue;
            }

            let belongs_to_this_table = prefix_ident.is_empty()
                || (!table_name.is_empty() && excel_names_eq_ignore_case(prefix_ident, table_name));

            if !belongs_to_this_table {
                out.push_str(&formula[i..=close_pos]);
                i = close_pos + 1;
                continue;
            }
            // Check if `inner` contains any unescaped nested `[`.
            let inner_bytes = inner.as_bytes();
            let mut has_nested = false;
            let mut scan = 0usize;
            while scan < inner_bytes.len() {
                if inner_bytes[scan] == b'\''
                    && scan + 1 < inner_bytes.len()
                    && matches!(
                        inner_bytes[scan + 1],
                        b'\'' | b'[' | b']' | b'#' | b'@'
                    )
                {
                    scan += 2;
                    continue;
                }
                if inner_bytes[scan] == b'[' {
                    has_nested = true;
                    break;
                }
                scan += 1;
            }

            if !has_nested {
                if let Some(after_at) = inner.strip_prefix('@') {
                    if !after_at.starts_with('#') {
                        if let Some(new_nm) = lookup_renamed_col(after_at, renames) {
                            let esc = escape_table_col_token(new_nm);
                            if col_name_needs_inner_brackets_after_at(new_nm) {
                                out.push_str("[@[");
                                out.push_str(&esc);
                                out.push_str("]]");
                            } else {
                                out.push_str("[@");
                                out.push_str(&esc);
                                out.push(']');
                            }
                        } else {
                            out.push_str(&formula[i..=close_pos]);
                        }
                    } else {
                        out.push_str(&formula[i..=close_pos]);
                    }
                } else if inner.starts_with('#') {
                    out.push_str(&formula[i..=close_pos]);
                } else if let Some(new_nm) = lookup_renamed_col(inner, renames) {
                    out.push('[');
                    out.push_str(&escape_table_col_token(new_nm));
                    out.push(']');
                } else {
                    out.push_str(&formula[i..=close_pos]);
                }
            } else {
                // Nested form: `[[#This Row],[Col]]`, `[@[Col]]`, `[[Col1]:[Col2]]`, etc.
                out.push('[');
                let mut k = 0usize;
                while k < inner_bytes.len() {
                    if inner_bytes[k] == b'[' {
                        if let Some(sub_close) = find_matching_structured_bracket_end(inner_bytes, k)
                        {
                            let sub_body = &inner[k + 1..sub_close];
                            if sub_body.starts_with('#') {
                                out.push_str(&inner[k..=sub_close]);
                            } else if let Some(new_nm) = lookup_renamed_col(sub_body, renames) {
                                out.push('[');
                                out.push_str(&escape_table_col_token(new_nm));
                                out.push(']');
                            } else {
                                out.push_str(&inner[k..=sub_close]);
                            }
                            k = sub_close + 1;
                            continue;
                        }
                    }
                    let ch = inner[k..].chars().next().unwrap_or(' ');
                    out.push(ch);
                    k += ch.len_utf8();
                }
                out.push(']');
            }

            i = close_pos + 1;
            continue;
        }

        let ch = formula[i..].chars().next().unwrap_or(' ');
        out.push(ch);
        i += ch.len_utf8();
    }

    out
}

fn rewrite_table_column_xml(
    raw_col: &[u8],
    new_name: Option<&str>,
    table_name: &str,
    col_renames: &[(String, String)],
) -> Result<Vec<u8>, IoError> {
    let mut reader = Reader::from_reader(raw_col);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(
        raw_col.len() + new_name.map_or(0, str::len) + 32,
    ));
    let mut buf = Vec::new();
    let mut patched_root = false;
    let clean_nm = new_name.map(crate::xlsx::xml_util::strip_illegal_xml10_chars);
    loop {
        buf.clear();
        let ev = reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;
        match &ev {
            Event::Start(e) if !patched_root && e.local_name().as_ref() == "tableColumn" => {
                patched_root = true;
                if let Some(ref clean_nm) = clean_nm {
                    let mut out = BytesStart::new(e.name().as_ref().to_string());
                    let mut saw_name = false;
                    for attr_res in e.attributes().with_checks(false) {
                        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
                        if attr.key.local_name().as_ref() == "name" {
                            out.push_attribute((attr.key.as_ref(), clean_nm.as_ref()));
                            saw_name = true;
                        } else {
                            out.push_attribute((attr.key.as_ref(), attr.value.as_ref()));
                        }
                    }
                    if !saw_name {
                        out.push_attribute(("name", clean_nm.as_ref()));
                    }
                    writer
                        .write_event(Event::Start(out))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else {
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                }
            }
            Event::Empty(e) if !patched_root && e.local_name().as_ref() == "tableColumn" => {
                patched_root = true;
                if let Some(ref clean_nm) = clean_nm {
                    let mut out = BytesStart::new(e.name().as_ref().to_string());
                    let mut saw_name = false;
                    for attr_res in e.attributes().with_checks(false) {
                        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
                        if attr.key.local_name().as_ref() == "name" {
                            out.push_attribute((attr.key.as_ref(), clean_nm.as_ref()));
                            saw_name = true;
                        } else {
                            out.push_attribute((attr.key.as_ref(), attr.value.as_ref()));
                        }
                    }
                    if !saw_name {
                        out.push_attribute(("name", clean_nm.as_ref()));
                    }
                    writer
                        .write_event(Event::Empty(out))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else {
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                }
            }
            Event::Start(e)
                if !col_renames.is_empty()
                    && matches!(
                        e.local_name().as_ref(),
                        "calculatedColumnFormula" | "totalsRowFormula"
                    ) =>
            {
                let start_owned = e.to_owned();
                let end_name = e.name().as_ref().to_string();
                let raw_formula = read_element_text(&mut reader, &start_owned)?;
                let rewritten = rewrite_structured_formula_column_names(
                    &raw_formula,
                    table_name,
                    col_renames,
                );
                let clean_f = crate::xlsx::xml_util::strip_illegal_xml10_chars(&rewritten);
                writer
                    .write_event(Event::Start(start_owned))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
                writer
                    .write_event(Event::Text(BytesText::new(clean_f.as_ref())))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
                writer
                    .write_event(Event::End(BytesEnd::new(end_name)))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::Eof => break,
            _ => {
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
    }
    Ok(writer.into_inner())
}

type TableHeaderOverrides = Vec<((u32, u32), String)>;

fn plan_preserved_table_export(
    wb: &Workbook,
    sh: &SheetStore,
    anchor: &PreservedTableAnchor,
    orig_table_xml: &[u8],
) -> Result<(TableExportDecision, TableHeaderOverrides), IoError> {
    let orig_meta = scan_orig_table_meta(orig_table_xml)?;
    let live_table = orig_meta
        .table_id
        .and_then(|tid| sh.tables.iter().find(|t| t.id == tid));

    // 1. Header row check: if `header_row_count > 0`, the original header row MUST still be alive.
    let header_vr = if anchor.header_row_count > 0 {
        let Some(h_vr) = sh.rows.index_of(anchor.start_row_id) else {
            return Ok((TableExportDecision::Detach, Vec::new()));
        };
        Some(h_vr)
    } else {
        None
    };

    // 2. Resolve surviving `(min_vr, max_vr)`, preferring the live projected `TableDef` bounds so
    //    rows inserted inside the table survive when an original boundary row is deleted.
    let (min_vr, max_vr) = if let Some((r1, r2)) = live_table.and_then(|tbl| {
        Some((
            sh.rows.index_of(tbl.range.start_row)?,
            sh.rows.index_of(tbl.range.end_row)?,
        ))
    }) {
        (r1.min(r2), r1.max(r2))
    } else {
        match (
            sh.rows.index_of(anchor.start_row_id),
            sh.rows.index_of(anchor.end_row_id),
        ) {
            (Some(r1), Some(r2)) => (r1.min(r2), r1.max(r2)),
            _ => {
                let mut lo: Option<u32> = None;
                let mut hi: Option<u32> = None;
                for (vr, rid) in sh.rows.iter() {
                    if rid.0 >= anchor.start_row_id.0 && rid.0 <= anchor.end_row_id.0 {
                        lo = Some(lo.map_or(vr, |cur| cur.min(vr)));
                        hi = Some(hi.map_or(vr, |cur| cur.max(vr)));
                    }
                }
                let (Some(r1), Some(r2)) = (lo, hi) else {
                    return Ok((TableExportDecision::Detach, Vec::new()));
                };
                (r1, r2)
            }
        }
    };
    if let Some(h_vr) = header_vr {
        if h_vr != min_vr {
            return Ok((TableExportDecision::Detach, Vec::new()));
        }
    }

    let totals_deleted = anchor.totals_row_count > 0
        && (sh.rows.index_of(anchor.end_row_id).is_none()
            || live_table.is_some_and(|tbl| tbl.totals_row_count == 0));
    let effective_totals_rows = if totals_deleted {
        0
    } else {
        anchor.totals_row_count
    };

    // Excel requires at least 1 body row in addition to header/totals rows (unless the original
    // `.xlsx` table already had fewer rows).
    let min_body = u32::from(anchor.header_row_count > 0 || effective_totals_rows > 0).max(1);
    let min_required_rows = anchor
        .initial_ref
        .row_span()
        .min(anchor.header_row_count.saturating_add(effective_totals_rows).saturating_add(min_body))
        .max(1);
    let new_row_span = max_vr.saturating_sub(min_vr).saturating_add(1);
    if new_row_span < min_required_rows {
        return Ok((TableExportDecision::Detach, Vec::new()));
    }

    // 3. Resolve surviving `(left_col, right_col)`, preferring the live `TableDef` bounds so
    //    columns inserted inside the table survive when an original boundary column is deleted.
    let orig_col_count = (anchor
        .end_col_id
        .0
        .saturating_sub(anchor.start_col_id.0)
        .saturating_add(1)) as usize;
    let (left_col, right_col) = if let Some((c1, c2)) = live_table.and_then(|tbl| {
        Some((
            sh.cols.index_of(tbl.range.start_col)?,
            sh.cols.index_of(tbl.range.end_col)?,
        ))
    }) {
        (c1.min(c2), c1.max(c2))
    } else {
        let mut min_vc: Option<u32> = None;
        let mut max_vc: Option<u32> = None;
        for (vc, cid) in sh.cols.iter() {
            if cid.0 >= anchor.start_col_id.0 && cid.0 <= anchor.end_col_id.0 {
                min_vc = Some(min_vc.map_or(vc, |cur| cur.min(vc)));
                max_vc = Some(max_vc.map_or(vc, |cur| cur.max(vc)));
            }
        }
        let (Some(lc), Some(rc)) = (min_vc, max_vc) else {
            return Ok((TableExportDecision::Detach, Vec::new()));
        };
        (lc, rc)
    };

    enum RawColSlot {
        KeepOrig {
            vc: u32,
            orig_idx: usize,
            orig_name: Option<String>,
            live_hdr: Option<String>,
        },
        Inserted {
            vc: u32,
            desired_name: String,
            live_hdr: Option<String>,
        },
    }

    let col_span = (right_col - left_col + 1) as usize;
    let mut raw_slots: Vec<RawColSlot> = Vec::with_capacity(col_span);
    let mut cols_identical_to_orig = col_span == orig_col_count;

    for (offset, vc) in (left_col..=right_col).enumerate() {
        let Some(cid) = sh.cols.id_at(vc) else {
            return Ok((TableExportDecision::Detach, Vec::new()));
        };
        if cid.0 >= anchor.start_col_id.0 && cid.0 <= anchor.end_col_id.0 {
            let orig_idx = (cid.0 - anchor.start_col_id.0) as usize;
            if orig_idx != offset {
                cols_identical_to_orig = false;
            }
            let live_hdr = if anchor.header_row_count > 0 {
                extract_non_empty_table_header_text(wb, sh, min_vr, vc)
            } else {
                None
            };
            let orig_name = orig_meta.col_names.get(orig_idx).cloned();
            raw_slots.push(RawColSlot::KeepOrig {
                vc,
                orig_idx,
                orig_name,
                live_hdr,
            });
        } else {
            cols_identical_to_orig = false;
            if anchor.header_row_count > 0 {
                let Some(hdr_text) = extract_non_empty_table_header_text(wb, sh, min_vr, vc) else {
                    // Blank inserted header cell inside a table triggers Excel File Repair -> detach cleanly.
                    return Ok((TableExportDecision::Detach, Vec::new()));
                };
                raw_slots.push(RawColSlot::Inserted {
                    vc,
                    desired_name: hdr_text.clone(),
                    live_hdr: Some(hdr_text),
                });
            } else {
                raw_slots.push(RawColSlot::Inserted {
                    vc,
                    desired_name: format!("Column{}", offset + 1),
                    live_hdr: None,
                });
            }
        }
    }

    // Two-pass collision-free column name resolution mirroring `resolve_table_column_names` so
    // `sheet*.xml` headers, `table*.xml` `<tableColumn name>`, and `<f>` formulas stay 100% aligned.
    let mut reserved_names: Vec<String> = Vec::with_capacity(raw_slots.len());
    let mut is_unchanged_orig: Vec<bool> = vec![false; raw_slots.len()];
    for (idx, slot) in raw_slots.iter().enumerate() {
        if let RawColSlot::KeepOrig {
            orig_name: Some(orig),
            live_hdr,
            ..
        } = slot
        {
            let unchanged = match live_hdr {
                None => true,
                Some(live) => live == orig,
            };
            if unchanged
                && !reserved_names
                    .iter()
                    .any(|e| excel_names_eq_ignore_case(e, orig))
            {
                is_unchanged_orig[idx] = true;
                reserved_names.push(orig.clone());
            }
        }
    }

    let mut col_plan: Vec<PlannedTableCol> = Vec::with_capacity(raw_slots.len());
    let mut any_header_renamed = false;
    let mut col_renames: Vec<(String, String)> = Vec::new();
    let mut header_overrides: Vec<((u32, u32), String)> = Vec::new();

    for (idx, slot) in raw_slots.into_iter().enumerate() {
        match slot {
            RawColSlot::KeepOrig {
                vc,
                orig_idx,
                orig_name,
                live_hdr,
            } => {
                if is_unchanged_orig[idx] {
                    if anchor.header_row_count > 0 {
                        if let Some(ref orig) = orig_name {
                            if live_hdr.as_deref() != Some(orig.as_str()) {
                                header_overrides.push(((min_vr, vc), orig.clone()));
                            }
                        }
                    }
                    col_plan.push(PlannedTableCol::KeepOrig {
                        orig_idx,
                        synced_name: None,
                    });
                    continue;
                }
                let (synced_name, final_name) = match (live_hdr.clone(), orig_name) {
                    (Some(live), Some(orig)) => {
                        let same_ci_self = excel_names_eq_ignore_case(&live, &orig);
                        let collides = reserved_names
                            .iter()
                            .any(|existing| excel_names_eq_ignore_case(existing, &live));
                        let chosen = if !collides || same_ci_self {
                            live
                        } else {
                            dedupe_table_col_name(&live, &reserved_names)
                        };
                        any_header_renamed = true;
                        reserved_names.push(chosen.clone());
                        if !excel_names_eq_ignore_case(&orig, &chosen) {
                            col_renames.push((orig, chosen.clone()));
                        }
                        (Some(chosen.clone()), Some(chosen))
                    }
                    (Some(live), None) => {
                        let unique = dedupe_table_col_name(&live, &reserved_names);
                        reserved_names.push(unique.clone());
                        (None, Some(unique))
                    }
                    (None, Some(orig)) => {
                        let unique = dedupe_table_col_name(&orig, &reserved_names);
                        let changed = unique != orig;
                        reserved_names.push(unique.clone());
                        if changed {
                            any_header_renamed = true;
                            if !excel_names_eq_ignore_case(&orig, &unique) {
                                col_renames.push((orig, unique.clone()));
                            }
                            (Some(unique.clone()), Some(unique))
                        } else {
                            (None, Some(unique))
                        }
                    }
                    (None, None) => (None, None),
                };
                if anchor.header_row_count > 0 {
                    if let Some(ref resolved) = final_name {
                        if live_hdr.as_deref() != Some(resolved.as_str()) {
                            header_overrides.push(((min_vr, vc), resolved.clone()));
                        }
                    }
                }
                col_plan.push(PlannedTableCol::KeepOrig {
                    orig_idx,
                    synced_name,
                });
            }
            RawColSlot::Inserted {
                vc,
                desired_name,
                live_hdr,
            } => {
                let unique = dedupe_table_col_name(&desired_name, &reserved_names);
                reserved_names.push(unique.clone());
                if anchor.header_row_count > 0 && live_hdr.as_deref() != Some(unique.as_str()) {
                    header_overrides.push(((min_vr, vc), unique.clone()));
                }
                col_plan.push(PlannedTableCol::Inserted {
                    header_name: unique,
                });
            }
        }
    }

    let new_rect = VisualRect {
        top_row: min_vr,
        left_col,
        bottom_row: max_vr,
        right_col,
    };

    if cols_identical_to_orig && !any_header_renamed && !totals_deleted && new_rect == anchor.initial_ref {
        return Ok((TableExportDecision::Unchanged, header_overrides));
    }

    let new_af_rect = anchor.initial_autofilter_ref.map(|init_af| {
        let excluded_tail = anchor
            .initial_ref
            .bottom_row
            .saturating_sub(init_af.bottom_row);
        let eff_tail = if totals_deleted { 0 } else { excluded_tail };
        VisualRect {
            top_row: new_rect.top_row,
            left_col: new_rect.left_col,
            bottom_row: new_rect
                .bottom_row
                .saturating_sub(eff_tail)
                .max(new_rect.top_row),
            right_col: new_rect.right_col,
        }
    });

    let rewritten = rewrite_table_xml(
        orig_table_xml,
        new_rect,
        new_af_rect,
        totals_deleted,
        if cols_identical_to_orig && !any_header_renamed {
            None
        } else {
            Some(&col_plan)
        },
        &orig_meta.table_name,
        &col_renames,
    )?;
    Ok((TableExportDecision::Rewritten(rewritten), header_overrides))
}

/// Synthesizes a valid ECMA-376 `xl/tables/table{N}.xml` part for a `TableDef` that has no
/// preserved original XML part on this worksheet (e.g., after duplicating a worksheet).
fn synthesize_table_xml(
    wb: &Workbook,
    sh: &SheetStore,
    table: &rspreadsheet_model::TableDef,
    rect: VisualRect,
    xml_table_id: u32,
    table_name: &str,
) -> Result<(Vec<u8>, TableHeaderOverrides), IoError> {
    let resolved_cols = rspreadsheet_model::resolve_table_column_names(
        wb,
        sh,
        table,
        rect,
        |n| format!("{}", round_15_significant(n)),
    );
    let mut col_renames: Vec<(String, String)> = Vec::new();
    let mut header_overrides: Vec<((u32, u32), String)> = Vec::new();
    for &(vc, cid, ref resolved_name) in &resolved_cols {
        if let Some(col_def) = table.columns.iter().find(|c| c.col == cid) {
            if !excel_names_eq_ignore_case(&col_def.name, resolved_name) {
                col_renames.push((col_def.name.clone(), resolved_name.clone()));
            }
        }
        if table.header_row_count > 0 {
            let live_hdr = extract_non_empty_table_header_text(wb, sh, rect.top_row, vc);
            if live_hdr.as_deref() != Some(resolved_name.as_str()) {
                header_overrides.push(((rect.top_row, vc), resolved_name.clone()));
            }
        }
    }

    let mut writer = Writer::new(Vec::with_capacity(512));
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("table");
    let id_s = xml_table_id.to_string();
    let ref_s = format_visual_rect_a1(rect);
    let clean_name = crate::xlsx::xml_util::strip_illegal_xml10_chars(table_name);
    root.extend_attributes([
        (
            "xmlns",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        ),
        ("id", id_s.as_str()),
        ("name", clean_name.as_ref()),
        ("displayName", clean_name.as_ref()),
        ("ref", ref_s.as_str()),
    ]);
    let hdr_cnt_s = table.header_row_count.to_string();
    if table.header_row_count != 1 {
        root.push_attribute(("headerRowCount", hdr_cnt_s.as_str()));
    }
    let tot_cnt_s = table.totals_row_count.to_string();
    if table.totals_row_count > 0 {
        root.push_attribute(("totalsRowCount", tot_cnt_s.as_str()));
    } else {
        root.push_attribute(("totalsRowShown", "0"));
    }
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    if table.header_row_count > 0 {
        let af_rect = VisualRect {
            top_row: rect.top_row,
            left_col: rect.left_col,
            bottom_row: rect
                .bottom_row
                .saturating_sub(table.totals_row_count)
                .max(rect.top_row),
            right_col: rect.right_col,
        };
        let af_s = format_visual_rect_a1(af_rect);
        let mut af = BytesStart::new("autoFilter");
        af.push_attribute(("ref", af_s.as_str()));
        writer
            .write_event(Event::Empty(af))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    let mut cols_elem = BytesStart::new("tableColumns");
    let count_s = resolved_cols.len().to_string();
    cols_elem.push_attribute(("count", count_s.as_str()));
    writer
        .write_event(Event::Start(cols_elem))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    for (idx, &(_, cid, ref col_name)) in resolved_cols.iter().enumerate() {
        let col_def = table.columns.iter().find(|c| c.col == cid);
        let col_id_s = (idx + 1).to_string();
        let clean_col = crate::xlsx::xml_util::strip_illegal_xml10_chars(col_name);
        let mut col_elem = BytesStart::new("tableColumn");
        col_elem.extend_attributes([("id", col_id_s.as_str()), ("name", clean_col.as_ref())]);
        let totals_fn_str = col_def.and_then(|d| {
            d.totals_row_function.map(|f| match f {
                rspreadsheet_model::TotalsRowFunction::None => "none",
                rspreadsheet_model::TotalsRowFunction::Sum => "sum",
                rspreadsheet_model::TotalsRowFunction::Min => "min",
                rspreadsheet_model::TotalsRowFunction::Max => "max",
                rspreadsheet_model::TotalsRowFunction::Average => "average",
                rspreadsheet_model::TotalsRowFunction::Count => "count",
                rspreadsheet_model::TotalsRowFunction::CountNums => "countNums",
                rspreadsheet_model::TotalsRowFunction::StdDev => "stdDev",
                rspreadsheet_model::TotalsRowFunction::Var => "var",
                rspreadsheet_model::TotalsRowFunction::Custom => "custom",
            })
        });
        let totals_label_clean = col_def
            .and_then(|d| d.totals_row_label.as_deref())
            .map(crate::xlsx::xml_util::strip_illegal_xml10_chars);
        if table.totals_row_count > 0 {
            if let Some(ref lbl) = totals_label_clean {
                col_elem.push_attribute(("totalsRowLabel", lbl.as_ref()));
            }
            if let Some(tf) = totals_fn_str {
                col_elem.push_attribute(("totalsRowFunction", tf));
            }
        }

        let calc_formula = col_def
            .and_then(|d| d.calculated_column_formula.as_deref())
            .map(|f| {
                let rewritten = rewrite_structured_formula_column_names(f, table_name, &col_renames);
                crate::xlsx::xml_util::strip_illegal_xml10_chars(&rewritten).into_owned()
            });
        let totals_formula = if table.totals_row_count > 0 {
            col_def
                .and_then(|d| d.totals_row_formula.as_deref())
                .map(|f| {
                    let rewritten =
                        rewrite_structured_formula_column_names(f, table_name, &col_renames);
                    crate::xlsx::xml_util::strip_illegal_xml10_chars(&rewritten).into_owned()
                })
        } else {
            None
        };

        if calc_formula.is_none() && totals_formula.is_none() {
            writer
                .write_event(Event::Empty(col_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        } else {
            writer
                .write_event(Event::Start(col_elem))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            if let Some(ref cf) = calc_formula {
                writer
                    .write_event(Event::Start(BytesStart::new("calculatedColumnFormula")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::Text(BytesText::new(cf)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::End(BytesEnd::new("calculatedColumnFormula")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            if let Some(ref tf) = totals_formula {
                writer
                    .write_event(Event::Start(BytesStart::new("totalsRowFormula")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::Text(BytesText::new(tf)))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
                writer
                    .write_event(Event::End(BytesEnd::new("totalsRowFormula")))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
            writer
                .write_event(Event::End(BytesEnd::new("tableColumn")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
    }

    writer
        .write_event(Event::End(BytesEnd::new("tableColumns")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut style_elem = BytesStart::new("tableStyleInfo");
    let clean_style_name = table
        .style_info
        .style_name
        .as_deref()
        .map(crate::xlsx::xml_util::strip_illegal_xml10_chars);
    if let Some(ref sname) = clean_style_name {
        style_elem.push_attribute(("name", sname.as_ref()));
    }
    style_elem.extend_attributes([
        (
            "showFirstColumn",
            if table.style_info.show_first_column { "1" } else { "0" },
        ),
        (
            "showLastColumn",
            if table.style_info.show_last_column { "1" } else { "0" },
        ),
        (
            "showRowStripes",
            if table.style_info.show_row_stripes { "1" } else { "0" },
        ),
        (
            "showColumnStripes",
            if table.style_info.show_column_stripes { "1" } else { "0" },
        ),
    ]);
    writer
        .write_event(Event::Empty(style_elem))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::End(BytesEnd::new("table")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    Ok((writer.into_inner(), header_overrides))
}

fn extract_non_empty_table_header_text(
    wb: &Workbook,
    sh: &SheetStore,
    row: u32,
    col: u32,
) -> Option<String> {
    match sh.get_value_at(row, col) {
        CellValue::Text(sid) => {
            let s = wb.strings.get(sid).trim();
            (!s.is_empty()).then(|| s.to_string())
        }
        CellValue::Number(n) if n.is_finite() => Some(format!("{}", round_15_significant(n))),
        CellValue::Bool(b) => Some(if b { "TRUE" } else { "FALSE" }.to_string()),
        _ => None,
    }
}

fn rewrite_table_xml(
    orig_xml: &[u8],
    new_rect: VisualRect,
    new_af_rect: Option<VisualRect>,
    clear_totals_row: bool,
    col_plan: Option<&[PlannedTableCol]>,
    table_name: &str,
    col_renames: &[(String, String)],
) -> Result<Vec<u8>, IoError> {
    // Pre-capture raw `<tableColumn>` elements when column count/order or names changed.
    let mut orig_col_xmls: Vec<Vec<u8>> = Vec::new();
    let mut max_col_id: u32 = 0;
    if col_plan.is_some() {
        let mut scan = Reader::from_reader(orig_xml);
        scan.config_mut().trim_text(false);
        let mut sbuf = Vec::new();
        let mut in_cols = false;
        loop {
            sbuf.clear();
            match scan
                .read_event_into(&mut sbuf)
                .map_err(|e| IoError::Xml(e.to_string()))?
            {
                Event::Start(e) => {
                    if e.local_name().as_ref() == "tableColumns" {
                        in_cols = true;
                    } else if in_cols && e.local_name().as_ref() == "tableColumn" {
                        if let Some(id_v) =
                            attr_local(&e, "id")?.and_then(|s| s.trim().parse::<u32>().ok())
                        {
                            max_col_id = max_col_id.max(id_v);
                        }
                        let raw =
                            crate::xlsx::xml_util::capture_raw_element_with_ns(&mut scan, &e, false, &[])?;
                        orig_col_xmls.push(raw);
                    }
                }
                Event::Empty(e) if in_cols && e.local_name().as_ref() == "tableColumn" => {
                    if let Some(id_v) =
                        attr_local(&e, "id")?.and_then(|s| s.trim().parse::<u32>().ok())
                    {
                        max_col_id = max_col_id.max(id_v);
                    }
                    let raw =
                        crate::xlsx::xml_util::capture_raw_element_with_ns(&mut scan, &e, true, &[])?;
                    orig_col_xmls.push(raw);
                }
                Event::End(e) if e.local_name().as_ref() == "tableColumns" => break,
                Event::Eof => break,
                _ => {}
            }
        }
    }

    let new_ref_str = format_visual_rect_a1(new_rect);
    let new_af_str = new_af_rect
        .map(format_visual_rect_a1)
        .unwrap_or_else(|| new_ref_str.clone());

    let mut reader = Reader::from_reader(orig_xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(orig_xml.len() + 128));
    let mut buf = Vec::new();
    let mut depth = 0usize;

    loop {
        buf.clear();
        let ev = reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;
        match &ev {
            Event::Start(e) => {
                let cur_depth = depth;
                depth += 1;
                let local = e.local_name();
                match local.as_ref() {
                    "table" if cur_depth == 0 => {
                        let rewritten = rewrite_table_root_attrs(e, &new_ref_str, clear_totals_row)?;
                        writer
                            .write_event(Event::Start(rewritten))
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                    "autoFilter" if cur_depth == 1 => {
                        let rewritten = rewrite_ref_attr_only(e, &new_af_str)?;
                        writer
                            .write_event(Event::Start(rewritten))
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                    "tableColumns" if cur_depth == 1 && col_plan.is_some() => {
                        let plan = col_plan.unwrap_or(&[]);
                        write_rewritten_table_columns(
                            &mut writer,
                            e,
                            plan,
                            &orig_col_xmls,
                            &mut max_col_id,
                            table_name,
                            col_renames,
                        )?;
                        skip_element(&mut reader, e)?;
                        depth -= 1;
                    }
                    _ => {
                        writer
                            .write_event(ev.borrow())
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                }
            }
            Event::Empty(e) => {
                let local = e.local_name();
                match local.as_ref() {
                    "table" if depth == 0 => {
                        let rewritten = rewrite_table_root_attrs(e, &new_ref_str, clear_totals_row)?;
                        writer
                            .write_event(Event::Empty(rewritten))
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                    "autoFilter" if depth == 1 => {
                        let rewritten = rewrite_ref_attr_only(e, &new_af_str)?;
                        writer
                            .write_event(Event::Empty(rewritten))
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                    _ => {
                        writer
                            .write_event(ev.borrow())
                            .map_err(|err| IoError::Xml(err.to_string()))?;
                    }
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::Eof => break,
            _ => {
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
    }

    Ok(writer.into_inner())
}

fn rewrite_table_root_attrs(
    e: &BytesStart<'_>,
    new_ref: &str,
    clear_totals_row: bool,
) -> Result<BytesStart<'static>, IoError> {
    let tag_name = e.name().as_ref().to_string();
    let mut out = BytesStart::new(tag_name);
    let mut saw_ref = false;
    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        let key_local = attr.key.local_name();
        match key_local.as_ref() {
            "ref" => {
                out.push_attribute((attr.key.as_ref(), new_ref));
                saw_ref = true;
            }
            "totalsRowCount" if clear_totals_row => {}
            "totalsRowShown" if clear_totals_row => {
                out.push_attribute((attr.key.as_ref(), "0"));
            }
            _ => out.push_attribute((attr.key.as_ref(), attr.value.as_ref())),
        }
    }
    if !saw_ref {
        out.push_attribute(("ref", new_ref));
    }
    Ok(out)
}

fn rewrite_ref_attr_only(e: &BytesStart<'_>, new_ref: &str) -> Result<BytesStart<'static>, IoError> {
    let tag_name = e.name().as_ref().to_string();
    let mut out = BytesStart::new(tag_name);
    let mut saw_ref = false;
    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        if attr.key.local_name().as_ref() == "ref" {
            out.push_attribute((attr.key.as_ref(), new_ref));
            saw_ref = true;
        } else {
            out.push_attribute((attr.key.as_ref(), attr.value.as_ref()));
        }
    }
    if !saw_ref {
        out.push_attribute(("ref", new_ref));
    }
    Ok(out)
}

fn write_rewritten_table_columns(
    writer: &mut Writer<Vec<u8>>,
    orig_start: &BytesStart<'_>,
    plan: &[PlannedTableCol],
    orig_col_xmls: &[Vec<u8>],
    max_col_id: &mut u32,
    table_name: &str,
    col_renames: &[(String, String)],
) -> Result<(), IoError> {
    let tag_name = orig_start.name().as_ref().to_string();
    let mut root = BytesStart::new(tag_name.clone());
    let cnt_str = plan.len().to_string();
    let mut saw_count = false;
    for attr_res in orig_start.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        if attr.key.local_name().as_ref() == "count" {
            root.push_attribute((attr.key.as_ref(), cnt_str.as_str()));
            saw_count = true;
        } else {
            root.push_attribute((attr.key.as_ref(), attr.value.as_ref()));
        }
    }
    if !saw_count {
        root.push_attribute(("count", cnt_str.as_str()));
    }
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    for item in plan {
        match item {
            PlannedTableCol::KeepOrig {
                orig_idx,
                synced_name,
            } => {
                if let Some(raw_col) = orig_col_xmls.get(*orig_idx) {
                    if synced_name.is_some() || !col_renames.is_empty() {
                        let patched = rewrite_table_column_xml(
                            raw_col,
                            synced_name.as_deref(),
                            table_name,
                            col_renames,
                        )?;
                        writer
                            .get_mut()
                            .write_all(&patched)
                            .map_err(|e| IoError::Xml(e.to_string()))?;
                    } else {
                        writer
                            .get_mut()
                            .write_all(raw_col)
                            .map_err(|e| IoError::Xml(e.to_string()))?;
                    }
                }
            }
            PlannedTableCol::Inserted { header_name } => {
                *max_col_id = max_col_id.saturating_add(1);
                let mut col_elem = BytesStart::new("tableColumn");
                let id_s = max_col_id.to_string();
                let clean_nm = crate::xlsx::xml_util::strip_illegal_xml10_chars(header_name);
                col_elem.extend_attributes([
                    ("id", id_s.as_str()),
                    ("name", clean_nm.as_ref()),
                ]);
                writer
                    .write_event(Event::Empty(col_elem))
                    .map_err(|e| IoError::Xml(e.to_string()))?;
            }
        }
    }

    writer
        .write_event(Event::End(BytesEnd::new(tag_name)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}
