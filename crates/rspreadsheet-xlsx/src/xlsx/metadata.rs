//! `xl/metadata.xml` (`XLDAPR` Dynamic Array metadata `{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`)
//! reader and depth-safe non-destructive merger, `[Content_Types].xml` / `.rels` helpers, and
//! internal round-trip binding sidecar (`SheetId` ↔ OPC target / Chartsheets / non-`XLDAPR` `cm`/`vm`).

use std::collections::{HashMap, HashSet};

use quick_xml::Reader;
use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::writer::Writer;
use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellBorders, CellError, CellProtection, CellStyle, ColId,
    HorizontalAlign, RowId, SheetId, StyleId, UnderlineStyle, VerticalAlign, VisualRect,
};

use crate::IoError;
use crate::xlsx::xml_util::{attr_local, parse_xml_bool, read_element_text, skip_element};

pub const XLDAPR_METADATA_NAME: &str = "XLDAPR";
pub const XLDAPR_EXT_URI: &str = "{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}";
pub const XDA_NAMESPACE: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

pub const REL_TYPE_SHEET_METADATA: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
pub const CONTENT_TYPE_SHEET_METADATA: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
pub const REL_TYPE_TABLE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
pub const REL_TYPE_TABLE_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/table";
pub const CONTENT_TYPE_TABLE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
pub const CONTENT_TYPE_DRAWING: &str =
    "application/vnd.openxmlformats-officedocument.drawing+xml";
pub const CONTENT_TYPE_CHART: &str =
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

/// Internal-only key inside `UnknownPartsStore::raw_zip_entries` storing lossless round-trip
/// `SheetId` ↔ OPC target bindings, preserved non-worksheet tabs (Chartsheets), `xf[0]` default
/// style ID, and non-`XLDAPR` cell `cm`/`vm` attributes. Never emitted to output `.xlsx` ZIPs!
pub(crate) const INTERNAL_ROUNDTRIP_SIDECAR_PREFIX: &str = "__rspreadsheet_internal__/";
pub(crate) const INTERNAL_ROUNDTRIP_SIDECAR_PATH: &str =
    "__rspreadsheet_internal__/roundtrip_meta.xml";

/// Summary of `xl/metadata.xml` parsed during `.xlsx` import.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParsedMetadataInfo {
    /// 1-based `<metadataType>` indices whose `name == "XLDAPR"`.
    pub xldapr_type_indices: HashSet<u32>,
    /// 1-based `<cellMetadata>` (`cm="..."`) indices pointing to an `XLDAPR` record.
    pub xldapr_cm_indices: HashSet<u32>,
    /// First `1-based` `cm` index containing ONLY `XLDAPR` (safe to assign to plain dynamic array cells).
    pub first_xldapr_cm: Option<u32>,
    /// Total number of `<metadataType>` entries currently in `xl/metadata.xml`.
    pub metadata_type_count: u32,
    /// Total number of `<bk>` blocks in `<cellMetadata>`.
    pub cell_metadata_count: u32,
    /// `true` if `<futureMetadata name="XLDAPR">` already exists.
    pub has_xldapr_future_metadata: bool,
    /// Maps 1-based `vm` indices pointing to `_error` `XLRICHVALUE` records to their [`CellError`].
    pub rich_value_errors: HashMap<u32, CellError>,
}

/// Parses `xl/metadata.xml` with strict XML tree `depth` tracking to locate all `1-based` `cm`
/// indices corresponding to `XLDAPR` dynamic array properties (`{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`).
pub fn parse_metadata_xml(bytes: &[u8]) -> Result<ParsedMetadataInfo, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);

    let mut info = ParsedMetadataInfo::default();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_metadata_types = false;
    let mut in_cell_metadata = false;
    let mut in_cell_bk = false;
    let mut cur_bk_has_xldapr = false;
    let mut cur_bk_has_non_xldapr = false;

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                match e.local_name().as_ref() {
                    "metadataTypes" if elem_depth == 1 => in_metadata_types = true,
                    "metadataType" if in_metadata_types && elem_depth == 2 => {
                        info.metadata_type_count += 1;
                        if let Some(name) = attr_local(&e, "name")? {
                            if name.eq_ignore_ascii_case(XLDAPR_METADATA_NAME) {
                                info.xldapr_type_indices.insert(info.metadata_type_count);
                            }
                        }
                    }
                    "futureMetadata" if elem_depth == 1 => {
                        if let Some(name) = attr_local(&e, "name")? {
                            if name.eq_ignore_ascii_case(XLDAPR_METADATA_NAME) {
                                info.has_xldapr_future_metadata = true;
                            }
                        }
                    }
                    "cellMetadata" if elem_depth == 1 => in_cell_metadata = true,
                    "bk" if in_cell_metadata && elem_depth == 2 => {
                        info.cell_metadata_count += 1;
                        in_cell_bk = true;
                        cur_bk_has_xldapr = false;
                        cur_bk_has_non_xldapr = false;
                    }
                    "rc" if in_cell_bk && elem_depth == 3 => {
                        if let Some(t_str) = attr_local(&e, "t")? {
                            if let Ok(t_idx) = t_str.trim().parse::<u32>() {
                                if info.xldapr_type_indices.contains(&t_idx) {
                                    cur_bk_has_xldapr = true;
                                } else {
                                    cur_bk_has_non_xldapr = true;
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "metadataType" if in_metadata_types && elem_depth == 2 => {
                        info.metadata_type_count += 1;
                        if let Some(name) = attr_local(&e, "name")? {
                            if name.eq_ignore_ascii_case(XLDAPR_METADATA_NAME) {
                                info.xldapr_type_indices.insert(info.metadata_type_count);
                            }
                        }
                    }
                    "futureMetadata" if elem_depth == 1 => {
                        if let Some(name) = attr_local(&e, "name")? {
                            if name.eq_ignore_ascii_case(XLDAPR_METADATA_NAME) {
                                info.has_xldapr_future_metadata = true;
                            }
                        }
                    }
                    "bk" if in_cell_metadata && elem_depth == 2 => {
                        info.cell_metadata_count += 1;
                    }
                    "rc" if in_cell_bk && elem_depth == 3 => {
                        if let Some(t_str) = attr_local(&e, "t")? {
                            if let Ok(t_idx) = t_str.trim().parse::<u32>() {
                                if info.xldapr_type_indices.contains(&t_idx) {
                                    cur_bk_has_xldapr = true;
                                } else {
                                    cur_bk_has_non_xldapr = true;
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "metadataTypes" if elem_depth == 1 => in_metadata_types = false,
                    "cellMetadata" if elem_depth == 1 => in_cell_metadata = false,
                    "bk" if in_cell_bk && elem_depth == 2 => {
                        if cur_bk_has_xldapr {
                            let cm_idx = info.cell_metadata_count;
                            info.xldapr_cm_indices.insert(cm_idx);
                            if !cur_bk_has_non_xldapr && info.first_xldapr_cm.is_none() {
                                info.first_xldapr_cm = Some(cm_idx);
                            }
                        }
                        in_cell_bk = false;
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(info)
}

/// Builds a fresh `[MS-XLSX]` `xl/metadata.xml` containing `XLDAPR` (`cm="1"`), OR safely merges
/// `XLDAPR` into an existing `xl/metadata.xml` at `elem_depth == 1` directly under `<metadata>`
/// (never splicing inside nested `<futureMetadata name="XLRICHVALUE"><bk><extLst>` elements, and
/// preserving every existing `XLRICHVALUE` `cm` / `vm` index untouched!).
///
/// Returns `(xml_bytes, xldapr_1_based_cm_index)`.
pub fn build_or_merge_xldapr_metadata(
    existing_metadata_xml: Option<&[u8]>,
) -> Result<(Vec<u8>, u32), IoError> {
    let Some(raw) = existing_metadata_xml.filter(|b| !b.is_empty()) else {
        return Ok((generate_fresh_xldapr_metadata_xml()?, 1));
    };

    let info = parse_metadata_xml(raw)?;
    if let Some(existing_cm) = info.first_xldapr_cm {
        // File already defines XLDAPR and a `<cellMetadata>` entry for it -> reuse byte-for-byte!
        return Ok((raw.to_vec(), existing_cm));
    }

    let target_type_idx = match info.xldapr_type_indices.iter().copied().min() {
        Some(existing_t) => existing_t,
        None => info.metadata_type_count + 1,
    };
    let need_add_type = info.xldapr_type_indices.is_empty();
    let need_add_future = !info.has_xldapr_future_metadata;
    let new_cm_idx = info.cell_metadata_count + 1;

    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(raw.len() + 512));

    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut wrote_types = !need_add_type;
    let mut wrote_future = !need_add_future;
    let mut wrote_cell_meta = false;

    loop {
        buf.clear();
        let ev = reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;

        match &ev {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if elem_depth == 0 && local == "metadata" {
                    let mut root = e.to_owned();
                    let has_xda = root
                        .attributes()
                        .with_checks(false)
                        .flatten()
                        .any(|a| a.key.as_ref() == "xmlns:xda");
                    if !has_xda {
                        root.push_attribute(("xmlns:xda", XDA_NAMESPACE));
                    }
                    writer
                        .write_event(Event::Start(root))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else if elem_depth == 1 && local == "metadataTypes" && need_add_type {
                    let updated = rewrite_count_attr(e, info.metadata_type_count + 1)?;
                    writer
                        .write_event(Event::Start(updated))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else if elem_depth == 1
                    && matches!(local, "metadataStrings" | "mdxMetadata" | "futureMetadata")
                {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else if elem_depth == 1 && local == "cellMetadata" {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    if !wrote_future {
                        write_xldapr_future_metadata(&mut writer)?;
                        wrote_future = true;
                    }
                    let updated = rewrite_count_attr(e, new_cm_idx)?;
                    writer
                        .write_event(Event::Start(updated))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else if elem_depth == 1 && matches!(local, "valueMetadata" | "extLst") {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    if !wrote_future {
                        write_xldapr_future_metadata(&mut writer)?;
                        wrote_future = true;
                    }
                    if !wrote_cell_meta {
                        write_cell_metadata_section(&mut writer, target_type_idx)?;
                        wrote_cell_meta = true;
                    }
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else {
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if elem_depth == 0 && local == "metadata" {
                    let mut root = e.to_owned();
                    let has_xda = root
                        .attributes()
                        .with_checks(false)
                        .flatten()
                        .any(|a| a.key.as_ref() == "xmlns:xda");
                    if !has_xda {
                        root.push_attribute(("xmlns:xda", XDA_NAMESPACE));
                    }
                    writer
                        .write_event(Event::Start(root.borrow()))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    if !wrote_future {
                        write_xldapr_future_metadata(&mut writer)?;
                        wrote_future = true;
                    }
                    if !wrote_cell_meta {
                        write_cell_metadata_section(&mut writer, target_type_idx)?;
                        wrote_cell_meta = true;
                    }
                    writer
                        .write_event(Event::End(root.to_end()))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else if elem_depth == 1 && local == "metadataTypes" && need_add_type {
                    let updated = rewrite_count_attr(e, 1)?;
                    writer
                        .write_event(Event::Start(updated.borrow()))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    write_xldapr_metadata_type(&mut writer)?;
                    writer
                        .write_event(Event::End(updated.to_end()))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    wrote_types = true;
                } else if elem_depth == 1
                    && matches!(local, "metadataStrings" | "mdxMetadata" | "futureMetadata")
                {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else if elem_depth == 1 && local == "cellMetadata" {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    if !wrote_future {
                        write_xldapr_future_metadata(&mut writer)?;
                        wrote_future = true;
                    }
                    let updated = rewrite_count_attr(e, new_cm_idx)?;
                    writer
                        .write_event(Event::Start(updated.borrow()))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    write_xldapr_cell_bk(&mut writer, target_type_idx)?;
                    writer
                        .write_event(Event::End(updated.to_end()))
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    wrote_cell_meta = true;
                } else if elem_depth == 1 && matches!(local, "valueMetadata" | "extLst") {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    if !wrote_future {
                        write_xldapr_future_metadata(&mut writer)?;
                        wrote_future = true;
                    }
                    if !wrote_cell_meta {
                        write_cell_metadata_section(&mut writer, target_type_idx)?;
                        wrote_cell_meta = true;
                    }
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else {
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                let elem_depth = depth;
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if elem_depth == 1 && local == "metadataTypes" && !wrote_types {
                    write_xldapr_metadata_type(&mut writer)?;
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    wrote_types = true;
                } else if elem_depth == 1 && local == "cellMetadata" && !wrote_cell_meta {
                    write_xldapr_cell_bk(&mut writer, target_type_idx)?;
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                    wrote_cell_meta = true;
                } else if elem_depth == 0 && local == "metadata" {
                    if !wrote_types {
                        write_metadata_types_section(&mut writer)?;
                        wrote_types = true;
                    }
                    if !wrote_future {
                        write_xldapr_future_metadata(&mut writer)?;
                        wrote_future = true;
                    }
                    if !wrote_cell_meta {
                        write_cell_metadata_section(&mut writer, target_type_idx)?;
                        wrote_cell_meta = true;
                    }
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                } else {
                    writer
                        .write_event(ev.borrow())
                        .map_err(|err| IoError::Xml(err.to_string()))?;
                }
            }
            Event::Eof => break,
            _ => {
                writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
    }

    let _ = (wrote_types, wrote_future, wrote_cell_meta);
    Ok((writer.into_inner(), new_cm_idx))
}

fn generate_fresh_xldapr_metadata_xml() -> Result<Vec<u8>, IoError> {
    let mut writer = Writer::new(Vec::with_capacity(640));
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("metadata");
    root.push_attribute((
        "xmlns",
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    ));
    root.push_attribute(("xmlns:xda", XDA_NAMESPACE));
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    write_metadata_types_section(&mut writer)?;
    write_xldapr_future_metadata(&mut writer)?;
    write_cell_metadata_section(&mut writer, 1)?;

    writer
        .write_event(Event::End(BytesEnd::new("metadata")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    Ok(writer.into_inner())
}

fn write_metadata_types_section(writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
    let mut mt = BytesStart::new("metadataTypes");
    mt.push_attribute(("count", "1"));
    writer
        .write_event(Event::Start(mt))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    write_xldapr_metadata_type(writer)?;
    writer
        .write_event(Event::End(BytesEnd::new("metadataTypes")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_xldapr_metadata_type(writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
    let mut elem = BytesStart::new("metadataType");
    elem.extend_attributes([
        ("name", XLDAPR_METADATA_NAME),
        ("minSupportedVersion", "120000"),
        ("copy", "1"),
        ("pasteAll", "1"),
        ("pasteValues", "1"),
        ("merge", "1"),
        ("splitFirst", "1"),
        ("rowColShift", "1"),
        ("clearFormats", "1"),
        ("clearComments", "1"),
        ("assign", "1"),
        ("coerce", "1"),
        ("cellMeta", "1"),
    ]);
    writer
        .write_event(Event::Empty(elem))
        .map_err(|e| IoError::Xml(e.to_string()))
}

fn write_xldapr_future_metadata(writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
    let mut fm = BytesStart::new("futureMetadata");
    fm.extend_attributes([("name", XLDAPR_METADATA_NAME), ("count", "1")]);
    writer
        .write_event(Event::Start(fm))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::Start(BytesStart::new("bk")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::Start(BytesStart::new("extLst")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut ext = BytesStart::new("ext");
    ext.push_attribute(("uri", XLDAPR_EXT_URI));
    writer
        .write_event(Event::Start(ext))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut xda = BytesStart::new("xda:dynamicArrayProperties");
    xda.extend_attributes([("fDynamic", "1"), ("fCollapsed", "0")]);
    writer
        .write_event(Event::Empty(xda))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::End(BytesEnd::new("ext")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("extLst")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("bk")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("futureMetadata")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_cell_metadata_section(
    writer: &mut Writer<Vec<u8>>,
    type_1based_idx: u32,
) -> Result<(), IoError> {
    let mut cm = BytesStart::new("cellMetadata");
    cm.push_attribute(("count", "1"));
    writer
        .write_event(Event::Start(cm))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    write_xldapr_cell_bk(writer, type_1based_idx)?;
    writer
        .write_event(Event::End(BytesEnd::new("cellMetadata")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_xldapr_cell_bk(
    writer: &mut Writer<Vec<u8>>,
    type_1based_idx: u32,
) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("bk")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let mut rc = BytesStart::new("rc");
    let t_str = type_1based_idx.to_string();
    rc.extend_attributes([("t", t_str.as_str()), ("v", "0")]);
    writer
        .write_event(Event::Empty(rc))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("bk")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

pub(crate) fn rewrite_count_attr(
    e: &BytesStart<'_>,
    new_count: u32,
) -> Result<BytesStart<'static>, IoError> {
    let tag_name = e.name().as_ref().to_string();
    let mut out = BytesStart::new(tag_name);
    let mut saw_count = false;
    let count_str = new_count.to_string();

    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        if attr.key.local_name().as_ref() == "count" {
            out.push_attribute((attr.key.as_ref(), count_str.as_str()));
            saw_count = true;
        } else {
            out.push_attribute((attr.key.as_ref(), attr.value.as_ref()));
        }
    }
    if !saw_count {
        out.push_attribute(("count", count_str.as_str()));
    }
    Ok(out)
}

/// One OPC `.rels` `<Relationship>` entry.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct OpcRelationship {
    pub id: String,
    pub rel_type: String,
    pub target: String,
    pub target_mode: Option<String>,
}

/// Parses an OPC `.rels` XML stream (`_rels/.rels`, `xl/_rels/workbook.xml.rels`, `sheet1.xml.rels`).
pub fn parse_rels_xml(bytes: &[u8]) -> Result<Vec<OpcRelationship>, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(true);
    let mut rels = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.local_name().as_ref() == "Relationship" {
                    if let Some(rel) = extract_rel_attrs(&e)? {
                        rels.push(rel);
                    }
                    skip_element(&mut reader, &e)?;
                }
            }
            Event::Empty(e) => {
                if e.local_name().as_ref() == "Relationship" {
                    if let Some(rel) = extract_rel_attrs(&e)? {
                        rels.push(rel);
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(rels)
}

fn extract_rel_attrs(e: &BytesStart<'_>) -> Result<Option<OpcRelationship>, IoError> {
    let Some(id) = attr_local(e, "Id")? else {
        return Ok(None);
    };
    let Some(rel_type) = attr_local(e, "Type")? else {
        return Ok(None);
    };
    let Some(target) = attr_local(e, "Target")? else {
        return Ok(None);
    };
    let target_mode = attr_local(e, "TargetMode")?;
    Ok(Some(OpcRelationship {
        id,
        rel_type,
        target,
        target_mode,
    }))
}

/// Serializes a list of [`OpcRelationship`]s into canonical OPC `.rels` XML.
pub fn write_rels_xml(rels: &[OpcRelationship]) -> Result<Vec<u8>, IoError> {
    let mut writer = Writer::new(Vec::with_capacity(512 + rels.len() * 160));
    writer
        .write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut root = BytesStart::new("Relationships");
    root.push_attribute((
        "xmlns",
        "http://schemas.openxmlformats.org/package/2006/relationships",
    ));
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    for r in rels {
        let mut elem = BytesStart::new("Relationship");
        let clean_tgt = crate::xlsx::xml_util::strip_illegal_xml10_chars(&r.target);
        elem.extend_attributes([
            ("Id", r.id.as_str()),
            ("Type", r.rel_type.as_str()),
            ("Target", clean_tgt.as_ref()),
        ]);
        if let Some(ref mode) = r.target_mode {
            elem.push_attribute(("TargetMode", mode.as_str()));
        }
        writer
            .write_event(Event::Empty(elem))
            .map_err(|e| IoError::Xml(e.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("Relationships")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(writer.into_inner())
}

/// Resolves a relative OPC relationship target (`"worksheets/sheet1.xml"`, `"../drawings/drawing1.xml"`,
/// `"/xl/workbook.xml"`) relative to `base_dir` (e.g. `"xl"` or `"xl/worksheets"`).
pub fn resolve_opc_target(base_dir: &str, target: &str) -> String {
    if let Some(abs) = target.strip_prefix('/') {
        return normalize_segments(abs);
    }
    if base_dir.is_empty() {
        return normalize_segments(target);
    }
    normalize_segments(&format!("{base_dir}/{target}"))
}

fn normalize_segments(path: &str) -> String {
    let mut stack: Vec<&str> = Vec::new();
    for seg in path.split(['/', '\\']) {
        if seg.is_empty() || seg == "." {
            continue;
        }
        if seg == ".." {
            stack.pop();
        } else {
            stack.push(seg);
        }
    }
    stack.join("/")
}

// ---------------------------------------------------------------------------
// Internal Round-Trip Binding Sidecar (SheetId <-> OPC Target, Chartsheets, Rich Data cm/vm, xf[0])
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) enum PreservedWorkbookTab {
    Worksheet {
        model_sheet_id: SheetId,
        xml_sheet_id: u32,
        rel_id: String,
        rel_target: String,
        zip_path: String,
    },
    NonWorksheet {
        name: String,
        xml_sheet_id: u32,
        state: Option<String>,
        rel_id: String,
    },
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct PreservedCellMeta {
    pub sheet_id: SheetId,
    pub row_id: RowId,
    pub col_id: ColId,
    pub non_xldapr_cm: Option<u32>,
    pub vm: Option<u32>,
    pub was_empty_on_import: bool,
}

/// Summary of `.xlsx` worksheet features detected on open that are not preserved when saving
/// back to `.xlsx`, used to warn the user before overwriting an existing workbook.
///
/// `<sheetProtection>` and external workbook formulas (`[n]Sheet!A1`) are now preserved losslessly
/// on save; `protected_sheets`, `external_formula_count`, and `external_formula_sheets` remain
/// empty/`0` for backwards-compatible struct and JSON schema layout.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct UnsupportedContentReport {
    /// Kept empty for schema compatibility (`<sheetProtection>` is preserved losslessly on save).
    pub protected_sheets: Vec<String>,
    /// Kept `0` for schema compatibility (external workbook formulas are preserved losslessly on save).
    pub external_formula_count: u32,
    /// Kept empty for schema compatibility.
    pub external_formula_sheets: Vec<String>,
    /// Total number of `<control>` elements inside `<controls>` (direct or inside `<mc:Choice>`).
    pub control_count: u32,
    /// Distinct worksheet names containing form/ActiveX `<controls>`.
    pub control_sheets: Vec<String>,
    /// Total number of `<oleObject>` elements inside `<oleObjects>` (direct or inside `<mc:Choice>`).
    pub ole_object_count: u32,
    /// Distinct worksheet names containing embedded `<oleObjects>`.
    pub ole_object_sheets: Vec<String>,
    /// Number of unparseable formulas whose internal references could not be shifted after a
    /// structural edit (row/col insert/delete or sheet rename/delete).
    pub unshifted_formula_count: u32,
    /// Distinct worksheet names containing unshifted unparseable formulas.
    pub unshifted_formula_sheets: Vec<String>,
}

impl UnsupportedContentReport {
    /// Returns `true` when at least one unsupported feature (`<controls>`, `<oleObjects>`, or
    /// unshifted unparseable formulas) requires user confirmation before overwriting `.xlsx`.
    #[inline]
    pub fn has_unsupported(&self) -> bool {
        self.control_count > 0 || self.ole_object_count > 0 || self.unshifted_formula_count > 0
    }

    pub fn record_unshifted_formulas(&mut self, sheet_name: &str, count: u32) {
        if count > 0 {
            self.unshifted_formula_count = self.unshifted_formula_count.saturating_add(count);
            push_unique_sheet_name(&mut self.unshifted_formula_sheets, sheet_name);
        }
    }

    pub(crate) fn record_controls(&mut self, sheet_name: &str, count: u32) {
        if count > 0 {
            self.control_count = self.control_count.saturating_add(count);
            push_unique_sheet_name(&mut self.control_sheets, sheet_name);
        }
    }

    pub(crate) fn record_ole_objects(&mut self, sheet_name: &str, count: u32) {
        if count > 0 {
            self.ole_object_count = self.ole_object_count.saturating_add(count);
            push_unique_sheet_name(&mut self.ole_object_sheets, sheet_name);
        }
    }
}

fn push_unique_sheet_name(list: &mut Vec<String>, name: &str) {
    if !name.is_empty() && !list.iter().any(|existing| existing == name) {
        list.push(name.to_string());
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct PreservedTableAnchor {
    pub sheet_id: SheetId,
    pub rel_id: String,
    pub zip_path: String,
    pub initial_ref: VisualRect,
    pub initial_autofilter_ref: Option<VisualRect>,
    pub header_row_count: u32,
    pub totals_row_count: u32,
    pub start_row_id: RowId,
    pub end_row_id: RowId,
    pub start_col_id: ColId,
    pub end_col_id: ColId,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub(crate) struct RoundtripSidecar {
    pub orig_wb_path: Option<String>,
    pub xf0_style_id: Option<StyleId>,
    pub xf0_style: Option<CellStyle>,
    pub tabs: Vec<PreservedWorkbookTab>,
    pub cell_meta: Vec<PreservedCellMeta>,
    pub sheet_protections: Vec<(SheetId, String)>,
    pub external_ref_rids: Vec<String>,
    pub tables: Vec<PreservedTableAnchor>,
    pub unsupported: UnsupportedContentReport,
}

pub(crate) fn is_internal_sidecar_path(path: &str) -> bool {
    path.starts_with(INTERNAL_ROUNDTRIP_SIDECAR_PREFIX)
}

pub(crate) fn encode_roundtrip_sidecar(sidecar: &RoundtripSidecar) -> Result<Vec<u8>, IoError> {
    let mut writer = Writer::new(Vec::with_capacity(
        256 + sidecar.tabs.len() * 96 + sidecar.cell_meta.len() * 64,
    ));
    let mut root = BytesStart::new("roundtripMeta");
    if let Some(ref p) = sidecar.orig_wb_path {
        root.push_attribute(("origWbPath", p.as_str()));
    }
    if let Some(st) = sidecar.xf0_style_id {
        let s = st.0.to_string();
        root.push_attribute(("xf0StyleId", s.as_str()));
    }
    writer
        .write_event(Event::Start(root))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    if let Some(ref xf0) = sidecar.xf0_style {
        write_xf0_style_element(&mut writer, xf0)?;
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
                let mut e = BytesStart::new("wsTab");
                let m_s = model_sheet_id.0.to_string();
                let x_s = xml_sheet_id.to_string();
                e.extend_attributes([
                    ("modelId", m_s.as_str()),
                    ("xmlSheetId", x_s.as_str()),
                    ("relId", rel_id.as_str()),
                    ("relTarget", rel_target.as_str()),
                    ("zipPath", zip_path.as_str()),
                ]);
                writer
                    .write_event(Event::Empty(e))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            PreservedWorkbookTab::NonWorksheet {
                name,
                xml_sheet_id,
                state,
                rel_id,
            } => {
                let mut e = BytesStart::new("otherTab");
                let x_s = xml_sheet_id.to_string();
                e.extend_attributes([
                    ("name", name.as_str()),
                    ("xmlSheetId", x_s.as_str()),
                    ("relId", rel_id.as_str()),
                ]);
                if let Some(ref st) = state {
                    e.push_attribute(("state", st.as_str()));
                }
                writer
                    .write_event(Event::Empty(e))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
    }

    for cm in &sidecar.cell_meta {
        let mut e = BytesStart::new("cellMeta");
        let s_s = cm.sheet_id.0.to_string();
        let r_s = cm.row_id.0.to_string();
        let c_s = cm.col_id.0.to_string();
        e.extend_attributes([
            ("s", s_s.as_str()),
            ("r", r_s.as_str()),
            ("c", c_s.as_str()),
        ]);
        if let Some(v) = cm.non_xldapr_cm {
            let cs = v.to_string();
            e.push_attribute(("cm", cs.as_str()));
        }
        if let Some(v) = cm.vm {
            let vs = v.to_string();
            e.push_attribute(("vm", vs.as_str()));
        }
        if cm.was_empty_on_import {
            e.push_attribute(("empty", "1"));
        }
        writer
            .write_event(Event::Empty(e))
            .map_err(|err| IoError::Xml(err.to_string()))?;
    }

    for (sheet_id, raw_xml) in &sidecar.sheet_protections {
        let mut pe = BytesStart::new("sheetProt");
        let s_id = sheet_id.0.to_string();
        pe.push_attribute(("modelId", s_id.as_str()));
        writer
            .write_event(Event::Start(pe))
            .map_err(|err| IoError::Xml(err.to_string()))?;
        let clean_raw = crate::xlsx::xml_util::strip_illegal_xml10_chars(raw_xml);
        writer
            .write_event(Event::Text(BytesText::new(&clean_raw)))
            .map_err(|err| IoError::Xml(err.to_string()))?;
        writer
            .write_event(Event::End(BytesEnd::new("sheetProt")))
            .map_err(|err| IoError::Xml(err.to_string()))?;
    }

    for rid in &sidecar.external_ref_rids {
        let mut ee = BytesStart::new("extRef");
        ee.push_attribute(("rId", rid.as_str()));
        writer
            .write_event(Event::Empty(ee))
            .map_err(|err| IoError::Xml(err.to_string()))?;
    }

    for tbl in &sidecar.tables {
        let mut te = BytesStart::new("tableAnchor");
        let s_s = tbl.sheet_id.0.to_string();
        let ir = format!(
            "{},{},{},{}",
            tbl.initial_ref.top_row,
            tbl.initial_ref.left_col,
            tbl.initial_ref.bottom_row,
            tbl.initial_ref.right_col
        );
        let hrc = tbl.header_row_count.to_string();
        let trc = tbl.totals_row_count.to_string();
        let sr = tbl.start_row_id.0.to_string();
        let er = tbl.end_row_id.0.to_string();
        let sc = tbl.start_col_id.0.to_string();
        let ec = tbl.end_col_id.0.to_string();
        te.extend_attributes([
            ("s", s_s.as_str()),
            ("relId", tbl.rel_id.as_str()),
            ("zipPath", tbl.zip_path.as_str()),
            ("initRef", ir.as_str()),
            ("hdrRows", hrc.as_str()),
            ("totRows", trc.as_str()),
            ("sr", sr.as_str()),
            ("er", er.as_str()),
            ("sc", sc.as_str()),
            ("ec", ec.as_str()),
        ]);
        if let Some(af) = tbl.initial_autofilter_ref {
            let af_s = format!(
                "{},{},{},{}",
                af.top_row, af.left_col, af.bottom_row, af.right_col
            );
            te.push_attribute(("afRef", af_s.as_str()));
        }
        writer
            .write_event(Event::Empty(te))
            .map_err(|err| IoError::Xml(err.to_string()))?;
    }

    if sidecar.unsupported.has_unsupported() {
        let u = &sidecar.unsupported;
        let mut ue = BytesStart::new("unsupported");
        let ext_s = u.external_formula_count.to_string();
        let ctrl_s = u.control_count.to_string();
        let ole_s = u.ole_object_count.to_string();
        let unshifted_s = u.unshifted_formula_count.to_string();
        ue.extend_attributes([
            ("extFormulas", ext_s.as_str()),
            ("controls", ctrl_s.as_str()),
            ("oleObjects", ole_s.as_str()),
            ("unshiftedFormulas", unshifted_s.as_str()),
        ]);
        writer
            .write_event(Event::Start(ue))
            .map_err(|err| IoError::Xml(err.to_string()))?;
        for (tag, list) in [
            ("protSheet", &u.protected_sheets),
            ("extSheet", &u.external_formula_sheets),
            ("ctrlSheet", &u.control_sheets),
            ("oleSheet", &u.ole_object_sheets),
            ("unshiftedSheet", &u.unshifted_formula_sheets),
        ] {
            for sheet_name in list {
                let mut se = BytesStart::new(tag);
                let clean_sn = crate::xlsx::xml_util::strip_illegal_xml10_chars(sheet_name);
                se.push_attribute(("name", clean_sn.as_ref()));
                writer
                    .write_event(Event::Empty(se))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
        writer
            .write_event(Event::End(BytesEnd::new("unsupported")))
            .map_err(|err| IoError::Xml(err.to_string()))?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("roundtripMeta")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(writer.into_inner())
}

pub(crate) fn decode_roundtrip_sidecar(bytes: &[u8]) -> Result<RoundtripSidecar, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);
    let mut out = RoundtripSidecar::default();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "sheetProt" => {
                let model_id =
                    attr_local(&e, "modelId")?.and_then(|s| s.trim().parse::<u16>().ok());
                let raw_xml = read_element_text(&mut reader, &e)?;
                if let Some(m_id) = model_id {
                    if !raw_xml.is_empty() {
                        out.sheet_protections.push((SheetId(m_id), raw_xml));
                    }
                }
            }
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                "roundtripMeta" => {
                    out.orig_wb_path = attr_local(&e, "origWbPath")?;
                    out.xf0_style_id = attr_local(&e, "xf0StyleId")?
                        .and_then(|s| s.trim().parse::<u16>().ok())
                        .map(StyleId);
                }
                "xf0Style" => {
                    out.xf0_style = Some(decode_xf0_style_element(&e)?);
                }
                "wsTab" => {
                    if let (Some(m_id), Some(x_id), Some(rel_id), Some(rel_target), Some(zip_path)) = (
                        attr_local(&e, "modelId")?.and_then(|s| s.trim().parse::<u16>().ok()),
                        attr_local(&e, "xmlSheetId")?.and_then(|s| s.trim().parse::<u32>().ok()),
                        attr_local(&e, "relId")?,
                        attr_local(&e, "relTarget")?,
                        attr_local(&e, "zipPath")?,
                    ) {
                        out.tabs.push(PreservedWorkbookTab::Worksheet {
                            model_sheet_id: SheetId(m_id),
                            xml_sheet_id: x_id,
                            rel_id,
                            rel_target,
                            zip_path,
                        });
                    }
                }
                "otherTab" => {
                    if let (Some(name), Some(x_id), Some(rel_id)) = (
                        attr_local(&e, "name")?,
                        attr_local(&e, "xmlSheetId")?.and_then(|s| s.trim().parse::<u32>().ok()),
                        attr_local(&e, "relId")?,
                    ) {
                        out.tabs.push(PreservedWorkbookTab::NonWorksheet {
                            name,
                            xml_sheet_id: x_id,
                            state: attr_local(&e, "state")?,
                            rel_id,
                        });
                    }
                }
                "cellMeta" => {
                    if let (Some(s_id), Some(r_id), Some(c_id)) = (
                        attr_local(&e, "s")?.and_then(|s| s.trim().parse::<u16>().ok()),
                        attr_local(&e, "r")?.and_then(|s| s.trim().parse::<u64>().ok()),
                        attr_local(&e, "c")?.and_then(|s| s.trim().parse::<u64>().ok()),
                    ) {
                        let non_xldapr_cm =
                            attr_local(&e, "cm")?.and_then(|s| s.trim().parse::<u32>().ok());
                        let vm = attr_local(&e, "vm")?.and_then(|s| s.trim().parse::<u32>().ok());
                        let was_empty_on_import = attr_local(&e, "empty")?
                            .as_deref()
                            .map(parse_xml_bool)
                            .unwrap_or(false);
                        if non_xldapr_cm.is_some() || vm.is_some() {
                            out.cell_meta.push(PreservedCellMeta {
                                sheet_id: SheetId(s_id),
                                row_id: RowId(r_id),
                                col_id: ColId(c_id),
                                non_xldapr_cm,
                                vm,
                                was_empty_on_import,
                            });
                        }
                    }
                }
                "extRef" => {
                    if let Some(rid) = attr_local(&e, "rId")? {
                        if !rid.is_empty() {
                            out.external_ref_rids.push(rid);
                        }
                    }
                }
                "tableAnchor" => {
                    if let (
                        Some(s_id),
                        Some(rel_id),
                        Some(zip_path),
                        Some(init_ref),
                        Some(sr),
                        Some(er),
                        Some(sc),
                        Some(ec),
                    ) = (
                        attr_local(&e, "s")?.and_then(|s| s.trim().parse::<u16>().ok()),
                        attr_local(&e, "relId")?,
                        attr_local(&e, "zipPath")?,
                        attr_local(&e, "initRef")?.and_then(|s| parse_rect_quad(&s)),
                        attr_local(&e, "sr")?.and_then(|s| s.trim().parse::<u64>().ok()),
                        attr_local(&e, "er")?.and_then(|s| s.trim().parse::<u64>().ok()),
                        attr_local(&e, "sc")?.and_then(|s| s.trim().parse::<u64>().ok()),
                        attr_local(&e, "ec")?.and_then(|s| s.trim().parse::<u64>().ok()),
                    ) {
                        let header_row_count = attr_local(&e, "hdrRows")?
                            .and_then(|s| s.trim().parse::<u32>().ok())
                            .unwrap_or(1);
                        let totals_row_count = attr_local(&e, "totRows")?
                            .and_then(|s| s.trim().parse::<u32>().ok())
                            .unwrap_or(0);
                        let initial_autofilter_ref =
                            attr_local(&e, "afRef")?.and_then(|s| parse_rect_quad(&s));
                        out.tables.push(PreservedTableAnchor {
                            sheet_id: SheetId(s_id),
                            rel_id,
                            zip_path,
                            initial_ref: init_ref,
                            initial_autofilter_ref,
                            header_row_count,
                            totals_row_count,
                            start_row_id: RowId(sr),
                            end_row_id: RowId(er),
                            start_col_id: ColId(sc),
                            end_col_id: ColId(ec),
                        });
                    }
                }
                "unsupported" => {
                    out.unsupported.external_formula_count = attr_local(&e, "extFormulas")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or(0);
                    out.unsupported.control_count = attr_local(&e, "controls")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or(0);
                    out.unsupported.ole_object_count = attr_local(&e, "oleObjects")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or(0);
                    out.unsupported.unshifted_formula_count = attr_local(&e, "unshiftedFormulas")?
                        .and_then(|s| s.trim().parse::<u32>().ok())
                        .unwrap_or(0);
                }
                "protSheet" => {
                    if let Some(name) = attr_local(&e, "name")? {
                        push_unique_sheet_name(&mut out.unsupported.protected_sheets, &name);
                    }
                }
                "extSheet" => {
                    if let Some(name) = attr_local(&e, "name")? {
                        push_unique_sheet_name(&mut out.unsupported.external_formula_sheets, &name);
                    }
                }
                "ctrlSheet" => {
                    if let Some(name) = attr_local(&e, "name")? {
                        push_unique_sheet_name(&mut out.unsupported.control_sheets, &name);
                    }
                }
                "oleSheet" => {
                    if let Some(name) = attr_local(&e, "name")? {
                        push_unique_sheet_name(&mut out.unsupported.ole_object_sheets, &name);
                    }
                }
                "unshiftedSheet" => {
                    if let Some(name) = attr_local(&e, "name")? {
                        push_unique_sheet_name(&mut out.unsupported.unshifted_formula_sheets, &name);
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(out)
}

fn parse_rect_quad(s: &str) -> Option<VisualRect> {
    let mut parts = s.split(',');
    let top_row = parts.next()?.trim().parse::<u32>().ok()?;
    let left_col = parts.next()?.trim().parse::<u32>().ok()?;
    let bottom_row = parts.next()?.trim().parse::<u32>().ok()?;
    let right_col = parts.next()?.trim().parse::<u32>().ok()?;
    if parts.next().is_some() || top_row > bottom_row || left_col > right_col {
        return None;
    }
    Some(VisualRect {
        top_row,
        left_col,
        bottom_row,
        right_col,
    })
}

fn border_style_to_u8(style: BorderStyle) -> u8 {
    style as u8
}

fn border_style_from_u8(v: u8) -> BorderStyle {
    match v {
        1 => BorderStyle::Thin,
        2 => BorderStyle::Medium,
        3 => BorderStyle::Thick,
        4 => BorderStyle::Dashed,
        5 => BorderStyle::Dotted,
        6 => BorderStyle::Double,
        7 => BorderStyle::Hair,
        8 => BorderStyle::MediumDashed,
        9 => BorderStyle::DashDot,
        10 => BorderStyle::MediumDashDot,
        11 => BorderStyle::DashDotDot,
        12 => BorderStyle::MediumDashDotDot,
        13 => BorderStyle::SlantDashDot,
        _ => BorderStyle::None,
    }
}

fn underline_from_u8(v: u8) -> UnderlineStyle {
    match v {
        1 => UnderlineStyle::Single,
        2 => UnderlineStyle::Double,
        3 => UnderlineStyle::SingleAccounting,
        4 => UnderlineStyle::DoubleAccounting,
        _ => UnderlineStyle::None,
    }
}

fn h_align_from_u8(v: u8) -> HorizontalAlign {
    match v {
        1 => HorizontalAlign::Left,
        2 => HorizontalAlign::Center,
        3 => HorizontalAlign::Right,
        4 => HorizontalAlign::Fill,
        5 => HorizontalAlign::Justify,
        6 => HorizontalAlign::CenterContinuous,
        7 => HorizontalAlign::Distributed,
        _ => HorizontalAlign::General,
    }
}

fn v_align_from_u8(v: u8) -> VerticalAlign {
    match v {
        0 => VerticalAlign::Top,
        2 => VerticalAlign::Bottom,
        3 => VerticalAlign::Justify,
        4 => VerticalAlign::Distributed,
        _ => VerticalAlign::Middle,
    }
}

fn write_xf0_style_element(
    writer: &mut Writer<Vec<u8>>,
    style: &CellStyle,
) -> Result<(), IoError> {
    let mut e = BytesStart::new("xf0Style");
    if let Some(ref fam) = style.font_family {
        e.push_attribute(("ff", fam.as_str()));
    }
    let fsz = style.font_size_pt.to_bits().to_string();
    e.push_attribute(("fsz", fsz.as_str()));
    if style.bold {
        e.push_attribute(("b", "1"));
    }
    if style.italic {
        e.push_attribute(("i", "1"));
    }
    if style.underline != UnderlineStyle::None {
        let u = (style.underline as u8).to_string();
        e.push_attribute(("u", u.as_str()));
    }
    if style.strike {
        e.push_attribute(("s", "1"));
    }
    if let Some(fg) = style.fg_argb {
        let hex = format!("{fg:08X}");
        e.push_attribute(("fg", hex.as_str()));
    }
    if let Some(bg) = style.bg_argb {
        let hex = format!("{bg:08X}");
        e.push_attribute(("bg", hex.as_str()));
    }
    for (sk, ck, edge) in [
        ("bt", "btc", style.borders.top),
        ("br", "brc", style.borders.right),
        ("bb", "bbc", style.borders.bottom),
        ("bl", "blc", style.borders.left),
    ] {
        if !edge.is_none() {
            let st = border_style_to_u8(edge.style).to_string();
            e.push_attribute((sk, st.as_str()));
            if let Some(c) = edge.color_argb {
                let hex = format!("{c:08X}");
                e.push_attribute((ck, hex.as_str()));
            }
        }
    }
    if style.h_align != HorizontalAlign::General {
        let ha = (style.h_align as u8).to_string();
        e.push_attribute(("ha", ha.as_str()));
    }
    if style.v_align != VerticalAlign::Middle {
        let va = (style.v_align as u8).to_string();
        e.push_attribute(("va", va.as_str()));
    }
    if style.wrap_text {
        e.push_attribute(("w", "1"));
    }
    if style.indent != 0 {
        let ind = style.indent.to_string();
        e.push_attribute(("ind", ind.as_str()));
    }
    if style.num_fmt_id != 0 {
        let nfi = style.num_fmt_id.to_string();
        e.push_attribute(("nfi", nfi.as_str()));
    }
    if let Some(ref code) = style.num_fmt_code {
        e.push_attribute(("nfc", code.as_str()));
    }
    if style.checkbox {
        e.push_attribute(("cb", "1"));
    }
    if let Some(prot) = style.protection {
        e.push_attribute(("pl", if prot.locked { "1" } else { "0" }));
        e.push_attribute(("ph", if prot.hidden { "1" } else { "0" }));
    }
    writer
        .write_event(Event::Empty(e))
        .map_err(|err| IoError::Xml(err.to_string()))?;
    Ok(())
}

fn decode_xf0_style_element(e: &BytesStart<'_>) -> Result<CellStyle, IoError> {
    let mut style = CellStyle {
        font_family: attr_local(e, "ff")?,
        ..CellStyle::default()
    };
    if let Some(fsz) = attr_local(e, "fsz")? {
        if let Ok(bits) = fsz.trim().parse::<u32>() {
            let pt = f32::from_bits(bits);
            if pt.is_finite() && pt > 0.0 {
                style.font_size_pt = pt;
            }
        }
    }
    if let Some(b) = attr_local(e, "b")? {
        style.bold = parse_xml_bool(&b);
    }
    if let Some(i) = attr_local(e, "i")? {
        style.italic = parse_xml_bool(&i);
    }
    if let Some(u) = attr_local(e, "u")? {
        if let Ok(v) = u.trim().parse::<u8>() {
            style.underline = underline_from_u8(v);
        }
    }
    if let Some(s) = attr_local(e, "s")? {
        style.strike = parse_xml_bool(&s);
    }
    if let Some(fg) = attr_local(e, "fg")? {
        style.fg_argb = u32::from_str_radix(fg.trim(), 16).ok();
    }
    if let Some(bg) = attr_local(e, "bg")? {
        style.bg_argb = u32::from_str_radix(bg.trim(), 16).ok();
    }
    let parse_edge = |sk: &str, ck: &str| -> Result<BorderEdge, IoError> {
        let st = attr_local(e, sk)?
            .and_then(|v| v.trim().parse::<u8>().ok())
            .map(border_style_from_u8)
            .unwrap_or(BorderStyle::None);
        let col = attr_local(e, ck)?.and_then(|v| u32::from_str_radix(v.trim(), 16).ok());
        Ok(BorderEdge::new(st, col))
    };
    style.borders = CellBorders {
        top: parse_edge("bt", "btc")?,
        right: parse_edge("br", "brc")?,
        bottom: parse_edge("bb", "bbc")?,
        left: parse_edge("bl", "blc")?,
    };
    if let Some(ha) = attr_local(e, "ha")? {
        if let Ok(v) = ha.trim().parse::<u8>() {
            style.h_align = h_align_from_u8(v);
        }
    }
    if let Some(va) = attr_local(e, "va")? {
        if let Ok(v) = va.trim().parse::<u8>() {
            style.v_align = v_align_from_u8(v);
        }
    }
    if let Some(w) = attr_local(e, "w")? {
        style.wrap_text = parse_xml_bool(&w);
    }
    if let Some(ind) = attr_local(e, "ind")? {
        if let Ok(v) = ind.trim().parse::<u8>() {
            style.indent = v;
        }
    }
    if let Some(nfi) = attr_local(e, "nfi")? {
        if let Ok(v) = nfi.trim().parse::<u16>() {
            style.num_fmt_id = v;
        }
    }
    style.num_fmt_code = attr_local(e, "nfc")?;
    if let Some(cb) = attr_local(e, "cb")? {
        style.checkbox = parse_xml_bool(&cb);
    }
    let pl = attr_local(e, "pl")?;
    let ph = attr_local(e, "ph")?;
    if pl.is_some() || ph.is_some() {
        style.protection = Some(CellProtection {
            locked: pl.as_deref().map(parse_xml_bool).unwrap_or(true),
            hidden: ph.as_deref().map(parse_xml_bool).unwrap_or(false),
        });
    }
    Ok(style)
}
