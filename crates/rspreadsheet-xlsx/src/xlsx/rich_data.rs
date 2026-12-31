//! Excel 365 `XLRICHVALUE` (`vm` + `xl/richData/*`) reader and non-destructive merger for
//! modern dynamic-array errors (`#SPILL!`, `#CALC!`).
//!
//! Legacy ECMA-376 `<c t="e"><v>...</v></c>` only permits the 7 classic Excel errors (`#NULL!`,
//! `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`). Excel 365 encodes `#SPILL!` and
//! `#CALC!` as `<c t="e" vm="k"><v>#VALUE!</v></c>` referencing `xl/metadata.xml` (`XLRICHVALUE`)
//! and `xl/richData/rdRichValue*.xml` (`t="_error"`, `errorType = 8` for `#SPILL!`, `13` for `#CALC!`).

use std::collections::{HashMap, HashSet};

use quick_xml::Reader;
use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::writer::Writer;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::CellError;

use crate::IoError;
use crate::xlsx::metadata::{OpcRelationship, resolve_opc_target, rewrite_count_attr};
use crate::xlsx::xml_util::{attr_local, read_element_text};

pub const XLRICHVALUE_METADATA_NAME: &str = "XLRICHVALUE";
pub const XLRICHVALUE_EXT_URI: &str = "{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}";
pub const XLRD_NAMESPACE: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

pub const REL_TYPE_RD_RICH_VALUE: &str =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue";
pub const REL_TYPE_RD_RICH_VALUE_STRUCTURE: &str =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure";
pub const REL_TYPE_RD_RICH_VALUE_TYPES: &str =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";

pub const CONTENT_TYPE_RD_RICH_VALUE: &str = "application/vnd.ms-excel.rdrichvalue+xml";
pub const CONTENT_TYPE_RD_RICH_VALUE_STRUCTURE: &str =
    "application/vnd.ms-excel.rdrichvaluestructure+xml";
pub const CONTENT_TYPE_RD_RICH_VALUE_TYPES: &str = "application/vnd.ms-excel.rdrichvaluetypes+xml";

pub const DEFAULT_RD_RICH_VALUE_PATH: &str = "xl/richData/rdrichvalue.xml";
pub const DEFAULT_RD_RICH_VALUE_STRUCTURE_PATH: &str = "xl/richData/rdrichvaluestructure.xml";
pub const DEFAULT_RD_RICH_VALUE_TYPES_PATH: &str = "xl/richData/rdRichValueTypes.xml";

const ERROR_TYPE_VALUE: i32 = 2;
const ERROR_TYPE_SPILL: i32 = 8;
const ERROR_TYPE_CALC: i32 = 13;

const RICH_VALUE_TYPES_XML: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags><key name="_Self"><flag name="ExcludeFromFile" value="1"/><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_DisplayString"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Flags"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Format"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_SubLabel"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Attribution"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Icon"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Display"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_CanonicalPropertyNames"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_ClassificationId"><flag name="ExcludeFromCalcComparison" value="1"/></key></keyFlags></global></rvTypesInfo>"#;

/// 1-based `vm` indices assigned to `#SPILL!` and `#CALC!` during `.xlsx` export.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) struct RichErrorVmIndices {
    pub spill_vm: Option<u32>,
    pub calc_vm: Option<u32>,
}

/// Output of planning `XLRICHVALUE` export parts for `#SPILL!` and `#CALC!`.
#[derive(Clone, Debug, Default)]
pub(crate) struct RichDataExportPlan {
    pub metadata_xml: Option<Vec<u8>>,
    pub rich_parts_to_write: Vec<(String, Vec<u8>, &'static str)>,
    pub needed_wb_rels: Vec<(&'static str, String)>,
    pub vm_indices: RichErrorVmIndices,
}

/// Finds a relationship target in `rels` whose `Type` matches `suffix` case-insensitively.
pub(crate) fn find_rel_target_by_suffix(
    rels: &[OpcRelationship],
    base_dir: &str,
    suffix: &str,
) -> Option<String> {
    let suf = suffix.as_bytes();
    for r in rels {
        let bytes = r.rel_type.as_bytes();
        if bytes.len() >= suf.len() && bytes[bytes.len() - suf.len()..].eq_ignore_ascii_case(suf) {
            return Some(resolve_opc_target(base_dir, &r.target));
        }
    }
    None
}

/// Returns `true` if `rels` already contains a relationship whose `Type` ends with `suffix`.
pub(crate) fn has_rel_with_suffix(rels: &[OpcRelationship], suffix: &str) -> bool {
    let suf = suffix.as_bytes();
    rels.iter().any(|r| {
        let bytes = r.rel_type.as_bytes();
        bytes.len() >= suf.len() && bytes[bytes.len() - suf.len()..].eq_ignore_ascii_case(suf)
    })
}

/// Parses `(xl/metadata.xml, xl/richData/rdrichvalue.xml, xl/richData/rdrichvaluestructure.xml)`
/// and resolves each 1-based `vm` index representing an `_error` rich value into its [`CellError`].
pub(crate) fn parse_rich_value_errors(
    metadata_xml: &[u8],
    rd_rich_value_xml: &[u8],
    rd_rich_value_structure_xml: &[u8],
) -> Result<HashMap<u32, CellError>, IoError> {
    let vm_to_rv = parse_metadata_vm_to_rv_indices(metadata_xml)?;
    if vm_to_rv.is_empty() {
        return Ok(HashMap::new());
    }
    let struct_error_pos = parse_error_structure_key_positions(rd_rich_value_structure_xml)?;
    if struct_error_pos.iter().all(Option::is_none) {
        return Ok(HashMap::new());
    }
    let rv_errors = parse_rv_error_codes(rd_rich_value_xml, &struct_error_pos)?;
    let mut out = HashMap::new();
    for (vm_zero_idx, rv_opt) in vm_to_rv.into_iter().enumerate() {
        if let Some(rv_idx) = rv_opt {
            if let Some(Some(err)) = rv_errors.get(rv_idx) {
                out.insert((vm_zero_idx + 1) as u32, *err);
            }
        }
    }
    Ok(out)
}

/// Resolves each `<valueMetadata><bk>` (0-based position `vm - 1`) to its 0-based `rv` index.
fn parse_metadata_vm_to_rv_indices(bytes: &[u8]) -> Result<Vec<Option<usize>>, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);

    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_metadata_types = false;
    let mut in_rich_future = false;
    let mut in_rich_future_bk = false;
    let mut in_value_metadata = false;
    let mut in_value_bk = false;

    let mut type_count = 0u32;
    let mut rich_type_indices: HashSet<u32> = HashSet::new();
    let mut future_rvbs: Vec<Option<usize>> = Vec::new();
    let mut cur_future_rvb: Option<usize> = None;
    let mut vm_entries: Vec<Option<(u32, usize)>> = Vec::new();
    let mut cur_vm_rc: Option<(u32, usize)> = None;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                match e.local_name().as_ref() {
                    "metadataTypes" if elem_depth == 1 => in_metadata_types = true,
                    "metadataType" if in_metadata_types && elem_depth == 2 => {
                        type_count += 1;
                        if attr_local(&e, "name")?
                            .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME))
                        {
                            rich_type_indices.insert(type_count);
                        }
                    }
                    "futureMetadata" if elem_depth == 1 => {
                        in_rich_future = attr_local(&e, "name")?
                            .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME));
                    }
                    "bk" if in_rich_future && elem_depth == 2 => {
                        in_rich_future_bk = true;
                        cur_future_rvb = None;
                    }
                    "rvb" if in_rich_future_bk => {
                        if let Some(i_str) = attr_local(&e, "i")? {
                            if let Ok(idx) = i_str.trim().parse::<usize>() {
                                cur_future_rvb = Some(idx);
                            }
                        }
                    }
                    "valueMetadata" if elem_depth == 1 => in_value_metadata = true,
                    "bk" if in_value_metadata && elem_depth == 2 => {
                        in_value_bk = true;
                        cur_vm_rc = None;
                    }
                    "rc" if in_value_bk && elem_depth == 3 => {
                        if let (Some(t_s), Some(v_s)) = (attr_local(&e, "t")?, attr_local(&e, "v")?)
                        {
                            if let (Ok(t), Ok(v)) =
                                (t_s.trim().parse::<u32>(), v_s.trim().parse::<usize>())
                            {
                                if cur_vm_rc.is_none() || rich_type_indices.contains(&t) {
                                    cur_vm_rc = Some((t, v));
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
                        type_count += 1;
                        if attr_local(&e, "name")?
                            .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME))
                        {
                            rich_type_indices.insert(type_count);
                        }
                    }
                    "bk" if in_rich_future && elem_depth == 2 => future_rvbs.push(None),
                    "rvb" if in_rich_future_bk => {
                        if let Some(i_str) = attr_local(&e, "i")? {
                            if let Ok(idx) = i_str.trim().parse::<usize>() {
                                cur_future_rvb = Some(idx);
                            }
                        }
                    }
                    "bk" if in_value_metadata && elem_depth == 2 => vm_entries.push(None),
                    "rc" if in_value_bk && elem_depth == 3 => {
                        if let (Some(t_s), Some(v_s)) = (attr_local(&e, "t")?, attr_local(&e, "v")?)
                        {
                            if let (Ok(t), Ok(v)) =
                                (t_s.trim().parse::<u32>(), v_s.trim().parse::<usize>())
                            {
                                if cur_vm_rc.is_none() || rich_type_indices.contains(&t) {
                                    cur_vm_rc = Some((t, v));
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
                    "futureMetadata" if elem_depth == 1 => in_rich_future = false,
                    "bk" if in_rich_future_bk && elem_depth == 2 => {
                        future_rvbs.push(cur_future_rvb);
                        in_rich_future_bk = false;
                    }
                    "valueMetadata" if elem_depth == 1 => in_value_metadata = false,
                    "bk" if in_value_bk && elem_depth == 2 => {
                        vm_entries.push(cur_vm_rc);
                        in_value_bk = false;
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(vm_entries
        .into_iter()
        .map(|entry| {
            let (t, v) = entry?;
            if !rich_type_indices.contains(&t) {
                return None;
            }
            future_rvbs.get(v).copied().flatten()
        })
        .collect())
}

/// For each `<s>` in `rdrichvaluestructure.xml`, returns the 0-based `<k>` index of `errorType`
/// when `t="_error"`, or `None` for non-error rich value structures.
fn parse_error_structure_key_positions(bytes: &[u8]) -> Result<Vec<Option<usize>>, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);

    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut out = Vec::new();
    let mut in_s = false;
    let mut is_error_struct = false;
    let mut key_idx = 0usize;
    let mut error_type_pos: Option<usize> = None;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                match e.local_name().as_ref() {
                    "s" if elem_depth == 1 => {
                        in_s = true;
                        is_error_struct = attr_local(&e, "t")?.as_deref() == Some("_error");
                        key_idx = 0;
                        error_type_pos = None;
                    }
                    "k" if in_s && elem_depth == 2 => {
                        if is_error_struct
                            && error_type_pos.is_none()
                            && attr_local(&e, "n")?.as_deref() == Some("errorType")
                        {
                            error_type_pos = Some(key_idx);
                        }
                        key_idx += 1;
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "s" if elem_depth == 1 => out.push(None),
                    "k" if in_s && elem_depth == 2 => {
                        if is_error_struct
                            && error_type_pos.is_none()
                            && attr_local(&e, "n")?.as_deref() == Some("errorType")
                        {
                            error_type_pos = Some(key_idx);
                        }
                        key_idx += 1;
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                if depth == 1 && in_s && e.local_name().as_ref() == "s" {
                    out.push(error_type_pos);
                    in_s = false;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Parses `rdrichvalue.xml` and resolves each `<rv>` entry to `Some(CellError)` if its structure
/// is `_error` and its `errorType` field is a known Excel error code.
fn parse_rv_error_codes(
    bytes: &[u8],
    struct_error_pos: &[Option<usize>],
) -> Result<Vec<Option<CellError>>, IoError> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);

    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut out = Vec::new();
    let mut in_rv = false;
    let mut target_v_pos: Option<usize> = None;
    let mut cur_v_idx = 0usize;
    let mut cur_err: Option<CellError> = None;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                match e.local_name().as_ref() {
                    "rv" if elem_depth == 1 => {
                        in_rv = true;
                        let s_idx = attr_local(&e, "s")?.and_then(|s| s.trim().parse::<usize>().ok());
                        target_v_pos = s_idx.and_then(|i| struct_error_pos.get(i).copied().flatten());
                        cur_v_idx = 0;
                        cur_err = None;
                    }
                    "v" if in_rv && elem_depth == 2 => {
                        let txt = read_element_text(&mut reader, &e)?;
                        depth = depth.saturating_sub(1);
                        if target_v_pos == Some(cur_v_idx) {
                            if let Ok(code) = txt.trim().parse::<i32>() {
                                cur_err = match code {
                                    ERROR_TYPE_VALUE => Some(CellError::Value),
                                    ERROR_TYPE_SPILL => Some(CellError::Spill),
                                    ERROR_TYPE_CALC => Some(CellError::Calc),
                                    _ => None,
                                };
                            }
                        }
                        cur_v_idx += 1;
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "rv" if elem_depth == 1 => out.push(None),
                    "v" if in_rv && elem_depth == 2 => cur_v_idx += 1,
                    _ => {}
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                if depth == 1 && in_rv && e.local_name().as_ref() == "rv" {
                    out.push(cur_err);
                    in_rv = false;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Plans `XLRICHVALUE` metadata and `xl/richData/*` XML parts needed to encode `#SPILL!` and/or
/// `#CALC!` without losing or reindexing any existing `XLRICHVALUE` or `XLDAPR` metadata.
#[allow(clippy::too_many_arguments)]
pub(crate) fn plan_rich_error_export(
    existing_metadata_xml: Option<&[u8]>,
    existing_rv_path: Option<&str>,
    existing_rv_xml: Option<&[u8]>,
    existing_struct_path: Option<&str>,
    existing_struct_xml: Option<&[u8]>,
    has_existing_types_part: bool,
    need_spill: bool,
    need_calc: bool,
) -> Result<RichDataExportPlan, IoError> {
    if !need_spill && !need_calc {
        return Ok(RichDataExportPlan::default());
    }

    // Reuse existing `#SPILL!` / `#CALC!` `vm` entries if already defined so repeated round-trips
    // remain idempotent and never append duplicate records.
    let mut spill_vm: Option<u32> = None;
    let mut calc_vm: Option<u32> = None;
    if let (Some(m), Some(rv), Some(st)) =
        (existing_metadata_xml, existing_rv_xml, existing_struct_xml)
    {
        let existing_map = parse_rich_value_errors(m, rv, st)?;
        let mut sorted: Vec<(u32, CellError)> = existing_map.into_iter().collect();
        sorted.compact_sort_by_key(|&(vm, _)| vm);
        for (vm, err) in sorted {
            if err == CellError::Spill && spill_vm.is_none() {
                spill_vm = Some(vm);
            } else if err == CellError::Calc && calc_vm.is_none() {
                calc_vm = Some(vm);
            }
        }
    }

    let add_spill = need_spill && spill_vm.is_none();
    let add_calc = need_calc && calc_vm.is_none();
    if !add_spill && !add_calc {
        return Ok(RichDataExportPlan {
            metadata_xml: None,
            rich_parts_to_write: Vec::new(),
            needed_wb_rels: Vec::new(),
            vm_indices: RichErrorVmIndices { spill_vm, calc_vm },
        });
    }

    let mut plan = RichDataExportPlan::default();

    // 1. Ensure `rdrichvaluestructure.xml` defines an exact 2-key `_error(errorType, subType)` structure.
    let struct_path = existing_struct_path
        .unwrap_or(DEFAULT_RD_RICH_VALUE_STRUCTURE_PATH)
        .to_string();
    let (error_struct_idx, updated_struct_xml) =
        ensure_error_structure_xml(existing_struct_xml)?;
    if let Some(bytes) = updated_struct_xml {
        plan.rich_parts_to_write.push((
            struct_path.clone(),
            bytes,
            CONTENT_TYPE_RD_RICH_VALUE_STRUCTURE,
        ));
    }
    plan.needed_wb_rels.push((
        REL_TYPE_RD_RICH_VALUE_STRUCTURE,
        strip_xl_prefix(&struct_path),
    ));

    // 2. Append missing `#SPILL!` (`8`) and/or `#CALC!` (`13`) entries to `rdrichvalue.xml`.
    let rv_path = existing_rv_path
        .unwrap_or(DEFAULT_RD_RICH_VALUE_PATH)
        .to_string();
    let mut codes_to_add = Vec::with_capacity(2);
    if add_spill {
        codes_to_add.push(ERROR_TYPE_SPILL);
    }
    if add_calc {
        codes_to_add.push(ERROR_TYPE_CALC);
    }
    let (updated_rv_xml, new_rv_indices) =
        append_error_rich_values_xml(existing_rv_xml, error_struct_idx, &codes_to_add)?;
    plan.rich_parts_to_write
        .push((rv_path.clone(), updated_rv_xml, CONTENT_TYPE_RD_RICH_VALUE));
    plan.needed_wb_rels
        .push((REL_TYPE_RD_RICH_VALUE, strip_xl_prefix(&rv_path)));

    // 3. Emit `rdRichValueTypes.xml` if the workbook does not already carry one.
    if !has_existing_types_part {
        plan.rich_parts_to_write.push((
            DEFAULT_RD_RICH_VALUE_TYPES_PATH.to_string(),
            RICH_VALUE_TYPES_XML.to_vec(),
            CONTENT_TYPE_RD_RICH_VALUE_TYPES,
        ));
        plan.needed_wb_rels.push((
            REL_TYPE_RD_RICH_VALUE_TYPES,
            strip_xl_prefix(DEFAULT_RD_RICH_VALUE_TYPES_PATH),
        ));
    }

    // 4. Non-destructively merge `XLRICHVALUE` entries into `xl/metadata.xml`.
    let (merged_meta, new_vms) =
        merge_xlrichvalue_into_metadata_xml(existing_metadata_xml, &new_rv_indices)?;
    plan.metadata_xml = Some(merged_meta);

    let mut vm_iter = new_vms.into_iter();
    if add_spill {
        spill_vm = vm_iter.next();
    }
    if add_calc {
        calc_vm = vm_iter.next();
    }
    plan.vm_indices = RichErrorVmIndices { spill_vm, calc_vm };
    Ok(plan)
}

fn strip_xl_prefix(zip_path: &str) -> String {
    zip_path
        .strip_prefix("xl/")
        .unwrap_or(zip_path)
        .to_string()
}

/// Ensures `rdrichvaluestructure.xml` has a `<s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s>`
/// entry, reusing an exact match if present or appending one without changing existing indices.
fn ensure_error_structure_xml(
    existing: Option<&[u8]>,
) -> Result<(usize, Option<Vec<u8>>), IoError> {
    let Some(raw) = existing.filter(|b| !b.is_empty()) else {
        let mut writer = Writer::new(Vec::with_capacity(256));
        writer.write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))?;
        let mut root = BytesStart::new("rvStructures");
        root.extend_attributes([("xmlns", XLRD_NAMESPACE), ("count", "1")]);
        writer.write_event(Event::Start(root))?;
        write_error_structure_elem(&mut writer)?;
        writer.write_event(Event::End(BytesEnd::new("rvStructures")))?;
        return Ok((0, Some(writer.into_inner())));
    };

    // Inspect existing structures for an exact 2-key `_error(errorType, subType)` match and count total `<s>`.
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut struct_count = 0usize;
    let mut matched_idx: Option<usize> = None;
    let mut in_s = false;
    let mut cur_is_error = false;
    let mut cur_keys: Vec<String> = Vec::new();

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                match e.local_name().as_ref() {
                    "s" if elem_depth == 1 => {
                        in_s = true;
                        cur_is_error = attr_local(&e, "t")?.as_deref() == Some("_error");
                        cur_keys.clear();
                    }
                    "k" if in_s && elem_depth == 2 => {
                        cur_keys.push(attr_local(&e, "n")?.unwrap_or_default());
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "s" if elem_depth == 1 => struct_count += 1,
                    "k" if in_s && elem_depth == 2 => {
                        cur_keys.push(attr_local(&e, "n")?.unwrap_or_default());
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                if depth == 1 && in_s && e.local_name().as_ref() == "s" {
                    if cur_is_error
                        && matched_idx.is_none()
                        && cur_keys.len() == 2
                        && cur_keys[0] == "errorType"
                        && cur_keys[1] == "subType"
                    {
                        matched_idx = Some(struct_count);
                    }
                    struct_count += 1;
                    in_s = false;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    if let Some(idx) = matched_idx {
        return Ok((idx, None));
    }

    // Append new `_error` structure right before `</rvStructures>` and update `count`.
    let new_idx = struct_count;
    let new_count = (struct_count + 1) as u32;
    let updated = append_to_counted_list(raw, "rvStructures", new_count, write_error_structure_elem)?;
    Ok((new_idx, Some(updated)))
}

/// Copies `raw` with `count` set on its `root` element and new items written at the end of it.
fn append_to_counted_list(
    raw: &[u8],
    root: &str,
    new_count: u32,
    write_items: impl Fn(&mut Writer<Vec<u8>>) -> Result<(), IoError>,
) -> Result<Vec<u8>, IoError> {
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(raw.len() + 128));
    let mut buf = Vec::new();
    let mut depth = 0usize;

    loop {
        buf.clear();
        let ev = reader.read_event_into(&mut buf)?;
        match &ev {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                if elem_depth == 0 && e.local_name().as_ref() == root {
                    let updated = rewrite_count_attr(e, new_count)?;
                    writer.write_event(Event::Start(updated))?;
                } else {
                    writer.write_event(ev.borrow())?;
                }
            }
            Event::Empty(e) => {
                if depth == 0 && e.local_name().as_ref() == root {
                    let updated = rewrite_count_attr(e, new_count)?;
                    writer.write_event(Event::Start(updated.borrow()))?;
                    write_items(&mut writer)?;
                    writer.write_event(Event::End(updated.to_end()))?;
                } else {
                    writer.write_event(ev.borrow())?;
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                if depth == 0 && e.local_name().as_ref() == root {
                    write_items(&mut writer)?;
                }
                writer.write_event(ev.borrow())?;
            }
            Event::Eof => break,
            _ => {
                writer.write_event(ev.borrow())?;
            }
        }
    }
    Ok(writer.into_inner())
}

fn write_error_structure_elem(writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
    let mut s = BytesStart::new("s");
    s.push_attribute(("t", "_error"));
    writer.write_event(Event::Start(s))?;
    let mut k1 = BytesStart::new("k");
    k1.extend_attributes([("n", "errorType"), ("t", "i")]);
    writer.write_event(Event::Empty(k1))?;
    let mut k2 = BytesStart::new("k");
    k2.extend_attributes([("n", "subType"), ("t", "i")]);
    writer.write_event(Event::Empty(k2))?;
    writer.write_event(Event::End(BytesEnd::new("s")))?;
    Ok(())
}

/// Creates or appends `<rv s="{struct_idx}"><v>{code}</v><v>0</v></rv>` records into
/// `rdrichvalue.xml`, returning `(xml_bytes, newly_assigned_0based_rv_indices)`.
fn append_error_rich_values_xml(
    existing: Option<&[u8]>,
    struct_idx: usize,
    error_codes: &[i32],
) -> Result<(Vec<u8>, Vec<usize>), IoError> {
    let Some(raw) = existing.filter(|b| !b.is_empty()) else {
        let mut writer = Writer::new(Vec::with_capacity(256));
        writer.write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))?;
        let count_str = error_codes.len().to_string();
        let mut root = BytesStart::new("rvData");
        root.extend_attributes([("xmlns", XLRD_NAMESPACE), ("count", count_str.as_str())]);
        writer.write_event(Event::Start(root))?;
        for &code in error_codes {
            write_error_rv_elem(&mut writer, struct_idx, code)?;
        }
        writer.write_event(Event::End(BytesEnd::new("rvData")))?;
        let indices: Vec<usize> = (0..error_codes.len()).collect();
        return Ok((writer.into_inner(), indices));
    };

    // Count existing `<rv>` children at depth 1.
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut existing_count = 0usize;
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                if depth == 1 && e.local_name().as_ref() == "rv" {
                    existing_count += 1;
                }
                depth += 1;
            }
            Event::Empty(e) => {
                if depth == 1 && e.local_name().as_ref() == "rv" {
                    existing_count += 1;
                }
            }
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => break,
            _ => {}
        }
    }

    let new_count = (existing_count + error_codes.len()) as u32;
    let new_indices: Vec<usize> = (existing_count..existing_count + error_codes.len()).collect();

    let updated = append_to_counted_list(raw, "rvData", new_count, |writer| {
        error_codes
            .iter()
            .try_for_each(|&code| write_error_rv_elem(writer, struct_idx, code))
    })?;
    Ok((updated, new_indices))
}

fn write_error_rv_elem(
    writer: &mut Writer<Vec<u8>>,
    struct_idx: usize,
    error_code: i32,
) -> Result<(), IoError> {
    let s_str = struct_idx.to_string();
    let mut rv = BytesStart::new("rv");
    rv.push_attribute(("s", s_str.as_str()));
    writer.write_event(Event::Start(rv))?;

    let code_str = error_code.to_string();
    writer.write_event(Event::Start(BytesStart::new("v")))?;
    writer.write_event(Event::Text(BytesText::new(&code_str)))?;
    writer.write_event(Event::End(BytesEnd::new("v")))?;

    writer.write_event(Event::Start(BytesStart::new("v")))?;
    writer.write_event(Event::Text(BytesText::new("0")))?;
    writer.write_event(Event::End(BytesEnd::new("v")))?;

    writer.write_event(Event::End(BytesEnd::new("rv")))?;
    Ok(())
}

#[derive(Default)]
struct RichMetadataStats {
    metadata_type_count: u32,
    xlrichvalue_type_idx: Option<u32>,
    has_xlrichvalue_future: bool,
    xlrichvalue_future_bk_count: u32,
    value_metadata_count: u32,
}

fn scan_rich_metadata_stats(raw: &[u8]) -> Result<RichMetadataStats, IoError> {
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_types = false;
    let mut in_rich_future = false;
    let mut in_value_meta = false;
    let mut stats = RichMetadataStats::default();

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                match e.local_name().as_ref() {
                    "metadataTypes" if elem_depth == 1 => in_types = true,
                    "metadataType" if in_types && elem_depth == 2 => {
                        stats.metadata_type_count += 1;
                        if stats.xlrichvalue_type_idx.is_none()
                            && attr_local(&e, "name")?
                                .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME))
                        {
                            stats.xlrichvalue_type_idx = Some(stats.metadata_type_count);
                        }
                    }
                    "futureMetadata" if elem_depth == 1 => {
                        if attr_local(&e, "name")?
                            .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME))
                        {
                            stats.has_xlrichvalue_future = true;
                            in_rich_future = true;
                        }
                    }
                    "bk" if in_rich_future && elem_depth == 2 => {
                        stats.xlrichvalue_future_bk_count += 1;
                    }
                    "valueMetadata" if elem_depth == 1 => in_value_meta = true,
                    "bk" if in_value_meta && elem_depth == 2 => {
                        stats.value_metadata_count += 1;
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "metadataType" if in_types && elem_depth == 2 => {
                        stats.metadata_type_count += 1;
                        if stats.xlrichvalue_type_idx.is_none()
                            && attr_local(&e, "name")?
                                .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME))
                        {
                            stats.xlrichvalue_type_idx = Some(stats.metadata_type_count);
                        }
                    }
                    "futureMetadata" if elem_depth == 1 => {
                        if attr_local(&e, "name")?
                            .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME))
                        {
                            stats.has_xlrichvalue_future = true;
                        }
                    }
                    "bk" if in_rich_future && elem_depth == 2 => {
                        stats.xlrichvalue_future_bk_count += 1;
                    }
                    "bk" if in_value_meta && elem_depth == 2 => {
                        stats.value_metadata_count += 1;
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                let elem_depth = depth;
                match e.local_name().as_ref() {
                    "metadataTypes" if elem_depth == 1 => in_types = false,
                    "futureMetadata" if elem_depth == 1 => in_rich_future = false,
                    "valueMetadata" if elem_depth == 1 => in_value_meta = false,
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(stats)
}

/// Sections of `metadata.xml` that the file lacks, written where the schema wants them.
struct MissingSections<'a> {
    types: bool,
    future: bool,
    value_meta: bool,
    type_idx: u32,
    base_future: u32,
    rv_indices: &'a [usize],
}

impl MissingSections<'_> {
    fn write_types(&mut self, writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
        if std::mem::take(&mut self.types) {
            write_xlrichvalue_types_section(writer)?;
        }
        Ok(())
    }

    fn write_future(&mut self, writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
        self.write_types(writer)?;
        if std::mem::take(&mut self.future) {
            write_xlrichvalue_future_section(writer, self.rv_indices)?;
        }
        Ok(())
    }

    fn write_all(&mut self, writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
        self.write_future(writer)?;
        if std::mem::take(&mut self.value_meta) {
            let added = self.rv_indices.len() as u32;
            write_value_metadata_section(writer, self.type_idx, self.base_future, added)?;
        }
        Ok(())
    }
}

/// Non-destructively merges `XLRICHVALUE` metadata records for `new_rv_indices` into
/// `xl/metadata.xml` (respecting strict ECMA-376 `CT_Metadata` child ordering at `elem_depth == 1`
/// and leaving all existing `cm` and `vm` indices unchanged).
fn merge_xlrichvalue_into_metadata_xml(
    existing_xml: Option<&[u8]>,
    new_rv_indices: &[usize],
) -> Result<(Vec<u8>, Vec<u32>), IoError> {
    let Some(raw) = existing_xml.filter(|b| !b.is_empty()) else {
        let mut writer = Writer::new(Vec::with_capacity(768));
        writer.write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes"))))?;
        let mut root = BytesStart::new("metadata");
        root.extend_attributes([
            (
                "xmlns",
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            ),
            ("xmlns:xlrd", XLRD_NAMESPACE),
        ]);
        writer.write_event(Event::Start(root))?;
        write_xlrichvalue_types_section(&mut writer)?;
        write_xlrichvalue_future_section(&mut writer, new_rv_indices)?;
        write_value_metadata_section(&mut writer, 1, 0, new_rv_indices.len() as u32)?;
        writer.write_event(Event::End(BytesEnd::new("metadata")))?;
        let vms: Vec<u32> = (1..=new_rv_indices.len() as u32).collect();
        return Ok((writer.into_inner(), vms));
    };

    let stats = scan_rich_metadata_stats(raw)?;
    let add_n = new_rv_indices.len() as u32;
    let target_type_idx = stats
        .xlrichvalue_type_idx
        .unwrap_or(stats.metadata_type_count + 1);
    let need_add_type = stats.xlrichvalue_type_idx.is_none();
    let base_future_v = stats.xlrichvalue_future_bk_count;
    let base_vm = stats.value_metadata_count + 1;
    let assigned_vms: Vec<u32> = (0..add_n).map(|i| base_vm + i).collect();

    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(raw.len() + 512));
    let mut buf = Vec::new();
    let mut depth = 0usize;

    let mut missing = MissingSections {
        types: need_add_type,
        future: true,
        value_meta: true,
        type_idx: target_type_idx,
        base_future: base_future_v,
        rv_indices: new_rv_indices,
    };
    let mut in_target_future = false;

    loop {
        buf.clear();
        let ev = reader.read_event_into(&mut buf)?;

        match &ev {
            Event::Start(e) => {
                let elem_depth = depth;
                depth += 1;
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if elem_depth == 0 && local == "metadata" {
                    let mut root = e.to_owned();
                    let has_xlrd = root
                        .attributes()
                        .with_checks(false)
                        .flatten()
                        .any(|a| a.key.as_ref() == "xmlns:xlrd");
                    if !has_xlrd {
                        root.push_attribute(("xmlns:xlrd", XLRD_NAMESPACE));
                    }
                    writer.write_event(Event::Start(root))?;
                } else if elem_depth == 1 && local == "metadataTypes" && need_add_type {
                    let updated = rewrite_count_attr(e, stats.metadata_type_count + 1)?;
                    writer.write_event(Event::Start(updated))?;
                } else if elem_depth == 1 && matches!(local, "metadataStrings" | "mdxMetadata") {
                    missing.write_types(&mut writer)?;
                    writer.write_event(ev.borrow())?;
                } else if elem_depth == 1 && local == "futureMetadata" {
                    missing.write_types(&mut writer)?;
                    let is_rich = attr_local(e, "name")?
                        .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME));
                    if is_rich && missing.future {
                        in_target_future = true;
                        let updated =
                            rewrite_count_attr(e, stats.xlrichvalue_future_bk_count + add_n)?;
                        writer.write_event(Event::Start(updated))?;
                    } else {
                        writer.write_event(ev.borrow())?;
                    }
                } else if elem_depth == 1 && local == "cellMetadata" {
                    missing.write_types(&mut writer)?;
                    if missing.future && !stats.has_xlrichvalue_future {
                        write_xlrichvalue_future_section(&mut writer, new_rv_indices)?;
                        missing.future = false;
                    }
                    writer.write_event(ev.borrow())?;
                } else if elem_depth == 1 && local == "valueMetadata" {
                    missing.write_future(&mut writer)?;
                    let updated =
                        rewrite_count_attr(e, stats.value_metadata_count + add_n)?;
                    writer.write_event(Event::Start(updated))?;
                } else if elem_depth == 1 && local == "extLst" {
                    missing.write_all(&mut writer)?;
                    writer.write_event(ev.borrow())?;
                } else {
                    writer.write_event(ev.borrow())?;
                }
            }
            Event::Empty(e) => {
                let elem_depth = depth;
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if elem_depth == 0 && local == "metadata" {
                    let mut root = e.to_owned();
                    let has_xlrd = root
                        .attributes()
                        .with_checks(false)
                        .flatten()
                        .any(|a| a.key.as_ref() == "xmlns:xlrd");
                    if !has_xlrd {
                        root.push_attribute(("xmlns:xlrd", XLRD_NAMESPACE));
                    }
                    writer.write_event(Event::Start(root.borrow()))?;
                    missing.write_all(&mut writer)?;
                    writer.write_event(Event::End(root.to_end()))?;
                } else if elem_depth == 1 && local == "metadataTypes" && need_add_type {
                    let updated = rewrite_count_attr(e, 1)?;
                    writer.write_event(Event::Start(updated.borrow()))?;
                    write_xlrichvalue_metadata_type(&mut writer)?;
                    writer.write_event(Event::End(updated.to_end()))?;
                    missing.types = false;
                } else if elem_depth == 1 && local == "futureMetadata" {
                    missing.write_types(&mut writer)?;
                    let is_rich = attr_local(e, "name")?
                        .is_some_and(|n| n.eq_ignore_ascii_case(XLRICHVALUE_METADATA_NAME));
                    if is_rich && missing.future {
                        let updated = rewrite_count_attr(e, add_n)?;
                        writer.write_event(Event::Start(updated.borrow()))?;
                        for &rv_idx in new_rv_indices {
                            write_xlrichvalue_future_bk(&mut writer, rv_idx)?;
                        }
                        writer.write_event(Event::End(updated.to_end()))?;
                        missing.future = false;
                    } else {
                        writer.write_event(ev.borrow())?;
                    }
                } else if elem_depth == 1 && local == "cellMetadata" {
                    missing.write_types(&mut writer)?;
                    if missing.future && !stats.has_xlrichvalue_future {
                        write_xlrichvalue_future_section(&mut writer, new_rv_indices)?;
                        missing.future = false;
                    }
                    writer.write_event(ev.borrow())?;
                } else if elem_depth == 1 && local == "valueMetadata" {
                    missing.write_future(&mut writer)?;
                    let updated = rewrite_count_attr(e, add_n)?;
                    writer.write_event(Event::Start(updated.borrow()))?;
                    for i in 0..add_n {
                        write_value_metadata_bk(&mut writer, target_type_idx, base_future_v + i)?;
                    }
                    writer.write_event(Event::End(updated.to_end()))?;
                    missing.value_meta = false;
                } else if elem_depth == 1 && local == "extLst" {
                    missing.write_all(&mut writer)?;
                    writer.write_event(ev.borrow())?;
                } else {
                    writer.write_event(ev.borrow())?;
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                let elem_depth = depth;
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if elem_depth == 1 && local == "metadataTypes" && missing.types {
                    write_xlrichvalue_metadata_type(&mut writer)?;
                    writer.write_event(ev.borrow())?;
                    missing.types = false;
                } else if elem_depth == 1 && local == "futureMetadata" && in_target_future {
                    for &rv_idx in new_rv_indices {
                        write_xlrichvalue_future_bk(&mut writer, rv_idx)?;
                    }
                    writer.write_event(ev.borrow())?;
                    in_target_future = false;
                    missing.future = false;
                } else if elem_depth == 1 && local == "valueMetadata" && missing.value_meta {
                    for i in 0..add_n {
                        write_value_metadata_bk(&mut writer, target_type_idx, base_future_v + i)?;
                    }
                    writer.write_event(ev.borrow())?;
                    missing.value_meta = false;
                } else if elem_depth == 0 && local == "metadata" {
                    missing.write_all(&mut writer)?;
                    writer.write_event(ev.borrow())?;
                } else {
                    writer.write_event(ev.borrow())?;
                }
            }
            Event::Eof => break,
            _ => {
                writer.write_event(ev.borrow())?;
            }
        }
    }

    Ok((writer.into_inner(), assigned_vms))
}

fn write_xlrichvalue_types_section(writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
    let mut mt = BytesStart::new("metadataTypes");
    mt.push_attribute(("count", "1"));
    writer.write_event(Event::Start(mt))?;
    write_xlrichvalue_metadata_type(writer)?;
    writer.write_event(Event::End(BytesEnd::new("metadataTypes")))?;
    Ok(())
}

fn write_xlrichvalue_metadata_type(writer: &mut Writer<Vec<u8>>) -> Result<(), IoError> {
    let mut elem = BytesStart::new("metadataType");
    elem.extend_attributes([
        ("name", XLRICHVALUE_METADATA_NAME),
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
    ]);
    writer
        .write_event(Event::Empty(elem))
        .map_err(|e| IoError::Xml(e.to_string()))
}

fn write_xlrichvalue_future_section(
    writer: &mut Writer<Vec<u8>>,
    rv_indices: &[usize],
) -> Result<(), IoError> {
    let count_str = rv_indices.len().to_string();
    let mut fm = BytesStart::new("futureMetadata");
    fm.extend_attributes([
        ("name", XLRICHVALUE_METADATA_NAME),
        ("count", count_str.as_str()),
    ]);
    writer.write_event(Event::Start(fm))?;
    for &rv_idx in rv_indices {
        write_xlrichvalue_future_bk(writer, rv_idx)?;
    }
    writer.write_event(Event::End(BytesEnd::new("futureMetadata")))?;
    Ok(())
}

fn write_xlrichvalue_future_bk(writer: &mut Writer<Vec<u8>>, rv_idx: usize) -> Result<(), IoError> {
    writer.write_event(Event::Start(BytesStart::new("bk")))?;
    writer.write_event(Event::Start(BytesStart::new("extLst")))?;
    let mut ext = BytesStart::new("ext");
    ext.push_attribute(("uri", XLRICHVALUE_EXT_URI));
    writer.write_event(Event::Start(ext))?;
    let i_str = rv_idx.to_string();
    let mut rvb = BytesStart::new("xlrd:rvb");
    rvb.push_attribute(("i", i_str.as_str()));
    writer.write_event(Event::Empty(rvb))?;
    writer.write_event(Event::End(BytesEnd::new("ext")))?;
    writer.write_event(Event::End(BytesEnd::new("extLst")))?;
    writer.write_event(Event::End(BytesEnd::new("bk")))?;
    Ok(())
}

fn write_value_metadata_section(
    writer: &mut Writer<Vec<u8>>,
    type_1based_idx: u32,
    base_v: u32,
    count: u32,
) -> Result<(), IoError> {
    let count_str = count.to_string();
    let mut vm = BytesStart::new("valueMetadata");
    vm.push_attribute(("count", count_str.as_str()));
    writer.write_event(Event::Start(vm))?;
    for i in 0..count {
        write_value_metadata_bk(writer, type_1based_idx, base_v + i)?;
    }
    writer.write_event(Event::End(BytesEnd::new("valueMetadata")))?;
    Ok(())
}

fn write_value_metadata_bk(
    writer: &mut Writer<Vec<u8>>,
    type_1based_idx: u32,
    v_0based: u32,
) -> Result<(), IoError> {
    writer.write_event(Event::Start(BytesStart::new("bk")))?;
    let t_str = type_1based_idx.to_string();
    let v_str = v_0based.to_string();
    let mut rc = BytesStart::new("rc");
    rc.extend_attributes([("t", t_str.as_str()), ("v", v_str.as_str())]);
    writer.write_event(Event::Empty(rc))?;
    writer.write_event(Event::End(BytesEnd::new("bk")))?;
    Ok(())
}
