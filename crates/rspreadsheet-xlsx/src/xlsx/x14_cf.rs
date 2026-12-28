//! Excel 2010+ `<x14:conditionalFormattings>` advanced DataBar codec.
//!
//! Reads and writes the `[MS-XLSX]` `x14:dataBar` extension (`uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"`,
//! also accepting legacy/variant URIs whose `<ext>` wraps `<x14:conditionalFormattings>`), linking
//! primary `<cfRule type="dataBar">` entries via `<x14:id>` GUIDs while preserving all unrelated
//! `<ext>` and non-DataBar `<x14:conditionalFormatting>` entries byte-for-byte.

use std::io::{BufRead, Write};

use quick_xml::Reader;
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::writer::Writer;
use rspreadsheet_model::{
    CfValueObject, ConditionalFormatKind, DataBarAxisPosition, DataBarDirection, DataBarExt,
    RuleId, SheetId, Workbook,
};

use crate::IoError;
use crate::xlsx::prefix::{ensure_openxml_formula_prefixes, strip_openxml_formula_prefixes};
use crate::xlsx::styles::ColorPalette;
use crate::xlsx::xml_util::{
    attr_local, ensure_ext_lst_namespaces, parse_xml_bool, read_element_text, skip_element,
    strip_illegal_xml10_chars,
};

/// `[MS-XLSX]` SpreadsheetML 2009/9 extension namespace (`x14`).
pub const X14_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/// `[MS-XLSX]` Excel 2006 formula/sqref extension namespace (`xm`).
pub const XM_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

/// `[MS-XLSX]` worksheet `<ext>` URI for `<x14:conditionalFormattings>`.
pub const X14_CF_EXT_URI: &str = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

/// `[MS-XLSX]` `<cfRule>` `<ext>` URI carrying `<x14:id>` linking to an `x14:cfRule`.
pub const X14_CFRULE_ID_EXT_URI: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";

/// Parses an already-opened `<extLst>` inside `<cfRule>` and returns any `<x14:id>` text.
pub fn parse_cf_rule_ext_x14_id<R: BufRead>(
    reader: &mut Reader<R>,
) -> Result<Option<String>, IoError> {
    let mut found: Option<String> = None;
    let mut buf = Vec::new();
    let mut depth = 1usize;

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => {
                if e.local_name().as_ref() == "id" && found.is_none() {
                    let txt = read_element_text(reader, &e)?;
                    let trimmed = txt.trim();
                    if !trimmed.is_empty() {
                        found = Some(trimmed.to_string());
                    }
                } else {
                    depth += 1;
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(found)
}

#[derive(Clone, Debug)]
struct ParsedX14DataBar {
    id: String,
    ext: DataBarExt,
    border_argb: Option<u32>,
    negative_fill_argb: Option<u32>,
    min_cfvo: Option<CfValueObject>,
    max_cfvo: Option<CfValueObject>,
}

/// Parses an already-opened `<x14:cfvo>` (or self-closing `<x14:cfvo .../>`).
/// Returns `(Option<CfValueObject>, is_auto)`.
fn parse_x14_cfvo<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    is_empty: bool,
) -> Result<(Option<CfValueObject>, bool), IoError> {
    let cfvo_type = attr_local(start, "type")?.unwrap_or_default();
    let mut formula_text: Option<String> = None;

    if !is_empty {
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader
                .read_event_into(&mut buf)
                .map_err(|e| IoError::Xml(e.to_string()))?
            {
                Event::Start(e) => {
                    if e.local_name().as_ref() == "f" {
                        formula_text = Some(read_element_text(reader, &e)?);
                    } else {
                        skip_element(reader, &e)?;
                    }
                }
                Event::End(e) if e.local_name().as_ref() == "cfvo" => break,
                Event::Eof => break,
                _ => {}
            }
        }
    }

    match cfvo_type.as_str() {
        "autoMin" | "autoMax" => Ok((None, true)),
        "min" => Ok((Some(CfValueObject::Min), false)),
        "max" => Ok((Some(CfValueObject::Max), false)),
        "num" => {
            let v = formula_text
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok())
                .unwrap_or(0.0);
            Ok((Some(CfValueObject::Number(v)), false))
        }
        "percent" => {
            let v = formula_text
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok())
                .unwrap_or(0.0);
            Ok((Some(CfValueObject::Percent(v)), false))
        }
        "percentile" => {
            let v = formula_text
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok())
                .unwrap_or(0.0);
            Ok((Some(CfValueObject::Percentile(v)), false))
        }
        "formula" => {
            let f = strip_openxml_formula_prefixes(formula_text.as_deref().unwrap_or(""));
            Ok((Some(CfValueObject::Formula(f)), false))
        }
        _ => Ok((None, false)),
    }
}

/// Parses an already-opened `<x14:dataBar ...>...</x14:dataBar>`.
fn parse_x14_data_bar_element<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    id: String,
    palette: &ColorPalette,
) -> Result<ParsedX14DataBar, IoError> {
    let gradient = attr_local(start, "gradient")?
        .as_deref()
        .is_none_or(parse_xml_bool);
    let border = attr_local(start, "border")?
        .as_deref()
        .is_some_and(parse_xml_bool);
    let neg_same_as_pos = attr_local(start, "negativeBarColorSameAsPositive")?
        .as_deref()
        .is_some_and(parse_xml_bool);
    let neg_border_same_as_pos = attr_local(start, "negativeBarBorderColorSameAsPositive")?
        .as_deref()
        .is_some_and(parse_xml_bool);
    let axis_position = match attr_local(start, "axisPosition")?.as_deref() {
        Some("middle" | "midpoint") => DataBarAxisPosition::Midpoint,
        Some("none") => DataBarAxisPosition::None,
        _ => DataBarAxisPosition::Automatic,
    };
    let direction = match attr_local(start, "direction")?.as_deref() {
        Some("leftToRight") => DataBarDirection::LeftToRight,
        Some("rightToLeft") => DataBarDirection::RightToLeft,
        _ => DataBarDirection::Context,
    };
    let min_length = attr_local(start, "minLength")?
        .and_then(|s| s.trim().parse::<u8>().ok())
        .map(|v| v.min(100))
        .unwrap_or(0);
    let max_length = attr_local(start, "maxLength")?
        .and_then(|s| s.trim().parse::<u8>().ok())
        .map(|v| v.min(100))
        .unwrap_or(100);

    let mut cfvos: Vec<(Option<CfValueObject>, bool)> = Vec::new();
    let mut border_argb: Option<u32> = None;
    let mut negative_fill_argb: Option<u32> = None;
    let mut negative_border_argb: Option<u32> = None;
    let mut axis_argb: Option<u32> = None;

    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "cfvo" => cfvos.push(parse_x14_cfvo(reader, &e, false)?),
                "borderColor" => {
                    border_argb = palette.resolve_color_tag(&e)?;
                    skip_element(reader, &e)?;
                }
                "negativeFillColor" => {
                    if !neg_same_as_pos {
                        negative_fill_argb = palette.resolve_color_tag(&e)?;
                    }
                    skip_element(reader, &e)?;
                }
                "negativeBorderColor" => {
                    if !neg_border_same_as_pos {
                        negative_border_argb = palette.resolve_color_tag(&e)?;
                    }
                    skip_element(reader, &e)?;
                }
                "axisColor" => {
                    axis_argb = palette.resolve_color_tag(&e)?;
                    skip_element(reader, &e)?;
                }
                _ => skip_element(reader, &e)?,
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "cfvo" => cfvos.push(parse_x14_cfvo(reader, &e, true)?),
                "borderColor" => {
                    border_argb = palette.resolve_color_tag(&e)?;
                }
                "negativeFillColor" => {
                    if !neg_same_as_pos {
                        negative_fill_argb = palette.resolve_color_tag(&e)?;
                    }
                }
                "negativeBorderColor" => {
                    if !neg_border_same_as_pos {
                        negative_border_argb = palette.resolve_color_tag(&e)?;
                    }
                }
                "axisColor" => {
                    axis_argb = palette.resolve_color_tag(&e)?;
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "dataBar" => break,
            Event::Eof => break,
            _ => {}
        }
    }

    let (min_cfvo, auto_min) = cfvos.first().cloned().unwrap_or((None, false));
    let (max_cfvo, auto_max) = cfvos.get(1).cloned().unwrap_or((None, false));

    let ext = DataBarExt {
        x14_id: Some(id.clone()),
        gradient,
        border: border || border_argb.is_some(),
        negative_border_argb,
        axis_argb,
        axis_position,
        direction,
        min_length,
        max_length,
        auto_min,
        auto_max,
    };

    Ok(ParsedX14DataBar {
        id,
        ext,
        border_argb,
        negative_fill_argb,
        min_cfvo,
        max_cfvo,
    })
}

/// Parses a single `<x14:conditionalFormatting>...</x14:conditionalFormatting>` block.
/// Returns `Some(parsed_rules)` if every `<x14:cfRule>` inside is a `dataBar` with an `id`,
/// or `None` if it contains any non-DataBar rule that should remain preserved verbatim.
fn parse_x14_cf_block(
    block: &[u8],
    palette: &ColorPalette,
) -> Result<Option<Vec<ParsedX14DataBar>>, IoError> {
    let mut reader = Reader::from_reader(block);
    let mut buf = Vec::new();
    let mut parsed = Vec::new();

    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "cfRule" => {
                if attr_local(&e, "type")?.as_deref() != Some("dataBar") {
                    return Ok(None);
                }
                let Some(id) = attr_local(&e, "id")?.filter(|s| !s.trim().is_empty()) else {
                    return Ok(None);
                };
                let mut inner_buf = Vec::new();
                let mut db_found: Option<ParsedX14DataBar> = None;
                loop {
                    inner_buf.clear();
                    match reader
                        .read_event_into(&mut inner_buf)
                        .map_err(|err| IoError::Xml(err.to_string()))?
                    {
                        Event::Start(child) if child.local_name().as_ref() == "dataBar" => {
                            db_found = Some(parse_x14_data_bar_element(
                                &mut reader,
                                &child,
                                id.clone(),
                                palette,
                            )?);
                        }
                        Event::Start(child) => skip_element(&mut reader, &child)?,
                        Event::End(end) if end.local_name().as_ref() == "cfRule" => break,
                        Event::Eof => break,
                        _ => {}
                    }
                }
                if let Some(db) = db_found {
                    parsed.push(db);
                } else {
                    return Ok(None);
                }
            }
            Event::Empty(e) if e.local_name().as_ref() == "cfRule" => {
                return Ok(None);
            }
            Event::Eof => break,
            _ => {}
        }
    }

    if parsed.is_empty() {
        Ok(None)
    } else {
        Ok(Some(parsed))
    }
}

/// Applies parsed `x14:dataBar` entries onto matching primary `ConditionalFormatKind::DataBar`
/// rules on `sheet_id`. Returns `true` if every entry in `entries` matched a rule on the sheet.
fn apply_x14_data_bars(
    wb: &mut Workbook,
    sheet_id: SheetId,
    entries: &[ParsedX14DataBar],
) -> bool {
    let Some(sh) = wb.sheet_mut(sheet_id) else {
        return false;
    };

    // Map each entry to its target rule index first so we only consume the block if all match.
    let mut matched_indices: Vec<usize> = Vec::with_capacity(entries.len());
    for entry in entries {
        let mut target_idx: Option<usize> = None;
        for (idx, rule) in sh.conditional_formats.iter().enumerate() {
            if !matches!(rule.kind, ConditionalFormatKind::DataBar { .. }) {
                continue;
            }
            if let Some(existing_ext) = sh.data_bar_exts.get(&rule.id) {
                if existing_ext
                    .x14_id
                    .as_deref()
                    .is_some_and(|g| g.eq_ignore_ascii_case(&entry.id))
                {
                    target_idx = Some(idx);
                    break;
                }
            }
        }
        let Some(idx) = target_idx else {
            return false;
        };
        matched_indices.push(idx);
    }

    for (entry, idx) in entries.iter().zip(matched_indices) {
        let rule = &mut sh.conditional_formats[idx];
        let rule_id = rule.id;
        if let ConditionalFormatKind::DataBar {
            min,
            max,
            border_argb,
            negative_fill_argb,
            ..
        } = &mut rule.kind
        {
            if let Some(b) = entry.border_argb {
                *border_argb = Some(b);
            }
            if let Some(nf) = entry.negative_fill_argb {
                *negative_fill_argb = Some(nf);
            }
            if let Some(ref m) = entry.min_cfvo {
                *min = m.clone();
            }
            if let Some(ref m) = entry.max_cfvo {
                *max = m.clone();
            }
        }
        sh.data_bar_exts.insert(rule_id, entry.ext.clone());
    }
    true
}

/// Extracts matched `<x14:conditionalFormattings>` DataBar extensions out of a worksheet's
/// `<extLst>` bytes, updating `sh.conditional_formats` and `sh.data_bar_exts` while preserving
/// all unrelated `<ext>` entries and any non-DataBar `<x14:conditionalFormatting>` rules
/// byte-for-byte.
pub fn take_ext_conditional_formattings(
    raw: Vec<u8>,
    wb: &mut Workbook,
    sheet_id: SheetId,
    palette: &ColorPalette,
) -> Result<Option<Vec<u8>>, IoError> {
    let mut rest = Vec::with_capacity(raw.len());
    let mut kept_from = 0usize;
    let mut has_other_ext = false;

    let mut reader = Reader::from_reader(raw.as_slice());
    let mut ext_start = 0usize;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        let pos = reader.buffer_position() as usize;
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "ext" => {
                ext_start = pos;
            }
            Event::Start(e) if e.local_name().as_ref() == "conditionalFormattings" => {
                // Scan individual `<x14:conditionalFormatting>` children inside this container.
                let mut cf_inner_kept = Vec::new();
                let mut consumed_any = false;
                let mut kept_any_cf = false;
                let mut cf_kept_from = reader.buffer_position() as usize;
                let mut cf_buf = Vec::new();

                loop {
                    cf_buf.clear();
                    let cf_pos = reader.buffer_position() as usize;
                    match reader
                        .read_event_into(&mut cf_buf)
                        .map_err(|err| IoError::Xml(err.to_string()))?
                    {
                        Event::Start(cf_e)
                            if cf_e.local_name().as_ref() == "conditionalFormatting" =>
                        {
                            skip_element(&mut reader, &cf_e)?;
                            let cf_end = reader.buffer_position() as usize;
                            let consumed = match raw.get(cf_pos..cf_end) {
                                Some(block) => match parse_x14_cf_block(block, palette)? {
                                    Some(entries) => apply_x14_data_bars(wb, sheet_id, &entries),
                                    None => false,
                                },
                                None => false,
                            };
                            if consumed {
                                if let Some(prefix) = raw.get(cf_kept_from..cf_pos) {
                                    cf_inner_kept.extend_from_slice(prefix);
                                }
                                cf_kept_from = cf_end;
                                consumed_any = true;
                            } else {
                                kept_any_cf = true;
                            }
                        }
                        Event::Start(other) => {
                            skip_element(&mut reader, &other)?;
                            kept_any_cf = true;
                        }
                        Event::Empty(_) => {
                            kept_any_cf = true;
                        }
                        Event::End(end)
                            if end.local_name().as_ref() == "conditionalFormattings" =>
                        {
                            if let Some(tail) = raw.get(cf_kept_from..cf_pos) {
                                cf_inner_kept.extend_from_slice(tail);
                            }
                            break;
                        }
                        Event::Eof => break,
                        _ => {}
                    }
                }

                let cfs_end = reader.buffer_position() as usize;
                // Advance past the enclosing `</ext>`.
                while !matches!(
                    reader.read_event().map_err(|err| IoError::Xml(err.to_string()))?,
                    Event::End(_) | Event::Eof
                ) {}
                let ext_end = reader.buffer_position() as usize;

                if consumed_any {
                    if !kept_any_cf {
                        // Drop the entire `<ext>` wrapper cleanly.
                        if let Some(prefix) = raw.get(kept_from..ext_start) {
                            rest.extend_from_slice(prefix);
                        }
                        kept_from = ext_end;
                    } else {
                        // Rebuild this `<ext>` keeping only unconsumed `<x14:conditionalFormatting>` entries.
                        has_other_ext = true;
                        if let Some(prefix) = raw.get(kept_from..pos) {
                            rest.extend_from_slice(prefix);
                        }
                        // Write original opening `<x14:conditionalFormattings ...>` tag slice.
                        let open_end = find_tag_close(&raw, pos).unwrap_or(pos);
                        if let Some(open_slice) = raw.get(pos..open_end) {
                            rest.extend_from_slice(open_slice);
                        }
                        rest.extend_from_slice(&cf_inner_kept);
                        // Closing `</x14:conditionalFormattings>...</ext>`.
                        let close_start = raw
                            .get(..cfs_end)
                            .and_then(find_last_lt)
                            .unwrap_or(cfs_end);
                        if let Some(close_slice) = raw.get(close_start..ext_end) {
                            rest.extend_from_slice(close_slice);
                        }
                        kept_from = ext_end;
                    }
                } else {
                    has_other_ext = true;
                }
            }
            Event::Start(e) if e.local_name().as_ref() != "extLst" => {
                has_other_ext = true;
                skip_element(&mut reader, &e)?;
            }
            Event::Empty(e) if e.local_name().as_ref() != "extLst" => {
                has_other_ext = true;
            }
            Event::Eof => break,
            _ => {}
        }
    }

    if let Some(tail) = raw.get(kept_from..) {
        rest.extend_from_slice(tail);
    }
    Ok((has_other_ext || kept_from == 0).then_some(rest))
}

fn find_tag_close(bytes: &[u8], start: usize) -> Option<usize> {
    bytes
        .get(start..)?
        .iter()
        .position(|&b| b == b'>')
        .map(|rel| start + rel + 1)
}

fn find_last_lt(bytes: &[u8]) -> Option<usize> {
    bytes.iter().rposition(|&b| b == b'<')
}

/// Returns `true` if a `DataBar` rule carries any Excel 2010+ (`x14`) feature beyond classic
/// ECMA-376 `<dataBar>` (border color, negative fill color, or explicit [`DataBarExt`]).
#[inline]
pub fn databar_needs_x14(
    border_argb: Option<u32>,
    negative_fill_argb: Option<u32>,
    ext: Option<&DataBarExt>,
) -> bool {
    border_argb.is_some() || negative_fill_argb.is_some() || ext.is_some()
}

/// Resolves or deterministically generates an uppercase `{GUID}` linking `<cfRule>` to `<x14:cfRule>`.
pub fn resolve_databar_guid(
    sheet_idx: usize,
    rule_id: RuleId,
    ext: Option<&DataBarExt>,
) -> String {
    if let Some(existing) = ext.and_then(|e| e.x14_id.as_deref()) {
        let trimmed = existing.trim();
        if !trimmed.is_empty() {
            return trimmed.to_string();
        }
    }
    format!(
        "{{{:08X}-78C0-407D-A8EE-{:012X}}}",
        (sheet_idx as u32).wrapping_add(1),
        rule_id.0 & 0x0000_FFFF_FFFF_FFFF
    )
}

/// Writes `<extLst><ext uri="{B025F937-...}" xmlns:x14="..."><x14:id>{guid}</x14:id></ext></extLst>`
/// inside a primary `<cfRule type="dataBar">`.
pub fn write_cf_rule_x14_id_ext<W: Write>(
    writer: &mut Writer<W>,
    guid: &str,
) -> Result<(), IoError> {
    writer
        .write_event(Event::Start(BytesStart::new("extLst")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut ext_elem = BytesStart::new("ext");
    ext_elem.push_attribute(("uri", X14_CFRULE_ID_EXT_URI));
    ext_elem.push_attribute(("xmlns:x14", X14_NS));
    writer
        .write_event(Event::Start(ext_elem))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::Start(BytesStart::new("x14:id")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    let clean_guid = strip_illegal_xml10_chars(guid);
    writer
        .write_event(Event::Text(BytesText::new(clean_guid.as_ref())))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("x14:id")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::End(BytesEnd::new("ext")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("extLst")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

fn write_x14_cfvo<W: Write>(
    writer: &mut Writer<W>,
    vo: &CfValueObject,
    is_auto: bool,
    is_max: bool,
) -> Result<(), IoError> {
    let mut el = BytesStart::new("x14:cfvo");
    if is_auto {
        el.push_attribute(("type", if is_max { "autoMax" } else { "autoMin" }));
        writer
            .write_event(Event::Empty(el))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        return Ok(());
    }

    let (kind, val_opt): (&str, Option<String>) = match vo {
        CfValueObject::Min => ("min", None),
        CfValueObject::Max => ("max", None),
        CfValueObject::Number(v) => ("num", Some(v.to_string())),
        CfValueObject::Percent(v) => ("percent", Some(v.to_string())),
        CfValueObject::Percentile(v) => ("percentile", Some(v.to_string())),
        CfValueObject::Formula(f) => {
            let clean = f.trim().strip_prefix('=').unwrap_or(f.trim());
            ("formula", Some(ensure_openxml_formula_prefixes(clean)))
        }
    };
    el.push_attribute(("type", kind));
    match val_opt {
        None => {
            writer
                .write_event(Event::Empty(el))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
        Some(val) => {
            writer
                .write_event(Event::Start(el))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::Start(BytesStart::new("xm:f")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            let clean_val = strip_illegal_xml10_chars(&val);
            writer
                .write_event(Event::Text(BytesText::new(clean_val.as_ref())))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("xm:f")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
            writer
                .write_event(Event::End(BytesEnd::new("x14:cfvo")))
                .map_err(|e| IoError::Xml(e.to_string()))?;
        }
    }
    Ok(())
}

fn write_x14_rgb_tag<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    argb: u32,
) -> Result<(), IoError> {
    let mut el = BytesStart::new(tag);
    let hex = format!("{argb:08X}");
    el.push_attribute(("rgb", hex.as_str()));
    writer
        .write_event(Event::Empty(el))
        .map_err(|e| IoError::Xml(e.to_string()))
}

/// Serializes one `<x14:conditionalFormatting>` fragment for an advanced DataBar rule.
pub fn build_x14_databar_fragment(
    guid: &str,
    sqref: &str,
    min: &CfValueObject,
    max: &CfValueObject,
    border_argb: Option<u32>,
    negative_fill_argb: Option<u32>,
    ext: &DataBarExt,
) -> Result<String, IoError> {
    let mut writer = Writer::new(Vec::with_capacity(384));

    let mut cf = BytesStart::new("x14:conditionalFormatting");
    cf.push_attribute(("xmlns:xm", XM_NS));
    writer
        .write_event(Event::Start(cf))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut rule = BytesStart::new("x14:cfRule");
    rule.push_attribute(("type", "dataBar"));
    let clean_guid = strip_illegal_xml10_chars(guid);
    rule.push_attribute(("id", clean_guid.as_ref()));
    writer
        .write_event(Event::Start(rule))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let mut db = BytesStart::new("x14:dataBar");
    let min_len_s = ext.min_length.min(100).to_string();
    let max_len_s = ext.max_length.min(100).to_string();
    db.push_attribute(("minLength", min_len_s.as_str()));
    db.push_attribute(("maxLength", max_len_s.as_str()));
    if !ext.gradient {
        db.push_attribute(("gradient", "0"));
    }
    if ext.border || border_argb.is_some() {
        db.push_attribute(("border", "1"));
    }
    if negative_fill_argb.is_some() {
        db.push_attribute(("negativeBarColorSameAsPositive", "0"));
    }
    if ext.negative_border_argb.is_some() {
        db.push_attribute(("negativeBarBorderColorSameAsPositive", "0"));
    }
    match ext.axis_position {
        DataBarAxisPosition::Automatic => {}
        DataBarAxisPosition::Midpoint => db.push_attribute(("axisPosition", "middle")),
        DataBarAxisPosition::None => db.push_attribute(("axisPosition", "none")),
    }
    match ext.direction {
        DataBarDirection::Context => {}
        DataBarDirection::LeftToRight => db.push_attribute(("direction", "leftToRight")),
        DataBarDirection::RightToLeft => db.push_attribute(("direction", "rightToLeft")),
    }
    writer
        .write_event(Event::Start(db))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    write_x14_cfvo(&mut writer, min, ext.auto_min, false)?;
    write_x14_cfvo(&mut writer, max, ext.auto_max, true)?;

    // Strict [MS-XLSX] CT_DataBar child sequence order:
    // borderColor -> negativeFillColor -> negativeBorderColor -> axisColor
    if let Some(argb) = border_argb {
        write_x14_rgb_tag(&mut writer, "x14:borderColor", argb)?;
    }
    if let Some(argb) = negative_fill_argb {
        write_x14_rgb_tag(&mut writer, "x14:negativeFillColor", argb)?;
    }
    if let Some(argb) = ext.negative_border_argb {
        write_x14_rgb_tag(&mut writer, "x14:negativeBorderColor", argb)?;
    }
    if let Some(argb) = ext.axis_argb {
        write_x14_rgb_tag(&mut writer, "x14:axisColor", argb)?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("x14:dataBar")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("x14:cfRule")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::Start(BytesStart::new("xm:sqref")))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::Text(BytesText::new(sqref)))
        .map_err(|e| IoError::Xml(e.to_string()))?;
    writer
        .write_event(Event::End(BytesEnd::new("xm:sqref")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    writer
        .write_event(Event::End(BytesEnd::new("x14:conditionalFormatting")))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    String::from_utf8(writer.into_inner()).map_err(|e| IoError::Xml(e.to_string()))
}

/// Merges generated `<x14:conditionalFormatting>` DataBar fragments with any preserved worksheet
/// `<extLst>` bytes, guaranteeing a single W3C-valid `<extLst>` element on `<worksheet>`.
pub fn merge_worksheet_ext_lst(
    raw_ext_lst: Option<&[u8]>,
    x14_cf_fragments: &[String],
) -> Result<Option<Vec<u8>>, IoError> {
    if x14_cf_fragments.is_empty() {
        return match raw_ext_lst {
            Some(raw) => Ok(Some(ensure_ext_lst_namespaces(raw, &[], &["r"])?)),
            None => Ok(None),
        };
    }

    let joined: String = x14_cf_fragments.concat();
    let wrapped_ext = format!(
        r#"<ext uri="{X14_CF_EXT_URI}" xmlns:x14="{X14_NS}"><x14:conditionalFormattings>{joined}</x14:conditionalFormattings></ext>"#
    );

    let Some(raw) = raw_ext_lst else {
        return Ok(Some(format!("<extLst>{wrapped_ext}</extLst>").into_bytes()));
    };

    let ns_safe = ensure_ext_lst_namespaces(raw, &[], &["r"])?;
    let Ok(existing) = std::str::from_utf8(&ns_safe) else {
        return Ok(Some(ns_safe));
    };

    // If preserved `<extLst>` already has an `<x14:conditionalFormattings>` container (for
    // non-DataBar x14 rules), splice our DataBar fragments inside it to avoid duplicate ext URIs.
    if let Some(close_cfs) = existing.rfind("</x14:conditionalFormattings>") {
        let mut out = String::with_capacity(existing.len() + joined.len());
        out.push_str(&existing[..close_cfs]);
        out.push_str(&joined);
        out.push_str(&existing[close_cfs..]);
        return Ok(Some(out.into_bytes()));
    }

    // Otherwise splice our `<ext>` before the closing `</extLst>` (or expand self-closing `<extLst/>`).
    if let Some(close_ext_lst) = existing.rfind("</extLst>") {
        let mut out = String::with_capacity(existing.len() + wrapped_ext.len());
        out.push_str(&existing[..close_ext_lst]);
        out.push_str(&wrapped_ext);
        out.push_str(&existing[close_ext_lst..]);
        return Ok(Some(out.into_bytes()));
    }

    // Fallback: self-closing `<extLst/>` -> replace with populated `<extLst>...</extLst>`.
    Ok(Some(format!("<extLst>{wrapped_ext}</extLst>").into_bytes()))
}
