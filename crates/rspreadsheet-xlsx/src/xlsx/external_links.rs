//! Read-only cached external-workbook link parser for `xl/externalLinks/externalLink*.xml`.
//!
//! Parses `<externalBook><sheetNames>`, `<definedNames>`, and `<sheetDataSet>` entries preserved
//! inside `Workbook.unknown_parts.raw_zip_entries` so formulas referencing external workbooks
//! (such as `=[1]Sheet1!A1+C1`, `=VLOOKUP(C2,[1]Price!$A:$B,2,FALSE)`, or `=[1]!ExtRate*C1`)
//! can recalculate live against Excel's embedded read-only cache without ever opening external
//! files from disk or the network.

use std::collections::{BTreeMap, HashMap, HashSet};

use quick_xml::Reader;
use quick_xml::events::Event;
use rspreadsheet_model::formula_refs::{FormulaPiece, split_formula_refs};
use rspreadsheet_model::{
    CellError, CellValue, SheetId, SheetStore, StringInterner, VisualRect, Workbook,
    parse_a1_cell, unquote_sheet_name,
};

use crate::xlsx::metadata::{
    INTERNAL_ROUNDTRIP_SIDECAR_PATH, decode_roundtrip_sidecar, parse_rels_xml, resolve_opc_target,
};
use crate::xlsx::reader::parse_workbook_sheet_decls_and_ext_refs;
use crate::xlsx::xml_util::{attr_local, read_element_text};

/// Cached cells of one external worksheet extracted from `<sheetData sheetId="...">`.
#[derive(Clone, Debug)]
pub struct ExternalCachedSheet {
    /// Original unquoted sheet name from `<sheetNames>`.
    pub name: String,
    /// Sparse worksheet grid holding cached values from `<sheetData>`.
    pub store: SheetStore,
    /// Exact `(visual_row, visual_col)` coordinates explicitly present as `<cell r="...">`
    /// elements in `<sheetData>`. Coordinates absent from this set are cache misses (not
    /// implicit zeros).
    pub present_cells: HashSet<(u32, u32)>,
}

/// Cached worksheets and defined names for one `<externalReference>` entry (`[n]`, 1-based).
#[derive(Clone, Debug, Default)]
pub struct ExternalCachedBook {
    /// 1-based external reference index `[n]` matching `<externalReferences>` order.
    pub index: u32,
    /// Sheet names in 0-based `sheetId` order from `<sheetNames>`.
    pub sheet_names: Vec<String>,
    /// Cached worksheet data keyed by lowercased sheet name.
    pub sheets: HashMap<String, ExternalCachedSheet>,
    /// Workbook-scoped external `<definedNames>` keyed by lowercased name -> formula scoped to `[n]`.
    pub workbook_names: HashMap<String, String>,
    /// Sheet-scoped external `<definedNames>` keyed by `(lowercased sheet name, lowercased name)`.
    pub sheet_scoped_names: HashMap<(String, String), String>,
}

impl rspreadsheet_model::SheetReferenceResolver for ExternalLinkCache {
    fn resolve_sheet<'a>(&'a self, name: &str) -> Option<(&'a SheetStore, &'a StringInterner)> {
        ExternalLinkCache::resolve_sheet(self, name)
    }

    fn has_cached_cell(&self, name: &str, visual_row: u32, visual_col: u32) -> bool {
        ExternalLinkCache::has_cached_cell(self, name, visual_row, visual_col)
    }

    fn has_cached_range(
        &self,
        name: &str,
        rect: VisualRect,
        whole_cols: bool,
        whole_rows: bool,
    ) -> bool {
        ExternalLinkCache::has_cached_range(self, name, rect, whole_cols, whole_rows)
    }

    fn resolve_external_defined_name(&self, book_or_sheet: &str, name: &str) -> Option<String> {
        ExternalLinkCache::resolve_external_defined_name(self, book_or_sheet, name)
    }
}

/// Read-only cache of all `xl/externalLinks/externalLink*.xml` parts in a workbook.
#[derive(Clone, Debug, Default)]
pub struct ExternalLinkCache {
    /// Shared string interner backing all text values across cached external sheets.
    pub strings: StringInterner,
    /// Cached external workbooks keyed by 1-based `[n]` index.
    pub books: HashMap<u32, ExternalCachedBook>,
}

impl ExternalLinkCache {
    /// Returns `true` when no external workbook cache parts were parsed.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.books.is_empty()
    }

    /// Parses a leading `[n]` external workbook index and optional sheet name from an unquoted
    /// `BoundSheet::External` string (e.g. `"[1]Sheet1"` -> `Some((1, "Sheet1"))`,
    /// `"[1]"` -> `Some((1, ""))`).
    #[must_use]
    pub fn parse_external_book_and_sheet(raw: &str) -> Option<(u32, &str)> {
        let rest = raw.strip_prefix('[')?;
        let close = rest.find(']')?;
        let idx_str = &rest[..close];
        if idx_str.is_empty() || !idx_str.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        let idx: u32 = idx_str.parse().ok()?;
        if idx == 0 {
            return None;
        }
        Some((idx, &rest[close + 1..]))
    }

    /// Resolves an unquoted external sheet key (`"[1]Sheet1"`) to its cached `(&SheetStore, &StringInterner)`.
    #[must_use]
    pub fn resolve_sheet(&self, raw: &str) -> Option<(&SheetStore, &StringInterner)> {
        let (book_idx, sheet_name) = Self::parse_external_book_and_sheet(raw)?;
        if sheet_name.is_empty() {
            return None;
        }
        let book = self.books.get(&book_idx)?;
        let cached = book.sheets.get(&sheet_name.to_lowercase())?;
        Some((&cached.store, &self.strings))
    }

    /// Returns `true` when `(visual_row, visual_col)` was explicitly cached inside `<sheetData>`
    /// for the external sheet `raw` (`"[1]Sheet1"`).
    #[must_use]
    pub fn has_cached_cell(&self, raw: &str, visual_row: u32, visual_col: u32) -> bool {
        let Some((book_idx, sheet_name)) = Self::parse_external_book_and_sheet(raw) else {
            return false;
        };
        let Some(book) = self.books.get(&book_idx) else {
            return false;
        };
        let Some(cached) = book.sheets.get(&sheet_name.to_lowercase()) else {
            return false;
        };
        cached.present_cells.contains(&(visual_row, visual_col))
    }

    /// Returns `true` when cached external `<sheetData>` exists for `raw` and has cached cell
    /// entries intersecting `rect` (or non-empty cached rows/cols for whole-axis ranges like `$A:$B`).
    #[must_use]
    pub fn has_cached_range(
        &self,
        raw: &str,
        rect: VisualRect,
        whole_cols: bool,
        whole_rows: bool,
    ) -> bool {
        let Some((book_idx, sheet_name)) = Self::parse_external_book_and_sheet(raw) else {
            return false;
        };
        let Some(book) = self.books.get(&book_idx) else {
            return false;
        };
        let Some(cached) = book.sheets.get(&sheet_name.to_lowercase()) else {
            return false;
        };
        if cached.present_cells.is_empty() {
            return false;
        }
        if whole_cols {
            return cached
                .present_cells
                .iter()
                .any(|&(_, vc)| vc >= rect.left_col && vc <= rect.right_col);
        }
        if whole_rows {
            return cached
                .present_cells
                .iter()
                .any(|&(vr, _)| vr >= rect.top_row && vr <= rect.bottom_row);
        }
        cached
            .present_cells
            .iter()
            .any(|&(vr, vc)| rect.contains(vr, vc))
    }

    /// Resolves an external defined name (`"[1]"` + `"ExtRate"`, or sheet-scoped `"[1]Sheet1"` + `"Rate"`)
    /// to a formula string scoped to `[n]` (e.g. `"[1]Sheet1!$A$1"` or `"42"`).
    #[must_use]
    pub fn resolve_external_defined_name(
        &self,
        raw_book_or_sheet: &str,
        name: &str,
    ) -> Option<String> {
        let (book_idx, sheet_name) = Self::parse_external_book_and_sheet(raw_book_or_sheet)?;
        let book = self.books.get(&book_idx)?;
        let lower_name = name.to_lowercase();
        if !sheet_name.is_empty() {
            if let Some(f) = book
                .sheet_scoped_names
                .get(&(sheet_name.to_lowercase(), lower_name.clone()))
            {
                return Some(f.clone());
            }
        }
        book.workbook_names.get(&lower_name).cloned()
    }
}

fn find_raw_entry_ci<'a>(
    entries: &'a BTreeMap<String, std::sync::Arc<[u8]>>,
    target: &str,
) -> Option<&'a [u8]> {
    if let Some(exact) = entries.get(target) {
        return Some(exact.as_ref());
    }
    entries
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case(target))
        .map(|(_, v)| v.as_ref())
}

fn extract_external_ref_rids(wb: &Workbook) -> Vec<String> {
    if let Some(raw_sidecar) =
        find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, INTERNAL_ROUNDTRIP_SIDECAR_PATH)
    {
        if let Ok(sidecar) = decode_roundtrip_sidecar(raw_sidecar) {
            if !sidecar.external_ref_rids.is_empty() {
                return sidecar.external_ref_rids;
            }
        }
    }
    if let Some(bytes) = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, "xl/workbook.xml") {
        if let Ok((_, rids)) = parse_workbook_sheet_decls_and_ext_refs(bytes) {
            return rids;
        }
    }
    Vec::new()
}

/// Returns the number of `<externalReference>` links registered on `wb` (`1..=N` are valid `[n]`
/// workbook reference indices).
#[must_use]
pub fn extract_external_link_count(wb: &Workbook) -> u32 {
    extract_external_ref_rids(wb)
        .len()
        .min(u32::MAX as usize) as u32
}

/// Parses all cached `xl/externalLinks/externalLink*.xml` entries stored in `wb.unknown_parts`
/// into a read-only [`ExternalLinkCache`]. Never accesses external files or the network.
#[must_use]
pub fn parse_external_link_cache(wb: &Workbook) -> ExternalLinkCache {
    let mut cache = ExternalLinkCache::default();
    let rids = extract_external_ref_rids(wb);
    if rids.is_empty() {
        return cache;
    }

    let rels_bytes = if !wb.unknown_parts.preserved_workbook_rels.is_empty() {
        Some(wb.unknown_parts.preserved_workbook_rels.as_slice())
    } else {
        find_raw_entry_ci(
            &wb.unknown_parts.raw_zip_entries,
            "xl/_rels/workbook.xml.rels",
        )
    };
    let Some(rels_bytes) = rels_bytes else {
        return cache;
    };
    let Ok(rels) = parse_rels_xml(rels_bytes) else {
        return cache;
    };

    let mut total_axis_slots: u64 = 0;
    let max_axis_slots = crate::DEFAULT_MAX_TOTAL_AXIS_SLOTS;
    for (idx0, rid) in rids.iter().enumerate() {
        let book_idx = (idx0 as u32).saturating_add(1);
        let Some(rel) = rels.iter().find(|r| r.id == *rid) else {
            continue;
        };
        let target_path = resolve_opc_target("xl", &rel.target);
        let Some(xml_bytes) = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &target_path)
        else {
            continue;
        };
        if let Some(book) = parse_single_external_link_xml(
            book_idx,
            xml_bytes,
            &mut cache.strings,
            &mut total_axis_slots,
            max_axis_slots,
        ) {
            cache.books.insert(book_idx, book);
        }
    }

    cache
}

/// Validates that cached external-link worksheet cell coordinates stored in `wb.unknown_parts`
/// do not push total workbook + external-cache axis allocations past `max_total_axis_slots`.
pub(crate) fn validate_external_link_axis_budget(
    wb: &Workbook,
    max_total_axis_slots: u64,
) -> Result<(), crate::IoError> {
    let rids = extract_external_ref_rids(wb);
    if rids.is_empty() {
        return Ok(());
    }
    let rels_bytes = if !wb.unknown_parts.preserved_workbook_rels.is_empty() {
        Some(wb.unknown_parts.preserved_workbook_rels.as_slice())
    } else {
        find_raw_entry_ci(
            &wb.unknown_parts.raw_zip_entries,
            "xl/_rels/workbook.xml.rels",
        )
    };
    let Some(rels_bytes) = rels_bytes else {
        return Ok(());
    };
    let Ok(rels) = parse_rels_xml(rels_bytes) else {
        return Ok(());
    };

    let mut total_slots: u64 = wb
        .sheets
        .iter()
        .map(|s| u64::from(s.rows.len()).saturating_add(u64::from(s.cols.len())))
        .fold(0u64, u64::saturating_add);

    for rid in &rids {
        let Some(rel) = rels.iter().find(|r| r.id == *rid) else {
            continue;
        };
        let target_path = resolve_opc_target("xl", &rel.target);
        let Some(xml_bytes) = find_raw_entry_ci(&wb.unknown_parts.raw_zip_entries, &target_path)
        else {
            continue;
        };
        let mut sheet_dims: HashMap<usize, (u32, u32)> = HashMap::new();
        let mut reader = Reader::from_reader(xml_bytes);
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();
        let mut active_sheet_idx: Option<usize> = None;
        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                    let local = e.local_name();
                    match local.as_ref() {
                        "sheetData" => {
                            active_sheet_idx = attr_local(e, "sheetId")
                                .ok()
                                .flatten()
                                .and_then(|s| s.trim().parse::<usize>().ok());
                        }
                        "cell" | "c" => {
                            if let Some(s_idx) = active_sheet_idx {
                                if let Some((vr, vc, _, _)) = attr_local(e, "r")
                                    .ok()
                                    .flatten()
                                    .and_then(|r| parse_a1_cell(r.trim()))
                                {
                                    let entry = sheet_dims.entry(s_idx).or_insert((0, 0));
                                    let next_rows = entry.0.max(vr.saturating_add(1));
                                    let next_cols = entry.1.max(vc.saturating_add(1));
                                    let added = u64::from(next_rows - entry.0)
                                        .saturating_add(u64::from(next_cols - entry.1));
                                    if added > 0 {
                                        total_slots = total_slots.saturating_add(added);
                                        if total_slots > max_total_axis_slots {
                                            return Err(crate::IoError::Model(format!(
                                                "workbook axis allocation budget exceeded ({total_slots} slots requested including external links, limit {max_total_axis_slots})"
                                            )));
                                        }
                                        *entry = (next_rows, next_cols);
                                    }
                                }
                            }
                        }
                        _ => {}
                    }
                }
                Ok(Event::End(ref e)) if e.local_name().as_ref() == "sheetData" => {
                    active_sheet_idx = None;
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    Ok(())
}

fn format_scoped_external_sheet_prefix(book_idx: u32, sheet_name: &str) -> String {
    let simple = !sheet_name.is_empty()
        && sheet_name
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || c == '_');
    if simple {
        format!("[{book_idx}]{sheet_name}!")
    } else {
        let escaped = sheet_name.replace('\'', "''");
        format!("'[{book_idx}]{escaped}'!")
    }
}

fn scope_bare_external_names_in_text(
    text: &str,
    book_idx: u32,
    known_ext_names: &HashSet<String>,
    out: &mut String,
) {
    if known_ext_names.is_empty() {
        out.push_str(text);
        return;
    }
    let bytes = text.as_bytes();
    let mut i = 0usize;
    let mut prev_non_space: Option<char> = out.chars().rev().find(|c| !c.is_whitespace());
    while i < bytes.len() {
        let ch = match text[i..].chars().next() {
            Some(c) => c,
            None => break,
        };
        if ch == '"' || ch == '\'' {
            let quote = ch as u8;
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == quote {
                    if i + 1 < bytes.len() && bytes[i + 1] == quote {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += text[i..].chars().next().map_or(1, char::len_utf8);
            }
            out.push_str(&text[start..i]);
            prev_non_space = Some(ch);
            continue;
        }
        if ch.is_alphabetic() || ch == '_' || ch == '\\' {
            let start = i;
            i += ch.len_utf8();
            while i < bytes.len() {
                let next_c = match text[i..].chars().next() {
                    Some(c) => c,
                    None => break,
                };
                if next_c.is_alphanumeric() || matches!(next_c, '_' | '.' | '\\') {
                    i += next_c.len_utf8();
                } else {
                    break;
                }
            }
            let ident = &text[start..i];
            let next_byte = bytes.get(i).copied();
            let can_be_bare_name = !matches!(prev_non_space, Some('!' | '.' | '['))
                && !matches!(next_byte, Some(b'(' | b'!' | b'['))
                && !ident.eq_ignore_ascii_case("TRUE")
                && !ident.eq_ignore_ascii_case("FALSE");
            if can_be_bare_name && known_ext_names.contains(&ident.to_lowercase()) {
                out.push('[');
                out.push_str(&book_idx.to_string());
                out.push_str("]!");
                out.push_str(ident);
            } else {
                out.push_str(ident);
            }
            prev_non_space = ident.chars().last();
            continue;
        }
        out.push(ch);
        if !ch.is_whitespace() {
            prev_non_space = Some(ch);
        }
        i += ch.len_utf8();
    }
}

fn scope_external_defined_name_formula(
    book_idx: u32,
    raw_refers_to: &str,
    known_ext_names: &HashSet<String>,
) -> String {
    let trimmed = raw_refers_to.trim();
    let core = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
    if core.is_empty() {
        return String::new();
    }
    let pieces = split_formula_refs(core);
    let mut out = String::with_capacity(core.len() + 8);
    for piece in pieces {
        match piece {
            FormulaPiece::Sheet(s) => {
                if let Some(body) = s.strip_suffix('!') {
                    let unquoted = unquote_sheet_name(body).unwrap_or_else(|| body.to_string());
                    if unquoted.starts_with('[') {
                        out.push_str(s);
                    } else {
                        out.push_str(&format_scoped_external_sheet_prefix(book_idx, &unquoted));
                    }
                } else {
                    out.push_str(s);
                }
            }
            FormulaPiece::Text(t) => {
                scope_bare_external_names_in_text(t, book_idx, known_ext_names, &mut out);
            }
            other => out.push_str(&other.to_string()),
        }
    }
    out
}

fn parse_single_external_link_xml(
    book_idx: u32,
    bytes: &[u8],
    strings: &mut StringInterner,
    total_axis_slots: &mut u64,
    max_axis_slots: u64,
) -> Option<ExternalCachedBook> {
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();

    let mut book = ExternalCachedBook {
        index: book_idx,
        ..ExternalCachedBook::default()
    };

    // Pending `<definedName>` entries collected before `<sheetNames>` or after (usually after,
    // but deferring sheetId resolution guarantees order independence).
    let mut pending_defs: Vec<(String, String, Option<usize>)> = Vec::new();
    let mut active_sheet_idx: Option<usize> = None;
    let mut active_cell_pos: Option<(u32, u32)> = None;
    let mut active_cell_type: Option<String> = None;
    let mut active_cell_had_value = false;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Start(e) => {
                let local = e.local_name();
                match local.as_ref() {
                    "sheetName" => {
                        if let Ok(Some(val)) = attr_local(&e, "val") {
                            book.sheet_names.push(val);
                        }
                    }
                    "definedName" => {
                        let name = attr_local(&e, "name").ok().flatten().unwrap_or_default();
                        let refers_to = attr_local(&e, "refersTo")
                            .ok()
                            .flatten()
                            .unwrap_or_default();
                        let sheet_id = attr_local(&e, "sheetId")
                            .ok()
                            .flatten()
                            .and_then(|s| s.trim().parse::<usize>().ok());
                        if !name.is_empty() && !refers_to.is_empty() {
                            pending_defs.push((name, refers_to, sheet_id));
                        }
                    }
                    "sheetData" => {
                        active_sheet_idx = attr_local(&e, "sheetId")
                            .ok()
                            .flatten()
                            .and_then(|s| s.trim().parse::<usize>().ok());
                    }
                    "cell" | "c" if active_sheet_idx.is_some() => {
                        active_cell_pos = attr_local(&e, "r")
                            .ok()
                            .flatten()
                            .and_then(|r| parse_a1_cell(r.trim()))
                            .map(|(vr, vc, _, _)| (vr, vc));
                        active_cell_type = attr_local(&e, "t").ok().flatten();
                        active_cell_had_value = false;
                    }
                    "v" if active_sheet_idx.is_some() && active_cell_pos.is_some() => {
                        let text = read_element_text(&mut reader, &e).unwrap_or_default();
                        if let (Some(s_idx), Some((vr, vc))) = (active_sheet_idx, active_cell_pos) {
                            let val = parse_external_cell_value(
                                active_cell_type.as_deref(),
                                &text,
                                strings,
                            );
                            insert_cached_cell(
                                &mut book,
                                s_idx,
                                vr,
                                vc,
                                val,
                                total_axis_slots,
                                max_axis_slots,
                            );
                            active_cell_had_value = true;
                        }
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let local = e.local_name();
                match local.as_ref() {
                    "sheetName" => {
                        if let Ok(Some(val)) = attr_local(&e, "val") {
                            book.sheet_names.push(val);
                        }
                    }
                    "definedName" => {
                        let name = attr_local(&e, "name").ok().flatten().unwrap_or_default();
                        let refers_to = attr_local(&e, "refersTo")
                            .ok()
                            .flatten()
                            .unwrap_or_default();
                        let sheet_id = attr_local(&e, "sheetId")
                            .ok()
                            .flatten()
                            .and_then(|s| s.trim().parse::<usize>().ok());
                        if !name.is_empty() && !refers_to.is_empty() {
                            pending_defs.push((name, refers_to, sheet_id));
                        }
                    }
                    "cell" | "c" if active_sheet_idx.is_some() => {
                        if let (Some(s_idx), Some((vr, vc, _, _))) = (
                            active_sheet_idx,
                            attr_local(&e, "r")
                                .ok()
                                .flatten()
                                .and_then(|r| parse_a1_cell(r.trim())),
                        ) {
                            let cell_t = attr_local(&e, "t").ok().flatten();
                            let val = match cell_t.as_deref() {
                                Some("str" | "inlineStr") => {
                                    parse_external_cell_value(cell_t.as_deref(), "", strings)
                                }
                                _ => CellValue::Empty,
                            };
                            insert_cached_cell(
                                &mut book,
                                s_idx,
                                vr,
                                vc,
                                val,
                                total_axis_slots,
                                max_axis_slots,
                            );
                        }
                    }
                    "v" if active_sheet_idx.is_some() && active_cell_pos.is_some() => {
                        if let (Some(s_idx), Some((vr, vc))) = (active_sheet_idx, active_cell_pos) {
                            let val = parse_external_cell_value(
                                active_cell_type.as_deref(),
                                "",
                                strings,
                            );
                            insert_cached_cell(
                                &mut book,
                                s_idx,
                                vr,
                                vc,
                                val,
                                total_axis_slots,
                                max_axis_slots,
                            );
                            active_cell_had_value = true;
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                let local = e.local_name();
                match local.as_ref() {
                    "sheetData" => {
                        active_sheet_idx = None;
                        active_cell_pos = None;
                        active_cell_type = None;
                    }
                    "cell" | "c" => {
                        if !active_cell_had_value {
                            if let (Some(s_idx), Some((vr, vc))) =
                                (active_sheet_idx, active_cell_pos)
                            {
                                let val = match active_cell_type.as_deref() {
                                    Some("str" | "inlineStr") => parse_external_cell_value(
                                        active_cell_type.as_deref(),
                                        "",
                                        strings,
                                    ),
                                    _ => CellValue::Empty,
                                };
                                insert_cached_cell(
                                    &mut book,
                                    s_idx,
                                    vr,
                                    vc,
                                    val,
                                    total_axis_slots,
                                    max_axis_slots,
                                );
                            }
                        }
                        active_cell_pos = None;
                        active_cell_type = None;
                        active_cell_had_value = false;
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    let known_ext_names: HashSet<String> = pending_defs
        .iter()
        .filter(|(_, r, _)| {
            let trimmed = r.trim();
            let core = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
            !core.is_empty() && !core.eq_ignore_ascii_case("#REF!")
        })
        .map(|(n, _, _)| n.to_lowercase())
        .collect();

    for (name, refers_to, sheet_id) in pending_defs {
        let scoped = scope_external_defined_name_formula(book_idx, &refers_to, &known_ext_names);
        // Excel writes `refersTo="#REF!"` in `externalLink*.xml` for external constant/non-range
        // defined names (e.g. `ConstRate = 1.5`) whose definition cannot be cached as a sheet ref;
        // omit them so evaluation treats them as an external cache miss and preserves cached `<v>`.
        if scoped.is_empty() || scoped.eq_ignore_ascii_case("#REF!") {
            continue;
        }
        let lower_name = name.to_lowercase();
        if let Some(s_idx) = sheet_id {
            if let Some(sh_name) = book.sheet_names.get(s_idx) {
                book.sheet_scoped_names
                    .insert((sh_name.to_lowercase(), lower_name), scoped);
                continue;
            }
        }
        book.workbook_names.insert(lower_name, scoped);
    }

    Some(book)
}

fn parse_external_cell_value(
    cell_type: Option<&str>,
    raw: &str,
    strings: &mut StringInterner,
) -> CellValue {
    match cell_type {
        Some("str" | "inlineStr") => CellValue::Text(strings.intern(raw)),
        Some("b") => {
            let trimmed = raw.trim();
            CellValue::Bool(trimmed == "1" || trimmed.eq_ignore_ascii_case("true"))
        }
        Some("e") => CellValue::Error(CellError::parse(raw.trim()).unwrap_or(CellError::Value)),
        _ => {
            let trimmed = raw.trim();
            if trimmed.is_empty() {
                CellValue::Empty
            } else if let Ok(n) = trimmed.parse::<f64>() {
                CellValue::from_f64(n)
            } else {
                CellValue::Text(strings.intern(raw))
            }
        }
    }
}

fn insert_cached_cell(
    book: &mut ExternalCachedBook,
    sheet_idx: usize,
    vr: u32,
    vc: u32,
    val: CellValue,
    total_axis_slots: &mut u64,
    max_axis_slots: u64,
) {
    let Some(sheet_name) = book.sheet_names.get(sheet_idx).cloned() else {
        return;
    };
    let key = sheet_name.to_lowercase();
    let entry = book.sheets.entry(key).or_insert_with(|| {
        let sid = SheetId(sheet_idx.min(u16::MAX as usize) as u16);
        ExternalCachedSheet {
            name: sheet_name.clone(),
            store: SheetStore::new(sid, sheet_name),
            present_cells: HashSet::new(),
        }
    });
    let cur_rows = entry.store.rows.len();
    let cur_cols = entry.store.cols.len();
    let target_rows = cur_rows.max(vr.saturating_add(1));
    let target_cols = cur_cols.max(vc.saturating_add(1));
    let added =
        u64::from(target_rows - cur_rows).saturating_add(u64::from(target_cols - cur_cols));
    if added > 0 {
        let projected = total_axis_slots.saturating_add(added);
        if projected > max_axis_slots {
            return;
        }
        *total_axis_slots = projected;
    }
    if let Ok((rid, cid)) = entry.store.ensure_cell_ids(vr, vc) {
        entry.store.set_value(rid, cid, val);
        entry.present_cells.insert((vr, vc));
    }
}
