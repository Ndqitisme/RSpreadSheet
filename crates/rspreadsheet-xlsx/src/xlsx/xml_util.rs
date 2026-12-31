//! Low-level `quick-xml 0.43` helpers: entity/character-reference decoding, OpenXML `_xHHHH_`
//! `ST_Xstring` unescaping/escaping, attribute extraction, and namespace-complete raw XML subtree
//! capture (for `<extLst>`).

use std::borrow::Cow;
use std::io::BufRead;

use quick_xml::Reader;
use quick_xml::escape::resolve_predefined_entity;
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::writer::Writer;

use crate::IoError;

/// Returns `true` if `ch` matches the W3C XML 1.0 `Char` production (`#x9 | #xA | #xD |
/// [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]`).
#[inline]
pub const fn is_valid_xml10_char(ch: char) -> bool {
    matches!(
        ch,
        '\t' | '\n' | '\r' | '\u{20}'..='\u{D7FF}' | '\u{E000}'..='\u{FFFD}' | '\u{10000}'..='\u{10FFFF}'
    )
}

/// Strips any character disallowed by W3C XML 1.0 (`0x00..=0x1F` except `\t`, `\n`, `\r`, plus
/// `U+FFFE` and `U+FFFF`), returning `Cow::Borrowed(s)` with zero allocation when `s` is already clean.
#[inline]
pub fn strip_illegal_xml10_chars(s: &str) -> Cow<'_, str> {
    // Every character XML 1.0 leaves out is a control character or starts with 0xEF in UTF-8.
    if s.bytes().all(|b| b >= 0x20 && b != 0xef) {
        return Cow::Borrowed(s);
    }
    if s.chars().all(is_valid_xml10_char) {
        return Cow::Borrowed(s);
    }
    Cow::Owned(s.chars().filter(|&ch| is_valid_xml10_char(ch)).collect())
}

/// Parses a numeric character reference body (after `&`, before `;`, e.g. `"#x0"`, `"#0"`,
/// `"#10"`, `"#x000A"`, `"#xFFFE"`).
///
/// - Returns `None` if `ent` does not start with `'#'` (named entity).
/// - Returns `Some(Ok(Some(ch)))` if `ent` is a valid XML 1.0 character.
/// - Returns `Some(Ok(None))` if `ent` is syntactically numeric (`#dec` or `#xHEX`) but refers to
///   a codepoint forbidden in XML 1.0 (`0x0`, `0x1..=0x8`, `0xB`, `0xC`, `0xE..=0x1F`, surrogates,
///   `0xFFFE`, `0xFFFF`, or `> 0x10FFFF`), allowing lenient recovery of malformed third-party `.xlsx` files.
/// - Returns `Some(Err(...))` if `ent` starts with `'#'` but contains non-digit syntax.
fn try_parse_xml_numeric_char_ref(ent: &str) -> Option<Result<Option<char>, IoError>> {
    let rest = ent.strip_prefix('#')?;
    let (digits, radix) = if let Some(hex) = rest.strip_prefix('x').or_else(|| rest.strip_prefix('X'))
    {
        (hex, 16u32)
    } else {
        (rest, 10u32)
    };
    if digits.is_empty()
        || !digits.bytes().all(|b| {
            if radix == 16 {
                b.is_ascii_hexdigit()
            } else {
                b.is_ascii_digit()
            }
        })
    {
        return Some(Err(IoError::Xml(format!(
            "malformed numeric character reference &{ent};"
        ))));
    }
    let trimmed = digits.trim_start_matches('0');
    if trimmed.is_empty() {
        // `&#0;` or `&#x0;` -> NUL (forbidden in XML 1.0; skip during lenient recovery).
        return Some(Ok(None));
    }
    let Ok(code) = u32::from_str_radix(trimmed, radix) else {
        return Some(Ok(None));
    };
    Some(Ok(char::from_u32(code).filter(|&ch| is_valid_xml10_char(ch))))
}

/// Decodes and normalizes an XML 1.0 attribute value while gracefully skipping illegal XML 1.0
/// raw bytes and illegal numeric character references (`&#x0;`, `&#0;`, `&#xFFFE;`, etc.).
pub fn decode_attr_xml10_lenient<'a>(attr: &'a Attribute<'a>) -> Result<Cow<'a, str>, IoError> {
    let raw = attr.value.as_ref();
    let s = std::str::from_utf8(raw.as_bytes()).map_err(|e| IoError::Xml(e.to_string()))?;
    if !raw.as_bytes().contains(&b'&')
        && s.chars()
            .all(|ch| !matches!(ch, '\r' | '\n' | '\t') && is_valid_xml10_char(ch))
    {
        return Ok(Cow::Borrowed(s));
    }

    let mut out = String::with_capacity(s.len());
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        match bytes[i] {
            b'&' => {
                let Some(rel_semi) = s[i + 1..].find(';') else {
                    return Err(IoError::Xml(
                        "unterminated entity reference in XML attribute".to_string(),
                    ));
                };
                let ent = &s[i + 1..i + 1 + rel_semi];
                if let Some(num_res) = try_parse_xml_numeric_char_ref(ent) {
                    if let Some(ch) = num_res? {
                        out.push(ch);
                    }
                } else if let Some(resolved) = resolve_predefined_entity(ent) {
                    out.push_str(resolved);
                } else {
                    return Err(IoError::Xml(format!(
                        "unrecognized XML entity &{ent}; in attribute"
                    )));
                }
                i += rel_semi + 2;
            }
            b'\r' => {
                out.push(' ');
                if i + 1 < bytes.len() && bytes[i + 1] == b'\n' {
                    i += 2;
                } else {
                    i += 1;
                }
            }
            b'\n' | b'\t' => {
                out.push(' ');
                i += 1;
            }
            _ => {
                let Some(ch) = s[i..].chars().next() else {
                    break;
                };
                if is_valid_xml10_char(ch) {
                    out.push(ch);
                }
                i += ch.len_utf8();
            }
        }
    }
    Ok(Cow::Owned(out))
}

/// Strips raw illegal XML 1.0 characters and illegal numeric character references (`&#x0;`, `&#0;`,
/// `&#xFFFE;`, etc.) from a preserved raw UTF-8 XML buffer (`<extLst>` or untouched `.xml`/`.rels`
/// parts), returning `Cow::Borrowed(raw)` byte-for-byte when the input is already valid XML 1.0.
pub fn sanitize_raw_xml10_bytes(raw: &[u8]) -> Cow<'_, [u8]> {
    let Ok(s) = std::str::from_utf8(raw) else {
        return Cow::Borrowed(raw);
    };
    let has_raw_illegal = !s.chars().all(is_valid_xml10_char);
    let has_illegal_num_ref = !has_raw_illegal && raw_str_has_illegal_xml10_num_ref(s);
    if !has_raw_illegal && !has_illegal_num_ref {
        return Cow::Borrowed(raw);
    }

    let mut out = String::with_capacity(s.len());
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'&' && bytes.get(i + 1) == Some(&b'#') {
            if let Some(rel_semi) = s[i + 1..].find(';') {
                let ent = &s[i + 1..i + 1 + rel_semi];
                if matches!(try_parse_xml_numeric_char_ref(ent), Some(Ok(None))) {
                    i += rel_semi + 2;
                    continue;
                }
            }
        }
        let Some(ch) = s[i..].chars().next() else {
            break;
        };
        if is_valid_xml10_char(ch) {
            out.push(ch);
        }
        i += ch.len_utf8();
    }
    Cow::Owned(out.into_bytes())
}

fn raw_str_has_illegal_xml10_num_ref(s: &str) -> bool {
    let mut rest = s;
    while let Some(pos) = rest.find("&#") {
        let after_amp = &rest[pos + 1..];
        if let Some(semi) = after_amp.find(';') {
            if matches!(
                try_parse_xml_numeric_char_ref(&after_amp[..semi]),
                Some(Ok(None))
            ) {
                return true;
            }
            rest = &after_amp[semi + 1..];
        } else {
            break;
        }
    }
    false
}

/// Extracts a normalized attribute value matching `key` verbatim (e.g. `"r:id"`).
pub fn attr_exact(e: &BytesStart<'_>, key: &str) -> Result<Option<String>, IoError> {
    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        if attr.key.as_ref() == key {
            let val = decode_attr_xml10_lenient(&attr)?;
            return Ok(Some(val.into_owned()));
        }
    }
    Ok(None)
}

/// Extracts a normalized attribute value matching `local_key` (ignoring namespace prefix).
pub fn attr_local(e: &BytesStart<'_>, local_key: &str) -> Result<Option<String>, IoError> {
    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        if attr.key.local_name().as_ref() == local_key {
            let val = decode_attr_xml10_lenient(&attr)?;
            return Ok(Some(val.into_owned()));
        }
    }
    Ok(None)
}

/// Parses an OpenXML `ST_Boolean` attribute (`"1"` / `"true"` -> `true`, `"0"` / `"false"` -> `false`).
#[inline]
pub fn parse_xml_bool(val: &str) -> bool {
    let t = val.trim();
    t == "1" || t.eq_ignore_ascii_case("true") || t.eq_ignore_ascii_case("on")
}

/// Parses an OpenXML boolean toggle tag like `<b/>` (default `true`) vs `<b val="0"/>` (`false`).
pub fn parse_toggle_tag_bool(e: &BytesStart<'_>) -> Result<bool, IoError> {
    match attr_local(e, "val")? {
        None => Ok(true),
        Some(v) => Ok(parse_xml_bool(&v)),
    }
}

/// Appends a resolved `Event::GeneralRef` (`&amp;`, `&lt;`, `&#10;`, `&#x000A;`) into `out`,
/// silently skipping numeric character references to codepoints disallowed by XML 1.0 (`&#x0;`, etc.).
pub fn push_general_ref(r: &BytesRef<'_>, out: &mut String) -> Result<(), IoError> {
    push_entity(r.as_ref(), out)
}

/// Appends what the entity `name` (without `&` and `;`) stands for.
pub fn push_entity(name: &str, out: &mut String) -> Result<(), IoError> {
    if let Some(num_res) = try_parse_xml_numeric_char_ref(name) {
        if let Some(ch) = num_res? {
            out.push(ch);
        }
        return Ok(());
    }
    if let Some(resolved) = resolve_predefined_entity(name) {
        out.push_str(resolved);
        return Ok(());
    }
    Err(IoError::Xml(format!("unrecognized XML entity &{name};")))
}

/// Reads the full text content of an already-opened element `<tag>...</tag>` into a reusable
/// caller-owned `out` buffer (clearing `out` first) using a reusable `buf` scratch vector,
/// avoiding per-cell heap allocations on hot `<v>` and `<t>` tags.
pub fn read_element_text_into<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    buf: &mut Vec<u8>,
    out: &mut String,
) -> Result<(), IoError> {
    let end_name = start.name();
    let mut depth = 1usize;
    out.clear();

    loop {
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
                    if depth == 0 {
                        break;
                    }
                }
            }
            Event::Text(t) => {
                let s = t.xml10_content();
                if s.chars().all(is_valid_xml10_char) {
                    out.push_str(&s);
                } else {
                    out.extend(s.chars().filter(|&ch| is_valid_xml10_char(ch)));
                }
            }
            Event::CData(c) => {
                let s = c.xml10_content();
                if s.chars().all(is_valid_xml10_char) {
                    out.push_str(&s);
                } else {
                    out.extend(s.chars().filter(|&ch| is_valid_xml10_char(ch)));
                }
            }
            Event::GeneralRef(r) => {
                push_general_ref(&r, out)?;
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

/// Reads the full text content of an already-opened element `<tag>...</tag>` (handling
/// `Event::Text`, `Event::CData`, and `Event::GeneralRef` in `quick-xml 0.43`) up to its matching
/// closing tag.
pub fn read_element_text<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
) -> Result<String, IoError> {
    let mut buf = Vec::new();
    let mut out = String::new();
    read_element_text_into(reader, start, &mut buf, &mut out)?;
    Ok(out)
}

/// Extracts all `xmlns:<prefix>="<uri>"` declarations from `e`, appending `(prefix, uri)` into `out`.
pub fn extract_xmlns_bindings(
    e: &BytesStart<'_>,
    out: &mut Vec<(String, String)>,
) -> Result<(), IoError> {
    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        let key = attr.key.as_ref();
        if let Some(prefix) = key.strip_prefix("xmlns:") {
            if !prefix.is_empty() {
                let val = decode_attr_xml10_lenient(&attr)?;
                out.push((prefix.to_string(), val.into_owned()));
            }
        }
    }
    Ok(())
}

/// Captures `<tag ...>...</tag>` and hoists any needed `xmlns:<prefix>` declarations from
/// `ancestor_ns` (such as `<workbook>` or `<worksheet>` root tags) directly onto `<tag>` so
/// `<extLst>` remains 100% self-contained and W3C XML Namespace valid across round-trips.
pub fn capture_raw_element_with_ns<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    is_empty: bool,
    ancestor_ns: &[(String, String)],
) -> Result<Vec<u8>, IoError> {
    let mut raw_writer = Writer::new(Vec::new());
    if is_empty {
        raw_writer
            .write_event(Event::Empty(start.borrow()))
            .map_err(|e| IoError::Xml(e.to_string()))?;
        let captured = raw_writer.into_inner();
        let clean = sanitize_raw_xml10_bytes(&captured);
        return ensure_ext_lst_namespaces(&clean, ancestor_ns, &[]);
    }

    raw_writer
        .write_event(Event::Start(start.borrow()))
        .map_err(|e| IoError::Xml(e.to_string()))?;

    let target_name = start.name();
    let mut depth = 1usize;
    let mut buf = Vec::new();

    loop {
        buf.clear();
        let ev = reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;
        match &ev {
            Event::Start(e) => {
                if e.name() == target_name {
                    depth += 1;
                }
                raw_writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::End(e) => {
                raw_writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
                if e.name() == target_name {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                }
            }
            Event::Eof => {
                return Err(IoError::Xml(format!(
                    "unexpected EOF while capturing raw <{}>",
                    target_name.as_ref()
                )));
            }
            _ => {
                raw_writer
                    .write_event(ev.borrow())
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
        }
    }

    let captured = raw_writer.into_inner();
    let clean = sanitize_raw_xml10_bytes(&captured);
    ensure_ext_lst_namespaces(&clean, ancestor_ns, &[])
}

/// Ensures every namespace prefix referenced inside `raw_ext_lst` (on element QNames, attribute
/// QNames, and `Ignorable`/`Requires`/`MustUnderstand`/`ProcessContent` prefix-list attributes)
/// is declared in scope (either via `already_declared_on_parent` or inside `raw_ext_lst` itself),
/// injecting any missing `xmlns:<prefix>="<uri>"` declarations onto the root `<extLst>` element.
pub fn ensure_ext_lst_namespaces(
    raw_ext_lst: &[u8],
    available_ancestor_ns: &[(String, String)],
    already_declared_on_parent: &[&str],
) -> Result<Vec<u8>, IoError> {
    let mut reader = Reader::from_reader(raw_ext_lst);
    reader.config_mut().trim_text(false);

    let mut scope_stack: Vec<Vec<String>> = vec![
        already_declared_on_parent
            .iter()
            .map(|s| (*s).to_string())
            .collect(),
    ];
    let mut missing_prefixes: Vec<String> = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        let ev = reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;
        match ev {
            Event::Start(e) => {
                let mut local_decls = Vec::new();
                collect_local_xmlns_prefixes(&e, &mut local_decls)?;
                scope_stack.push(local_decls);
                record_missing_prefixes_on_tag(&e, &scope_stack, &mut missing_prefixes)?;
            }
            Event::Empty(e) => {
                let mut local_decls = Vec::new();
                collect_local_xmlns_prefixes(&e, &mut local_decls)?;
                scope_stack.push(local_decls);
                record_missing_prefixes_on_tag(&e, &scope_stack, &mut missing_prefixes)?;
                scope_stack.pop();
            }
            Event::End(_) => {
                if scope_stack.len() > 1 {
                    scope_stack.pop();
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    if missing_prefixes.is_empty() {
        return Ok(raw_ext_lst.to_vec());
    }

    let mut reader2 = Reader::from_reader(raw_ext_lst);
    reader2.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(
        raw_ext_lst.len() + missing_prefixes.len() * 72,
    ));
    let mut patched_root = false;

    loop {
        buf.clear();
        let ev = reader2
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?;
        match &ev {
            Event::Start(e) if !patched_root => {
                patched_root = true;
                let mut root = e.to_owned();
                append_missing_xmlns_attrs(&mut root, &missing_prefixes, available_ancestor_ns);
                writer
                    .write_event(Event::Start(root))
                    .map_err(|err| IoError::Xml(err.to_string()))?;
            }
            Event::Empty(e) if !patched_root => {
                patched_root = true;
                let mut root = e.to_owned();
                append_missing_xmlns_attrs(&mut root, &missing_prefixes, available_ancestor_ns);
                writer
                    .write_event(Event::Empty(root))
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

fn collect_local_xmlns_prefixes(
    e: &BytesStart<'_>,
    out: &mut Vec<String>,
) -> Result<(), IoError> {
    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        if let Some(p) = attr.key.as_ref().strip_prefix("xmlns:") {
            if !p.is_empty() {
                out.push(p.to_string());
            }
        }
    }
    Ok(())
}

fn is_prefix_declared(prefix: &str, scope_stack: &[Vec<String>]) -> bool {
    if prefix.is_empty() || prefix == "xml" || prefix == "xmlns" {
        return true;
    }
    scope_stack
        .iter()
        .any(|frame| frame.iter().any(|p| p == prefix))
}

fn push_unique_missing(prefix: &str, scope_stack: &[Vec<String>], missing: &mut Vec<String>) {
    if !is_prefix_declared(prefix, scope_stack) && !missing.iter().any(|m| m == prefix) {
        missing.push(prefix.to_string());
    }
}

fn record_missing_prefixes_on_tag(
    e: &BytesStart<'_>,
    scope_stack: &[Vec<String>],
    missing: &mut Vec<String>,
) -> Result<(), IoError> {
    if let Some((elem_prefix, _)) = e.name().as_ref().split_once(':') {
        push_unique_missing(elem_prefix, scope_stack, missing);
    }

    for attr_res in e.attributes().with_checks(false) {
        let attr = attr_res.map_err(|err| IoError::Xml(err.to_string()))?;
        let key = attr.key.as_ref();
        if key == "xmlns" || key.starts_with("xmlns:") {
            continue;
        }
        let attr_prefix_opt = key.split_once(':').map(|(p, _)| p);
        if let Some(attr_prefix) = attr_prefix_opt {
            push_unique_missing(attr_prefix, scope_stack, missing);
        }
        let local = attr.key.local_name();
        if matches!(
            local.as_ref(),
            "Ignorable" | "Requires" | "MustUnderstand" | "ProcessContent"
        ) {
            let val = decode_attr_xml10_lenient(&attr)?;
            for tok in val.split_whitespace() {
                let p = tok.split(':').next().unwrap_or("");
                push_unique_missing(p, scope_stack, missing);
            }
        } else if attr_prefix_opt == Some("xsi") && local.as_ref() == "type" {
            let val = decode_attr_xml10_lenient(&attr)?;
            if let Some((qname_prefix, _)) = val.trim().split_once(':') {
                push_unique_missing(qname_prefix, scope_stack, missing);
            }
        }
    }
    Ok(())
}

fn append_missing_xmlns_attrs(
    root: &mut BytesStart<'_>,
    missing_prefixes: &[String],
    available_ancestor_ns: &[(String, String)],
) {
    for prefix in missing_prefixes {
        let uri = available_ancestor_ns
            .iter()
            .rev()
            .find(|(p, _)| p == prefix)
            .map(|(_, u)| u.clone())
            .unwrap_or_else(|| known_openxml_ext_namespace_uri(prefix));
        let attr_name = format!("xmlns:{prefix}");
        root.push_attribute((attr_name.as_str(), uri.as_str()));
    }
}

fn known_openxml_ext_namespace_uri(prefix: &str) -> String {
    let std_uri = match prefix {
        "r" => "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "mc" => "http://schemas.openxmlformats.org/markup-compatibility/2006",
        "xsi" => "http://www.w3.org/2001/XMLSchema-instance",
        "x" => "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "a" => "http://schemas.openxmlformats.org/drawingml/2006/main",
        "c" => "http://schemas.openxmlformats.org/drawingml/2006/chart",
        "xdr" => "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "v" => "urn:schemas-microsoft-com:vml",
        "o" => "urn:schemas-microsoft-com:office:office",
        "x14" => "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        "x14ac" => "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
        "xm" => "http://schemas.microsoft.com/office/excel/2006/main",
        "x15" => "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
        "x15ac" => "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac",
        "x16" => "http://schemas.microsoft.com/office/spreadsheetml/2014/main",
        "x16r2" => "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main",
        "x16r3" => "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main",
        "xr" => "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
        "xr2" => "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
        "xr3" => "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
        "xr6" => "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6",
        "xr10" => "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10",
        "xr16" => "http://schemas.microsoft.com/office/spreadsheetml/2017/revision16",
        "xda" => "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray",
        "xlrd" => "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata",
        "xlrd2" => "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2",
        "xcalcf" => "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures",
        "xlPr" => "http://schemas.microsoft.com/office/spreadsheetml/2016/01/main",
        _ => return format!("urn:schemas-microsoft-com:office:spreadsheetml:ext:{prefix}"),
    };
    std_uri.to_string()
}

/// Skips the remainder of an opened element `<tag>...</tag>` using a caller-owned scratch buffer.
pub fn skip_element_with_buf<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    buf: &mut Vec<u8>,
) -> Result<(), IoError> {
    buf.clear();
    reader
        .read_to_end_into(start.name(), buf)
        .map_err(|e| IoError::Xml(e.to_string()))?;
    Ok(())
}

/// Skips the remainder of an opened element `<tag>...</tag>`.
pub fn skip_element<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
) -> Result<(), IoError> {
    let mut buf = Vec::new();
    skip_element_with_buf(reader, start, &mut buf)
}

/// Unescapes OpenXML `ST_Xstring` `_xHHHH_` hexadecimal escapes (ECMA-376 Part 1 §22.9.2.19),
/// e.g. `"_x000D_\n"` -> `"\r\n"`, `"_x005F_x000D_"` -> `"_x000D_"`.
pub fn unescape_openxml_xstring(s: &str) -> Cow<'_, str> {
    if !s.contains("_x") && !s.contains("_X") {
        return Cow::Borrowed(s);
    }

    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len());
    let mut i = 0usize;

    while i < bytes.len() {
        if i + 7 <= bytes.len()
            && bytes[i] == b'_'
            && matches!(bytes[i + 1], b'x' | b'X')
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            if let Ok(code) = u32::from_str_radix(&s[i + 2..i + 6], 16) {
                if let Some(ch) = char::from_u32(code) {
                    out.push(ch);
                    i += 7;
                    continue;
                }
            }
        }
        let Some(ch) = s[i..].chars().next() else {
            break;
        };
        out.push(ch);
        i += ch.len_utf8();
    }

    Cow::Owned(out)
}

/// Escapes control characters disallowed in XML 1.0 (`0x00..=0x1F` except `\t` and `\n`, plus `\r`
/// and literal `_xHHHH_` sequences) using OpenXML `ST_Xstring` `_xHHHH_` notation.
pub fn escape_openxml_xstring(s: &str) -> Cow<'_, str> {
    let bytes = s.as_bytes();
    // Every character to escape is a control character, or starts with 0xEF in UTF-8, or follows `_`.
    if bytes.iter().all(|&b| b >= 0x20 && b != b'_' && b != 0xef) {
        return Cow::Borrowed(s);
    }
    let needs_escape = s.chars().any(|ch| {
        let code = ch as u32;
        (code < 0x20 && ch != '\t' && ch != '\n') || ch == '\u{FFFE}' || ch == '\u{FFFF}'
    }) || has_literal_xstring_pattern(bytes);

    if !needs_escape {
        return Cow::Borrowed(s);
    }

    let mut out = String::with_capacity(s.len() + 8);
    let mut i = 0usize;
    while i < bytes.len() {
        if i + 7 <= bytes.len()
            && bytes[i] == b'_'
            && matches!(bytes[i + 1], b'x' | b'X')
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            // Escape the leading `_` as `_x005F_` so literal `_x000D_` round-trips unchanged!
            out.push_str("_x005F_");
            i += 1;
            continue;
        }
        let Some(ch) = s[i..].chars().next() else {
            break;
        };
        let code = ch as u32;
        if (code < 0x20 && ch != '\t' && ch != '\n') || ch == '\u{FFFE}' || ch == '\u{FFFF}' {
            out.push_str(&format!("_x{code:04X}_"));
        } else {
            out.push(ch);
        }
        i += ch.len_utf8();
    }

    Cow::Owned(out)
}

fn has_literal_xstring_pattern(bytes: &[u8]) -> bool {
    let mut i = 0usize;
    while i + 7 <= bytes.len() {
        if bytes[i] == b'_'
            && matches!(bytes[i + 1], b'x' | b'X')
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            return true;
        }
        i += 1;
    }
    false
}

/// Returns `true` if `<t>` requires `xml:space="preserve"` so leading/trailing spaces or newlines
/// are never stripped by Excel or XML parsers.
#[inline]
pub fn needs_xml_space_preserve(s: &str) -> bool {
    s.starts_with(|c: char| c.is_whitespace())
        || s.ends_with(|c: char| c.is_whitespace())
        || s.bytes().any(|b| matches!(b, b'\n' | b'\r' | b'\t'))
        || s.as_bytes().windows(2).any(|pair| pair == b"  ")
}
