//! Reads the ordinary cells and shared strings of a part straight from its text.
//!
//! Nearly every cell of a real file looks like `<c r="B7" s="3" t="s"><f>A7*2</f><v>14</v></c>`.
//! Asking the XML reader for each tag, copying it and scanning its attributes takes most of the time
//! of opening a file, so these functions read that shape directly from the buffered bytes. Anything
//! else (other attributes, rich text, comments, a cell cut by the end of the buffer, malformed text)
//! is left where it is for the XML reader, which stays the only place that decides what it means.
//! Files written with the Open XML SDK put a namespace prefix on every tag (`<x:c r="B7">`); a run of
//! cells or strings is read with the prefix of its first tag.

use std::borrow::Cow;
use std::io::BufRead;

use quick_xml::Reader;
use rspreadsheet_model::{CellValue, EXCEL_MAX_COLS, StyleId, Workbook};

use super::reader::{
    CellTypeAttr, InternedSharedString, ParsedCellFormula, ParsedRowCell, parse_ascii_u32,
    parse_ascii_usize, parse_fast_a1_col, parse_v_number,
};
use super::xml_util::{parse_xml_bool, unescape_openxml_xstring};
use crate::IoError;

/// Reads the plain cells that follow, up to the first one that is not plain. The reader must stand
/// right after a tag, where its next event starts with the next byte.
pub(super) fn take_plain_cells<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    sst: &[InternedSharedString],
    xf_to_style_id: &[StyleId],
    next_auto_col: &mut u32,
    row_cells: &mut Vec<ParsedRowCell>,
) -> Result<(), IoError> {
    let source = reader.get_mut();
    let bytes = source
        .fill_buf()
        .map_err(|e| IoError::Xml(quick_xml::Error::from(e).to_string()))?;
    let ns = namespace_prefix(bytes);
    let mut rest = bytes;
    while let Some(after) = plain_cell(rest, ns, wb, sst, xf_to_style_id, next_auto_col, row_cells)? {
        rest = after;
    }
    let used = bytes.len() - rest.len();
    source.consume(used);
    Ok(())
}

/// Reads up to `limit` shared strings of the form `<si><t>text</t></si>`, under the same condition
/// on the reader, and returns how many there were.
pub(super) fn take_plain_shared_strings<R: BufRead>(
    reader: &mut Reader<R>,
    wb: &mut Workbook,
    limit: usize,
    sst: &mut Vec<InternedSharedString>,
) -> Result<usize, IoError> {
    let source = reader.get_mut();
    let bytes = source
        .fill_buf()
        .map_err(|e| IoError::Xml(quick_xml::Error::from(e).to_string()))?;
    let ns = namespace_prefix(bytes);
    let mut rest = bytes;
    let mut count = 0;
    while count < limit {
        let Some((text, after)) = plain_shared_string(rest, ns) else {
            break;
        };
        let sid = wb
            .strings
            .try_intern(&unescape_openxml_xstring(&text))
            .map_err(|e| IoError::Model(e.to_string()))?;
        sst.push(InternedSharedString { sid, runs: None });
        rest = after;
        count += 1;
    }
    let used = bytes.len() - rest.len();
    source.consume(used);
    Ok(count)
}

/// The prefix of the first tag with its colon (`x:`), empty when the tag has none.
fn namespace_prefix(bytes: &[u8]) -> &[u8] {
    let name = bytes.strip_prefix(b"<").unwrap_or_default();
    match name.iter().position(|b| !b.is_ascii_alphanumeric()) {
        Some(end) if name[end] == b':' => &name[..=end],
        _ => b"",
    }
}

/// What follows `lead`, the prefix and `name`: `<x:v>` is `("<", "x:", "v>")`. Runs four times a cell;
/// the size-optimized WASM build would call it, `strip_prefix` and `memcmp` each time.
#[inline(always)]
fn strip_tag<'a>(bytes: &'a [u8], lead: &[u8], ns: &[u8], name: &[u8]) -> Option<&'a [u8]> {
    let mut at = 0;
    for part in [lead, ns, name] {
        for b in part {
            if bytes.get(at) != Some(b) {
                return None;
            }
            at += 1;
        }
    }
    bytes.get(at..)
}

fn plain_shared_string<'a>(bytes: &'a [u8], ns: &[u8]) -> Option<(Cow<'a, str>, &'a [u8])> {
    let rest = strip_tag(strip_tag(bytes, b"<", ns, b"si>")?, b"<", ns, b"t")?;
    let rest = rest
        .strip_prefix(b">")
        .or_else(|| rest.strip_prefix(b" xml:space=\"preserve\">"))?;
    let (text, rest) = plain_text(rest)?;
    let rest = strip_tag(rest, b"</", ns, b"t>")?;
    Some((text, strip_tag(rest, b"</", ns, b"si>")?))
}

/// Text up to the next tag, with the five named entities resolved. `None` when it needs the XML
/// reader: another entity, a line end to normalize, a character XML 1.0 does not allow, invalid
/// UTF-8, or no tag in sight.
fn plain_text(bytes: &[u8]) -> Option<(Cow<'_, str>, &[u8])> {
    let mut entities = false;
    let mut end = None;
    for (i, &b) in bytes.iter().enumerate() {
        match b {
            b'<' => {
                end = Some(i);
                break;
            }
            b'&' => entities = true,
            // U+FFFE and U+FFFF
            0xef if matches!(bytes.get(i + 1..i + 3), Some([0xbf, 0xbe | 0xbf])) => return None,
            b'\t' | b'\n' | 0x20.. => {}
            _ => return None,
        }
    }
    let (text, rest) = bytes.split_at(end?);
    let text = std::str::from_utf8(text).ok()?;
    if !entities {
        return Some((Cow::Borrowed(text), rest));
    }
    let mut out = String::with_capacity(text.len());
    let mut left = text;
    while let Some((before, after)) = left.split_once('&') {
        out.push_str(before);
        let (name, after) = after.split_once(';')?;
        out.push(match name {
            "amp" => '&',
            "lt" => '<',
            "gt" => '>',
            "quot" => '"',
            "apos" => '\'',
            _ => return None,
        });
        left = after;
    }
    out.push_str(left);
    Some((Cow::Owned(out), rest))
}

/// Reads one plain cell into `row_cells` and returns what follows it, or `None` with nothing changed.
fn plain_cell<'a>(
    bytes: &'a [u8],
    ns: &[u8],
    wb: &mut Workbook,
    sst: &[InternedSharedString],
    xf_to_style_id: &[StyleId],
    next_auto_col: &mut u32,
    row_cells: &mut Vec<ParsedRowCell>,
) -> Result<Option<&'a [u8]>, IoError> {
    let Some(tag) = plain_cell_tag(bytes, ns, xf_to_style_id) else {
        return Ok(None);
    };
    let v_col = tag.v_col.unwrap_or(*next_auto_col);
    if v_col >= EXCEL_MAX_COLS {
        return Ok(None);
    }
    let mut cell = ParsedRowCell {
        v_col,
        style: tag.style,
        value: CellValue::Empty,
        had_cached_value: false,
        rich_runs: None,
        formula: None,
        is_xldapr_cm: false,
        non_xldapr_cm: None,
        vm: None,
    };
    let mut rest = tag.rest;
    if !tag.is_empty {
        if strip_tag(rest, b"<", ns, b"f").is_some() {
            let Some((formula, after)) = plain_formula(rest, ns) else {
                return Ok(None);
            };
            cell.formula = Some(formula);
            rest = after;
        }
        if let Some(value) = strip_tag(rest, b"<", ns, b"v>") {
            let Some((text, after)) = plain_text(value) else {
                return Ok(None);
            };
            let Some(after) = strip_tag(after, b"</", ns, b"v>") else {
                return Ok(None);
            };
            match tag.cell_type {
                CellTypeAttr::SharedString => {
                    let Some(entry) = parse_ascii_usize(text.as_bytes()).and_then(|i| sst.get(i))
                    else {
                        return Ok(None);
                    };
                    cell.value = CellValue::Text(entry.sid);
                    cell.rich_runs = entry.runs.clone();
                }
                CellTypeAttr::Number | CellTypeAttr::None => {
                    let Some(number) = parse_v_number(&text) else {
                        return Ok(None);
                    };
                    cell.value = CellValue::from_f64(number);
                }
                CellTypeAttr::Bool if !text.trim().is_empty() => {
                    cell.value = CellValue::Bool(parse_xml_bool(&text));
                }
                CellTypeAttr::Str if strip_tag(after, b"</", ns, b"c>").is_some() => {
                    let sid = wb
                        .strings
                        .try_intern(&unescape_openxml_xstring(&text))
                        .map_err(|e| IoError::Model(e.to_string()))?;
                    cell.value = CellValue::Text(sid);
                }
                _ => return Ok(None),
            }
            cell.had_cached_value = true;
            rest = after;
        }
        let Some(after) = strip_tag(rest, b"</", ns, b"c>") else {
            return Ok(None);
        };
        rest = after;
    }
    *next_auto_col = v_col + 1;
    row_cells.push(cell);
    Ok(Some(rest))
}

struct PlainCellTag<'a> {
    v_col: Option<u32>,
    style: StyleId,
    cell_type: CellTypeAttr,
    is_empty: bool,
    rest: &'a [u8],
}

fn plain_cell_tag<'a>(
    bytes: &'a [u8],
    ns: &[u8],
    xf_to_style_id: &[StyleId],
) -> Option<PlainCellTag<'a>> {
    let mut rest = strip_tag(bytes, b"<", ns, b"c")?;
    let default_style = xf_to_style_id.first().copied().unwrap_or(StyleId::DEFAULT);
    let mut tag = PlainCellTag {
        v_col: None,
        style: default_style,
        cell_type: CellTypeAttr::None,
        is_empty: false,
        rest,
    };
    loop {
        match *rest {
            [b' ', name, b'=', b'"', ref after @ ..] => {
                let end = after.iter().position(|&b| b == b'"')?;
                let value = &after[..end];
                match name {
                    b'r' => tag.v_col = Some(parse_fast_a1_col(value)?),
                    b's' => {
                        tag.style = xf_to_style_id
                            .get(parse_ascii_usize(value)?)
                            .copied()
                            .unwrap_or(default_style);
                    }
                    b't' => {
                        tag.cell_type = match value {
                            b"s" => CellTypeAttr::SharedString,
                            b"str" => CellTypeAttr::Str,
                            b"b" => CellTypeAttr::Bool,
                            b"n" => CellTypeAttr::Number,
                            _ => return None,
                        };
                    }
                    _ => return None,
                }
                rest = &after[end + 1..];
            }
            [b'>', ref after @ ..] => {
                tag.rest = after;
                return Some(tag);
            }
            [b'/', b'>', ref after @ ..] => {
                tag.is_empty = true;
                tag.rest = after;
                return Some(tag);
            }
            _ => return None,
        }
    }
}

/// `<f>text</f>`, or `<f t="shared" si="4"/>` for a cell that repeats a shared formula.
fn plain_formula<'a>(bytes: &'a [u8], ns: &[u8]) -> Option<(ParsedCellFormula, &'a [u8])> {
    if let Some(shared) = strip_tag(bytes, b"<", ns, b"f t=\"shared\" si=\"") {
        let end = shared.iter().position(|&b| b == b'"')?;
        let si = parse_ascii_u32(&shared[..end])?;
        let rest = shared[end..].strip_prefix(b"\"/>")?;
        return Some((ParsedCellFormula::SharedSlave { si }, rest));
    }
    let (text, rest) = plain_text(strip_tag(bytes, b"<", ns, b"f>")?)?;
    let rest = strip_tag(rest, b"</", ns, b"f>")?;
    if text.trim().is_empty() {
        return None;
    }
    let formula = ParsedCellFormula::Normal {
        raw_xml: text.into_owned(),
        array_ref: None,
        is_array_tag: false,
    };
    Some((formula, rest))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn plain_text_leaves_what_needs_the_xml_reader() {
        let text = |xml: &str| plain_text(xml.as_bytes()).map(|(t, rest)| (t.into_owned(), rest.len()));
        assert_eq!(text("a &lt;b&gt; &quot;c&quot; &amp;&apos;<"), Some(("a <b> \"c\" &'".into(), 1)));
        assert_eq!(text("Nhỏ，\u{FFFD}\t\n</v>"), Some(("Nhỏ，\u{FFFD}\t\n".into(), 4)));
        assert_eq!(text("<"), Some((String::new(), 1)));
        for other in ["no end", "&#10;<", "&nbsp;<", "& <", "a\rb<", "\u{1}<", "\u{FFFE}<", "\u{FFFF}<"] {
            assert_eq!(text(other), None, "{other:?}");
        }
        assert!(plain_text(b"\xff<").is_none());
    }
}
