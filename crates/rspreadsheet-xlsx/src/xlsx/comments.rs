//! Cell notes: `xl/comments*.xml` plus the VML drawing Excel needs to display them.
//!
//! A sheet whose notes did not change keeps its original parts byte for byte. Otherwise both parts
//! are written again; other shapes in the VML drawing, such as form buttons, are kept.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;

use quick_xml::events::Event;
use quick_xml::reader::Reader;
use rspreadsheet_model::{CellComment, SheetStore, col_index_to_letters, parse_a1_cell};

use crate::xlsx::metadata::{OpcRelationship, resolve_opc_target};
use crate::xlsx::reader::parse_string_item;
use crate::xlsx::styles::ColorPalette;
use crate::xlsx::xml_util::{attr_local, escape_openxml_xstring, read_element_text, skip_element};
use crate::IoError;

pub(super) const REL_TYPE_VML_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const REL_TYPE_COMMENTS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const REL_TYPE_COMMENTS_STRICT: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/comments";
const REL_TYPE_THREADED_COMMENTS: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
pub(super) const CT_COMMENTS: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
pub(super) const CT_VML_DRAWING: &str =
    "application/vnd.openxmlformats-officedocument.vmlDrawing";

/// Notes by visual `(row, col)`.
pub(super) type SheetComments = BTreeMap<(u32, u32), CellComment>;

fn is_comments_rel(rel: &OpcRelationship) -> bool {
    rel.rel_type == REL_TYPE_COMMENTS || rel.rel_type == REL_TYPE_COMMENTS_STRICT
}

/// Reads the notes linked from a worksheet; `part` looks up a package part by path.
pub(super) fn read_sheet_comments<'a>(
    sheet_dir: &str,
    sheet_rels: &[OpcRelationship],
    part: impl Fn(&str) -> Option<&'a [u8]>,
) -> Result<SheetComments, IoError> {
    let raw = sheet_rels
        .iter()
        .find(|r| is_comments_rel(r))
        .and_then(|r| part(&resolve_opc_target(sheet_dir, &r.target)));
    raw.map_or_else(|| Ok(SheetComments::new()), parse_comments_xml)
}

fn parse_comments_xml(bytes: &[u8]) -> Result<SheetComments, IoError> {
    let palette = ColorPalette::default();
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);
    let mut authors = Vec::new();
    let mut comments = SheetComments::new();
    let mut current: Option<((u32, u32), String)> = None;
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| IoError::Xml(e.to_string()))?
        {
            Event::Start(e) => match e.local_name().as_ref() {
                "comments" | "authors" | "commentList" => {}
                "author" => authors.push(read_element_text(&mut reader, &e)?),
                "comment" => {
                    let at = attr_local(&e, "ref")?
                        .and_then(|r| parse_a1_cell(&r))
                        .map(|(row, col, _, _)| (row, col));
                    let author = attr_local(&e, "authorId")?
                        .and_then(|id| id.trim().parse::<usize>().ok())
                        .and_then(|id| authors.get(id).cloned())
                        .unwrap_or_default();
                    current = at.map(|at| (at, author));
                }
                "text" => {
                    let item = parse_string_item(&mut reader, &palette, "text")?;
                    if let Some((at, author)) = current.take() {
                        comments.insert(
                            at,
                            CellComment {
                                author,
                                text: item.plain,
                                resolved: false,
                            },
                        );
                    }
                }
                _ => skip_element(&mut reader, &e)?,
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(comments)
}

/// Package changes needed to store the notes of one worksheet.
#[derive(Default)]
pub(super) struct CommentParts {
    /// Relationships of the worksheet when they differ from the preserved ones.
    pub rels: Option<Vec<OpcRelationship>>,
    /// Parts to write as `(path, content)`.
    pub written: Vec<(String, Vec<u8>)>,
    /// Preserved parts that must not be copied to the output.
    pub removed: Vec<String>,
}

/// Works out how to store the notes of `sheet`. `taken` holds the lowercase paths in use.
pub(super) fn plan_sheet_comments<'a>(
    sheet: &SheetStore,
    sheet_dir: &str,
    sheet_rels: &[OpcRelationship],
    part: impl Fn(&str) -> Option<&'a [u8]>,
    taken: &mut HashSet<String>,
) -> Result<CommentParts, IoError> {
    // One by one: collecting them would bring a sort of its own into the program.
    let mut live = SheetComments::new();
    for (row, col, comment) in sheet.iter_comments() {
        if let (Some(row), Some(col)) = (sheet.rows.index_of(row), sheet.cols.index_of(col)) {
            live.insert((row, col), comment.clone());
        }
    }
    if live == read_sheet_comments(sheet_dir, sheet_rels, &part)? {
        return Ok(CommentParts::default());
    }

    let mut plan = CommentParts::default();
    let mut rels = Vec::with_capacity(sheet_rels.len() + 2);
    let mut comments_path = None;
    let mut vml: Option<(String, &[u8])> = None;
    for rel in sheet_rels {
        let path = resolve_opc_target(sheet_dir, &rel.target);
        if is_comments_rel(rel) {
            comments_path = Some(path);
        } else if rel.rel_type == REL_TYPE_THREADED_COMMENTS {
            // Replies refer to cells by address and would end up on the wrong ones.
            plan.removed.push(path);
        } else if rel.rel_type == REL_TYPE_VML_DRAWING && vml.is_none() {
            vml = Some((path.clone(), part(&path).unwrap_or_default()));
        } else {
            rels.push(rel.clone());
        }
    }

    let kept_shapes = vml
        .as_ref()
        .and_then(|(_, raw)| std::str::from_utf8(raw).ok())
        .map(remove_note_shapes);
    if live.is_empty() {
        plan.removed.extend(comments_path);
    } else {
        let path = comments_path
            .unwrap_or_else(|| free_path(taken, |n| format!("xl/comments{n}.xml")));
        add_rel(&mut rels, REL_TYPE_COMMENTS, &path);
        plan.written.push((path, comments_xml(&live)));
    }

    let has_other_shapes = kept_shapes
        .as_deref()
        .is_some_and(|xml| xml.contains("<v:shape "));
    if live.is_empty() && !has_other_shapes {
        plan.removed.extend(vml.map(|(path, _)| path));
    } else {
        let path = vml.map_or_else(
            || free_path(taken, |n| format!("xl/drawings/vmlDrawing{n}.vml")),
            |(path, _)| path,
        );
        add_rel(&mut rels, REL_TYPE_VML_DRAWING, &path);
        plan.written
            .push((path, vml_with_notes(kept_shapes, live.keys().copied())));
    }
    plan.rels = Some(rels);
    Ok(plan)
}

fn free_path(taken: &mut HashSet<String>, name: impl Fn(u32) -> String) -> String {
    let path = (1..)
        .map(name)
        .find(|p| !taken.contains(&p.to_ascii_lowercase()))
        .unwrap_or_default();
    taken.insert(path.to_ascii_lowercase());
    path
}

fn add_rel(rels: &mut Vec<OpcRelationship>, rel_type: &str, path: &str) {
    let id = (1..)
        .map(|n| format!("rId{n}"))
        .find(|id| rels.iter().all(|r| r.id != *id))
        .unwrap_or_default();
    rels.push(OpcRelationship {
        id,
        rel_type: rel_type.to_string(),
        target: format!("/{path}"),
        target_mode: None,
    });
}

fn push_escaped(out: &mut String, text: &str) {
    for ch in escape_openxml_xstring(text).chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            c => out.push(c),
        }
    }
}

fn comments_xml(comments: &SheetComments) -> Vec<u8> {
    let mut authors: Vec<&str> = Vec::new();
    let mut ids: HashMap<&str, usize> = HashMap::new();
    for c in comments.values() {
        ids.entry(&c.author).or_insert_with(|| {
            authors.push(&c.author);
            authors.len() - 1
        });
    }
    let mut out = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors>",
    );
    for author in authors {
        out.push_str("<author>");
        push_escaped(&mut out, author);
        out.push_str("</author>");
    }
    out.push_str("</authors><commentList>");
    for (&(row, col), c) in comments {
        let _ = write!(
            out,
            "<comment ref=\"{}{}\" authorId=\"{}\"><text><t xml:space=\"preserve\">",
            col_index_to_letters(col),
            row + 1,
            ids[c.author.as_str()]
        );
        push_escaped(&mut out, &c.text);
        out.push_str("</t></text></comment>");
    }
    out.push_str("</commentList></comments>");
    out.into_bytes()
}

/// Drops the note boxes from a VML drawing.
fn remove_note_shapes(xml: &str) -> String {
    const END: &str = "</v:shape>";
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(start) = rest.find("<v:shape ") {
        let Some(len) = rest[start..].find(END).map(|i| i + END.len()) else {
            break;
        };
        out.push_str(&rest[..start]);
        let shape = &rest[start..start + len];
        if !shape.contains("ObjectType=\"Note\"") {
            out.push_str(shape);
        }
        rest = &rest[start + len..];
    }
    out.push_str(rest);
    out
}

const NOTE_SHAPE_TYPE: &str = "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>";

fn vml_with_notes(existing: Option<String>, cells: impl Iterator<Item = (u32, u32)>) -> Vec<u8> {
    let mut xml = existing
        .filter(|x| x.contains("</xml>"))
        .unwrap_or_else(|| {
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout></xml>".to_string()
        });
    let tail = xml.rfind("</xml>").map_or_else(String::new, |i| xml.split_off(i));
    if !xml.contains("id=\"_x0000_t202\"") {
        xml.push_str(NOTE_SHAPE_TYPE);
    }
    for (i, (row, col)) in cells.enumerate() {
        // Excel positions the box by `x:Anchor`: left, dx, top, dy, right, dx, bottom, dy.
        let top = row.saturating_sub(1);
        let _ = write!(
            xml,
            "<v:shape id=\"_x0000_s9{i:05}\" type=\"#_x0000_t202\" style=\"position:absolute;width:108pt;height:60pt;z-index:{z};visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{l}, 15, {top}, 10, {r}, 15, {b}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{col}</x:Column></x:ClientData></v:shape>",
            z = i + 1,
            l = col + 1,
            r = col + 3,
            b = top + 4,
        );
    }
    xml.push_str(&tail);
    xml.into_bytes()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn removing_notes_keeps_other_shapes() {
        let note = "<v:shape id=\"a\"><x:ClientData ObjectType=\"Note\"/></v:shape>";
        let button = "<v:shape id=\"b\"><x:ClientData ObjectType=\"Button\"/></v:shape>";
        let xml = format!("<xml><v:shapetype id=\"t\"/>{note}{button}{note}</xml>");
        assert_eq!(
            remove_note_shapes(&xml),
            format!("<xml><v:shapetype id=\"t\"/>{button}</xml>")
        );
    }
}
