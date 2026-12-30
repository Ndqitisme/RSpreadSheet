//! Charts of a drawing: the formulas inside a chart part, and the anchor that puts a new chart on a
//! sheet. What a chart looks like is read and written by the user interface.

use std::fmt::Write as _;
use std::ops::Range;

use rspreadsheet_model::formula_refs::pin_formula_refs;
use rspreadsheet_model::{DrawingAnchor, SheetDrawing, SheetStore, UnknownPartsStore};

use super::xml_util::push_entity;

/// The colours of `DEFAULT_OFFICE_THEME_COLORS` as the theme of a file that has none.
pub(crate) const OFFICE_THEME: &str = "\
<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office\"><a:themeElements>\
<a:clrScheme name=\"Office\">\
<a:dk1><a:srgbClr val=\"000000\"/></a:dk1><a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1>\
<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>\
<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>\
<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3><a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>\
<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>\
<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>\
</a:clrScheme><a:fontScheme name=\"Office\">\
<a:majorFont><a:latin typeface=\"Calibri Light\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>\
<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>\
</a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst>\
<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
</a:fillStyleLst><a:lnStyleLst>\
<a:ln w=\"6350\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>\
<a:ln w=\"12700\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>\
<a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>\
</a:lnStyleLst><a:effectStyleLst>\
<a:effectStyle><a:effectLst/></a:effectStyle>\
<a:effectStyle><a:effectLst/></a:effectStyle>\
<a:effectStyle><a:effectLst/></a:effectStyle>\
</a:effectStyleLst><a:bgFillStyleLst>\
<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";

/// Where the texts of the formulas (`<c:f>`, and `<c15:sqref>` of a filtered series) are in `xml`.
fn formula_spans(xml: &str) -> Vec<Range<usize>> {
    let mut spans = Vec::new();
    let mut at = 0;
    while let Some(tag) = xml[at..].find('<').map(|i| at + i + 1) {
        let Some(end) = xml[tag..].find('>').map(|i| tag + i) else {
            break;
        };
        at = end + 1;
        let name = xml[tag..end].split_ascii_whitespace().next().unwrap_or_default();
        let local = name.rsplit(':').next().unwrap_or_default();
        if matches!(local, "f" | "sqref") && !name.starts_with('/') && !xml[tag..end].ends_with('/') {
            let close = xml[at..].find('<').map_or(xml.len(), |i| at + i);
            if close > at {
                spans.push(at..close);
            }
            at = close;
        }
    }
    spans
}

fn unescape(text: &str) -> String {
    let mut parts = text.trim().split('&');
    let mut out = parts.next().unwrap_or_default().to_string();
    for part in parts {
        let (name, rest) = part.split_once(';').unwrap_or((part, ""));
        if push_entity(name, &mut out).is_err() {
            out.push_str(name);
        }
        out.push_str(rest);
    }
    out
}

/// The formulas inside a chart part, in document order.
#[must_use]
pub fn chart_formulas(xml: &str) -> Vec<String> {
    let spans = formula_spans(xml);
    spans.into_iter().map(|span| unescape(&xml[span])).collect()
}

/// Whether two formulas of a chart mean the same cells, however they are written.
fn same_refs(a: &str, b: &str) -> bool {
    let plain = |f: &str| pin_formula_refs(f).replace('\'', "").to_lowercase();
    a == b || plain(a) == plain(b)
}

/// `xml` with `formulas` in place of its own, or `None` when it means the same without a change.
#[must_use]
pub fn with_chart_formulas(xml: &str, formulas: &[String]) -> Option<String> {
    let mut out = String::new();
    let mut done = 0;
    for (span, formula) in formula_spans(xml).into_iter().zip(formulas) {
        if !same_refs(&unescape(&xml[span.clone()]), formula) {
            out.push_str(&xml[done..span.start]);
            for c in formula.chars() {
                match c {
                    '&' => out.push_str("&amp;"),
                    '<' => out.push_str("&lt;"),
                    '>' => out.push_str("&gt;"),
                    c => out.push(c),
                }
            }
            done = span.end;
        }
    }
    (done > 0).then(|| {
        out.push_str(&xml[done..]);
        out
    })
}

/// The XML the chart of `drawing` was made of or opened with; its formulas may have moved since.
#[must_use]
pub fn chart_source<'a>(drawing: &'a SheetDrawing, parts: &'a UnknownPartsStore) -> Option<&'a str> {
    let chart = drawing.chart.as_ref()?;
    match (&chart.xml, &chart.part) {
        (Some(xml), _) => Some(xml),
        (None, Some(part)) => std::str::from_utf8(parts.raw_zip_entries.get(part)?).ok(),
        (None, None) => None,
    }
}

/// The chart part as it is to be saved, or `None` when it stays as it was in the opened file.
pub(crate) fn changed_chart_xml(drawing: &SheetDrawing, parts: &UnknownPartsStore) -> Option<String> {
    let xml = chart_source(drawing, parts)?;
    let chart = drawing.chart.as_ref()?;
    with_chart_formulas(xml, &chart.formulas).or_else(|| chart.xml.as_ref().map(|x| x.to_string()))
}

/// The anchor that shows the chart part `rel_id` where `drawing` is.
pub(crate) fn chart_anchor_xml(
    sheet: &SheetStore,
    drawing: &SheetDrawing,
    object_id: u32,
    rel_id: &str,
) -> String {
    let was = drawing.initial_anchor_coords.unwrap_or_default();
    let mut out = String::from(
        "<xdr:twoCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" \
         xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">",
    );
    if let DrawingAnchor::TwoCell { from, to, .. } = drawing.anchor {
        let ends = [
            ("from", from, was.from_row, was.from_col),
            ("to", to, was.to_row.unwrap_or(was.from_row), was.to_col.unwrap_or(was.from_col)),
        ];
        for (tag, at, was_row, was_col) in ends {
            // Where the row or column was deleted, the start of the one that took its place.
            let (row, row_off) = match sheet.rows.index_of(at.row) {
                Some(row) => (row, at.row_off_emu),
                None => (was_row.min(sheet.rows.len().saturating_sub(1)), 0),
            };
            let (col, col_off) = match sheet.cols.index_of(at.col) {
                Some(col) => (col, at.col_off_emu),
                None => (was_col.min(sheet.cols.len().saturating_sub(1)), 0),
            };
            let _ = write!(
                out,
                "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>{col_off}</xdr:colOff>\
                 <xdr:row>{row}</xdr:row><xdr:rowOff>{row_off}</xdr:rowOff></xdr:{tag}>"
            );
        }
    }
    let _ = write!(
        out,
        "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{object_id}\" name=\"Chart {object_id}\"/>\
         <xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>\
         <xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>\
         <a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">\
         <c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" \
         xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{rel_id}\"/>\
         </a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
    );
    out
}

/// A drawing part with `anchors` after the ones it has.
pub(crate) fn append_anchors(drawing_xml: Option<&str>, anchors: &str) -> String {
    const EMPTY: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
        <xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"/>";
    let mut out = drawing_xml.unwrap_or(EMPTY).to_string();
    let open = out.rfind('<').unwrap_or(0);
    if !out[open..].starts_with("</") {
        // The root element is empty: `<xdr:wsDr/>`.
        let slash = out.rfind('/').unwrap_or(out.len());
        let name = out[open + 1..slash].split_ascii_whitespace().next().unwrap_or_default().to_string();
        out.truncate(slash);
        out.push('>');
        out.push_str(anchors);
        out.push_str("</");
        out.push_str(&name);
        out.push('>');
    } else {
        out.insert_str(open, anchors);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formulas_are_found_under_any_prefix_and_replaced_only_where_they_differ() {
        let xml = "<c:chart a=\"f\"><c:f>'A &amp; B'!$A$1:$A$3</c:f><c:fmt/><f>Sheet1!B2</f><c:f/><c15:sqref>S!$C$1</c15:sqref></c:chart>";
        let mut formulas = chart_formulas(xml);
        assert_eq!(formulas, ["'A & B'!$A$1:$A$3", "Sheet1!B2", "S!$C$1"]);
        formulas[1] = "'Sheet1'!$B$2".to_string();
        assert_eq!(with_chart_formulas(xml, &formulas), None);
        formulas[0] = "'A < B'!$A$2:$A$4".to_string();
        assert_eq!(
            with_chart_formulas(xml, &formulas).unwrap(),
            xml.replace("'A &amp; B'!$A$1:$A$3", "'A &lt; B'!$A$2:$A$4")
        );
    }

    #[test]
    fn anchors_go_after_the_last_one_also_into_an_empty_part() {
        assert_eq!(append_anchors(Some("<x:wsDr a=\"1\"/>\n"), "<new/>"), "<x:wsDr a=\"1\"><new/></x:wsDr>");
        assert_eq!(append_anchors(Some("<wsDr><old/></wsDr>"), "<new/>"), "<wsDr><old/><new/></wsDr>");
        assert!(append_anchors(None, "<new/>").ends_with("\"><new/></xdr:wsDr>"));
    }
}
