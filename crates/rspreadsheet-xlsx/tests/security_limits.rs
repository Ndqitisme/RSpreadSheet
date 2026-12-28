//! OpenXML security limits (drawing nesting depth, workbook axis-slot budget) and
//! multi-anchor AlternateContent Fallback rewrite regression tests.

use rspreadsheet_model::CellValue;
use rspreadsheet_xlsx::{
    EmptyFormulaSource, IoError, LoadOptions, OpcArchive, OpcWriter, XlsxStreamLoader,
    ZipCompression, read_xlsx_bytes, write_xlsx_bytes,
};

fn build_xlsx_with_drawing(drawing_xml: &str) -> Vec<u8> {
    let mut w = OpcWriter::new();
    w.add_entry(
        "[Content_Types].xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/_rels/workbook.xml.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <drawing r:id="rId1"/>
</worksheet>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/worksheets/_rels/sheet1.xml.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/drawings/drawing1.xml",
        drawing_xml.as_bytes(),
        ZipCompression::Deflate,
    )
    .unwrap();
    w.finish()
}

fn build_multi_sheet_bottom_cell_xlsx(sheet_count: usize, row_1based: u32) -> Vec<u8> {
    let mut w = OpcWriter::new();
    let mut ct = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
    );
    let mut wb_sheets = String::new();
    let mut wb_rels = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for idx in 1..=sheet_count {
        ct.push_str(&format!(
            r#"<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
        ));
        wb_sheets.push_str(&format!(
            r#"<sheet name="S{idx}" sheetId="{idx}" r:id="rId{idx}"/>"#
        ));
        wb_rels.push_str(&format!(
            r#"<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>"#
        ));
        let sheet_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="{row_1based}"><c r="A{row_1based}"><v>1</v></c></row></sheetData>
</worksheet>"#
        );
        w.add_entry(
            &format!("xl/worksheets/sheet{idx}.xml"),
            sheet_xml.as_bytes(),
            ZipCompression::Deflate,
        )
        .unwrap();
    }
    ct.push_str("</Types>");
    wb_rels.push_str("</Relationships>");
    let wb_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>{wb_sheets}</sheets>
</workbook>"#
    );
    w.add_entry("[Content_Types].xml", ct.as_bytes(), ZipCompression::Deflate)
        .unwrap();
    w.add_entry(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry("xl/workbook.xml", wb_xml.as_bytes(), ZipCompression::Deflate)
        .unwrap();
    w.add_entry(
        "xl/_rels/workbook.xml.rels",
        wb_rels.as_bytes(),
        ZipCompression::Deflate,
    )
    .unwrap();
    w.finish()
}

#[test]
fn rejects_deeply_nested_drawing_group_shapes_without_stack_overflow() {
    // 1. Over-limit nesting (128 levels and 2,500 levels) must return a structured Xml error
    //    without causing a stack overflow.
    for depth in [128usize, 2_500usize] {
        let mut xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
        );
        for _ in 0..depth {
            xml.push_str("<xdr:grpSp>");
        }
        for _ in 0..depth {
            xml.push_str("</xdr:grpSp>");
        }
        xml.push_str("</xdr:twoCellAnchor></xdr:wsDr>");

        let xlsx = build_xlsx_with_drawing(&xml);
        let res = read_xlsx_bytes(&xlsx, &LoadOptions::default());
        assert!(
            matches!(res, Err(IoError::Xml(_))),
            "expected deeply nested <xdr:grpSp> ({depth} levels) to fail with IoError::Xml, got err={:?}",
            res.as_ref().err()
        );
    }

    // 2. Deeply nested <mc:AlternateContent><mc:Choice> (128 levels) must also return IoError::Xml.
    let mut xml_alt = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
    );
    for _ in 0..128 {
        xml_alt.push_str("<mc:AlternateContent><mc:Choice>");
    }
    for _ in 0..128 {
        xml_alt.push_str("</mc:Choice></mc:AlternateContent>");
    }
    xml_alt.push_str("</xdr:twoCellAnchor></xdr:wsDr>");

    let xlsx_alt = build_xlsx_with_drawing(&xml_alt);
    let res_alt = read_xlsx_bytes(&xlsx_alt, &LoadOptions::default());
    assert!(
        matches!(res_alt, Err(IoError::Xml(_))),
        "expected deeply nested <mc:AlternateContent> to fail with IoError::Xml, got err={:?}",
        res_alt.as_ref().err()
    );

    // 3. Legitimate shallow group nesting (4 levels) must continue to parse cleanly.
    let mut xml_ok = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
    );
    for _ in 0..4 {
        xml_ok.push_str("<xdr:grpSp>");
    }
    for _ in 0..4 {
        xml_ok.push_str("</xdr:grpSp>");
    }
    xml_ok.push_str("</xdr:twoCellAnchor></xdr:wsDr>");
    let xlsx_ok = build_xlsx_with_drawing(&xml_ok);
    assert!(read_xlsx_bytes(&xlsx_ok, &LoadOptions::default()).is_ok());
}

#[test]
fn rejects_multi_sheet_sparse_axis_amplification_before_allocation() {
    // 8 sheets each with a single cell at A1048576 (~3.3 KB compressed ZIP) would otherwise
    // materialize 8 * 1,048,576 = 8,388,608 row slots (~437 MiB RAM).
    let attack_xlsx = build_multi_sheet_bottom_cell_xlsx(8, 1_048_576);
    assert!(attack_xlsx.len() < 8 * 1024);

    let res = read_xlsx_bytes(&attack_xlsx, &LoadOptions::default());
    assert!(
        matches!(res, Err(IoError::Model(_))),
        "expected multi-sheet sparse bottom-row amplification to be rejected by axis slot budget, got err={:?}",
        res.as_ref().err()
    );

    // Streaming loader must enforce the exact same axis-slot budget.
    let mut stream_err: Option<IoError> = None;
    match XlsxStreamLoader::start(attack_xlsx, LoadOptions::default()) {
        Err(err) => stream_err = Some(err),
        Ok(mut loader) => loop {
            match loader.step(1024) {
                Ok(true) => break,
                Ok(false) => {}
                Err(err) => {
                    stream_err = Some(err);
                    break;
                }
            }
        },
    }
    assert!(
        matches!(stream_err, Some(IoError::Model(_))),
        "expected XlsxStreamLoader to reject sparse axis amplification, got {stream_err:?}"
    );

    // Legitimate workbook with 2 sheets and cells at row 5,000 must still succeed easily.
    let normal_xlsx = build_multi_sheet_bottom_cell_xlsx(2, 5_000);
    let (wb, _) = read_xlsx_bytes(&normal_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(wb.sheets.len(), 2);
    let rid = wb.sheets[0].rows.id_at(4_999).unwrap();
    let cid = wb.sheets[0].cols.id_at(0).unwrap();
    assert_eq!(wb.sheets[0].get_value(rid, cid), CellValue::Number(1.0));
}

#[test]
fn rewrites_multiple_fallback_anchors_inside_alternate_content() {
    let drawing_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:AlternateContent>
    <mc:Choice Requires="a14">
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="First"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp>
        <xdr:clientData/>
      </xdr:twoCellAnchor>
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Second"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp>
        <xdr:clientData/>
      </xdr:twoCellAnchor>
    </mc:Choice>
    <mc:Fallback>
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="FirstFallback"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp>
        <xdr:clientData/>
      </xdr:twoCellAnchor>
      <xdr:twoCellAnchor>
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="SecondFallback"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp>
        <xdr:clientData/>
      </xdr:twoCellAnchor>
    </mc:Fallback>
  </mc:AlternateContent>
</xdr:wsDr>"#;

    let orig_xlsx = build_xlsx_with_drawing(drawing_xml);
    let (mut wb, _) = read_xlsx_bytes(&orig_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(wb.sheets[0].drawings.len(), 2);

    // Insert 3 rows at top -> anchor 1 moves (2..4) -> (5..7), anchor 2 moves (10..12) -> (13..15).
    wb.sheets[0].rows.insert_at(0, 3, 1);

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let archive = OpcArchive::read(&saved).unwrap();
    let rewritten = String::from_utf8(
        archive
            .get("xl/drawings/drawing1.xml")
            .unwrap()
            .to_vec(),
    )
    .unwrap();

    let fallback_start = rewritten
        .find("<mc:Fallback>")
        .expect("rewritten drawing must retain <mc:Fallback>");
    let fallback_xml = &rewritten[fallback_start..];
    assert!(
        fallback_xml.contains("<xdr:row>5</xdr:row>")
            && fallback_xml.contains("<xdr:row>7</xdr:row>"),
        "first fallback anchor must shift to rows 5..7, got:\n{fallback_xml}"
    );
    assert!(
        fallback_xml.contains("<xdr:row>13</xdr:row>")
            && fallback_xml.contains("<xdr:row>15</xdr:row>"),
        "second fallback anchor must shift to rows 13..15, got:\n{fallback_xml}"
    );
}

#[test]
fn rejects_axis_amplification_via_hyperlinks_comments_and_external_links() {
    // 1. 6 sheets with `<hyperlink ref="A1048576" location="A1"/>` -> 6.29M rows > 4M cap.
    let build_hyperlink_bomb = || {
        let mut w = OpcWriter::new();
        let mut ct = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
        );
        let mut wb_sheets = String::new();
        let mut wb_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        for idx in 1..=6u32 {
            ct.push_str(&format!(
                r#"<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
            ));
            wb_sheets.push_str(&format!(
                r#"<sheet name="H{idx}" sheetId="{idx}" r:id="rId{idx}"/>"#
            ));
            wb_rels.push_str(&format!(
                r#"<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>"#
            ));
            let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData/>
  <hyperlinks><hyperlink ref="A1048576" location="A1"/></hyperlinks>
</worksheet>"#;
            w.add_entry(
                &format!("xl/worksheets/sheet{idx}.xml"),
                sheet_xml.as_bytes(),
                ZipCompression::Deflate,
            )
            .unwrap();
        }
        ct.push_str("</Types>");
        wb_rels.push_str("</Relationships>");
        let wb_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>{wb_sheets}</sheets>
</workbook>"#
        );
        w.add_entry("[Content_Types].xml", ct.as_bytes(), ZipCompression::Deflate)
            .unwrap();
        w.add_entry(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        w.add_entry("xl/workbook.xml", wb_xml.as_bytes(), ZipCompression::Deflate)
            .unwrap();
        w.add_entry(
            "xl/_rels/workbook.xml.rels",
            wb_rels.as_bytes(),
            ZipCompression::Deflate,
        )
        .unwrap();
        w.finish()
    };

    // 2. 6 sheets with `<comment ref="A1048576">` -> 6.29M rows > 4M cap.
    let build_comment_bomb = || {
        let mut w = OpcWriter::new();
        let mut ct = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
        );
        let mut wb_sheets = String::new();
        let mut wb_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        for idx in 1..=6u32 {
            ct.push_str(&format!(
                r#"<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
            ));
            ct.push_str(&format!(
                r#"<Override PartName="/xl/comments{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>"#
            ));
            wb_sheets.push_str(&format!(
                r#"<sheet name="C{idx}" sheetId="{idx}" r:id="rId{idx}"/>"#
            ));
            wb_rels.push_str(&format!(
                r#"<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>"#
            ));
            let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
            let sh_rels = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments{idx}.xml"/>
</Relationships>"#
            );
            let comment_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>A</author></authors>
  <commentList><comment ref="A1048576" authorId="0"><text><t>note</t></text></comment></commentList>
</comments>"#;
            w.add_entry(
                &format!("xl/worksheets/sheet{idx}.xml"),
                sheet_xml.as_bytes(),
                ZipCompression::Deflate,
            )
            .unwrap();
            w.add_entry(
                &format!("xl/worksheets/_rels/sheet{idx}.xml.rels"),
                sh_rels.as_bytes(),
                ZipCompression::Deflate,
            )
            .unwrap();
            w.add_entry(
                &format!("xl/comments{idx}.xml"),
                comment_xml.as_bytes(),
                ZipCompression::Deflate,
            )
            .unwrap();
        }
        ct.push_str("</Types>");
        wb_rels.push_str("</Relationships>");
        let wb_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>{wb_sheets}</sheets>
</workbook>"#
        );
        w.add_entry("[Content_Types].xml", ct.as_bytes(), ZipCompression::Deflate)
            .unwrap();
        w.add_entry(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        w.add_entry("xl/workbook.xml", wb_xml.as_bytes(), ZipCompression::Deflate)
            .unwrap();
        w.add_entry(
            "xl/_rels/workbook.xml.rels",
            wb_rels.as_bytes(),
            ZipCompression::Deflate,
        )
        .unwrap();
        w.finish()
    };

    // 3. `externalLink1.xml` with 6 external sheets referencing `A1048576` -> 6.29M rows > 4M cap.
    let build_ext_link_bomb = || {
        let mut w = OpcWriter::new();
        w.add_entry(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        w.add_entry(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        w.add_entry(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId2"/></externalReferences>
</workbook>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        w.add_entry(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        w.add_entry(
            "xl/worksheets/sheet1.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
            ZipCompression::Deflate,
        )
        .unwrap();
        let mut sheet_names = String::new();
        let mut sheet_data_set = String::new();
        for idx in 0..6u32 {
            sheet_names.push_str(&format!(r#"<sheetName val="Ext{idx}"/>"#));
            sheet_data_set.push_str(&format!(
                r#"<sheetData sheetId="{idx}"><row r="1048576"><cell r="A1048576"><v>42</v></cell></row></sheetData>"#
            ));
        }
        let ext_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook>
    <sheetNames>{sheet_names}</sheetNames>
    <sheetDataSet>{sheet_data_set}</sheetDataSet>
  </externalBook>
</externalLink>"#
        );
        w.add_entry(
            "xl/externalLinks/externalLink1.xml",
            ext_xml.as_bytes(),
            ZipCompression::Deflate,
        )
        .unwrap();
        w.finish()
    };

    for (label, bytes) in [
        ("hyperlinks", build_hyperlink_bomb()),
        ("comments", build_comment_bomb()),
        ("externalLinks", build_ext_link_bomb()),
    ] {
        let eager_err = match read_xlsx_bytes(&bytes, &LoadOptions::default()) {
            Err(err) => err,
            Ok(_) => panic!("{label} eager load must enforce axis slot budget"),
        };
        assert!(
            eager_err.to_string().contains("axis allocation budget"),
            "unexpected eager error for {label}: {eager_err}"
        );

        let mut loader =
            XlsxStreamLoader::start(bytes, LoadOptions::default()).expect("start stream loader");
        let mut stream_err = None;
        for _ in 0..10_000 {
            match loader.step(256) {
                Ok(true) => break,
                Ok(false) => continue,
                Err(e) => {
                    stream_err = Some(e);
                    break;
                }
            }
        }
        let stream_err = stream_err
            .unwrap_or_else(|| panic!("{label} streaming load must enforce axis slot budget"));
        assert!(
            stream_err.to_string().contains("axis allocation budget"),
            "unexpected stream error for {label}: {stream_err}"
        );
    }
}
