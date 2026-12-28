//! RED-FIRST end-to-end regression tests for Bugs #1, #2 (Rust hook), #4, #5, and #6.

use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn minimal_styles_xml() -> &'static str {
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#
}

fn extract_cell_formulas_and_values(sheet_xml: &str) -> Vec<(String, Option<String>, Option<String>)> {
    let mut out = Vec::new();
    let mut rest = sheet_xml;
    while let Some(c_pos) = rest.find("<c ") {
        rest = &rest[c_pos + 3..];
        let Some(tag_end) = rest.find('>') else {
            break;
        };
        let open_tag = &rest[..tag_end];
        let self_closing = open_tag.ends_with('/');
        let cell_ref = open_tag
            .find("r=\"")
            .and_then(|p| {
                let s = &open_tag[p + 3..];
                s.find('"').map(|e| s[..e].to_string())
            })
            .unwrap_or_default();
        rest = &rest[tag_end + 1..];
        if self_closing {
            out.push((cell_ref, None, None));
            continue;
        }
        let Some(close_pos) = rest.find("</c>") else {
            break;
        };
        let body = &rest[..close_pos];
        rest = &rest[close_pos + 4..];

        let extract_inner = |tag: &str| -> Option<String> {
            let start_pat = format!("<{tag}");
            let s_idx = body.find(&start_pat)?;
            let after = &body[s_idx + start_pat.len()..];
            let gt = after.find('>')?;
            if after[..gt].ends_with('/') {
                return Some(String::new());
            }
            let content = &after[gt + 1..];
            let end_pat = format!("</{tag}>");
            let e_idx = content.find(&end_pat)?;
            Some(
                content[..e_idx]
                    .replace("&amp;", "&")
                    .replace("&lt;", "<")
                    .replace("&gt;", ">")
                    .replace("&quot;", "\""),
            )
        };
        out.push((cell_ref, extract_inner("f"), extract_inner("v")));
    }
    out
}

fn build_bug1_unparseable_workbook() -> Vec<u8> {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>
    <row r="2"><c r="A2"><f>SUM(Bang1[Gia])</f><v>6</v></c><c r="B2" t="str"><f>Bang1[Ten]</f><v>OK</v></c></row>
    <row r="3"><c r="A3"><f>2+2</f><v>4</v></c><c r="B3" t="b"><f>[@Flag]=TRUE</f><v>1</v></c></row>
    <row r="4"><c r="A4"><f>SUM(S1:S3!A1)</f><v>10</v></c><c r="B4" t="e"><f>SUM(S1:S3!Z9)</f><v>#N/A</v></c></row>
    <row r="5"><c r="A5"><f>3+3</f><v>6</v></c></row>
    <row r="6"><c r="A6"><f>[@Gia]*2</f><v>12</v></c></row>
    <row r="7"><c r="A7"><f>SUM([1]!Bang[Gia])</f><v>100</v></c></row>
    <row r="8"><c r="A8"><f>SUM([1]Sheet1!A1:Sheet1!B2)</f><v>200</v></c></row>
  </sheetData>
</worksheet>"#;

    build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ])
}

#[test]
fn bug1_unparseable_formulas_never_borrow_other_cells_eager_and_streaming() {
    let bytes = build_bug1_unparseable_workbook();
    let expected = [
        (0, 0, "=1+1", "2"),
        (1, 0, "=SUM(Bang1[Gia])", "6"),
        (1, 1, "=Bang1[Ten]", "OK"),
        (2, 0, "=2+2", "4"),
        (2, 1, "=[@Flag]=TRUE", "TRUE"),
        (3, 0, "=SUM(S1:S3!A1)", "10"),
        (3, 1, "=SUM(S1:S3!Z9)", "#N/A"),
        (4, 0, "=3+3", "6"),
        (5, 0, "=[@Gia]*2", "12"),
        (6, 0, "=SUM([1]!Bang[Gia])", "100"),
        (7, 0, "=SUM([1]Sheet1!A1:Sheet1!B2)", "200"),
    ];

    for streaming in [false, true] {
        let eng = if streaming {
            let mut s = WorkbookLoadSession::start_native(&bytes, false).unwrap();
            while !s.step_native(2).unwrap() {}
            s.finish_native().unwrap()
        } else {
            WorkbookEngine::load_bytes_native(&bytes, false).unwrap()
        };

        for (r, c, exp_f, exp_v) in expected {
            assert_eq!(
                eng.get_cell_formula(0, r, c).as_deref(),
                Some(exp_f),
                "streaming={streaming} cell ({r},{c}) formula bar must match verbatim"
            );
            assert_eq!(
                eng.get_cell_display(0, r, c),
                exp_v,
                "streaming={streaming} cell ({r},{c}) cached display must match"
            );
        }

        let saved = eng.save_xlsx_native().unwrap();
        let arch = OpcArchive::read(&saved).unwrap();
        let xml = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        let parsed = extract_cell_formulas_and_values(xml);
        let by_ref: std::collections::HashMap<_, _> = parsed
            .into_iter()
            .map(|(r, f, v)| (r, (f, v)))
            .collect();

        assert_eq!(by_ref.get("A1").and_then(|x| x.0.as_deref()), Some("1+1"));
        assert_eq!(
            by_ref.get("A2").and_then(|x| x.0.as_deref()),
            Some("SUM(Bang1[Gia])")
        );
        assert_eq!(by_ref.get("A2").and_then(|x| x.1.as_deref()), Some("6"));
        assert_eq!(by_ref.get("B2").and_then(|x| x.0.as_deref()), Some("Bang1[Ten]"));
        assert_eq!(by_ref.get("B2").and_then(|x| x.1.as_deref()), Some("OK"));
        assert_eq!(by_ref.get("A3").and_then(|x| x.0.as_deref()), Some("2+2"));
        assert_eq!(by_ref.get("B3").and_then(|x| x.0.as_deref()), Some("[@Flag]=TRUE"));
        assert_eq!(by_ref.get("B3").and_then(|x| x.1.as_deref()), Some("1"));
        assert_eq!(
            by_ref.get("A4").and_then(|x| x.0.as_deref()),
            Some("SUM(S1:S3!A1)")
        );
        assert_eq!(by_ref.get("A4").and_then(|x| x.1.as_deref()), Some("10"));
        assert_eq!(
            by_ref.get("B4").and_then(|x| x.0.as_deref()),
            Some("SUM(S1:S3!Z9)")
        );
        assert_eq!(by_ref.get("B4").and_then(|x| x.1.as_deref()), Some("#N/A"));
        assert_eq!(by_ref.get("A5").and_then(|x| x.0.as_deref()), Some("3+3"));
        assert_eq!(by_ref.get("A6").and_then(|x| x.0.as_deref()), Some("[@Gia]*2"));
        assert_eq!(by_ref.get("A6").and_then(|x| x.1.as_deref()), Some("12"));
        assert_eq!(
            by_ref.get("A7").and_then(|x| x.0.as_deref()),
            Some("SUM([1]!Bang[Gia])")
        );
        assert_eq!(by_ref.get("A7").and_then(|x| x.1.as_deref()), Some("100"));
        assert_eq!(
            by_ref.get("A8").and_then(|x| x.0.as_deref()),
            Some("SUM([1]Sheet1!A1:Sheet1!B2)")
        );
        assert_eq!(by_ref.get("A8").and_then(|x| x.1.as_deref()), Some("200"));
    }
}

#[test]
fn bug4_reject_invalid_external_link_index_on_input_batch_and_defined_name() {
    let bytes = build_bug1_unparseable_workbook();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();

    // Workbook has exactly 1 external link (`rId3`); `[9]` MUST be rejected!
    let err = eng
        .set_cell_input_native(0, 10, 0, "=[9]Sheet1!Q7", 1000.0)
        .expect_err("out-of-range external link [9] must be rejected");
    assert!(
        err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"),
        "expected WASM_INVALID_EXTERNAL_LINK, got: {err}"
    );

    // Batch TSV must also reject `[9]`.
    let batch_err = eng
        .apply_batch_tsv_native(0, 10, 1, "=[9]Sheet1!Q7", 2000.0)
        .expect_err("batch TSV with invalid [9] must be rejected");
    assert!(
        batch_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"),
        "expected WASM_INVALID_EXTERNAL_LINK, got: {batch_err}"
    );

    // DefinedName must also reject `[9]`.
    let name_err = eng
        .set_defined_name_native(None, "BadExt", "=[9]Sheet1!$A$1", "", 3000.0)
        .expect_err("defined name with invalid [9] must be rejected");
    assert!(
        name_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"),
        "expected WASM_INVALID_EXTERNAL_LINK, got: {name_err}"
    );

    // Empty workbook (0 external links) must reject `[1]`.
    let mut fresh = WorkbookEngine::new("en-US");
    let fresh_err = fresh
        .set_cell_input_native(0, 0, 0, "=[1]Sheet1!A1", 4000.0)
        .expect_err("fresh workbook with 0 links must reject [1]");
    assert!(
        fresh_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"),
        "expected WASM_INVALID_EXTERNAL_LINK, got: {fresh_err}"
    );
}

#[test]
fn bug5_external_defined_name_preserves_cached_value_on_unrelated_edit() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
  <definedNames>
    <definedName name="Rate">[1]Sheet1!$A$1</definedName>
    <definedName name="Rate2">Rate*1.1</definedName>
    <definedName name="LoopA">LoopB</definedName>
    <definedName name="LoopB">LoopA</definedName>
  </definedNames>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    // Note: externalLink1.xml has NO `<sheetDataSet>` cache for Sheet1!A1.
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Rates.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="B1"><f>Rate*2</f><v>84</v></c><c r="D1"><v>10</v></c></row>
    <row r="2"><c r="B2"><f>Rate2*2</f><v>92.4</v></c></row>
    <row r="3"><c r="B3"><f>LoopA+1</f><v>5</v></c></row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);

    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng.set_locale("en-US");
    // Unrelated edit + full recalc MUST NOT clobber Rate*2 or nested Rate2*2 with #REF!
    eng.set_cell_input_native(0, 0, 3, "99", 1000.0).unwrap();
    eng.recalculate();

    assert_eq!(eng.get_cell_display(0, 0, 1), "84");
    assert_eq!(eng.get_cell_display(0, 1, 1), "92.4");
}

#[test]
fn bug6_mixed_external_formula_recalculates_from_external_link_cache() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames>
      <sheetName val="Sheet1"/>
      <sheetName val="Price"/>
    </sheetNames>
    <definedNames>
      <definedName name="ExtRate" refersTo="=Sheet1!$A$1"/>
    </definedNames>
    <sheetDataSet>
      <sheetData sheetId="0">
        <row r="1"><cell r="A1"><v>42</v></cell></row>
      </sheetData>
      <sheetData sheetId="1">
        <row r="1"><cell r="A1" t="str"><v>SKU1</v></cell><cell r="B1"><v>100</v></cell></row>
        <row r="2"><cell r="A2" t="str"><v>SKU2</v></cell><cell r="B2"><v>250</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Catalog.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="B1"><f>[1]Sheet1!A1+C1</f><v>52</v></c><c r="C1"><v>10</v></c></row>
    <row r="2"><c r="B2"><f>VLOOKUP(C2,[1]Price!$A:$B,2,FALSE)</f><v>100</v></c><c r="C2" t="str"><v>SKU1</v></c></row>
    <row r="3"><c r="B3"><f>[1]!ExtRate*C1</f><v>420</v></c></row>
    <row r="4"><c r="B4"><f>[1]Sheet1!Z99+C1</f><v>555</v></c></row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);

    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng.set_locale("en-US");
    eng.set_cell_input_native(0, 0, 2, "20", 1000.0).unwrap();
    eng.set_cell_input_native(0, 1, 2, "SKU2", 2000.0).unwrap();

    assert_eq!(
        eng.get_cell_display(0, 0, 1),
        "62",
        "mixed [1]Sheet1!A1+C1 must recalculate from 52 to 62"
    );
    assert_eq!(
        eng.get_cell_display(0, 1, 1),
        "250",
        "VLOOKUP against cached external Price!$A:$B must recalculate from 100 to 250"
    );
    assert_eq!(
        eng.get_cell_display(0, 2, 1),
        "840",
        "external defined name [1]!ExtRate*C1 must recalculate from 420 to 840"
    );
    assert_eq!(
        eng.get_cell_display(0, 3, 1),
        "555",
        "missing external cell cache [1]Sheet1!Z99+C1 must preserve cached 555"
    );

    // Snapshot & count checks for Bug #6 staleExternalFormula flag:
    assert_eq!(eng.stale_external_formula_count(), 1);
    let b1_snap = eng.cell_snapshot(0, 0, 1);
    assert!(
        !b1_snap.contains("staleExternalFormula"),
        "cached external formula B1 must not be flagged stale: {b1_snap}"
    );
    let b4_snap = eng.cell_snapshot(0, 3, 1);
    assert!(
        b4_snap.contains("\"staleExternalFormula\":true"),
        "uncached external formula B4 must be flagged stale: {b4_snap}"
    );

    // Overwriting B4 with a normal value clears its stale flag.
    eng.set_cell_input_native(0, 3, 1, "123", 3000.0).unwrap();
    assert_eq!(eng.stale_external_formula_count(), 0);
}

#[test]
fn bug6_external_defined_name_with_ref_error_preserves_cached_value_and_marks_stale() {
    // Real Excel 2013 saves `<definedName name="ConstRate" refersTo="#REF!"/>` in
    // `xl/externalLinks/externalLink1.xml` for external constant/non-range defined names while
    // storing the evaluated cached `<v>` on the worksheet cell.
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_link = r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
    <definedNames>
      <definedName name="ConstRate" refersTo="#REF!"/>
    </definedNames>
  </externalBook>
</externalLink>"##;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Rates.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>[1]!ConstRate*C1</f><v>15</v></c><c r="C1"><v>10</v></c></row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);

    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng.set_locale("en-US");
    eng.set_cell_input_native(0, 0, 2, "20", 1000.0).unwrap();

    assert_eq!(
        eng.get_cell_display(0, 0, 0),
        "15",
        "external <definedName refersTo=\"#REF!\"/> must preserve cached 15 instead of #REF!"
    );
    assert_eq!(eng.stale_external_formula_count(), 1);
    let snap = eng.cell_snapshot(0, 0, 0);
    assert!(
        snap.contains("\"staleExternalFormula\":true"),
        "expected staleExternalFormula:true, got: {snap}"
    );
}

#[test]
fn bug4_quoted_unparseable_external_refs_non_numeric_book_and_atomic_batch_tsv() {
    let bytes = build_bug1_unparseable_workbook();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng.set_locale("en-US");

    // 1. Unparseable external formulas with quoted hyphenated/parenthesized sheet names or
    //    non-numeric `[Book.xlsx]` MUST fail with `[WASM_INVALID_EXTERNAL_LINK]` (never
    //    falling through to `[WASM_FORMULA_ERROR]` or silently binding).
    for bad in [
        "=SUM('[9]Q1-2026'!Bang[Gia])",
        "=SUM('[9]Sales (2026)'!Bang[Gia])",
        "=SUM('[Book.xlsx]Sheet1'!Bang[Gia])",
        "=SUM([Book.xlsx]Sheet1!Bang[Gia])",
    ] {
        let err = eng
            .set_cell_input_native(0, 12, 0, bad, 1000.0)
            .expect_err("invalid external ref must be rejected");
        assert!(
            err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"),
            "input {bad} expected WASM_INVALID_EXTERNAL_LINK, got: {err}"
        );
    }

    // 2. Cross-workbook `paste_cells_with_values` catches quoted hyphen/paren & `[Book.xlsx]`
    //    unparseable foreign formulas and downgrades them to cached values + paste notice.
    eng.paste_cells_native(
        0,
        &[16, 0, 16, 2],
        &[0, 0],
        "=SUM('[1]Sales (2026)'!Bang[Gia])\t=SUM('[Book.xlsx]Sheet1'!Bang[Gia])\t=SUM('[1]Q1-2026'!Bang[Gia])",
        Some("111\t222\t333"),
        "",
        &[],
        "all",
        "none",
        false,
        false,
        2000.0,
    )
    .unwrap();
    assert_eq!(eng.get_cell_formula(0, 16, 0), None);
    assert_eq!(eng.get_cell_display(0, 16, 0), "111");
    assert_eq!(eng.get_cell_formula(0, 16, 1), None);
    assert_eq!(eng.get_cell_display(0, 16, 1), "222");
    assert_eq!(eng.get_cell_formula(0, 16, 2), None);
    assert_eq!(eng.get_cell_display(0, 16, 2), "333");
    assert_eq!(
        eng.take_last_paste_notice_json(),
        r#"{"code":"EXTERNAL_FORMULA_PASTED_AS_VALUES","count":3}"#
    );

    // 3. Atomic `apply_batch_tsv_native`: valid row 0 followed by invalid `[9]` on row 1 MUST
    //    reject the entire batch WITHOUT mutating row 0 or leaving dependents stale!
    eng.set_cell_input_native(0, 20, 0, "50", 3000.0).unwrap();
    eng.set_cell_input_native(0, 20, 1, "=A21*2", 3100.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 20, 1), "100");

    let batch_err = eng
        .apply_batch_tsv_native(0, 20, 0, "999\n=[9]Sheet1!Q7", 4000.0)
        .expect_err("batch with invalid [9] on row 2 must fail");
    assert!(batch_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));
    assert_eq!(
        eng.get_cell_display(0, 20, 0),
        "50",
        "row 0 (A21) must remain untouched after rejected batch"
    );
    assert_eq!(
        eng.get_cell_display(0, 20, 1),
        "100",
        "dependent B21 must remain consistent after rejected batch"
    );
}

#[test]
fn bug1_undo_redo_duplicate_sheet_copy_paste_structural_warnings_and_rules() {
    let bytes = build_bug1_unparseable_workbook();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();

    // Snapshot marks unparseable formulas cleanly, without unshifted warning before structural edits.
    let a2_snap = eng.cell_snapshot(0, 1, 0);
    assert!(a2_snap.contains("\"unparseableFormula\":true"), "{a2_snap}");
    assert!(!a2_snap.contains("unshiftedFormula"), "{a2_snap}");
    assert!(!eng.unsupported_content_native().has_unsupported());

    // 1. Edit + Undo + Redo on unparseable cell A2 (works in BOTH default collab and --no-default-features).
    eng.set_cell_input_native(0, 1, 0, "999", 1000.0).unwrap();
    assert_eq!(eng.get_cell_formula(0, 1, 0), None);
    assert_eq!(eng.get_cell_display(0, 1, 0), "999");

    assert!(eng.undo(2000.0));
    assert_eq!(eng.get_cell_formula(0, 1, 0).as_deref(), Some("=SUM(Bang1[Gia])"));
    assert_eq!(eng.get_cell_display(0, 1, 0), "6");
    assert_eq!(eng.get_cell_formula(0, 0, 0).as_deref(), Some("=1+1"));

    assert!(eng.redo(3000.0));
    assert_eq!(eng.get_cell_formula(0, 1, 0), None);
    assert_eq!(eng.get_cell_display(0, 1, 0), "999");

    assert!(eng.undo(4000.0));
    assert_eq!(eng.get_cell_formula(0, 1, 0).as_deref(), Some("=SUM(Bang1[Gia])"));
    assert_eq!(eng.get_cell_display(0, 1, 0), "6");

    // 2. Copy/Paste of unparseable formula cell A2:
    //    - Paste Values to D2 -> plain cached value "6"
    //    - Paste All to E2 -> preserves verbatim "=SUM(Bang1[Gia])" + cached "6" and flags unshifted
    eng.copy_range(0, &[1, 0, 1, 0], false);
    eng.paste_native(0, &[1, 3, 1, 3], "values", "none", false, false, 5000.0)
        .unwrap();
    assert_eq!(eng.get_cell_formula(0, 1, 3), None);
    assert_eq!(eng.get_cell_display(0, 1, 3), "6");

    eng.paste_native(0, &[1, 4, 1, 4], "all", "none", false, false, 6000.0)
        .unwrap();
    assert_eq!(eng.get_cell_formula(0, 1, 4).as_deref(), Some("=SUM(Bang1[Gia])"));
    assert_eq!(eng.get_cell_display(0, 1, 4), "6");
    let e2_snap = eng.cell_snapshot(0, 1, 4);
    assert!(e2_snap.contains("\"unshiftedFormula\":true"), "{e2_snap}");

    // 3. Duplicate sheet -> duplicated sheet keeps verbatim formulas + cached <v> (never borrows A1).
    let dup_idx = eng.duplicate_sheet_native(0, 7000.0).unwrap();
    assert_eq!(eng.get_cell_formula(dup_idx, 1, 0).as_deref(), Some("=SUM(Bang1[Gia])"));
    assert_eq!(eng.get_cell_display(dup_idx, 1, 0), "6");
    assert_eq!(eng.get_cell_formula(dup_idx, 3, 0).as_deref(), Some("=SUM(S1:S3!A1)"));
    assert_eq!(eng.get_cell_display(dup_idx, 3, 0), "10");
    assert_eq!(eng.get_cell_formula(dup_idx, 5, 0).as_deref(), Some("=[@Gia]*2"));
    assert_eq!(eng.get_cell_display(dup_idx, 5, 0), "12");

    // 4. Structural edit (insert row) -> raises unshiftedFormulaCount warning in unsupported_content_json.
    eng.clear_unsupported_content();
    assert!(!eng.unsupported_content_native().has_unsupported());
    eng.insert_rows(0, 0, 1, 8000.0);
    let rep = eng.unsupported_content_native();
    assert!(rep.has_unsupported());
    assert!(rep.unshifted_formula_count > 0);
    assert!(rep.unshifted_formula_sheets.iter().any(|s| s == "Sheet1"));
    let rep_json = eng.unsupported_content_json();
    assert!(rep_json.contains("\"hasUnsupported\":true"), "{rep_json}");
    assert!(rep_json.contains("\"unshiftedFormulaCount\":"), "{rep_json}");
    assert!(
        rep_json.contains("\"unshiftedFormulaSheets\":[\"Sheet1\""),
        "{rep_json}"
    );

    // Clearing the warning suppresses the save prompt until the next structural mutation.
    eng.clear_unsupported_content();
    assert!(!eng.unsupported_content_native().has_unsupported());

    // Sheet rename affecting 3D/verbatim formula raises unshifted warning again.
    eng.rename_sheet_native(0, "RenamedSheet").unwrap();
    assert!(eng.unsupported_content_native().unshifted_formula_count > 0);
}

#[cfg(feature = "collab")]
#[test]
fn bug1_collab_delta_and_join_room_preserve_verbatim_formulas_and_cached_values() {
    let bytes = build_bug1_unparseable_workbook();
    let peer_a = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    // Genuine empty RSSV v1 state vector (`RSSV`, version 1, 0 entries) used when joining a room.
    let empty_sv: &[u8] = b"RSSV\x01\x00";
    let full_delta = peer_a.collab_export_delta_native(empty_sv).unwrap();

    let peer_b = WorkbookEngine::join_room_native("vi-VN", 2, &full_delta, 5000.0).unwrap();
    assert_eq!(peer_b.get_cell_formula(0, 0, 0).as_deref(), Some("=1+1"));
    assert_eq!(peer_b.get_cell_formula(0, 1, 0).as_deref(), Some("=SUM(Bang1[Gia])"));
    assert_eq!(peer_b.get_cell_display(0, 1, 0), "6");
    assert_eq!(peer_b.get_cell_formula(0, 1, 1).as_deref(), Some("=Bang1[Ten]"));
    assert_eq!(peer_b.get_cell_display(0, 1, 1), "OK");
    assert_eq!(peer_b.get_cell_formula(0, 3, 0).as_deref(), Some("=SUM(S1:S3!A1)"));
    assert_eq!(peer_b.get_cell_display(0, 3, 0), "10");
    assert_eq!(peer_b.get_cell_formula(0, 3, 1).as_deref(), Some("=SUM(S1:S3!Z9)"));
    assert_eq!(peer_b.get_cell_display(0, 3, 1), "#N/A");
    assert_eq!(peer_b.get_cell_formula(0, 5, 0).as_deref(), Some("=[@Gia]*2"));
    assert_eq!(peer_b.get_cell_display(0, 5, 0), "12");
    assert_eq!(peer_b.get_cell_formula(0, 6, 0).as_deref(), Some("=SUM([1]!Bang[Gia])"));
    assert_eq!(peer_b.get_cell_display(0, 6, 0), "100");
    assert_eq!(
        peer_b.get_cell_formula(0, 7, 0).as_deref(),
        Some("=SUM([1]Sheet1!A1:Sheet1!B2)")
    );
    assert_eq!(peer_b.get_cell_display(0, 7, 0), "200");

    let saved = peer_b.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let xml = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(xml.contains("<f>SUM(Bang1[Gia])</f>"), "{xml}");
    assert!(xml.contains("<f>SUM(S1:S3!A1)</f>"), "{xml}");
    assert!(xml.contains("<f>[@Gia]*2</f>"), "{xml}");
}

#[test]
fn bug1_cf_dv_and_defined_names_with_unparseable_formulas_roundtrip_verbatim() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>
    <definedName name="TblCol">Bang1[Gia]</definedName>
  </definedNames>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData>
  <conditionalFormatting sqref="A1:A5">
    <cfRule type="expression" priority="1"><formula>SUM(Bang1[Gia])&gt;0</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="1">
    <dataValidation type="custom" sqref="B1:B5"><formula1>SUM(S1:S3!A1)&gt;0</formula1></dataValidation>
  </dataValidations>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
    ]);

    let eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let out_wb = std::str::from_utf8(arch.get("xl/workbook.xml").unwrap()).unwrap();
    let out_s1 = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();

    assert!(out_wb.contains("Bang1[Gia]"), "DefinedName lost: {out_wb}");
    assert!(out_s1.contains("SUM(Bang1[Gia])&gt;0"), "CF formula lost: {out_s1}");
    assert!(out_s1.contains("SUM(S1:S3!A1)&gt;0"), "DV formula lost: {out_s1}");
}

#[test]
fn bug4_cross_workbook_paste_downgrades_external_formulas_and_preserves_existing_on_reject() {
    let bytes = build_bug1_unparseable_workbook();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    assert_eq!(eng.external_link_count(), 1);

    // Existing formula A1 (`=1+1`) MUST remain untouched when invalid `=[9]Sheet1!Q7` is rejected!
    let err = eng
        .set_cell_input_native(0, 0, 0, "=[9]Sheet1!Q7", 1000.0)
        .expect_err("invalid [9] must fail");
    assert!(err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));
    assert_eq!(eng.get_cell_formula(0, 0, 0).as_deref(), Some("=1+1"));
    assert_eq!(eng.get_cell_display(0, 0, 0), "2");

    // Valid `[1]` external link IS allowed on a workbook that has externalLink 1.
    eng.set_cell_input_native(0, 12, 0, "=[1]Sheet1!A1", 1500.0)
        .unwrap();
    assert_eq!(eng.get_cell_formula(0, 12, 0).as_deref(), Some("=[1]Sheet1!A1"));

    // CF & DV rules must also reject invalid `[9]`.
    let cf_fields: Vec<String> = [
        "kind",
        "formula",
        "formula1",
        "=[9]Sheet1!$A$1>0",
        "style.bgColor",
        "#FF0000",
    ]
    .into_iter()
    .map(str::to_string)
    .collect();
    let cf_err = eng
        .set_conditional_format_native(0, "", &[0, 0, 0, 0], cf_fields, (0, 0), 1600.0)
        .expect_err("CF rule with invalid [9] must fail");
    assert!(cf_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));

    let dv_fields: Vec<String> = [
        "kind",
        "custom",
        "formula1",
        "=[9]Sheet1!$A$1>0",
        "showError",
        "true",
        "errorStyle",
        "stop",
    ]
    .into_iter()
    .map(str::to_string)
    .collect();
    let dv_err = eng
        .set_data_validation_native(0, &[0, 0, 0, 0], dv_fields, (0, 0), 1700.0)
        .expect_err("DV rule with invalid [9] must fail");
    assert!(dv_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));

    // Cross-workbook paste WITHOUT cached values rejects foreign `[1]` (even though dest has link 1!).
    let paste_err = eng
        .paste_cells_native(
            0,
            &[15, 0, 15, 0],
            &[0, 0],
            "=[1]Sheet1!A1",
            None,
            "",
            &[],
            "all",
            "none",
            false,
            false,
            2000.0,
        )
        .expect_err("cross-workbook paste_cells without values must not bind foreign [1]");
    assert!(paste_err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));

    // Cross-workbook paste WITH cached values downgrades foreign `[1]` to cached value `42` + notice!
    eng.paste_cells_native(
        0,
        &[15, 0, 15, 1],
        &[0, 0],
        "=[1]Sheet1!A1\t=1+2",
        Some("42\t3"),
        "",
        &[],
        "all",
        "none",
        false,
        false,
        3000.0,
    )
    .unwrap();
    assert_eq!(eng.get_cell_formula(0, 15, 0), None);
    assert_eq!(eng.get_cell_display(0, 15, 0), "42");
    assert_eq!(eng.get_cell_formula(0, 15, 1).as_deref(), Some("=1+2"));
    assert_eq!(eng.get_cell_display(0, 15, 1), "3");
    assert_eq!(
        eng.take_last_paste_notice_json(),
        r#"{"code":"EXTERNAL_FORMULA_PASTED_AS_VALUES","count":1}"#
    );
    assert_eq!(eng.take_last_paste_notice_json(), "");
}

#[test]
fn bug2_local_timezone_for_today_now_dst_and_time_period_cf() {
    // 2026-12-27T22:00:00Z:
    //   - UTC (0):     2026-12-27 22:00:00
    //   - UTC+7 (+420): 2026-12-28 05:00:00  (Asia/Ho_Chi_Minh)
    //   - UTC+8 (+480): 2026-12-28 06:00:00  (Asia/Shanghai)
    let utc_ms: f64 = 1_798_408_800_000.0;

    let mut eng = WorkbookEngine::new("en-US");
    assert_eq!(eng.get_timezone_offset_minutes(), 0);
    eng.set_cell_input_native(0, 0, 0, "=TODAY()", utc_ms)
        .unwrap();
    eng.set_cell_input_native(0, 0, 1, "=YEAR(A1)*10000+MONTH(A1)*100+DAY(A1)", utc_ms)
        .unwrap();
    eng.set_cell_input_native(0, 1, 0, "=NOW()", utc_ms).unwrap();
    eng.set_cell_input_native(0, 1, 1, "=HOUR(A2)", utc_ms)
        .unwrap();

    // At UTC (0), date is 2026-12-27, hour is 22.
    assert_eq!(eng.get_cell_display(0, 0, 1), "20261227");
    assert_eq!(eng.get_cell_display(0, 1, 1), "22");

    // Switching to UTC+7 (+420) immediately recalculates TODAY(), NOW(), and dependents!
    eng.set_timezone_offset_minutes(420);
    assert_eq!(eng.get_timezone_offset_minutes(), 420);
    assert_eq!(eng.get_cell_display(0, 0, 1), "20261228");
    assert_eq!(eng.get_cell_display(0, 1, 1), "5");

    // Switching to UTC+8 (+480): date is still 2026-12-28, hour becomes 6.
    eng.set_timezone_offset_minutes(480);
    assert_eq!(eng.get_cell_display(0, 0, 1), "20261228");
    assert_eq!(eng.get_cell_display(0, 1, 1), "6");

    // America/New_York DST transition: 2026-03-08T07:30:00Z
    //   - EST (-300): 2026-03-08 02:30 (hour 2)
    //   - EDT (-240): 2026-03-08 03:30 (hour 3)
    let dst_utc_ms: f64 = 1_772_955_000_000.0;
    eng.set_clock_unix_ms(dst_utc_ms);
    eng.set_timezone_offset_minutes(-300);
    assert_eq!(eng.get_cell_display(0, 0, 1), "20260308");
    assert_eq!(eng.get_cell_display(0, 1, 1), "2");
    eng.set_timezone_offset_minutes(-240);
    assert_eq!(eng.get_cell_display(0, 1, 1), "3");

    // TimePeriod::Today conditional formatting rule at 2026-12-27T22:00:00Z under UTC+7:
    // Row 0 = 28/12/2026 (local today -> MUST receive #FFCC00 fill!)
    // Row 1 = 27/12/2026 (UTC today, local yesterday -> MUST NOT receive #FFCC00 fill!)
    let mut cf_eng = WorkbookEngine::new("vi-VN");
    cf_eng.set_timezone_offset_minutes(420);
    cf_eng.set_clock_unix_ms(utc_ms);
    cf_eng
        .set_cell_input_native(0, 0, 0, "28/12/2026", utc_ms)
        .unwrap();
    cf_eng
        .set_cell_input_native(0, 1, 0, "27/12/2026", utc_ms)
        .unwrap();
    let cf_fields: Vec<String> = [
        "kind",
        "timePeriod",
        "period",
        "today",
        "style.bgColor",
        "#FFCC00",
    ]
    .into_iter()
    .map(str::to_string)
    .collect();
    cf_eng
        .set_conditional_format_native(0, "", &[0, 0, 1, 0], cf_fields, (0, 0), utc_ms)
        .unwrap();

    let frame_len = cf_eng.render_viewport(0, 0.0, 0.0, 400.0, 200.0, 1.0);
    assert!(frame_len > 0);
    // Inspect encoded RSF1 frame bytes for our #FFCC00 fill color (0xFFFFCC00 little-endian: 00 CC FF FF):
    // Exactly ONE cell (28/12/2026) should receive the CF fill color!
    let buf = cf_eng.render_buffer_slice();
    let needle: [u8; 4] = 0xFFFF_CC00_u32.to_le_bytes();
    let hits = buf.windows(4).filter(|w| *w == needle).count();
    assert_eq!(
        hits, 1,
        "TimePeriod::Today CF at 05:00 UTC+7 must highlight exactly 28/12/2026 (not both or zero)"
    );
}

fn normalize_formula_for_invariant(formula: &str) -> String {
    let trimmed = formula.trim();
    let stripped = trimmed.strip_prefix('=').unwrap_or(trimmed);
    let clean = rspreadsheet_xlsx::strip_openxml_formula_prefixes(stripped);
    // Normalize whitespace outside quotes and ASCII case outside quotes/strings for canonical comparison.
    let mut out = String::with_capacity(clean.len());
    let mut in_double = false;
    let mut in_single = false;
    for ch in clean.chars() {
        if ch == '"' && !in_single {
            in_double = !in_double;
            out.push(ch);
            continue;
        }
        if ch == '\'' && !in_double {
            in_single = !in_single;
            out.push(ch);
            continue;
        }
        if !in_double && !in_single && ch.is_ascii_whitespace() {
            continue;
        }
        if !in_double && !in_single {
            out.push(ch.to_ascii_uppercase());
        } else {
            out.push(ch);
        }
    }
    out
}

fn collect_formulas_by_sheet_and_a1(
    bytes: &[u8],
) -> std::collections::BTreeMap<(String, String), String> {
    let (wb, deferred) =
        rspreadsheet_xlsx::read_xlsx_bytes(bytes, &rspreadsheet_xlsx::LoadOptions::default())
            .expect("read_xlsx_bytes");
    let mut out = std::collections::BTreeMap::new();
    for df in deferred {
        if let Some(sh) = wb.sheet(df.coord.sheet) {
            if let (Some(vr), Some(vc)) = (
                sh.rows.index_of(df.coord.row),
                sh.cols.index_of(df.coord.col),
            ) {
                let a1 = rspreadsheet_model::format_a1(vr, vc, false, false);
                out.insert((sh.name.clone(), a1), df.formula);
            }
        }
    }
    out
}

/// General open -> immediate save invariant: every formula cell in every worksheet of `bytes`
/// must round-trip with identical canonical formula (never borrowing another cell's formula or
/// disappearing), returning `(total_formulas, unparseable_formulas)`.
fn assert_open_save_formula_invariant(label: &str, bytes: &[u8]) -> (usize, usize) {
    let orig_map = collect_formulas_by_sheet_and_a1(bytes);
    let eng = WorkbookEngine::load_bytes_native(bytes, false)
        .unwrap_or_else(|e| panic!("{label}: load_bytes_native failed: {e}"));

    let (wb_orig, deferred_orig) =
        rspreadsheet_xlsx::read_xlsx_bytes(bytes, &rspreadsheet_xlsx::LoadOptions::default())
            .expect("read_xlsx_bytes");
    let mut sheet_name_to_idx: std::collections::HashMap<String, u16> =
        std::collections::HashMap::new();
    for (idx, sh) in wb_orig.sheets.iter().enumerate() {
        sheet_name_to_idx.insert(sh.name.clone(), idx as u16);
    }
    let mut unparseable_count = 0usize;
    for df in &deferred_orig {
        if let Some(sh) = wb_orig.sheet(df.coord.sheet) {
            if let (Some(&s_idx), Some(vr), Some(vc)) = (
                sheet_name_to_idx.get(&sh.name),
                sh.rows.index_of(df.coord.row),
                sh.cols.index_of(df.coord.col),
            ) {
                let snap = eng.cell_snapshot(s_idx, vr, vc);
                if snap.contains("\"unparseableFormula\":true") {
                    unparseable_count += 1;
                }
            }
        }
    }

    let saved = eng
        .save_xlsx_native()
        .unwrap_or_else(|e| panic!("{label}: save_xlsx_native failed: {e}"));
    let saved_map = collect_formulas_by_sheet_and_a1(&saved);

    let mut mismatches = Vec::new();
    for (key, orig_f) in &orig_map {
        match saved_map.get(key) {
            Some(saved_f) => {
                if normalize_formula_for_invariant(orig_f)
                    != normalize_formula_for_invariant(saved_f)
                {
                    mismatches.push(format!(
                        "{}!{}: orig={orig_f:?} != saved={saved_f:?}",
                        key.0, key.1
                    ));
                }
            }
            None => mismatches.push(format!(
                "{}!{}: MISSING after save (orig={orig_f:?})",
                key.0, key.1
            )),
        }
    }
    for (key, saved_f) in &saved_map {
        if !orig_map.contains_key(key) {
            mismatches.push(format!(
                "{}!{}: EXTRA formula after save ({saved_f:?})",
                key.0, key.1
            ));
        }
    }
    assert!(
        mismatches.is_empty(),
        "{label}: open->save formula invariant failed ({} mismatches, showing first 10):\n{}",
        mismatches.len(),
        mismatches
            .iter()
            .take(10)
            .cloned()
            .collect::<Vec<_>>()
            .join("\n")
    );
    (orig_map.len(), unparseable_count)
}

#[test]
fn bug1_general_open_save_formula_invariant_passes_on_mixed_unparseable_workbook() {
    let bytes = build_bug1_unparseable_workbook();
    let (total, unparseable) = assert_open_save_formula_invariant("bug1_fixture", &bytes);
    assert_eq!(total, 11);
    assert_eq!(unparseable, 8);
}

#[test]
fn bug1_preserved_table_data_dxf_id_reserves_dxfs_slots_in_styles_xml() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Main" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let sheet1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#;
    let table1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Bang1" displayName="Bang1" ref="A1:B2" totalsRowShown="0">
  <tableColumns count="2">
    <tableColumn id="1" name="Gia"/>
    <tableColumn id="2" name="Double" dataDxfId="0"><calculatedColumnFormula>Bang1[[#This Row],[Gia]]*2</calculatedColumnFormula></tableColumn>
  </tableColumns>
</table>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1" t="str"><v>Gia</v></c><c r="B1" t="str"><v>Double</v></c></row>
    <row r="2"><c r="A2"><v>5</v></c><c r="B2"><f>Bang1[[#This Row],[Gia]]*2</f><v>10</v></c></row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/tables/table1.xml", table1),
    ]);

    let eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let out_styles = std::str::from_utf8(arch.get("xl/styles.xml").unwrap()).unwrap();
    assert!(
        out_styles.contains("<dxfs count=\"1\"><dxf/></dxfs>"),
        "table1.xml dataDxfId=0 must reserve dxfs slot in xl/styles.xml, got:\n{out_styles}"
    );
}

/// Optional real-workbook invariant scan run against isolated temp copies pointed to by
/// `RSPREADSHEET_WORKNV_TMP_DIR` (never mutates originals).
#[test]
#[ignore]
fn bug1_real_workbooks_open_save_formula_invariant_from_env_dir() {
    let dir = std::env::var("RSPREADSHEET_WORKNV_TMP_DIR")
        .expect("set RSPREADSHEET_WORKNV_TMP_DIR to a temp copy directory");
    let mut entries: Vec<std::path::PathBuf> = Vec::new();
    fn walk(p: &std::path::Path, out: &mut Vec<std::path::PathBuf>) {
        if let Ok(rd) = std::fs::read_dir(p) {
            for ent in rd.flatten() {
                let path = ent.path();
                if path.is_dir() {
                    walk(&path, out);
                } else if path
                    .extension()
                    .and_then(|e| e.to_str())
                    .is_some_and(|e| e.eq_ignore_ascii_case("xlsx"))
                {
                    out.push(path);
                }
            }
        }
    }
    walk(std::path::Path::new(&dir), &mut entries);
    entries.sort();
    assert!(!entries.is_empty(), "no .xlsx files found in {dir}");

    let mut grand_total_formulas = 0usize;
    let mut grand_unparseable = 0usize;
    let mut files_full_roundtrip = 0usize;
    let mut files_reader_only = 0usize;

    for path in entries {
        let name = path
            .file_name()
            .and_then(|n| n.to_str())
            .unwrap_or("unknown");
        let meta_len = std::fs::metadata(&path).map(|m| m.len()).unwrap_or(0);
        let bytes = std::fs::read(&path).expect("read temp xlsx copy");
        if bytes.len() > rspreadsheet_wasm::MAX_WASM_INPUT_BYTES {
            // Exceeds 128 MiB WASM linear-memory cap: audit formulas directly via read_xlsx_bytes + CalcGraph.
            let opts = rspreadsheet_xlsx::LoadOptions {
                max_uncompressed_bytes: 1024 * 1024 * 1024,
                max_streamed_uncompressed_bytes: Some(4 * 1024 * 1024 * 1024),
                ..rspreadsheet_xlsx::LoadOptions::default()
            };
            let (wb, deferred) = rspreadsheet_xlsx::read_xlsx_bytes(&bytes, &opts)
                .unwrap_or_else(|e| panic!("{name}: read_xlsx_bytes failed: {e}"));
            let mut calc = rspreadsheet_calc::CalcGraph::new();
            let mut unp = 0usize;
            for df in &deferred {
                if calc
                    .parse_and_bind(&wb, (df.coord.sheet, df.coord.row, df.coord.col), &df.formula)
                    .is_err()
                {
                    unp += 1;
                }
            }
            grand_total_formulas += deferred.len();
            grand_unparseable += unp;
            files_reader_only += 1;
            println!(
                "[READER_AUDIT >128MiB] {name} ({meta_len} B): total_formulas={}, unparseable={unp}",
                deferred.len()
            );
            continue;
        }
        // Count exact unparseable formulas on matching sheet names accurately:
        let (wb_orig, deferred_orig) =
            rspreadsheet_xlsx::read_xlsx_bytes(&bytes, &rspreadsheet_xlsx::LoadOptions::default())
                .unwrap_or_else(|e| panic!("{name}: read_xlsx_bytes failed: {e}"));
        let mut calc = rspreadsheet_calc::CalcGraph::new();
        let mut unp = 0usize;
        let mut unp_samples: Vec<String> = Vec::new();
        for df in &deferred_orig {
            if calc
                .parse_and_bind(
                    &wb_orig,
                    (df.coord.sheet, df.coord.row, df.coord.col),
                    &df.formula,
                )
                .is_err()
            {
                unp += 1;
                if unp_samples.len() < 5 {
                    unp_samples.push(df.formula.clone());
                }
            }
        }
        let (total, _) = assert_open_save_formula_invariant(name, &bytes);
        grand_total_formulas += total;
        grand_unparseable += unp;
        files_full_roundtrip += 1;
        println!(
            "[INVARIANT PASS] {name} ({meta_len} B): total_formulas={total}, unparseable={unp}, samples={unp_samples:?}"
        );
    }
    println!(
        "SUMMARY: full_roundtrip_files={files_full_roundtrip}, reader_only_files={files_reader_only}, total_formulas={grand_total_formulas}, total_unparseable={grand_unparseable}"
    );
}

/// Helper invoked during live Excel COM verification to emit `WorkbookEngine`-saved `.xlsx` files
/// into an isolated temp directory pointed to by `RSPREADSHEET_EXCEL_COM_TMP_DIR`.
#[test]
#[ignore]
fn bug_batch_export_excel_com_fixtures() {
    let dir = std::path::PathBuf::from(
        std::env::var("RSPREADSHEET_EXCEL_COM_TMP_DIR")
            .expect("set RSPREADSHEET_EXCEL_COM_TMP_DIR"),
    );

    // 1. Bug #1: open -> save workbook with 8 unparseable formulas + 3 parseable formulas.
    let bug1_orig = build_bug1_unparseable_workbook();
    std::fs::write(dir.join("bug1_orig.xlsx"), &bug1_orig).unwrap();
    let mut bug1_eng = WorkbookEngine::load_bytes_native(&bug1_orig, false).unwrap();
    // Also verify Bug #4 rejection did NOT pollute the workbook before save.
    let _ = bug1_eng.set_cell_input_native(0, 10, 0, "=[9]Sheet1!Q7", 1000.0);
    let bug1_saved = bug1_eng.save_xlsx_native().unwrap();
    std::fs::write(dir.join("bug1_saved.xlsx"), &bug1_saved).unwrap();

    // 2. Bug #5: external DefinedName Rate=[1]Sheet1!$A$1, Rate2=Rate*1.1, unrelated edit -> save.
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Catalog.xlsx" TargetMode="External"/>
</Relationships>"#;

    let bug5_wb = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
  <definedNames>
    <definedName name="Rate">[1]Sheet1!$A$1</definedName>
    <definedName name="Rate2">Rate*1.1</definedName>
  </definedNames>
</workbook>"#;
    let bug5_ext = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
  </externalBook>
</externalLink>"#;
    let bug5_s1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="B1"><f>Rate*2</f><v>84</v></c><c r="D1"><v>10</v></c></row>
    <row r="2"><c r="B2"><f>Rate2*2</f><v>92.4</v></c></row>
  </sheetData>
</worksheet>"#;
    let bug5_orig = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", bug5_wb),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", bug5_s1),
        ("xl/externalLinks/externalLink1.xml", bug5_ext),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);
    let mut bug5_eng = WorkbookEngine::load_bytes_native(&bug5_orig, false).unwrap();
    bug5_eng.set_locale("en-US");
    bug5_eng.set_cell_input_native(0, 0, 3, "99", 1000.0).unwrap();
    bug5_eng.recalculate();
    std::fs::write(dir.join("bug5_saved.xlsx"), bug5_eng.save_xlsx_native().unwrap()).unwrap();

    // 3. Bug #6: mixed external formula recalculates live from externalLink1.xml cache -> save.
    let bug6_wb = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
    let bug6_ext = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/><sheetName val="Price"/></sheetNames>
    <definedNames><definedName name="ExtRate" refersTo="=Sheet1!$A$1"/></definedNames>
    <sheetDataSet>
      <sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row></sheetData>
      <sheetData sheetId="1">
        <row r="1"><cell r="A1" t="str"><v>SKU1</v></cell><cell r="B1"><v>100</v></cell></row>
        <row r="2"><cell r="A2" t="str"><v>SKU2</v></cell><cell r="B2"><v>250</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let bug6_s1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="B1"><f>[1]Sheet1!A1+C1</f><v>52</v></c><c r="C1"><v>10</v></c></row>
    <row r="2"><c r="B2"><f>VLOOKUP(C2,[1]Price!$A:$B,2,FALSE)</f><v>100</v></c><c r="C2" t="str"><v>SKU1</v></c></row>
    <row r="3"><c r="B3"><f>[1]!ExtRate*C1</f><v>420</v></c></row>
    <row r="4"><c r="B4"><f>[1]Sheet1!Z99+C1</f><v>555</v></c></row>
  </sheetData>
</worksheet>"#;
    let bug6_orig = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", bug6_wb),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", bug6_s1),
        ("xl/externalLinks/externalLink1.xml", bug6_ext),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);
    let mut bug6_eng = WorkbookEngine::load_bytes_native(&bug6_orig, false).unwrap();
    bug6_eng.set_locale("en-US");
    bug6_eng.set_cell_input_native(0, 0, 2, "20", 1000.0).unwrap();
    bug6_eng.set_cell_input_native(0, 1, 2, "SKU2", 2000.0).unwrap();
    std::fs::write(dir.join("bug6_saved.xlsx"), bug6_eng.save_xlsx_native().unwrap()).unwrap();
}

/// Helper for live Excel COM round-trip of an Excel-generated workbook via env vars
/// `RSPREADSHEET_RT_IN` -> `RSPREADSHEET_RT_OUT`.
#[test]
#[ignore]
fn bug_batch_roundtrip_single_file_from_env() {
    let in_path = std::env::var("RSPREADSHEET_RT_IN").expect("RSPREADSHEET_RT_IN");
    let out_path = std::env::var("RSPREADSHEET_RT_OUT").expect("RSPREADSHEET_RT_OUT");
    let bytes = std::fs::read(&in_path).expect("read input xlsx");
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).expect("load_bytes_native");
    eng.set_locale("en-US");
    if std::env::var("RSPREADSHEET_RT_EDIT").ok().as_deref() == Some("1") {
        // Edit C6 (row 5, col 2) from 10 -> 20 and unrelated D1 (row 0, col 3) -> 99.
        eng.set_cell_input_native(0, 5, 2, "20", 1000.0).unwrap();
        eng.set_cell_input_native(0, 0, 3, "99", 2000.0).unwrap();
        // Verify Bug #4 rejection does not corrupt workbook.
        let err = eng
            .set_cell_input_native(0, 9, 0, "=[9]Sheet1!Q7", 3000.0)
            .expect_err("invalid [9] must be rejected");
        assert!(err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));
    }
    let saved = eng.save_xlsx_native().expect("save_xlsx_native");
    std::fs::write(&out_path, &saved).expect("write output xlsx");
    println!(
        "Rust engine readback: A1={:?}({}) A2={:?}({}) A4={:?}({}) A6={:?}({}) A7={:?}({}) H2={:?}({})",
        eng.get_cell_formula(0, 0, 0),
        eng.get_cell_display(0, 0, 0),
        eng.get_cell_formula(0, 1, 0),
        eng.get_cell_display(0, 1, 0),
        eng.get_cell_formula(0, 3, 0),
        eng.get_cell_display(0, 3, 0),
        eng.get_cell_formula(0, 5, 0),
        eng.get_cell_display(0, 5, 0),
        eng.get_cell_formula(0, 6, 0),
        eng.get_cell_display(0, 6, 0),
        eng.get_cell_formula(0, 1, 7),
        eng.get_cell_display(0, 1, 7),
    );
}
