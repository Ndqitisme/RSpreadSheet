//! The direct reader of ordinary cells must read exactly what the XML reader reads, and the row
//! writer must write the text it always wrote.

use rspreadsheet_model::{CellError, CellValue, FormulaId, RichTextRun, Workbook};
use rspreadsheet_xlsx::{
    DeferredFormula, FormulaExport, LoadOptions, MapFormulaSource, OpcArchive, OpcWriter,
    XlsxStreamLoader, read_xlsx_bytes, write_xlsx_bytes,
};

const SST: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="9" uniqueCount="9">"#,
    r#"<si><t>Nguyễn &amp; con</t></si><si><t xml:space="preserve">  hai  </t></si>"#,
    r#"<si><r><rPr><b/></rPr><t>đậm</t></r><r><t> thường</t></r></si><si><t/></si><si/>"#,
    "<si><t>dòng\r\nmới &#10;&#x41;</t></si>",
    r#"<si><t>_x0041_ ＡＢ</t></si>
 <si><t>sau khoảng trắng</t></si><!-- ghi chú --><si><t>cuối</t></si></sst>"#
);

const STYLES: &str = concat!(
    r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
    r#"<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="12"/><name val="Arial"/></font></fonts>"#,
    r#"<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>"#,
    r#"<cellXfs count="3"><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="1"/><xf numFmtId="14" fontId="0"/></cellXfs></styleSheet>"#
);

const ROWS: &str = concat!(
    // Every ordinary shape, then the same after a cell that is not ordinary.
    r#"<row r="1"><c r="A1"><v>1.5</v></c><c r="B1" s="1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c>"#,
    r#"<c r="D1" t="b"><v>1</v></c><c r="E1" t="n" s="2"><v>-1.25E-3</v></c><c r="F1" s="1"/>"#,
    r#"<c r="G1"><f>A1*2</f><v>3</v></c><c r="H1" t="str"><f>IF(A1&gt;1,&quot;Lớn&quot;,"")</f><v>Lớn _x0041_</v></c>"#,
    r#"<c r="I1" t="str"><f>""</f><v></v></c><c r="J1"><f>NOW()</f></c><c r="K1" t="e"><f>1/0</f><v>#DIV/0!</v></c>"#,
    r#"<c r="L1" t="inlineStr"><is><t>trong ô</t></is></c><c r="M1"><v>12345678901234567890</v></c></row>"#,
    // Shared formulas, an array formula, rich text and numbers written in unusual ways.
    r#"<row r="2"><c r="A2"><f t="shared" ref="A2:A4" si="0">A1+1</f><v>2.5</v></c><c r="B2" t="s"><v>2</v></c>"#,
    r#"<c r="C2" t="s"><v>5</v></c><c r="D2"><f t="array" ref="D2:E2">SEQUENCE(1,2)</f><v>1</v></c><c r="E2"><v>2</v></c>"#,
    "<c r=\"F2\"><v> 7 </v></c><c r=\"G2\"><v>\n8</v></c><c r=\"H2\"><v>1e400</v></c><c r=\"I2\"><v>chữ</v></c><c r=\"J2\"><v/></c>",
    r#"<c r="K2" s="99"><v>3</v></c><c r="L2" cm="1" vm="2"><v>4</v></c><c r="M2" t="d"><v>2026-06-01</v></c></row>"#,
    // No references, spaces and comments between cells, other quotes, a formula with an entity.
    "<row><c><f t=\"shared\" si=\"0\"/><v>3.5</v></c> <c t='s'><v>6</v></c>\n<!-- x --><c><v>5</v></c><c s=\"1\"><v>6</v></c>",
    r#"<c r="AA3"><f>&apos;Tờ 1&apos;!A1&amp;"&lt;"</f><v>7</v></c><c><v><![CDATA[8]]></v></c><c t="s"><v>8</v></c></row>"#,
    r#"<row r="4"><c r="A4"><f t="shared" si="0"/></c><c r="C4" t="s"><v>3</v></c><c r="B4" t="s"><v>4</v></c>"#,
    r#"<c r="D4" t="s"><v>7</v></c><c r="E4"><f>_xlfn.XLOOKUP(1,A:A,B:B)</f><v>1</v><extLst><ext uri="x"/></extLst></c>"#,
    r#"<c r="F4"><f>  </f><v>9</v></c><c r="G4" t="b"><v>0</v></c><c r="H4" t="str"><v>&#65;b</v></c></row>"#
);

fn xlsx(sheet_rows: &str, sst: &str) -> Vec<u8> {
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{sheet_rows}</sheetData></worksheet>"#
    );
    let mut opc = OpcWriter::with_deflate_level(1);
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"#),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#),
        ("xl/workbook.xml", r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Tờ 1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ("xl/_rels/workbook.xml.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#),
        ("xl/worksheets/sheet1.xml", sheet.as_str()),
        ("xl/sharedStrings.xml", sst),
        ("xl/styles.xml", STYLES),
    ];
    for (path, body) in parts {
        opc.add_auto(path, body.as_bytes()).unwrap();
    }
    opc.finish()
}

fn stream(bytes: &[u8], step: usize) -> (Workbook, Vec<DeferredFormula>) {
    let mut loader = XlsxStreamLoader::start(bytes.to_vec(), LoadOptions::default()).unwrap();
    while !loader.step(step).unwrap() {}
    loader.finish().unwrap()
}

/// Every cell and formula, written out.
fn contents((wb, formulas): &(Workbook, Vec<DeferredFormula>)) -> Vec<String> {
    let mut out = Vec::new();
    for sh in &wb.sheets {
        sh.for_each_populated_cell(|r, c, rid, cid, cell| {
            let value = match &cell.value {
                CellValue::Text(sid) => format!("{:?}", wb.strings.get(*sid)),
                CellValue::Number(n) => format!("{n} {:x}", n.to_bits()),
                other => format!("{other:?}"),
            };
            out.push(format!(
                "R{r}C{c} {value} {:?} {:?} {:?}",
                cell.formula,
                wb.styles.get(cell.style),
                sh.get_rich_text(rid, cid)
            ));
        });
    }
    out.extend(formulas.iter().map(|f| format!("{f:?}")));
    out
}

#[test]
fn ordinary_cells_read_the_same_directly_and_through_the_xml_reader() {
    // A second space or one before `>` changes nothing in XML, but no cell is ordinary any more.
    let slow = xlsx(&ROWS.replace("<c ", "<c  ").replace("<c>", "<c >"), &SST.replace("<si>", "<si >"));
    let slow = contents(&stream(&slow, 8192));
    assert!(slow.len() > 40, "{slow:#?}");
    let direct = xlsx(ROWS, SST);
    for step in [1, 3, 8192] {
        assert_eq!(contents(&stream(&direct, step)), slow, "step {step}");
    }
    let whole = read_xlsx_bytes(&direct, &LoadOptions::default()).unwrap();
    assert_eq!(contents(&whole), slow);
}

/// The Open XML SDK writes `<x:c r="A1"><x:v>`.
#[test]
fn tags_with_a_namespace_prefix_read_the_same() {
    let prefixed = |xml: &str| {
        let mut out = String::new();
        for (i, part) in xml.split('<').enumerate() {
            let (slash, name) = part.strip_prefix('/').map_or(("", part), |name| ("/", name));
            let is_tag = name.starts_with(|c: char| c.is_ascii_alphabetic());
            out.push_str(if i == 0 { "" } else { "<" });
            out.push_str(slash);
            out.push_str(if i > 0 && is_tag { "x:" } else { "" });
            out.push_str(name);
        }
        out
    };
    let expected = contents(&stream(&xlsx(ROWS, SST), 8192));
    let bytes = xlsx(&prefixed(ROWS), &prefixed(SST));
    for step in [1, 8192] {
        assert_eq!(contents(&stream(&bytes, step)), expected, "step {step}");
    }
    // Tags of different prefixes do not make a plain cell together.
    let mixed = xlsx(r#"<row r="1"><x:c r="A1"><v>1</v></x:c><c r="B1"><x:v>2</x:v></c></row>"#, SST);
    assert_eq!(contents(&stream(&mixed, 8192)).len(), 2);
}

#[test]
fn a_cell_cut_by_the_read_buffer_is_read_whole() {
    let mut rows = String::new();
    for r in 1..=9000 {
        rows.push_str(&format!(
            r#"<row r="{r}"><c r="A{r}"><v>{r}.25</v></c><c r="B{r}" t="str"><f>A{r}&amp;"é"</f><v>{r}.25é</v></c><c r="C{r}" t="s"><v>{}</v></c></row>"#,
            r % 2
        ));
    }
    let loaded = stream(&xlsx(&rows, SST), 500);
    let (wb, formulas) = &loaded;
    assert_eq!(formulas.len(), 9000);
    let sh = &wb.sheets[0];
    for r in 0..9000u32 {
        let value = |c| {
            let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
            sh.get_value(rid, cid)
        };
        let text = |c| match value(c) {
            CellValue::Text(sid) => wb.strings.get(sid).to_string(),
            other => panic!("{other:?}"),
        };
        assert_eq!(value(0), CellValue::Number(f64::from(r) + 1.25));
        assert_eq!(text(1), format!("{}.25é", r + 1));
        assert_eq!(formulas[r as usize].formula, format!("A{}&\"é\"", r + 1));
        assert_eq!(text(2), if r % 2 == 0 { "  hai  " } else { "Nguyễn & con" });
    }
}

#[test]
fn malformed_cells_are_still_refused() {
    for bad in [
        r#"<c r="A1" t="s"><v>77</v></c>"#,
        r#"<c r="A1"><v>1</f></c>"#,
        r#"<c r="A1"><v>&nope;</v></c>"#,
        r#"<c r="1A"><v>1</v></c>"#,
    ] {
        let bytes = xlsx(&format!(r#"<row r="1">{bad}</row>"#), SST);
        assert!(read_xlsx_bytes(&bytes, &LoadOptions::default()).is_err(), "{bad}");
    }
}

#[test]
fn rows_are_written_as_before() {
    let mut wb = Workbook::new();
    let sheet = wb.sheets[0].id;
    let mut put = |r: u32, c: u32, value: CellValue, fid: Option<u32>| {
        let sh = wb.sheet_mut(sheet).unwrap();
        sh.ensure_grid_size(r + 1, c + 1).unwrap();
        let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
        sh.set_value(rid, cid, value);
        sh.set_formula(rid, cid, fid.map(FormulaId));
        (rid, cid)
    };
    for (c, n) in [0.0, -0.0, 1.0, -42.0, 0.1 + 0.2, 1e15, -1e15, 999_999_999_999_999.0, 1e21, 1.5e-7, 1.0 / 3.0]
        .into_iter()
        .enumerate()
    {
        put(0, c as u32, CellValue::Number(n), None);
    }
    put(1, 26, CellValue::Bool(true), None);
    put(1, 702, CellValue::Error(CellError::Div0), None);
    put(2, 1, CellValue::Number(3.0), Some(1));
    put(2, 2, CellValue::Error(CellError::Spill), Some(2));
    put(2, 3, CellValue::Empty, Some(3));
    let plain = wb.strings.intern("a <b> & \"c\" 'd'\r\u{1}");
    let formula_text = wb.strings.intern("Nhỏ _x0041_ <");
    let rich = wb.strings.intern("đậm");
    let sh = wb.sheet_mut(sheet).unwrap();
    sh.ensure_grid_size(5, 5).unwrap();
    let (r3, a) = sh.cell_ids_at(3, 0).unwrap();
    let b = sh.cols.id_at(1).unwrap();
    let c = sh.cols.id_at(2).unwrap();
    let d = sh.cols.id_at(3).unwrap();
    sh.set_value(r3, a, CellValue::Text(plain));
    sh.set_value(r3, b, CellValue::Text(formula_text));
    sh.set_formula(r3, b, Some(FormulaId(4)));
    // A text inside another cell's array result.
    sh.set_value(r3, c, CellValue::Text(rich));
    sh.set_value(r3, d, CellValue::Text(rich));
    sh.set_rich_text(r3, d, Some(vec![RichTextRun { text: "đậm".into(), bold: true, ..RichTextRun::default() }]));

    let mut formulas = MapFormulaSource::new();
    for (id, xml_formula, spill_ref) in [
        (1, "XLOOKUP(1,A:A,B:B)+ROUND(1,2)", None),
        (2, "A1:A3", Some("C3:C5")),
        (3, "ROUND (A1,2)", None),
        (4, "IF(A1<2,\"a&b\",'x y'!A1)\u{1}", None),
    ] {
        formulas.insert_formula_id(
            FormulaId(id),
            FormulaExport {
                xml_formula: xml_formula.to_string(),
                is_dynamic_array: false,
                spill_ref: spill_ref.map(str::to_string),
            },
        );
    }
    let bytes = write_xlsx_bytes(&wb, &formulas).unwrap();
    let zip = OpcArchive::read(&bytes).unwrap();
    let part = |name: &str| String::from_utf8(zip.get(name).unwrap().to_vec()).unwrap();
    let xml = part("xl/worksheets/sheet1.xml");
    let from = xml.find("<sheetData>").unwrap();
    let to = xml.find("</sheetData>").unwrap();
    assert_eq!(
        &xml[from + 11..to],
        concat!(
            r#"<row r="1"><c r="A1"><v>0</v></c><c r="B1"><v>0</v></c><c r="C1"><v>1</v></c><c r="D1"><v>-42</v></c>"#,
            r#"<c r="E1"><v>0.3</v></c><c r="F1"><v>1000000000000000</v></c><c r="G1"><v>-1000000000000000</v></c>"#,
            r#"<c r="H1"><v>999999999999999</v></c><c r="I1"><v>1000000000000000000000</v></c><c r="J1"><v>0.00000015</v></c>"#,
            r#"<c r="K1"><v>0.333333333333333</v></c></row>"#,
            r#"<row r="2"><c r="AA2" t="b"><v>1</v></c><c r="AAA2" t="e"><v>#DIV/0!</v></c></row>"#,
            r#"<row r="3"><c r="B3"><f>_xlfn.XLOOKUP(1,A:A,B:B)+ROUND(1,2)</f><v>3</v></c>"#,
            r##"<c r="C3" vm="1" t="e"><f t="array" ref="C3:C5">A1:A3</f><v>#VALUE!</v></c><c r="D3"><f>ROUND (A1,2)</f></c></row>"##,
            r#"<row r="4"><c r="A4" t="s"><v>0</v></c><c r="B4" t="str">"#,
            r#"<f>IF(A1&lt;2,&quot;a&amp;b&quot;,&apos;x y&apos;!A1)</f><v>Nhỏ _x005F_x0041_ &lt;</v></c><c r="C4" t="str"><v>đậm</v></c><c r="D4" t="s"><v>1</v></c></row>"#
        )
    );
    let sst = part("xl/sharedStrings.xml");
    assert!(
        sst.ends_with(concat!(
            r#"count="2" uniqueCount="2"><si><t>a &lt;b&gt; &amp; &quot;c&quot; &apos;d&apos;_x000D__x0001_</t></si>"#,
            r#"<si><r><rPr><b/></rPr><t>đậm</t></r></si></sst>"#
        )),
        "{sst}"
    );
}
