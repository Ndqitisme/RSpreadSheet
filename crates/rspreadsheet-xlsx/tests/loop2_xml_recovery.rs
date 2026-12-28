//! Regression tests for illegal XML 1.0 character recovery (`&#x0;`, `&#0;`, `&#xFFFE;`,
//! `&#xFFFF;`, `0x01..=0x08`, `0x0B`, `0x0C`, `0x0E..=0x1F`, and raw NUL/control bytes) across
//! both eager and streaming `.xlsx` readers and strict XML 1.0 output sanitization on save.

use quick_xml::Reader;
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use rspreadsheet_model::{
    CellComment, CellCoord, CellStyle, CellValue, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DataValidationKind, DataValidationRule, DefinedName, DxfStyle,
    FormulaId, HeaderFooterSetup, Hyperlink, RuleId, StableRange, TableColumnDef, TableDef,
    TableStyleInfo, TextOperator, ValidationErrorStyle, Workbook,
};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, FormulaExport, LoadOptions, MapFormulaSource, OpcArchive, OpcWriter,
    XlsxStreamLoader, read_xlsx_bytes, write_xlsx_bytes,
};

fn build_raw_xlsx(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for &(path, body) in parts {
        opc.add_auto(path, body).unwrap();
    }
    opc.finish()
}

fn assert_all_zip_xml_parts_strict_xml10(xlsx_bytes: &[u8]) {
    let archive = OpcArchive::read(xlsx_bytes).unwrap();
    for (name, raw) in archive.entries() {
        if !(name.ends_with(".xml") || name.ends_with(".rels")) {
            continue;
        }
        let text = std::str::from_utf8(raw)
            .unwrap_or_else(|e| panic!("non-UTF8 XML part {name}: {e}"));
        for ch in text.chars() {
            let valid = matches!(
                ch,
                '\t' | '\n' | '\r' | '\u{20}'..='\u{D7FF}' | '\u{E000}'..='\u{FFFD}' | '\u{10000}'..='\u{10FFFF}'
            );
            assert!(
                valid,
                "saved XML part {name} contains raw illegal XML 1.0 character U+{:04X}: {text}",
                ch as u32
            );
        }

        let mut reader = Reader::from_reader(raw.as_slice());
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();
        loop {
            buf.clear();
            let ev = reader
                .read_event_into(&mut buf)
                .unwrap_or_else(|e| panic!("strict quick-xml read failed on {name}: {e}"));
            match ev {
                Event::Start(ref e) | Event::Empty(ref e) => {
                    for attr_res in e.attributes() {
                        let attr = attr_res
                            .unwrap_or_else(|err| panic!("invalid attr in {name}: {err}"));
                        attr.normalized_value(XmlVersion::Implicit1_0)
                            .unwrap_or_else(|err| {
                                panic!("strict XML 1.0 attr normalization failed in {name}: {err}")
                            });
                    }
                }
                Event::GeneralRef(ref r) => {
                    r.resolve_char_ref().unwrap_or_else(|err| {
                        panic!("strict XML 1.0 char ref failed in {name}: {err}")
                    });
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
}

#[test]
fn u_xml_illegal_char_refs_and_raw_nul_recover_across_eager_and_streaming_and_save_valid_xml10() {
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="AdA&#x0;Sheet" sheetId="1" r:id="rId1"/>
  </sheets>
  <definedNames>
    <definedName name="CleanRate" comment="note&#x0;here">Sheet1!$A$1&#x0;+1</definedName>
  </definedNames>
  <extLst>
    <ext uri="{11111111-2222-3333-4444-555555555555}">
      <customTag attr="ok&#x0;">val&#x0;&#xFFFE;ok</customTag>
    </ext>
  </extLst>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"#;
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri&#x0;"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;

    // Include `&#x0;&#x0;Ɛ&#x0;` (`AdA.xlsx` signature), `&#0;`, `&#x1;`, `&#x8;`, `&#xB;`, `&#xC;`,
    // `&#xE;`, `&#x1F;`, `&#xFFFE;`, `&#xFFFF;`, AND raw `0x00` + `0x07` bytes!
    let mut sst = Vec::new();
    sst.extend_from_slice(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"2\" uniqueCount=\"2\">\
         <si><t>&#x0;&#x0;Ɛ&#x0;&#0;&#x1;&#x8;&#xB;&#xC;&#xE;&#x1F;&#xFFFE;&#xFFFF;</t></si>\
         <si><t>Raw"
            .as_bytes(),
    );
    sst.push(0x00);
    sst.push(0x07);
    sst.extend_from_slice(b"End</t></si></sst>");

    let mut sheet1 = Vec::new();
    sheet1.extend_from_slice(
        b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
          <worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
          <sheetData>\
            <row r=\"1\">\
              <c r=\"A1\" t=\"s\"><v>0</v></c>\
              <c r=\"B1\" t=\"s\"><v>1</v></c>\
              <c r=\"C1\" t=\"inlineStr\"><is><t>In&#x0;line",
    );
    sheet1.push(0x00);
    sheet1.extend_from_slice(
        b"Ok</t></is></c>\
              <c r=\"D1\"><f>10&#x0;+5</f><v>15</v></c>\
            </row>\
          </sheetData>\
          </worksheet>",
    );

    let sheet1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
</Relationships>"#;
    let comments1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Alice&#x0;</author></authors>
  <commentList>
    <comment ref="A1" authorId="0"><text><t>Hello&#x0;Note</t></text></comment>
  </commentList>
</comments>"#;

    let bytes = build_raw_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/sharedStrings.xml", &sst),
        ("xl/worksheets/sheet1.xml", &sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/comments1.xml", comments1),
    ]);

    // 1. Eager reader:
    let (wb_eager, deferred_eager) = read_xlsx_bytes(&bytes, &LoadOptions::default())
        .expect("eager read_xlsx_bytes must recover from &#x0; and raw NUL");
    assert_eq!(wb_eager.sheets[0].name, "AdASheet");
    let v_a1 = wb_eager.sheets[0].get_value_at(0, 0);
    let CellValue::Text(sid_a1) = v_a1 else {
        panic!("expected Text at A1, got {v_a1:?}");
    };
    assert_eq!(wb_eager.strings.resolve(sid_a1), Some("Ɛ"));
    let CellValue::Text(sid_b1) = wb_eager.sheets[0].get_value_at(0, 1) else {
        panic!("expected Text at B1");
    };
    assert_eq!(wb_eager.strings.resolve(sid_b1), Some("RawEnd"));
    let CellValue::Text(sid_c1) = wb_eager.sheets[0].get_value_at(0, 2) else {
        panic!("expected Text at C1");
    };
    assert_eq!(wb_eager.strings.resolve(sid_c1), Some("InlineOk"));
    assert_eq!(deferred_eager.len(), 1);
    assert_eq!(deferred_eager[0].formula, "10+5");

    // 2. Streaming reader (`XlsxStreamLoader`):
    let mut loader = XlsxStreamLoader::start(bytes.clone(), LoadOptions::default())
        .expect("XlsxStreamLoader::start must recover from &#x0; and raw NUL");
    while !loader
        .step(64)
        .expect("XlsxStreamLoader::step must recover from &#x0; and raw NUL")
    {}
    let (mut wb_stream, _) = loader.finish().unwrap();
    let CellValue::Text(s_a1) = wb_stream.sheets[0].get_value_at(0, 0) else {
        panic!("expected Text at A1 in streaming load");
    };
    assert_eq!(wb_stream.strings.resolve(s_a1), Some("Ɛ"));

    // 3. Inject raw `\0` / control chars into non-ST_Xstring model fields and save -> every XML part
    //    in the saved `.xlsx` MUST pass strict W3C XML 1.0 parsing with 0 `IllegalCharacter`!
    wb_stream.sheets[0].name = "Clean\0Tab\u{0007}".to_string();
    wb_stream.defined_names.push(DefinedName {
        name: "My\0Name".to_string(),
        scope: None,
        formula: "=1\0+2".to_string(),
        comment: Some("Comment\0Text".to_string()),
        hidden: false,
    });
    let st_nul = wb_stream
        .styles
        .try_intern(CellStyle {
            font_family: Some("Arial\0".to_string()),
            num_fmt_id: 164,
            num_fmt_code: Some("0.00\0".to_string()),
            ..CellStyle::default()
        })
        .unwrap();
    let (r0, c0) = wb_stream.sheets[0].ensure_cell_ids(0, 0).unwrap();
    let (r2, _) = wb_stream.sheets[0].ensure_cell_ids(2, 0).unwrap();
    let (r3, _) = wb_stream.sheets[0].ensure_cell_ids(3, 0).unwrap();
    let sheet_id = wb_stream.sheets[0].id;
    wb_stream.sheets[0].set_style(r0, c0, st_nul);
    wb_stream.sheets[0].set_formula(r0, c0, Some(FormulaId(1)));
    wb_stream.sheets[0].set_comment(
        r0,
        c0,
        Some(CellComment {
            author: "Bob\0".to_string(),
            text: "Note\0Body".to_string(),
            resolved: false,
        }),
    );
    wb_stream.sheets[0].set_hyperlink(
        r0,
        c0,
        Some(Hyperlink {
            target: "https://example.com/\0path".to_string(),
            location: Some("Sheet1!A1\0".to_string()),
            tooltip: Some("Tip\0Here".to_string()),
            display: Some("Link\0Text".to_string()),
        }),
    );
    wb_stream.sheets[0].page_setup.header_footer = HeaderFooterSetup {
        odd_header: Some("&CHeader\0Text".to_string()),
        ..HeaderFooterSetup::default()
    };
    let single_sr = StableRange {
        start_row: r0,
        start_col: c0,
        end_row: r0,
        end_col: c0,
    };
    wb_stream.sheets[0]
        .data_validations
        .push(DataValidationRule {
            id: RuleId(1),
            ranges: vec![single_sr],
            kind: DataValidationKind::Whole {
                operator: ComparisonOperator::GreaterThan,
                formula1: "0\0".to_string(),
                formula2: None,
            },
            allow_blank: true,
            show_input_message: true,
            prompt_title: Some("Title\0".to_string()),
            prompt_message: Some("Prompt\0".to_string()),
            show_error_message: true,
            error_style: ValidationErrorStyle::Stop,
            error_title: Some("ErrTitle\0".to_string()),
            error_message: Some("ErrMsg\0".to_string()),
        });
    wb_stream.sheets[0]
        .conditional_formats
        .push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![single_sr],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::Text {
                operator: TextOperator::Contains,
                text: "abc\0def".to_string(),
                style: DxfStyle::default(),
            },
        });
    wb_stream.sheets[0].tables.push(TableDef {
        id: 1,
        name: "Tbl\0One".to_string(),
        display_name: "Tbl\0One".to_string(),
        range: StableRange {
            start_row: r2,
            start_col: c0,
            end_row: r3,
            end_col: c0,
        },
        header_row_count: 1,
        totals_row_count: 0,
        columns: vec![TableColumnDef {
            id: 1,
            col: c0,
            name: "Col\0A".to_string(),
            calculated_column_formula: Some("1\0+1".to_string()),
            totals_row_label: None,
            totals_row_function: None,
            totals_row_formula: None,
        }],
        style_info: TableStyleInfo {
            style_name: Some("TableStyleMedium2\0".to_string()),
            ..TableStyleInfo::default()
        },
        auto_filter: None,
    });

    let mut fsrc = MapFormulaSource::default();
    fsrc.insert_coord(
        CellCoord::new(sheet_id, r0, c0),
        FormulaExport {
            xml_formula: "\"Ɛ\"\0".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );

    let saved = write_xlsx_bytes(&wb_stream, &fsrc).expect("write_xlsx_bytes must succeed");
    assert_all_zip_xml_parts_strict_xml10(&saved);

    // Round-trip re-read must also succeed cleanly!
    let (reloaded, _) =
        read_xlsx_bytes(&saved, &LoadOptions::default()).expect("saved .xlsx must reload cleanly");
    assert_eq!(reloaded.sheets[0].name, "CleanTab");
    let _ = EmptyFormulaSource;
    let _ = Workbook::empty;
}
