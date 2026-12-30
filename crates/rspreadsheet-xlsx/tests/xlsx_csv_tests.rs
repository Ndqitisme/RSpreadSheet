//! Comprehensive unit & integration test suite for `rspreadsheet-xlsx`:
//! - Pure-Rust OPC ZIP container (`STORED`, `DEFLATE`, Bit-3 `Data Descriptor`, `ZIP64`,
//!   `Path Traversal` guard, `Zip Bomb` WASM OOM guard, `Encrypted` flag & OLE2 `EncryptedPackage`).
//! - `.xlsx` Unknown Parts 100% byte-for-byte round-trip (`charts`, `pivotTables`, `pivotCache`,
//!   `drawings`, `media`, `slicers`, `vbaProject.bin`, `customXml`, `docProps`, `<extLst>`, `.rels`,
//!   `[Content_Types].xml`, worksheet `<drawing>` / `<legacyDrawing>`).
//! - Dynamic Array `.xlsx` export & reload (`_xlfn._xlws.FILTER`, `_xlfn.LET` / `_xlpm.`, `_xlfn.GROUPBY`,
//!   `xl/metadata.xml` `XLDAPR` `{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`, `cm="1"`, plus non-destructive
//!   splicing into an existing Rich Data `xl/metadata.xml` at `cm="2"`).
//! - ReoGrid `NOTICE.md` regression suite:
//!   - `2026-12-22`: Rich text `<r>` runs do NOT append a trailing newline; runs without `<sz>` do NOT panic;
//!     `<rPh>` furigana phonetic runs are ignored.
//!   - `2026-12-23`: `<c t="str">` (`"0518431563"`) and `<c t="inlineStr">` keep leading zeros as `CellValue::Text`.
//!   - `2026-12-02`: Shared formula slave appearing BEFORE master resolves cleanly without panic and preserves
//!     cached `<v>` values when `recalculate_on_load == false`.
//! - Styles (`theme1.xml` + `tint`, `indexedColors`, `fonts`, `fills`, `borders`, `numFmts`, `alignments`),
//!   Freeze Panes, Merged Cells, PageSetup (`Fit All Columns on One Page`, `Print_Area`, `Print_Titles`),
//!   `AutoFilter`, `DataValidation`, `ConditionalFormatting`, and `DenseNumericRow` fast-path.
//! - High-speed SIMD `.csv` / `.tsv` streaming reader & writer (`,`, `;`, `\t`, UTF-8 BOM, UTF-16LE BOM,
//!   RFC 4180 escaped quotes `""` & multiline cells, leading-zero preservation, Vietnamese diacritics,
//!   and 50,000-row × 10-col `DenseNumericRow` throughput benchmark).

use std::collections::HashSet;
use std::time::Instant;

use miniz_oxide::deflate::compress_to_vec;
use rspreadsheet_model::{
    AutoFilterState, BorderEdge, BorderStyle, CellBorders, CellCoord, CellError, CellStyle,
    CellValue, ColumnFilter, ColumnFilterKind, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DataValidationKind, DataValidationRule, DefinedName, DxfStyle,
    FormulaId, HorizontalAlign, MergedRegion, PageOrientation, PaperSize, RuleId, SheetVisibility,
    StableRange, StyleId, UnderlineStyle, ValidationErrorStyle, VerticalAlign, VisualRect,
    Workbook,
};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, FormulaExport, IoError, LoadOptions, MapFormulaSource, OpcArchive,
    OpcError, OpcWriter, SpreadsheetFileFormat, ZipCompression, detect_csv_delimiter,
    detect_format_magic, ensure_openxml_formula_prefixes, read_csv_streaming, read_xlsx_bytes,
    strip_openxml_formula_prefixes, translate_shared_formula, write_csv_bytes, write_xlsx_bytes,
};

#[test]
fn magic_format_detection() {
    assert_eq!(
        detect_format_magic(b"PK\x03\x04\x14\x00\x00\x00"),
        SpreadsheetFileFormat::Xlsx
    );
    assert_eq!(
        detect_format_magic(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00]),
        SpreadsheetFileFormat::Xls
    );
    assert_eq!(
        detect_format_magic(b"\xEF\xBB\xBFMa,Ten,SoTien\r\n001,An,50000\r\n"),
        SpreadsheetFileFormat::Csv
    );
    assert_eq!(detect_format_magic(b"a;b;c\n1;2;3"), SpreadsheetFileFormat::Csv);
    assert_eq!(detect_format_magic(b""), SpreadsheetFileFormat::Csv);
}

#[test]
fn opc_zip_stored_deflate_data_descriptor_zip64_and_security_guards() {
    // 1. Standard STORED + DEFLATE + Unicode entry names round-trip.
    let mut writer = OpcWriter::new();
    let stored_payload = b"\x89PNG\r\n\x1a\nraw_binary_media_bytes".to_vec();
    let deflated_payload = "<sst><si><t>Tiếng Việt ệộữẳ lặp lại nhiều lần</t></si></sst>"
        .repeat(40)
        .into_bytes();
    writer
        .add_entry("xl/media/image1.png", &stored_payload, ZipCompression::Stored)
        .unwrap();
    writer
        .add_entry(
            "xl/sharedStrings.xml",
            &deflated_payload,
            ZipCompression::Deflate,
        )
        .unwrap();

    // Reject path traversal at write time too!
    assert!(matches!(
        writer.add_auto("../evil.xml", b"bad"),
        Err(OpcError::PathTraversal(_))
    ));
    assert!(matches!(
        writer.add_auto("/etc/passwd", b"bad"),
        Err(OpcError::PathTraversal(_))
    ));
    assert!(matches!(
        writer.add_auto("C:\\Windows\\win.ini", b"bad"),
        Err(OpcError::PathTraversal(_))
    ));

    let zip_bytes = writer.finish();
    let archive = OpcArchive::read(&zip_bytes).unwrap();
    assert_eq!(archive.len(), 2);
    assert_eq!(
        archive.get("xl/media/image1.png").unwrap(),
        stored_payload.as_slice()
    );
    assert_eq!(
        archive.get("XL/SHAREDSTRINGS.XML").unwrap(),
        deflated_payload.as_slice()
    );

    // 2. Hand-crafted Bit-3 Data Descriptor (`flags = 0x0008`, zeroed local sizes/CRC + `0x08074b50` trailer).
    let dd_data = b"Streaming OPC entry written by System.IO.Packaging with bit 3!";
    let dd_comp = compress_to_vec(dd_data, 6);
    let dd_crc = crc32fast::hash(dd_data);
    let dd_name = b"xl/workbook.xml";
    let mut dd_zip = Vec::new();
    // Local File Header with flags = 0x0008 and crc/sizes = 0
    dd_zip.extend_from_slice(&0x0403_4B50u32.to_le_bytes());
    dd_zip.extend_from_slice(&20u16.to_le_bytes());
    dd_zip.extend_from_slice(&0x0008u16.to_le_bytes());
    dd_zip.extend_from_slice(&8u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0x0021u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u32.to_le_bytes()); // crc = 0 in local header!
    dd_zip.extend_from_slice(&0u32.to_le_bytes()); // comp_size = 0 in local header!
    dd_zip.extend_from_slice(&0u32.to_le_bytes()); // uncomp_size = 0 in local header!
    dd_zip.extend_from_slice(&(dd_name.len() as u16).to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(dd_name);
    dd_zip.extend_from_slice(&dd_comp);
    // Data Descriptor (16 bytes with optional signature `0x08074b50`)
    dd_zip.extend_from_slice(&0x0807_4B50u32.to_le_bytes());
    dd_zip.extend_from_slice(&dd_crc.to_le_bytes());
    dd_zip.extend_from_slice(&(dd_comp.len() as u32).to_le_bytes());
    dd_zip.extend_from_slice(&(dd_data.len() as u32).to_le_bytes());
    // Central Directory
    let cd_off = dd_zip.len() as u32;
    dd_zip.extend_from_slice(&0x0201_4B50u32.to_le_bytes());
    dd_zip.extend_from_slice(&20u16.to_le_bytes());
    dd_zip.extend_from_slice(&20u16.to_le_bytes());
    dd_zip.extend_from_slice(&0x0008u16.to_le_bytes());
    dd_zip.extend_from_slice(&8u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0x0021u16.to_le_bytes());
    dd_zip.extend_from_slice(&dd_crc.to_le_bytes());
    dd_zip.extend_from_slice(&(dd_comp.len() as u32).to_le_bytes());
    dd_zip.extend_from_slice(&(dd_data.len() as u32).to_le_bytes());
    dd_zip.extend_from_slice(&(dd_name.len() as u16).to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u32.to_le_bytes());
    dd_zip.extend_from_slice(&0u32.to_le_bytes()); // local offset = 0
    dd_zip.extend_from_slice(dd_name);
    let cd_size = (dd_zip.len() as u32) - cd_off;
    // EOCD
    dd_zip.extend_from_slice(&0x0605_4B50u32.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());
    dd_zip.extend_from_slice(&1u16.to_le_bytes());
    dd_zip.extend_from_slice(&1u16.to_le_bytes());
    dd_zip.extend_from_slice(&cd_size.to_le_bytes());
    dd_zip.extend_from_slice(&cd_off.to_le_bytes());
    dd_zip.extend_from_slice(&0u16.to_le_bytes());

    let parsed_dd = OpcArchive::read(&dd_zip).unwrap();
    assert_eq!(parsed_dd.get("xl/workbook.xml").unwrap(), dd_data);

    // 3. Hand-crafted ZIP64 archive (`0xFFFFFFFF` sentinels + `0x0001` extra + `0x06064b50` EOCD64 + `0x07064b50` Locator).
    let z64_bytes = build_synthetic_zip64_archive("xl/styles.xml", b"<styleSheet/>");
    let parsed_z64 = OpcArchive::read(&z64_bytes).unwrap();
    assert_eq!(
        parsed_z64.get("xl/styles.xml").unwrap(),
        b"<styleSheet/>".as_slice()
    );

    // 4. Malicious Path Traversal in Central Directory (`xl/../../evil.dll`).
    let evil_zip = build_raw_single_entry_zip("xl/../../evil.dll", b"payload", 0);
    assert!(matches!(
        OpcArchive::read(&evil_zip),
        Err(OpcError::PathTraversal(_))
    ));

    // 5. Encrypted ZIP entry (`flags = 0x0001`).
    let enc_zip = build_raw_single_entry_zip("xl/workbook.xml", b"secret", 0x0001);
    assert_eq!(
        read_xlsx_bytes(&enc_zip, &LoadOptions::default()),
        Err(IoError::Encrypted)
    );

    // 6. Zip Bomb / WASM OOM Guard (1 MiB of zeros deflated to ~1 KB, even with lying header!).
    let bomb_raw = vec![0u8; 1024 * 1024];
    let mut bomb_writer = OpcWriter::new();
    bomb_writer
        .add_entry("xl/worksheets/sheet1.xml", &bomb_raw, ZipCompression::Deflate)
        .unwrap();
    let mut bomb_zip = bomb_writer.finish();
    assert!(bomb_zip.len() < 4096);
    assert!(matches!(
        OpcArchive::read_with_limit(&bomb_zip, 64 * 1024),
        Err(OpcError::DecompressionLimitExceeded { .. })
    ));

    // Even if an attacker patches Central Directory `uncomp_size` to lie (`16` bytes instead of `1 MiB`),
    // `decompress_to_vec_with_limit` aborts at `64 KiB` without allocating `1 MiB`!
    patch_first_cd_uncomp_size(&mut bomb_zip, 16);
    assert!(matches!(
        OpcArchive::read_with_limit(&bomb_zip, 64 * 1024),
        Err(OpcError::DecompressionLimitExceeded { .. })
    ));
}

#[test]
fn xlsx_round_trip_preserves_unknown_parts_100_percent_byte_for_byte() {
    // Construct a realistic `.xlsm` / `.xlsx` package containing Charts, PivotTables, PivotCache,
    // Drawings, Media PNG, Slicers, VBA Macro `vbaProject.bin`, CustomXML, DocProps, and `<extLst>`.
    let chart_bytes = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:title/></c:chart></c:chartSpace>"#.to_vec();
    let pivot_bytes = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1"/>"#.to_vec();
    let pivot_cache_bytes = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="12"/>"#.to_vec();
    let drawing_bytes = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor/></xdr:wsDr>"#.to_vec();
    let slicer_bytes = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><slicer name="Slicer_KhuVuc"/></slicers>"#.to_vec();
    let vba_bytes: Vec<u8> = (0..=255u8)
        .cycle()
        .take(1024)
        .enumerate()
        .map(|(i, b)| if i < 8 { [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1][i] } else { b })
        .collect();
    let png_bytes: Vec<u8> = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR_EXACT_LOGO_BYTES\x00\xFF\xAA".to_vec();
    let custom_xml_bytes = br#"<?xml version="1.0" encoding="UTF-8"?><erpMeta company="BDT" fiscalYear="2026"/>"#.to_vec();
    let core_props_bytes = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">NDQ</dc:creator></cp:coreProperties>"#.to_vec();
    let vml_bytes = br#"<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="_x0000_s1025"/></xml>"#.to_vec();

    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>
  <Override PartName="/xl/slicers/slicer1.xml" ContentType="application/vnd.ms-excel.slicer+xml"/>
  <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"#;

    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"#;

    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>
</Relationships>"#;

    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr codeName="ThisWorkbook"/>
  <sheets>
    <sheet name="Báo cáo Q4" sheetId="1" r:id="rId1"/>
  </sheets>
  <extLst><ext uri="{99999999-AAAA-BBBB-CCCC-DDDDDDDDDDDD}"><x15:workbookPr xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" chartTrackingRefBase="1"/></ext></extLst>
</workbook>"#.as_bytes();

    let sheet_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>
</Relationships>"#;

    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:B2"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1"><v>1500</v></c>
    </row>
  </sheetData>
  <drawing r:id="rId1"/>
  <legacyDrawing r:id="rId2"/>
  <extLst><ext uri="{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}"><x14:slicerList xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicer r:id="rId99"/></x14:slicerList></ext></extLst>
</worksheet>"#;

    let sst_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><t>Doanh thu gốc</t></si>
</sst>"#.as_bytes();

    let mut opc = OpcWriter::new();
    opc.add_auto("[Content_Types].xml", content_types).unwrap();
    opc.add_auto("_rels/.rels", root_rels).unwrap();
    opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
    opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
    opc.add_auto("xl/worksheets/sheet1.xml", sheet1_xml).unwrap();
    opc.add_auto("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels).unwrap();
    opc.add_auto("xl/sharedStrings.xml", sst_xml).unwrap();
    opc.add_auto("xl/charts/chart1.xml", &chart_bytes).unwrap();
    opc.add_auto("xl/pivotTables/pivotTable1.xml", &pivot_bytes).unwrap();
    opc.add_auto("xl/pivotCache/pivotCacheDefinition1.xml", &pivot_cache_bytes).unwrap();
    opc.add_auto("xl/drawings/drawing1.xml", &drawing_bytes).unwrap();
    opc.add_auto("xl/drawings/vmlDrawing1.vml", &vml_bytes).unwrap();
    opc.add_auto("xl/slicers/slicer1.xml", &slicer_bytes).unwrap();
    opc.add_auto("xl/vbaProject.bin", &vba_bytes).unwrap();
    opc.add_auto("xl/media/logo.png", &png_bytes).unwrap();
    opc.add_auto("customXml/item1.xml", &custom_xml_bytes).unwrap();
    opc.add_auto("docProps/core.xml", &core_props_bytes).unwrap();
    let input_xlsx = opc.finish();

    // Step 1: Read `.xlsx` into `Workbook`.
    let (mut wb, _formulas) = read_xlsx_bytes(&input_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(wb.sheets.len(), 1);
    assert_eq!(wb.sheets[0].name, "Báo cáo Q4");

    // Step 2: Edit 1 cell (`B2` = `"Đã duyệt Q4 — 2.500.000 ₫"` and `B1` = `2500.0`).
    let sid = wb.active_sheet;
    let msg_id = wb.strings.intern("Đã duyệt Q4 — 2.500.000 ₫");
    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.set_value_at(0, 1, CellValue::Number(2500.0)).unwrap();
        sh.set_value_at(1, 1, CellValue::Text(msg_id)).unwrap();
    }

    // Step 3: Save `.xlsx` back out.
    let output_xlsx = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();

    // Step 4: Unpack saved ZIP and verify EVERY SINGLE UNKNOWN PART is 100% byte-for-byte identical!
    let out_zip = OpcArchive::read(&output_xlsx).unwrap();
    assert_eq!(out_zip.get("xl/charts/chart1.xml").unwrap(), chart_bytes.as_slice());
    assert_eq!(out_zip.get("xl/pivotTables/pivotTable1.xml").unwrap(), pivot_bytes.as_slice());
    assert_eq!(
        out_zip.get("xl/pivotCache/pivotCacheDefinition1.xml").unwrap(),
        pivot_cache_bytes.as_slice()
    );
    assert_eq!(out_zip.get("xl/drawings/drawing1.xml").unwrap(), drawing_bytes.as_slice());
    assert_eq!(out_zip.get("xl/drawings/vmlDrawing1.vml").unwrap(), vml_bytes.as_slice());
    assert_eq!(out_zip.get("xl/slicers/slicer1.xml").unwrap(), slicer_bytes.as_slice());
    assert_eq!(out_zip.get("xl/vbaProject.bin").unwrap(), vba_bytes.as_slice());
    assert_eq!(out_zip.get("xl/media/logo.png").unwrap(), png_bytes.as_slice());
    assert_eq!(out_zip.get("customXml/item1.xml").unwrap(), custom_xml_bytes.as_slice());
    assert_eq!(out_zip.get("docProps/core.xml").unwrap(), core_props_bytes.as_slice());
    assert_eq!(out_zip.get("_rels/.rels").unwrap(), root_rels.as_slice());
    assert_eq!(
        out_zip.get("xl/worksheets/_rels/sheet1.xml.rels").unwrap(),
        sheet_rels.as_slice()
    );

    // Verify `workbook.xml.rels` kept `vbaProject.bin`, `pivotCacheDefinition1.xml`, `customXml/item1.xml`!
    let out_wb_rels = std::str::from_utf8(out_zip.get("xl/_rels/workbook.xml.rels").unwrap()).unwrap();
    assert!(out_wb_rels.contains("vbaProject.bin"));
    assert!(out_wb_rels.contains("pivotCache/pivotCacheDefinition1.xml"));
    assert!(out_wb_rels.contains("../customXml/item1.xml"));

    // Verify `[Content_Types].xml` kept macro workbook content-type and all chart/pivot/slicer/vba overrides!
    let out_ct = std::str::from_utf8(out_zip.get("[Content_Types].xml").unwrap()).unwrap();
    assert!(out_ct.contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml"));
    assert!(out_ct.contains("/xl/charts/chart1.xml"));
    assert!(out_ct.contains("/xl/pivotTables/pivotTable1.xml"));
    assert!(out_ct.contains("/xl/slicers/slicer1.xml"));
    assert!(out_ct.contains("/xl/vbaProject.bin"));

    // Verify `<extLst>` at workbook & worksheet levels AND `<drawing r:id="rId1"/>` + `<legacyDrawing r:id="rId2"/>`!
    let out_wb_xml = std::str::from_utf8(out_zip.get("xl/workbook.xml").unwrap()).unwrap();
    assert!(out_wb_xml.contains("{99999999-AAAA-BBBB-CCCC-DDDDDDDDDDDD}"));
    let out_sh_xml = std::str::from_utf8(out_zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(out_sh_xml.contains(r#"<drawing r:id="rId1"/>"#));
    assert!(out_sh_xml.contains(r#"<legacyDrawing r:id="rId2"/>"#));
    assert!(out_sh_xml.contains("{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}"));

    // Step 5: Reload the saved `.xlsx` and verify both original and edited cell values!
    let (reloaded, _) = read_xlsx_bytes(&output_xlsx, &LoadOptions::default()).unwrap();
    let r_sh = &reloaded.sheets[0];
    assert_eq!(
        reloaded.strings.get(r_sh.get_value_at(0, 0).as_text().unwrap()),
        "Doanh thu gốc"
    );
    assert_eq!(r_sh.get_value_at(0, 1), CellValue::Number(2500.0));
    assert_eq!(
        reloaded.strings.get(r_sh.get_value_at(1, 1).as_text().unwrap()),
        "Đã duyệt Q4 — 2.500.000 ₫"
    );
}

#[test]
fn xlsx_dynamic_array_xldapr_metadata_and_xlfn_xlws_xlpm_prefixes() {
    // 1. Direct unit checks on `_xlfn.` / `_xlws.` / `_xlpm.` prefix normalizer & stripper.
    assert_eq!(
        ensure_openxml_formula_prefixes("=FILTER(A2:B10, B2:B10 > 50)"),
        "_xlfn._xlws.FILTER(A2:B10, B2:B10 > 50)"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("SORT(UNIQUE(A2:A50))"),
        "_xlfn._xlws.SORT(_xlfn.UNIQUE(A2:A50))"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(tax, 0.1, net, B2, net * (1 + tax))"),
        "_xlfn.LET(_xlpm.tax, 0.1, _xlpm.net, B2, _xlpm.net * (1 + _xlpm.tax))"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("GROUPBY(A2:A20, C2:C20, LAMBDA(x, SUM(x)))"),
        "_xlfn.GROUPBY(A2:A20, C2:C20, _xlfn.LAMBDA(_xlpm.x, SUM(_xlpm.x)))"
    );
    // Do NOT touch string literals or quoted sheet names!
    assert_eq!(
        ensure_openxml_formula_prefixes(r#"XLOOKUP("FILTER(1)", 'FILTER'!A1:A5, 'FILTER'!B1:B5)"#),
        r#"_xlfn.XLOOKUP("FILTER(1)", 'FILTER'!A1:A5, 'FILTER'!B1:B5)"#
    );
    assert_eq!(
        strip_openxml_formula_prefixes(
            "_xlfn.LET(_xlpm.tax, 0.1, _xlfn._xlws.FILTER(A1:A5, A1:A5 > _xlpm.tax))"
        ),
        "LET(tax, 0.1, FILTER(A1:A5, A1:A5 > tax))"
    );

    // 2. End-to-end Dynamic Array `.xlsx` export (`XLDAPR` `{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`, `cm="1"`).
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let c_d2 = {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.set_value_at(1, 0, CellValue::Number(120.0)).unwrap();
        sh.set_value_at(2, 0, CellValue::Number(80.0)).unwrap();
        let (r_d2, col_d2) = sh.ensure_cell_ids(1, 3).unwrap(); // D2
        sh.set_cell(
            r_d2,
            col_d2,
            CellValue::Number(120.0),
            Some(FormulaId(1)),
            StyleId::DEFAULT,
        );
        CellCoord::new(sid, r_d2, col_d2)
    };

    let mut f_src = MapFormulaSource::new();
    f_src.insert_coord(
        c_d2,
        FormulaExport {
            // Deliberately pass unprefixed `FILTER` to verify `write_xlsx_bytes` auto-prefixes `_xlfn._xlws.FILTER`!
            xml_formula: "FILTER(A2:A10, A2:A10>=100)".to_string(),
            is_dynamic_array: true,
            spill_ref: Some("D2:D5".to_string()),
        },
    );

    let xlsx_bytes = write_xlsx_bytes(&wb, &f_src).unwrap();
    let zip = OpcArchive::read(&xlsx_bytes).unwrap();

    let meta_xml = std::str::from_utf8(zip.get("xl/metadata.xml").unwrap()).unwrap();
    assert!(meta_xml.contains("XLDAPR"));
    assert!(meta_xml.contains("{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"));
    assert!(meta_xml.contains("xda:dynamicArrayProperties"));

    let wb_rels_xml = std::str::from_utf8(zip.get("xl/_rels/workbook.xml.rels").unwrap()).unwrap();
    assert!(wb_rels_xml.contains("relationships/sheetMetadata"));
    assert!(wb_rels_xml.contains("metadata.xml"));

    let ct_xml = std::str::from_utf8(zip.get("[Content_Types].xml").unwrap()).unwrap();
    assert!(ct_xml.contains("/xl/metadata.xml"));
    assert!(ct_xml.contains("spreadsheetml.sheetMetadata+xml"));

    let sheet_xml = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sheet_xml.contains(r#"<c r="D2" cm="1">"#));
    assert!(sheet_xml.contains(r#"<f t="array" ref="D2:D5">_xlfn._xlws.FILTER("#));

    // Reload into `Workbook` and verify `DeferredFormula` round-trip!
    let (wb_back, deferred) = read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(deferred.len(), 1);
    assert_eq!(deferred[0].formula, "FILTER(A2:A10, A2:A10>=100)");
    assert!(deferred[0].is_dynamic_array);
    assert_eq!(
        deferred[0].array_ref,
        Some(VisualRect::normalized(1, 3, 4, 3))
    );
    assert_eq!(
        wb_back.sheets[0].get_value_at(1, 3),
        CellValue::Number(120.0)
    );

    // 3. Safe non-destructive merge when `xl/metadata.xml` ALREADY has `XLRICHVALUE` at `cm="1"`!
    let existing_rich_meta = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <metadataTypes count="1">
    <metadataType name="XLRICHVALUE" minSupportedVersion="120000" cellMeta="1"/>
  </metadataTypes>
  <cellMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </cellMetadata>
</metadata>"#;
    wb.unknown_parts
        .raw_zip_entries
        .insert("xl/metadata.xml".to_string(), existing_rich_meta.to_vec().into());

    let merged_xlsx = write_xlsx_bytes(&wb, &f_src).unwrap();
    let merged_zip = OpcArchive::read(&merged_xlsx).unwrap();
    let merged_meta = std::str::from_utf8(merged_zip.get("xl/metadata.xml").unwrap()).unwrap();
    assert!(merged_meta.contains("XLRICHVALUE"));
    assert!(merged_meta.contains("XLDAPR"));
    assert!(merged_meta.contains("{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"));
    // `cm="1"` stayed untouched for XLRICHVALUE, and Dynamic Array received `cm="2"`!
    let merged_sheet =
        std::str::from_utf8(merged_zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(merged_sheet.contains(r#"<c r="D2" cm="2">"#));

    let (_, merged_deferred) = read_xlsx_bytes(&merged_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(merged_deferred.len(), 1);
    assert!(merged_deferred[0].is_dynamic_array);
}

#[test]
fn reogrid_regression_suite_rich_text_leading_zero_str_and_slave_before_master_shared_formula() {
    // Hand-craft a worksheet & SST exercising all 3 historical ReoGrid `NOTICE.md` bugs at once:
    // 1. `2026-12-22`: Rich text `<si><r>...</r><r>...</r><rPh>...</rPh></si>` where `<rPr>` has NO `<sz>`
    //    and NO trailing newline must be injected!
    // 2. `2026-12-23`: `<c t="str"><f>...</f><v>0518431563</v></c>` and `<c t="inlineStr"><is><t>00789</t></is></c>`
    //    must keep leading zeros as `CellValue::Text`!
    // 3. `2026-12-02`: Shared formula slave (`C2`, `si="0"`) appearing BEFORE master (`C3`, `si="0"`)
    //    plus an orphan slave (`D2`, `si="77"`) with missing master, preserving cached `<v>`!
    let sst_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si>
    <r><rPr><b/><color rgb="FFCC0000"/></rPr><t xml:space="preserve">Khách hàng: </t></r>
    <r><rPr><sz val="14"/><i/><rFont val="Be Vietnam Pro"/></rPr><t>Nguyễn Văn Ệ</t></r>
    <rPh sb="0" eb="4"><t>PHONETIC_FURIGANA_MUST_BE_SKIPPED</t></rPh>
    <phoneticPr fontId="0"/>
  </si>
</sst>"#.as_bytes();

    let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="str"><f>TEXT(518431563,"0000000000")</f><v>0518431563</v></c>
      <c r="C1" t="inlineStr"><is><t>00789</t></is></c>
    </row>
    <row r="2">
      <c r="C2"><f t="shared" si="0"/><v>120</v></c>
      <c r="D2"><f t="shared" si="77"/><v>999</v></c>
    </row>
    <row r="3">
      <c r="C3"><f t="shared" ref="C2:C4" si="0">'Kho A1'!$A3+B3*10</f><v>130</v></c>
    </row>
    <row r="4">
      <c r="C4"><f t="shared" si="0"/><v>140</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let xlsx = wrap_minimal_xlsx_archive(sheet_xml, Some(sst_xml), None);
    let opts = LoadOptions::default();
    assert!(!opts.recalculate_on_load);

    let (wb, formulas) = read_xlsx_bytes(&xlsx, &opts).unwrap();
    let sh = &wb.sheets[0];

    // Check 1: Rich text (`A1`) — NO trailing `\n`, `<rPh>` ignored, run 0 `font_size_pt == None`!
    let a1_sid = sh.get_value_at(0, 0).as_text().expect("A1 must be Text");
    assert_eq!(wb.strings.get(a1_sid), "Khách hàng: Nguyễn Văn Ệ");
    assert!(!wb.strings.get(a1_sid).ends_with('\n'));
    let (r0, c0) = sh.cell_ids_at(0, 0).unwrap();
    let runs = sh.get_rich_text(r0, c0).expect("A1 must carry RichTextRuns");
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[0].text, "Khách hàng: ");
    assert!(runs[0].bold);
    assert_eq!(runs[0].font_size_pt, None);
    assert_eq!(runs[0].fg_argb, Some(0xFFCC_0000));
    assert_eq!(runs[1].text, "Nguyễn Văn Ệ");
    assert!(runs[1].italic);
    assert_eq!(runs[1].font_size_pt, Some(14.0));
    assert_eq!(runs[1].font_family.as_deref(), Some("Be Vietnam Pro"));

    // Check 2: `t="str"` (`B1`) & `t="inlineStr"` (`C1`) keep leading zeros as `CellValue::Text`!
    let b1_sid = sh
        .get_value_at(0, 1)
        .as_text()
        .expect("B1 t=str must stay Text");
    assert_eq!(wb.strings.get(b1_sid), "0518431563");
    let c1_sid = sh
        .get_value_at(0, 2)
        .as_text()
        .expect("C1 inlineStr must stay Text");
    assert_eq!(wb.strings.get(c1_sid), "00789");

    // Check 3: Shared formula slave `C2` BEFORE master `C3`, slave `C4` AFTER master `C3`, and orphan `D2`!
    assert_eq!(sh.get_value_at(1, 2), CellValue::Number(120.0)); // C2 cached <v> preserved!
    assert_eq!(sh.get_value_at(2, 2), CellValue::Number(130.0)); // C3 cached <v> preserved!
    assert_eq!(sh.get_value_at(3, 2), CellValue::Number(140.0)); // C4 cached <v> preserved!
    assert_eq!(sh.get_value_at(1, 3), CellValue::Number(999.0)); // Orphan D2 cached <v> preserved!

    let find_f = |vr: u32, vc: u32| -> &str {
        let (rid, cid) = sh.cell_ids_at(vr, vc).unwrap();
        let coord = CellCoord::new(sh.id, rid, cid);
        formulas
            .iter()
            .find(|f| f.coord == coord)
            .map(|f| f.formula.as_str())
            .unwrap()
    };
    assert_eq!(find_f(1, 2), "'Kho A1'!$A2+B2*10"); // C2 shifted up (-1, 0) without touching `'Kho A1'`!
    assert_eq!(find_f(2, 2), "'Kho A1'!$A3+B3*10"); // C3 master
    assert_eq!(find_f(3, 2), "'Kho A1'!$A4+B4*10"); // C4 shifted down (+1, 0)
    assert!(formulas.iter().all(|f| !f.needs_recalc));

    // Round-trip save & reload to verify Rich Text runs (with `None` font size) and `t="str"` `"0518431563"` survive!
    let f_map = MapFormulaSource::from_deferred(&formulas);
    let saved = write_xlsx_bytes(&wb, &f_map).unwrap();
    let (wb2, formulas2) = read_xlsx_bytes(&saved, &opts).unwrap();
    let sh2 = &wb2.sheets[0];
    let a1_sid2 = sh2.get_value_at(0, 0).as_text().unwrap();
    assert_eq!(wb2.strings.get(a1_sid2), "Khách hàng: Nguyễn Văn Ệ");
    let (r0_2, c0_2) = sh2.cell_ids_at(0, 0).unwrap();
    assert_eq!(sh2.get_rich_text(r0_2, c0_2).unwrap(), runs);
    let b1_sid2 = sh2.get_value_at(0, 1).as_text().unwrap();
    assert_eq!(wb2.strings.get(b1_sid2), "0518431563");
    assert_eq!(formulas2.len(), 4);
}

#[test]
fn shared_formula_translator_edge_cases() {
    // Out-of-bounds shift above row 0 becomes `#REF!`
    assert_eq!(
        translate_shared_formula("A1+$B$2", (1, 1), (0, 0)),
        "#REF!+$B$2"
    );
    // Whole-column and whole-row ranges shift cleanly while skipping string literals & functions
    assert_eq!(
        translate_shared_formula(r#"SUM(B:D, $1:3) & "B:D""#, (2, 1), (4, 3)),
        r#"SUM(D:F, $1:5) & "B:D""#
    );
    // Vietnamese Unicode identifiers (`GiáA1`) and 3D sheet spans (`Bảng1:Bảng3!A1`) never suffer
    // false mid-identifier A1 splits!
    assert_eq!(
        translate_shared_formula("GiáA1 + BảngGiá!A1 + Bảng1:Bảng3!B2", (0, 0), (2, 1)),
        "GiáA1 + BảngGiá!B3 + Bảng1:Bảng3!C4"
    );
}

#[test]
fn xlsx_full_features_styles_freeze_merges_pagesetup_autofilter_dv_cf_and_dense_numeric() {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Kho hàng 2026").unwrap();

    // Custom style: font, size, bold, underline, colors, borders, wrap, indent, custom VND format.
    let styled_id = wb.styles.intern(CellStyle {
        font_family: Some("Inter".to_string()),
        font_size_pt: 12.5,
        bold: true,
        italic: true,
        underline: UnderlineStyle::Double,
        strike: false,
        fg_argb: Some(0xFF1F_2937),
        bg_argb: Some(0xFFFE_F3C7),
        borders: CellBorders::all(BorderEdge::new(BorderStyle::Medium, Some(0xFFD9_7706))),
        h_align: HorizontalAlign::Right,
        v_align: VerticalAlign::Top,
        wrap_text: true,
        indent: 2,
        num_fmt_id: 165,
        num_fmt_code: Some("#,##0 \"₫\"".to_string()),
        checkbox: false,
        protection: None,
    });

    let title_str = wb.strings.intern("BẢNG KÊ NHẬP XUẤT TỒN");
    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.frozen_rows = 2;
        sh.frozen_cols = 1;
        sh.tab_color_argb = Some(0xFF1D_6F42);

        // Title at A1 merged A1:D1 with custom style
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        sh.set_cell(r0, c0, CellValue::Text(title_str), None, styled_id);
        sh.ensure_grid_size(10, 4).unwrap();
        let c3 = sh.cols.id_at(3).unwrap();
        sh.add_merge(MergedRegion::new(r0, c0, r0, c3)).unwrap();

        // Explicit column width & row height
        sh.cols
            .set_metric(c0, rspreadsheet_model::AxisMetric::explicit(180));
        sh.rows
            .set_metric(r0, rspreadsheet_model::AxisMetric::explicit(44));

        // Pure numeric rows 2..=6 -> must trigger `DenseNumericRow` on reload!
        for r_idx in 2..=6u32 {
            let rid = sh.rows.id_at(r_idx).unwrap();
            let base = (r_idx as f64) * 100.0;
            sh.bulk_load_row_numbers(rid, 0, &[base + 1.0, base + 2.5, base + 3.75, base + 4.0]);
        }

        // PageSetup: Landscape A4, Fit All Columns on One Page, Print Area, Repeating Title Row 1:2
        sh.page_setup.paper_size = PaperSize::A4;
        sh.page_setup.orientation = PageOrientation::Landscape;
        sh.page_setup.use_fit_to_page = true;
        sh.page_setup.fit_to_width = Some(1);
        sh.page_setup.fit_to_height = None;
        sh.page_setup.print_gridlines = true;
        let r1 = sh.rows.id_at(1).unwrap();
        let r6 = sh.rows.id_at(6).unwrap();
        sh.page_setup.print_area = Some(StableRange::new(r0, c0, r6, c3));
        sh.page_setup.print_title_rows = Some((r0, r1));
        sh.page_setup.header_footer.odd_header = Some("&CBáo cáo Nội bộ &P/&N".to_string());

        // AutoFilter
        let mut allowed = HashSet::new();
        allowed.insert("Kho A".to_string());
        sh.auto_filter = Some(AutoFilterState {
            range: StableRange::new(r1, c0, r6, c3),
            column_filters: vec![ColumnFilter {
                col: c0,
                kind: ColumnFilterKind::Values {
                    allowed,
                    include_blanks: true,
                    dates: Vec::new(),
                },
            }],
            sort_specs: Vec::new(),
        });

        // Data Validation
        sh.data_validations.push(DataValidationRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r1, c0, r6, c0)],
            kind: DataValidationKind::List {
                source: "\"Kho A,Kho B,Kho C\"".to_string(),
                show_dropdown: true,
            },
            allow_blank: true,
            show_input_message: true,
            prompt_title: Some("Chọn kho".to_string()),
            prompt_message: Some("Chọn đúng mã kho".to_string()),
            show_error_message: true,
            error_style: ValidationErrorStyle::Warning,
            error_title: Some("Sai mã".to_string()),
            error_message: Some("Mã kho không hợp lệ".to_string()),
        });

        // Conditional Formatting (`cellIs` with `DxfStyle`)
        sh.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r1, c3, r6, c3)],
            priority: 1,
            stop_if_true: true,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::GreaterThan,
                formula1: "500".to_string(),
                formula2: None,
                style: DxfStyle {
                    bold: Some(true),
                    bg_argb: Some(0xFFDC_FCE7),
                    fg_argb: Some(0xFF16_6534),
                    ..DxfStyle::default()
                },
            },
        });
    }
    wb.set_defined_name(DefinedName::new(
        "VungDuLieu",
        None,
        "'Kho hàng 2026'!$A$3:$D$7",
    ));

    let bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let (wb2, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let sh2 = wb2.sheet_by_name("Kho hàng 2026").unwrap();

    assert_eq!(sh2.frozen_rows, 2);
    assert_eq!(sh2.frozen_cols, 1);
    assert_eq!(sh2.tab_color_argb, Some(0xFF1D_6F42));
    assert_eq!(sh2.active_merges().len(), 1);
    assert_eq!(
        sh2.active_merges()[0].1,
        VisualRect::normalized(0, 0, 0, 3)
    );

    // Verify style round-trip
    let (r0_2, c0_2) = sh2.cell_ids_at(0, 0).unwrap();
    let st2 = wb2.styles.get(sh2.get_style(r0_2, c0_2));
    assert_eq!(st2.font_family.as_deref(), Some("Inter"));
    assert!((st2.font_size_pt - 12.5).abs() < 1e-3);
    assert!(st2.bold && st2.italic);
    assert_eq!(st2.underline, UnderlineStyle::Double);
    assert_eq!(st2.fg_argb, Some(0xFF1F_2937));
    assert_eq!(st2.bg_argb, Some(0xFFFE_F3C7));
    assert_eq!(st2.borders.top.style, BorderStyle::Medium);
    assert_eq!(st2.h_align, HorizontalAlign::Right);
    assert_eq!(st2.v_align, VerticalAlign::Top);
    assert!(st2.wrap_text);
    assert_eq!(st2.indent, 2);
    assert_eq!(st2.num_fmt_code.as_deref(), Some("#,##0 \"₫\""));

    // Verify col width & row height exact pixel round-trip
    assert_eq!(sh2.cols.metric_of(c0_2).size_px, 180);
    assert_eq!(sh2.rows.metric_of(r0_2).size_px, 44);

    // Verify pure numeric rows 2..=6 loaded into `DenseNumericRow` fast-path!
    for r_idx in 2..=6u32 {
        let rid = sh2.rows.id_at(r_idx).unwrap();
        assert!(
            sh2.is_row_dense_numeric(rid),
            "row {r_idx} must use DenseNumericRow fast-path"
        );
        let base = (r_idx as f64) * 100.0;
        assert_eq!(sh2.get_value_at(r_idx, 1), CellValue::Number(base + 2.5));
    }

    // Verify PageSetup, AutoFilter, DataValidation, ConditionalFormatting, DefinedNames
    assert_eq!(sh2.page_setup.orientation, PageOrientation::Landscape);
    assert!(sh2.page_setup.use_fit_to_page);
    assert_eq!(sh2.page_setup.fit_to_width, Some(1));
    assert_eq!(sh2.page_setup.fit_to_height, None);
    assert!(sh2.page_setup.print_gridlines);
    assert!(sh2.page_setup.print_area.is_some());
    assert!(sh2.page_setup.print_title_rows.is_some());
    assert_eq!(
        sh2.page_setup.header_footer.odd_header.as_deref(),
        Some("&CBáo cáo Nội bộ &P/&N")
    );
    assert!(sh2.auto_filter.is_some());
    assert_eq!(sh2.data_validations.len(), 1);
    assert_eq!(sh2.conditional_formats.len(), 1);
    assert!(wb2.defined_name("VungDuLieu", None).is_some());
}

#[test]
fn csv_diverse_delimiters_bom_quotes_newlines_leading_zeros_vietnamese_and_50k_bench() {
    // 1. Auto-detect `;` (Excel `vi-VN` CSV) even when `,` appears inside quoted Vietnamese text!
    let semi_csv = "\u{FEFF}Mã KH;Họ và tên;SĐT;Ghi chú;Số dư\r\n\
00123;\"Nguyễn, Văn Ệ\";\"0518431563\";\"Dòng 1\r\nDòng 2 có \"\"nháy\"\"\";1500000.75\r\n\
00124;Trần Thị Ữ;0908123456;TRUE;-42.5\r\n\
00125;Lê Ẳng;0;FALSE;#DIV/0!\r\n";

    assert_eq!(detect_csv_delimiter(semi_csv.as_bytes()), b';');
    let wb = read_csv_streaming(semi_csv.as_bytes(), &LoadOptions::default()).unwrap();
    let sh = &wb.sheets[0];
    assert_eq!(sh.rows.len(), 4);

    // Leading zeros preserved as Text (`00123`, `"0518431563"`, `0908123456`), whereas `"0"` is Number(0.0)!
    assert_eq!(
        wb.strings.get(sh.get_value_at(1, 0).as_text().unwrap()),
        "00123"
    );
    assert_eq!(
        wb.strings.get(sh.get_value_at(1, 1).as_text().unwrap()),
        "Nguyễn, Văn Ệ"
    );
    assert_eq!(
        wb.strings.get(sh.get_value_at(1, 2).as_text().unwrap()),
        "0518431563"
    );
    assert_eq!(
        wb.strings.get(sh.get_value_at(1, 3).as_text().unwrap()),
        "Dòng 1\r\nDòng 2 có \"nháy\""
    );
    assert_eq!(sh.get_value_at(1, 4), CellValue::Number(1_500_000.75));

    assert_eq!(
        wb.strings.get(sh.get_value_at(2, 2).as_text().unwrap()),
        "0908123456"
    );
    assert_eq!(sh.get_value_at(2, 3), CellValue::Bool(true));
    assert_eq!(sh.get_value_at(2, 4), CellValue::Number(-42.5));

    assert_eq!(sh.get_value_at(3, 2), CellValue::Number(0.0));
    assert_eq!(sh.get_value_at(3, 3), CellValue::Bool(false));
    assert_eq!(sh.get_value_at(3, 4), CellValue::Error(CellError::Div0));

    // 2. Round-trip `write_csv_bytes` with UTF-8 BOM (`EF BB BF`) and `,` delimiter!
    let exported_csv = write_csv_bytes(&wb, sh.id, b',', true);
    assert!(exported_csv.starts_with(&[0xEF, 0xBB, 0xBF]));
    let wb_reloaded = read_csv_streaming(&exported_csv, &LoadOptions::default()).unwrap();
    let sh_rel = &wb_reloaded.sheets[0];
    assert_eq!(
        wb_reloaded
            .strings
            .get(sh_rel.get_value_at(1, 2).as_text().unwrap()),
        "0518431563"
    );
    assert_eq!(
        wb_reloaded
            .strings
            .get(sh_rel.get_value_at(1, 3).as_text().unwrap()),
        "Dòng 1\r\nDòng 2 có \"nháy\""
    );

    // 3. Tab-delimited TSV (`\t`) + UTF-16LE BOM (`FF FE`) support!
    let tsv_text = "Mã\tGiá trị\n0099\t1234.5678\n";
    let mut utf16le_bytes = vec![0xFF, 0xFE];
    for u in tsv_text.encode_utf16() {
        utf16le_bytes.extend_from_slice(&u.to_le_bytes());
    }
    let wb_tsv = read_csv_streaming(&utf16le_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(
        wb_tsv
            .strings
            .get(wb_tsv.sheets[0].get_value_at(1, 0).as_text().unwrap()),
        "0099"
    );
    assert_eq!(
        wb_tsv.sheets[0].get_value_at(1, 1),
        CellValue::Number(1234.5678)
    );

    // 4. Non-UTF-8 byte sequence produces actionable `IoError::InvalidEncoding` with exact offset.
    let bad_bytes = b"Col1,Col2\nHello,\xFFWorld\n";
    assert!(matches!(
        read_csv_streaming(bad_bytes, &LoadOptions::default()),
        Err(IoError::InvalidEncoding {
            byte_offset: 16,
            ..
        })
    ));

    // 5. Fast-path benchmark: 50,000 rows × 10 numeric columns (500,000 cells)!
    let mut big_csv = Vec::with_capacity(50_000 * 64);
    for r in 0..50_000u32 {
        use std::io::Write;
        writeln!(
            &mut big_csv,
            "{},{}.5,{},{}.25,{},{},{}.75,{},{},{}",
            r,
            r + 1,
            r + 2,
            r + 3,
            r + 4,
            r + 5,
            r + 6,
            r + 7,
            r + 8,
            r + 9
        )
        .unwrap();
    }
    let t0 = Instant::now();
    let wb_50k = read_csv_streaming(&big_csv, &LoadOptions::default()).unwrap();
    let elapsed = t0.elapsed();
    let sh_50k = &wb_50k.sheets[0];
    assert_eq!(sh_50k.rows.len(), 50_000);
    assert_eq!(sh_50k.cols.len(), 10);
    // Verify `DenseNumericRow` fast-path kicked in across the sheet!
    for sample_row in [0u32, 1, 25_000, 49_999] {
        let rid = sh_50k.rows.id_at(sample_row).unwrap();
        assert!(sh_50k.is_row_dense_numeric(rid));
    }
    assert_eq!(
        sh_50k.get_value_at(49_999, 1),
        CellValue::Number(50_000.5)
    );
    // Even in unoptimized debug builds, 50k rows completes well under a couple seconds (~20ms in release).
    assert!(
        elapsed.as_secs() < 5,
        "50k CSV took unexpectedly long: {elapsed:?}"
    );
}

#[test]
fn xlsx_and_csv_adversarial_edge_cases() {
    // 1. Empty `.xlsx` (`0` bytes), corrupted CRC32, and OLE2 `EncryptedPackage` container.
    assert_eq!(
        read_xlsx_bytes(&[], &LoadOptions::default()),
        Err(IoError::EmptyInput)
    );

    let mut bad_crc_zip = build_raw_single_entry_zip("xl/workbook.xml", b"<workbook/>", 0);
    // Flip a payload byte so CRC32 fails!
    let flip_idx = 30 + "xl/workbook.xml".len() + 2;
    bad_crc_zip[flip_idx] ^= 0xFF;
    assert!(matches!(
        read_xlsx_bytes(&bad_crc_zip, &LoadOptions::default()),
        Err(IoError::Zip(OpcError::Crc32Mismatch { .. }))
    ));

    let mut ole2_enc = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    ole2_enc.extend_from_slice(b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0");
    assert_eq!(
        read_xlsx_bytes(&ole2_enc, &LoadOptions::default()),
        Err(IoError::Encrypted)
    );

    // 2. Empty CSV (`0` bytes) and `write_csv_bytes` on an empty sheet.
    let empty_csv_wb = read_csv_streaming(b"", &LoadOptions::default()).unwrap();
    assert_eq!(empty_csv_wb.sheets.len(), 1);
    assert_eq!(empty_csv_wb.sheets[0].rows.len(), 0);
    let empty_exported = write_csv_bytes(&empty_csv_wb, empty_csv_wb.active_sheet, b',', true);
    assert_eq!(empty_exported, vec![0xEF, 0xBB, 0xBF]);

    // 3. `date1904="1"`, `Hidden`/`VeryHidden` sheets, XML entities `& < > " ' \n`, and `_x000D_` `ST_Xstring` escaping!
    let mut wb = Workbook::empty();
    wb.date_system_1904 = true;
    let s1 = wb.add_sheet("Chính").unwrap();
    let s2 = wb.add_sheet("Ẩn").unwrap();
    let s3 = wb.add_sheet("RấtẨn").unwrap();
    wb.sheet_mut(s2).unwrap().visible = SheetVisibility::Hidden;
    wb.sheet_mut(s3).unwrap().visible = SheetVisibility::VeryHidden;

    let tricky_text = "A & B < C > D \"nháy\" 'đơn'\nDòng 2\rCR và literal _x000D_ giữ nguyên!";
    let tricky_sid = wb.strings.intern(tricky_text);
    wb.sheet_mut(s1)
        .unwrap()
        .set_value_at(0, 0, CellValue::Text(tricky_sid))
        .unwrap();

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let (reloaded, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    assert!(reloaded.date_system_1904);
    assert_eq!(reloaded.sheets.len(), 3);
    assert_eq!(reloaded.sheets[0].visible, SheetVisibility::Visible);
    assert_eq!(reloaded.sheets[1].visible, SheetVisibility::Hidden);
    assert_eq!(reloaded.sheets[2].visible, SheetVisibility::VeryHidden);
    let got_sid = reloaded.sheets[0].get_value_at(0, 0).as_text().unwrap();
    assert_eq!(reloaded.strings.get(got_sid), tricky_text);

    // 4. `<b val="0"/>` explicit false toggle in `styles.xml` must NOT mark font bold!
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b val="0"/><i val="false"/><u val="none"/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/>
  </cellXfs>
</styleSheet>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" s="1"><v>42</v></c></row></sheetData>
</worksheet>"#;
    let toggle_xlsx = wrap_minimal_xlsx_archive(sh_xml, None, Some(styles_xml));
    let (toggle_wb, _) = read_xlsx_bytes(&toggle_xlsx, &LoadOptions::default()).unwrap();
    let (tr0, tc0) = toggle_wb.sheets[0].cell_ids_at(0, 0).unwrap();
    let tst = toggle_wb.styles.get(toggle_wb.sheets[0].get_style(tr0, tc0));
    assert!(!tst.bold);
    assert!(!tst.italic);
    assert_eq!(tst.underline, UnderlineStyle::None);

    // 5. `<dimension ref="A1:XFD1048576"/>` sparse OOM defense + `<col min="11" max="16384" hidden="1"/>`
    //    dashboard right-hand hidden columns preservation!
    let sparse_dim_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:XFD1048576"/>
  <cols><col min="11" max="16384" width="9.14" hidden="1"/></cols>
  <sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>
</worksheet>"#;
    let sparse_xlsx = wrap_minimal_xlsx_archive(sparse_dim_xml, None, None);
    let (sparse_wb, _) = read_xlsx_bytes(&sparse_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(
        sparse_wb.sheets[0].rows.len(),
        1,
        "<dimension ref='A1:XFD1048576'/> must NOT allocate 1,048,576 empty rows"
    );
    let c_xfd = sparse_wb.sheets[0].cols.id_at(16_383).unwrap();
    assert!(sparse_wb.sheets[0].cols.metric_of(c_xfd).hidden);
}

// ---------------------------------------------------------------------------
// Test Helpers
// ---------------------------------------------------------------------------

fn wrap_minimal_xlsx_archive(
    sheet1_xml: &[u8],
    sst_xml: Option<&[u8]>,
    styles_xml: Option<&[u8]>,
) -> Vec<u8> {
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;

    let mut opc = OpcWriter::new();
    opc.add_auto("[Content_Types].xml", ct).unwrap();
    opc.add_auto("_rels/.rels", root_rels).unwrap();
    opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
    opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
    opc.add_auto("xl/worksheets/sheet1.xml", sheet1_xml).unwrap();
    if let Some(sst) = sst_xml {
        opc.add_auto("xl/sharedStrings.xml", sst).unwrap();
    }
    if let Some(st) = styles_xml {
        opc.add_auto("xl/styles.xml", st).unwrap();
    }
    opc.finish()
}

fn build_raw_single_entry_zip(name: &str, data: &[u8], flags: u16) -> Vec<u8> {
    let crc = crc32fast::hash(data);
    let mut buf = Vec::new();
    buf.extend_from_slice(&0x0403_4B50u32.to_le_bytes());
    buf.extend_from_slice(&20u16.to_le_bytes());
    buf.extend_from_slice(&flags.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0x0021u16.to_le_bytes());
    buf.extend_from_slice(&crc.to_le_bytes());
    buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
    buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
    buf.extend_from_slice(&(name.len() as u16).to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(name.as_bytes());
    buf.extend_from_slice(data);

    let cd_off = buf.len() as u32;
    buf.extend_from_slice(&0x0201_4B50u32.to_le_bytes());
    buf.extend_from_slice(&20u16.to_le_bytes());
    buf.extend_from_slice(&20u16.to_le_bytes());
    buf.extend_from_slice(&flags.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0x0021u16.to_le_bytes());
    buf.extend_from_slice(&crc.to_le_bytes());
    buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
    buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
    buf.extend_from_slice(&(name.len() as u16).to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(name.as_bytes());
    let cd_size = (buf.len() as u32) - cd_off;

    buf.extend_from_slice(&0x0605_4B50u32.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&1u16.to_le_bytes());
    buf.extend_from_slice(&1u16.to_le_bytes());
    buf.extend_from_slice(&cd_size.to_le_bytes());
    buf.extend_from_slice(&cd_off.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf
}

fn build_synthetic_zip64_archive(name: &str, data: &[u8]) -> Vec<u8> {
    let crc = crc32fast::hash(data);
    let mut buf = Vec::new();
    // Local File Header
    buf.extend_from_slice(&0x0403_4B50u32.to_le_bytes());
    buf.extend_from_slice(&45u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0x0021u16.to_le_bytes());
    buf.extend_from_slice(&crc.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(&(name.len() as u16).to_le_bytes());
    buf.extend_from_slice(&20u16.to_le_bytes());
    buf.extend_from_slice(name.as_bytes());
    buf.extend_from_slice(&0x0001u16.to_le_bytes());
    buf.extend_from_slice(&16u16.to_le_bytes());
    buf.extend_from_slice(&(data.len() as u64).to_le_bytes());
    buf.extend_from_slice(&(data.len() as u64).to_le_bytes());
    buf.extend_from_slice(data);

    let cd_off = buf.len() as u64;
    // Central Directory Header with 0xFFFFFFFF sentinels + 28-byte ZIP64 extra field
    buf.extend_from_slice(&0x0201_4B50u32.to_le_bytes());
    buf.extend_from_slice(&45u16.to_le_bytes());
    buf.extend_from_slice(&45u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0x0021u16.to_le_bytes());
    buf.extend_from_slice(&crc.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(&(name.len() as u16).to_le_bytes());
    buf.extend_from_slice(&28u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(name.as_bytes());
    buf.extend_from_slice(&0x0001u16.to_le_bytes());
    buf.extend_from_slice(&24u16.to_le_bytes());
    buf.extend_from_slice(&(data.len() as u64).to_le_bytes());
    buf.extend_from_slice(&(data.len() as u64).to_le_bytes());
    buf.extend_from_slice(&0u64.to_le_bytes());
    let cd_size = (buf.len() as u64) - cd_off;

    // ZIP64 EOCD Record
    let z64_off = buf.len() as u64;
    buf.extend_from_slice(&0x0606_4B50u32.to_le_bytes());
    buf.extend_from_slice(&44u64.to_le_bytes());
    buf.extend_from_slice(&45u16.to_le_bytes());
    buf.extend_from_slice(&45u16.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(&1u64.to_le_bytes());
    buf.extend_from_slice(&1u64.to_le_bytes());
    buf.extend_from_slice(&cd_size.to_le_bytes());
    buf.extend_from_slice(&cd_off.to_le_bytes());

    // ZIP64 EOCD Locator
    buf.extend_from_slice(&0x0706_4B50u32.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes());
    buf.extend_from_slice(&z64_off.to_le_bytes());
    buf.extend_from_slice(&1u32.to_le_bytes());

    // Standard EOCD with 0xFFFF / 0xFFFFFFFF sentinels
    buf.extend_from_slice(&0x0605_4B50u32.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&u16::MAX.to_le_bytes());
    buf.extend_from_slice(&u16::MAX.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(&u32::MAX.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf
}

fn patch_first_cd_uncomp_size(zip_bytes: &mut [u8], fake_uncomp_size: u32) {
    for i in 0..zip_bytes.len().saturating_sub(30) {
        if zip_bytes[i..i + 4] == 0x0201_4B50u32.to_le_bytes() {
            zip_bytes[i + 24..i + 28].copy_from_slice(&fake_uncomp_size.to_le_bytes());
            return;
        }
    }
    panic!("Central Directory header not found");
}

// ===========================================================================
// Verification Round 1 Regression Suite (N1..N5, V1..V5, L1..L3)
// ===========================================================================

/// Strict W3C XML Namespace validator for a single XML stream, returning `Err(msg)` if any
/// element prefix, attribute prefix, or `Ignorable`/`Requires` prefix token is undeclared!
fn validate_xml_w3c_namespaces(part_path: &str, raw: &[u8]) -> Result<(), String> {
    use quick_xml::NsReader;
    use quick_xml::XmlVersion;
    use quick_xml::events::Event;
    use quick_xml::name::{QName, ResolveResult};

    let mut ns_reader = NsReader::from_reader(raw);
    ns_reader.config_mut().trim_text(false);
    let mut buf = Vec::new();

    loop {
        buf.clear();
        let (resolved, ev) = ns_reader
            .read_resolved_event_into(&mut buf)
            .map_err(|e| format!("malformed XML in {part_path}: {e}"))?;

        if let ResolveResult::Unknown(unk) = resolved {
            return Err(format!(
                "W3C Namespace violation: undeclared element prefix {unk:?} in {part_path}"
            ));
        }

        match ev {
            Event::Start(ref e) | Event::Empty(ref e) => {
                for attr_res in e.attributes().with_checks(true) {
                    let attr =
                        attr_res.map_err(|err| format!("invalid attribute in {part_path}: {err}"))?;
                    let key_str = attr.key.as_ref();
                    if key_str == "xmlns" || key_str.starts_with("xmlns:") {
                        continue;
                    }
                    if let Some(p) = attr.key.prefix() {
                        if p.as_ref() != "xml" {
                            if let ResolveResult::Unknown(unk) =
                                ns_reader.resolver().resolve(attr.key, false).0
                            {
                                return Err(format!(
                                    "W3C Namespace violation: undeclared attribute prefix {unk:?} on <{}> in {part_path}",
                                    e.name().as_ref()
                                ));
                            }
                        }
                    }
                    if matches!(
                        attr.key.local_name().as_ref(),
                        "Ignorable" | "Requires" | "MustUnderstand" | "ProcessContent"
                    ) {
                        let val = attr
                            .normalized_value(XmlVersion::Implicit1_0)
                            .map_err(|err| format!("attr value err: {err}"))?;
                        for tok in val.split_whitespace() {
                            let p_str = tok.split(':').next().unwrap_or("");
                            if !p_str.is_empty() && p_str != "xml" {
                                let probe = format!("{p_str}:probe");
                                let (res, _) =
                                    ns_reader.resolver().resolve(QName(&probe), false);
                                if matches!(res, ResolveResult::Unknown(_)) {
                                    return Err(format!(
                                        "W3C Namespace violation: undeclared prefix {p_str:?} inside {}={val:?} in {part_path}",
                                        attr.key.as_ref()
                                    ));
                                }
                            }
                        }
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

/// Asserts every `.xml` and `.rels` entry inside `xlsx_bytes` passes strict W3C XML Namespace validation
/// and no internal sidecar key leaks into the ZIP.
fn assert_all_zip_xml_parts_w3c_namespace_valid(xlsx_bytes: &[u8]) {
    let archive = OpcArchive::read(xlsx_bytes).expect("valid OPC ZIP archive");
    for (part_path, raw) in archive.entries() {
        assert!(
            !part_path.starts_with("__rspreadsheet_internal__/"),
            "internal sidecar path {part_path:?} must NEVER leak into exported .xlsx ZIP!"
        );
        let lower = part_path.to_ascii_lowercase();
        if !lower.ends_with(".xml") && !lower.ends_with(".rels") {
            continue;
        }
        if let Err(msg) = validate_xml_w3c_namespaces(part_path, raw) {
            panic!("{msg}");
        }
    }
}

#[test]
fn regression_n1_xlrichvalue_with_nested_extlst_and_xldapr_two_roundtrips() {
    // Real Excel 365 Rich Data `xl/metadata.xml` has `<futureMetadata name="XLRICHVALUE"><bk><extLst>...</extLst></bk></futureMetadata>`
    // BEFORE `<cellMetadata>` and `<valueMetadata>`.
    let rich_metadata_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
  <metadataTypes count="1">
    <metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1" valueMeta="1"/>
  </metadataTypes>
  <futureMetadata name="XLRICHVALUE" count="1">
    <bk>
      <extLst>
        <ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}">
          <xlrd:rvb i="0"/>
        </ext>
      </extLst>
    </bk>
  </futureMetadata>
  <cellMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </cellMetadata>
  <valueMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </valueMetadata>
</metadata>"#;

    // Row 1 is pure numeric (`A1` has `cm="1" vm="1"`) to verify `DenseNumericRow` fast-path ALSO preserves `cm`/`vm`!
    // Row 2 has error fallback `B2` (`cm="1" vm="1"`) and empty Rich Data placeholder `C2` (`cm="1" vm="1"`).
    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" cm="1" vm="1"><v>0</v></c>
      <c r="B1"><v>150</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>250</v></c>
      <c r="B2" t="e" cm="1" vm="1"><v>#VALUE!</v></c>
      <c r="C2" cm="1" vm="1"/>
    </row>
  </sheetData>
</worksheet>"#;

    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;

    let mut opc = OpcWriter::new();
    opc.add_auto("[Content_Types].xml", ct).unwrap();
    opc.add_auto("_rels/.rels", root_rels).unwrap();
    opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
    opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
    opc.add_auto("xl/worksheets/sheet1.xml", sheet1_xml).unwrap();
    opc.add_auto("xl/metadata.xml", rich_metadata_xml).unwrap();
    let input_xlsx = opc.finish();

    // Round-trip 1: Load Rich Data workbook, add Dynamic Array `FILTER(...)` at `D2`, and save!
    let (mut wb1, _) = read_xlsx_bytes(&input_xlsx, &LoadOptions::default()).unwrap();
    let sid1 = wb1.active_sheet;
    let d2_coord = {
        let sh = wb1.sheet_mut(sid1).unwrap();
        let (r_d2, c_d2) = sh.ensure_cell_ids(1, 3).unwrap();
        sh.set_cell(
            r_d2,
            c_d2,
            CellValue::Number(150.0),
            Some(FormulaId(1)),
            StyleId::DEFAULT,
        );
        CellCoord::new(sid1, r_d2, c_d2)
    };
    let mut f_src1 = MapFormulaSource::new();
    f_src1.insert_coord(
        d2_coord,
        FormulaExport {
            xml_formula: "FILTER(B1:B2, B1:B2>100)".to_string(),
            is_dynamic_array: true,
            spill_ref: Some("D2:D3".to_string()),
        },
    );

    let saved_1 = write_xlsx_bytes(&wb1, &f_src1).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&saved_1);

    let zip1 = OpcArchive::read(&saved_1).unwrap();
    let meta1_str = std::str::from_utf8(zip1.get("xl/metadata.xml").unwrap()).unwrap();
    let parsed_meta1 = rspreadsheet_xlsx::xlsx::parse_metadata_xml(meta1_str.as_bytes()).unwrap();
    assert_eq!(parsed_meta1.metadata_type_count, 2);
    assert_eq!(parsed_meta1.cell_metadata_count, 2);
    assert_eq!(parsed_meta1.first_xldapr_cm, Some(2));
    assert_eq!(meta1_str.matches("<cellMetadata").count(), 1);
    assert_eq!(meta1_str.matches("</cellMetadata>").count(), 1);

    let sh1_str = std::str::from_utf8(zip1.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sh1_str.contains(r#"<c r="A1" cm="1" vm="1"><v>0</v></c>"#));
    assert!(sh1_str.contains(r#"<c r="B2" cm="1" vm="1" t="e"><v>#VALUE!</v></c>"#));
    assert!(sh1_str.contains(r#"<c r="C2" cm="1" vm="1"/>"#));
    assert!(sh1_str.contains(r#"<c r="D2" cm="2"><f t="array" ref="D2:D3">_xlfn._xlws.FILTER("#));

    // Round-trip 2: Reload `saved_1`, insert a new row at top (shifting `A1->A2`, `B2->B3`, `C2->C3`, `D2->D3`),
    // and save AGAIN to verify 100% stability across multiple consecutive read/save cycles!
    let (mut wb2, deferred2) = read_xlsx_bytes(&saved_1, &LoadOptions::default()).unwrap();
    assert_eq!(deferred2.len(), 1);
    assert!(deferred2[0].is_dynamic_array);
    wb2.sheets[0].insert_rows_at(0, 1, 0).unwrap();

    let mut f_src2 = MapFormulaSource::new();
    f_src2.insert_coord(
        deferred2[0].coord,
        FormulaExport {
            xml_formula: deferred2[0].formula.clone(),
            is_dynamic_array: deferred2[0].is_dynamic_array,
            spill_ref: Some("D3:D4".to_string()),
        },
    );
    let saved_2 = write_xlsx_bytes(&wb2, &f_src2).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&saved_2);

    let zip2 = OpcArchive::read(&saved_2).unwrap();
    let meta2_str = std::str::from_utf8(zip2.get("xl/metadata.xml").unwrap()).unwrap();
    let parsed_meta2 = rspreadsheet_xlsx::xlsx::parse_metadata_xml(meta2_str.as_bytes()).unwrap();
    assert_eq!(parsed_meta2.cell_metadata_count, 2);
    assert_eq!(parsed_meta2.first_xldapr_cm, Some(2));

    let sh2_str = std::str::from_utf8(zip2.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sh2_str.contains(r#"<c r="A2" cm="1" vm="1"><v>0</v></c>"#));
    assert!(sh2_str.contains(r#"<c r="B3" cm="1" vm="1" t="e"><v>#VALUE!</v></c>"#));
    assert!(sh2_str.contains(r#"<c r="C3" cm="1" vm="1"/>"#));
    assert!(sh2_str.contains(r#"<c r="D3" cm="2"><f t="array" ref="D3:D4">_xlfn._xlws.FILTER("#));
}

#[test]
fn regression_n2_out_of_order_rels_sheet_delete_chart_ownership_and_chartsheet_preservation() {
    let build_multi_tab_xlsx = |sh1_has_chart: bool, sh2_has_chart: bool| -> Vec<u8> {
        let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>"#;
        let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
        // Deliberately place `rId3 -> worksheets/sheet2.xml` BEFORE `rId1 -> worksheets/sheet1.xml`!
        let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/>
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
        let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView activeTab="2"/></bookViews>
  <sheets>
    <sheet name="Data1" sheetId="1" r:id="rId1"/>
    <sheet name="ChartTab" sheetId="2" r:id="rId2"/>
    <sheet name="Data2" sheetId="5" r:id="rId3"/>
  </sheets>
  <definedNames>
    <definedName name="_xlnm.Print_Area" localSheetId="2">Data2!$A$1:$B$5</definedName>
  </definedNames>
</workbook>"#;
        let chartsheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <drawing r:id="rId1"/>
</chartsheet>"#;
        let sh1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>111</v></c></row></sheetData>
</worksheet>"#;
        let sh2_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>222</v></c></row></sheetData>
</worksheet>"#;
        let sh1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
        let sh2_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/>
</Relationships>"#;

        let mut opc = OpcWriter::new();
        opc.add_auto("[Content_Types].xml", ct).unwrap();
        opc.add_auto("_rels/.rels", root_rels).unwrap();
        opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
        opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
        opc.add_auto("xl/worksheets/sheet1.xml", sh1_xml).unwrap();
        opc.add_auto("xl/chartsheets/sheet1.xml", chartsheet_xml).unwrap();
        opc.add_auto("xl/worksheets/sheet2.xml", sh2_xml).unwrap();
        opc.add_auto("xl/drawings/drawing1.xml", b"<wsDr1/>").unwrap();
        opc.add_auto("xl/drawings/drawing2.xml", b"<wsDr2/>").unwrap();
        if sh1_has_chart {
            opc.add_auto("xl/worksheets/_rels/sheet1.xml.rels", sh1_rels).unwrap();
        }
        if sh2_has_chart {
            opc.add_auto("xl/worksheets/_rels/sheet2.xml.rels", sh2_rels).unwrap();
        }
        opc.finish()
    };

    // Scenario 1: Out-of-order `workbook.xml.rels` + Chartsheet tab in middle -> 0 chart/sheet swap!
    let xlsx_s1 = build_multi_tab_xlsx(true, true);
    let (wb_s1, _) = read_xlsx_bytes(&xlsx_s1, &LoadOptions::default()).unwrap();
    assert_eq!(wb_s1.sheets.len(), 2);
    assert_eq!(wb_s1.sheets[0].name, "Data1");
    assert_eq!(wb_s1.sheets[1].name, "Data2");
    assert_eq!(wb_s1.active_sheet, wb_s1.sheets[1].id);

    let saved_s1 = write_xlsx_bytes(&wb_s1, &EmptyFormulaSource).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&saved_s1);
    let zip_s1 = OpcArchive::read(&saved_s1).unwrap();
    let out_wb_s1 = std::str::from_utf8(zip_s1.get("xl/workbook.xml").unwrap()).unwrap();
    assert!(out_wb_s1.contains(r#"<sheet name="Data1" sheetId="1" r:id="rId1"/>"#));
    assert!(out_wb_s1.contains(r#"<sheet name="ChartTab" sheetId="2" r:id="rId2"/>"#));
    assert!(out_wb_s1.contains(r#"<sheet name="Data2" sheetId="5" r:id="rId3"/>"#));
    assert!(out_wb_s1.contains(r#"localSheetId="2""#));
    let out_sh1_s1 = std::str::from_utf8(zip_s1.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    let out_sh2_s1 = std::str::from_utf8(zip_s1.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
    assert!(out_sh1_s1.contains("<v>111</v>") && out_sh1_s1.contains(r#"<drawing r:id="rId1"/>"#));
    assert!(out_sh2_s1.contains("<v>222</v>") && out_sh2_s1.contains(r#"<drawing r:id="rId9"/>"#));

    // Scenario 2: Sheet 1 has Chart, Sheet 2 is plain -> remove Sheet 1 & add Sheet 3 -> Sheet 2 & 3 MUST NOT steal Chart!
    let xlsx_s2 = build_multi_tab_xlsx(true, false);
    let (mut wb_s2, _) = read_xlsx_bytes(&xlsx_s2, &LoadOptions::default()).unwrap();
    let data1_id = wb_s2.sheet_id_by_name("Data1").unwrap();
    wb_s2.remove_sheet(data1_id).unwrap();
    wb_s2.add_sheet("Data3").unwrap();

    let saved_s2 = write_xlsx_bytes(&wb_s2, &EmptyFormulaSource).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&saved_s2);
    let zip_s2 = OpcArchive::read(&saved_s2).unwrap();
    assert!(zip_s2.get("xl/worksheets/sheet1.xml").is_none());
    assert!(zip_s2.get("xl/worksheets/_rels/sheet1.xml.rels").is_none());
    let out_sh2_s2 = std::str::from_utf8(zip_s2.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
    let out_sh3_s2 = std::str::from_utf8(zip_s2.get("xl/worksheets/sheet3.xml").unwrap()).unwrap();
    assert!(!out_sh2_s2.contains("<drawing"));
    assert!(!out_sh3_s2.contains("<drawing"));
    assert!(
        std::str::from_utf8(zip_s2.get("xl/workbook.xml").unwrap())
            .unwrap()
            .contains(r#"<sheet name="ChartTab" sheetId="2" r:id="rId2"/>"#)
    );

    // Scenario 3: Sheet 1 is plain, Sheet 2 has Chart -> remove Sheet 1, round-trip TWICE -> Sheet 2 keeps Chart & Chartsheet survives!
    let xlsx_s3 = build_multi_tab_xlsx(false, true);
    let (mut wb_s3, _) = read_xlsx_bytes(&xlsx_s3, &LoadOptions::default()).unwrap();
    let d1_id = wb_s3.sheet_id_by_name("Data1").unwrap();
    wb_s3.remove_sheet(d1_id).unwrap();

    let saved_s3_a = write_xlsx_bytes(&wb_s3, &EmptyFormulaSource).unwrap();
    let (wb_s3_reload, _) = read_xlsx_bytes(&saved_s3_a, &LoadOptions::default()).unwrap();
    let saved_s3_b = write_xlsx_bytes(&wb_s3_reload, &EmptyFormulaSource).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&saved_s3_b);

    let zip_s3 = OpcArchive::read(&saved_s3_b).unwrap();
    assert!(zip_s3.get("xl/worksheets/sheet1.xml").is_none());
    let out_sh2_s3 = std::str::from_utf8(zip_s3.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
    assert!(out_sh2_s3.contains("<v>222</v>"));
    assert!(out_sh2_s3.contains(r#"<drawing r:id="rId9"/>"#));
    assert!(zip_s3.get("xl/worksheets/_rels/sheet2.xml.rels").is_some());
    let out_wb_s3 = std::str::from_utf8(zip_s3.get("xl/workbook.xml").unwrap()).unwrap();
    assert!(out_wb_s3.contains(r#"<sheet name="ChartTab" sheetId="2" r:id="rId2"/>"#));
    assert!(out_wb_s3.contains(r#"<sheet name="Data2" sheetId="5" r:id="rId3"/>"#));
    assert!(out_wb_s3.contains(r#"activeTab="1""#));
    assert!(out_wb_s3.contains(r#"localSheetId="1""#));
}

#[test]
fn regression_n3_extlst_root_and_custom_namespaces_w3c_strict_validation() {
    // Self-check our W3C Namespace validator first (Step 6 rule: prove the test catches an intentional bug!):
    assert!(
        validate_xml_w3c_namespaces(
            "bad.xml",
            b"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><extLst><xr:undeclared/></extLst></worksheet>"
        )
        .is_err()
    );
    assert!(
        validate_xml_w3c_namespaces(
            "bad_attr.xml",
            b"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><extLst><ext weird:attr=\"1\"/></extLst></worksheet>"
        )
        .is_err()
    );
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    // Namespaces `x15`, `xr`, `mc`, and custom `mycorp` declared ONLY on `<workbook>` root tag!
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
          xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
          xmlns:mycorp="https://corp.example.vn/ns/2026"
          mc:Ignorable="x15 xr mycorp">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <extLst>
    <ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}">
      <x15:workbookPr chartTrackingRefBase="1"/>
      <mycorp:audit mycorp:rev="42"/>
    </ext>
  </extLst>
</workbook>"#;
    // Namespaces `xr`, `x14ac`, `mc`, and unfamiliar `weirdns` declared ONLY on `<worksheet>` root tag!
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
           xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xmlns:weirdns="urn:weird:addin:v9"
           mc:Ignorable="x14ac xr weirdns">
  <sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData>
  <extLst>
    <ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}">
      <xr:revisionPtr revIDLastSave="0" documentId="8_{1234}" xr:uid="{ABCD}"/>
      <mc:AlternateContent>
        <mc:Choice Requires="x14ac">
          <weirdns:widget weirdns:enabled="1"/>
        </mc:Choice>
      </mc:AlternateContent>
    </ext>
  </extLst>
</worksheet>"#;

    let mut opc = OpcWriter::new();
    opc.add_auto("[Content_Types].xml", ct).unwrap();
    opc.add_auto("_rels/.rels", root_rels).unwrap();
    opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
    opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
    opc.add_auto("xl/worksheets/sheet1.xml", sh_xml).unwrap();
    let input_xlsx = opc.finish();

    let (wb1, _) = read_xlsx_bytes(&input_xlsx, &LoadOptions::default()).unwrap();
    let out1 = write_xlsx_bytes(&wb1, &EmptyFormulaSource).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&out1);

    // Second consecutive round-trip
    let (wb2, _) = read_xlsx_bytes(&out1, &LoadOptions::default()).unwrap();
    let out2 = write_xlsx_bytes(&wb2, &EmptyFormulaSource).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&out2);

    let zip2 = OpcArchive::read(&out2).unwrap();
    let out_wb_str = std::str::from_utf8(zip2.get("xl/workbook.xml").unwrap()).unwrap();
    let out_sh_str = std::str::from_utf8(zip2.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(out_wb_str.contains("https://corp.example.vn/ns/2026"));
    assert!(out_sh_str.contains("urn:weird:addin:v9"));

    // Also verify programmatic `raw_ext_lst` injection without `read_xlsx_bytes` still passes strict W3C namespace checks!
    let mut manual_wb = Workbook::new();
    manual_wb.sheets[0].raw_ext_lst =
        Some(br#"<extLst><ext uri="{123}"><x15:customFlag/></ext></extLst>"#.to_vec());
    let manual_out = write_xlsx_bytes(&manual_wb, &EmptyFormulaSource).unwrap();
    assert_all_zip_xml_parts_w3c_namespace_valid(&manual_out);
}

#[test]
fn regression_n4_calc_xlfn_100_percent_sync_and_let_lambda_complex_scoping() {
    // 1. Verify single source of truth in `rspreadsheet-model/src/xlfn.rs` and delegation in both crates.
    let model_xlfn_src = include_str!("../../rspreadsheet-model/src/xlfn.rs");
    let calc_xlfn_src = include_str!("../../rspreadsheet-calc/src/xlfn.rs");
    let prefix_src = include_str!("../src/xlsx/prefix.rs");

    let calc_xlfn_prod = calc_xlfn_src.split("#[cfg(test)]").next().unwrap_or(calc_xlfn_src);
    assert!(
        calc_xlfn_prod.contains("rspreadsheet_model::xlfn::")
            && !calc_xlfn_prod.contains("\"_xlfn._xlws.\""),
        "rspreadsheet-calc::xlfn must re-export rspreadsheet_model::xlfn instead of duplicating the table"
    );
    assert!(
        prefix_src.contains("rspreadsheet_model::xlfn::openxml_function_prefix"),
        "rspreadsheet-xlsx::xlsx::prefix must delegate to rspreadsheet_model::xlfn::openxml_function_prefix"
    );

    let body_start = model_xlfn_src
        .find("pub fn openxml_function_prefix")
        .expect("openxml_function_prefix exists");
    let fn_body = &model_xlfn_src[body_start..];

    let xlws_split = fn_body
        .find("\"_xlfn._xlws.\"")
        .expect("_xlfn._xlws. arm exists");
    let xlfn_split = fn_body[xlws_split + 14..]
        .find("\"_xlfn.\"")
        .map(|off| xlws_split + 14 + off)
        .expect("_xlfn. arm exists");

    let extract_quoted_upper_names = |segment: &str| -> Vec<String> {
        let mut names = Vec::new();
        let bytes = segment.as_bytes();
        let mut i = 0;
        while i < bytes.len() {
            if bytes[i] == b'"' {
                let start = i + 1;
                i += 1;
                while i < bytes.len() && bytes[i] != b'"' {
                    i += 1;
                }
                let lit = &segment[start..i];
                if !lit.is_empty()
                    && !lit.starts_with("_xl")
                    && lit.bytes().any(|b| b.is_ascii_uppercase())
                    && lit
                        .bytes()
                        .all(|b| b.is_ascii_uppercase() || b.is_ascii_digit() || b == b'.')
                {
                    names.push(lit.to_string());
                }
            }
            i += 1;
        }
        names
    };

    let model_xlws_fns = extract_quoted_upper_names(&fn_body[..xlws_split]);
    let model_xlfn_fns = extract_quoted_upper_names(&fn_body[xlws_split + 14..xlfn_split]);
    assert_eq!(model_xlws_fns.len(), 3);
    assert_eq!(model_xlfn_fns.len(), 153);

    for f in &model_xlws_fns {
        let call = format!("{f}(A1)");
        assert_eq!(
            ensure_openxml_formula_prefixes(&call),
            format!("_xlfn._xlws.{f}(A1)"),
            "mismatch on _xlfn._xlws. function {f}"
        );
    }
    for f in &model_xlfn_fns {
        let call = if f == "LET" {
            "LET(a,1,a)".to_string()
        } else if f == "LAMBDA" {
            "LAMBDA(a,a)".to_string()
        } else {
            format!("{f}(A1)")
        };
        let got = ensure_openxml_formula_prefixes(&call);
        assert!(
            got.starts_with(&format!("_xlfn.{f}(")),
            "function {f} from model/xlfn.rs must start with _xlfn.{f}(, got {got:?}"
        );
    }

    // Explicitly check standard ECMA-376 functions stay unprefixed:
    for std_fn in ["WORKDAY.INTL", "NETWORKDAYS.INTL", "SUM", "VLOOKUP", "MMULT"] {
        let call = format!("{std_fn}(A1,B1)");
        assert_eq!(ensure_openxml_formula_prefixes(&call), call);
    }

    // 2. N4.2: Callable variable invocation `fn(5)` inside `LET` / `LAMBDA`
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(fn, LAMBDA(v, v*2), fn(5))"),
        "_xlfn.LET(_xlpm.fn, _xlfn.LAMBDA(_xlpm.v, _xlpm.v*2), _xlpm.fn(5))"
    );

    // 3. N4.3: Range endpoints `start_c:end_c`, `x:y`, `x.:.y` vs `$X:$Y` and 3D sheet `Sheet1:Sheet3!A1`
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(start_c, A1, end_c, B5, SUM(start_c:end_c))"),
        "_xlfn.LET(_xlpm.start_c, A1, _xlpm.end_c, B5, SUM(_xlpm.start_c:_xlpm.end_c))"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(x, A1, y, B5, SUM(x:y) + SUM($X:$Y) + SUM(x.:.y))"),
        "_xlfn.LET(_xlpm.x, A1, _xlpm.y, B5, SUM(_xlpm.x:_xlpm.y) + SUM($X:$Y) + SUM(_xlpm.x.:._xlpm.y))"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(Sheet1, 10, SUM(Sheet1:Sheet3!A1) + Sheet1)"),
        "_xlfn.LET(_xlpm.Sheet1, 10, SUM(Sheet1:Sheet3!A1) + _xlpm.Sheet1)"
    );

    // 4. N4.4: Structured reference with unmatched `)` `[A)B]` and table name shadowing variable `t[Col]`
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(x, Table1[A)B], x + 1)"),
        "_xlfn.LET(_xlpm.x, Table1[A)B], _xlpm.x + 1)"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(t, 5, SUM(t[Col]) + t)"),
        "_xlfn.LET(_xlpm.t, 5, SUM(t[Col]) + _xlpm.t)"
    );

    // 5. N4.5: Deduplication of stacked prefixes (`_xlfn._xlfn.XLOOKUP`, `_xlfn._xlfn.FILTER`, `_xlpm._xlpm.x`)
    assert_eq!(
        ensure_openxml_formula_prefixes("_xlfn._xlfn.XLOOKUP(A1, B1:B5, C1:C5)"),
        "_xlfn.XLOOKUP(A1, B1:B5, C1:C5)"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("_xlfn._xlfn.FILTER(A1:A5, B1:B5>0)"),
        "_xlfn._xlws.FILTER(A1:A5, B1:B5>0)"
    );
    assert_eq!(
        ensure_openxml_formula_prefixes("LET(_xlpm._xlpm.x, 1, _xlpm._xlpm.x + 2)"),
        "_xlfn.LET(_xlpm.x, 1, _xlpm.x + 2)"
    );
}

#[test]
fn regression_n5_shared_formula_table_names_trimrange_and_untyped_cached_error() {
    // N5(a): Structured Table names matching A1 syntax (`Q1`, `FY26`, `TB1`, `PL2026`) must NEVER shift!
    assert_eq!(
        translate_shared_formula(
            "SUM(Q1[Amount]) + FY26[Revenue] + TB1[[#Data],[Col1]] + A1",
            (0, 0),
            (1, 0)
        ),
        "SUM(Q1[Amount]) + FY26[Revenue] + TB1[[#Data],[Col1]] + A2"
    );

    // N5(b): `TRIMRANGE` dot-colon operators (`A1.:.B10`, `C2:.D8`, `E3.:F9`, `A.:.C`, `1.:.5`) must shift both endpoints!
    assert_eq!(
        translate_shared_formula(
            "SUM(A1.:.B10, C2:.D8, E3.:F9, A.:.C, 1.:.5)",
            (0, 0),
            (1, 1)
        ),
        "SUM(B2.:.C11, D3:.E9, F4.:G10, B.:.D, 2.:.6)"
    );

    // N5(c): Cached `<v>#REF!</v>` / `<v>#DIV/0!</v>` omitting `t="e"` must decode as `CellValue::Error`, NOT `Text`!
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f t="shared" ref="A1:A2" si="0">B1/C1</f><v>#DIV/0!</v></c>
    </row>
    <row r="2">
      <c r="A2"><f t="shared" si="0"/><v>#REF!</v></c>
      <c r="B2" t="str"><v>#REF!</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let xlsx = wrap_minimal_xlsx_archive(sh_xml, None, None);
    let (wb, formulas) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap();
    let sh = &wb.sheets[0];
    assert_eq!(sh.get_value_at(0, 0), CellValue::Error(CellError::Div0));
    assert_eq!(sh.get_value_at(1, 0), CellValue::Error(CellError::Ref));
    // Explicit `t="str"` `"#REF!"` at `B2` must still stay Text!
    assert_eq!(
        wb.strings.get(sh.get_value_at(1, 1).as_text().unwrap()),
        "#REF!"
    );

    let saved = write_xlsx_bytes(&wb, &MapFormulaSource::from_deferred(&formulas)).unwrap();
    let zip = OpcArchive::read(&saved).unwrap();
    let saved_sh = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(saved_sh.contains(r#"<c r="A2" t="e"><f>B2/C2</f><v>#REF!</v></c>"#));
}

#[test]
fn regression_v1_v2_v3_v4_v5_and_l1_l3() {
    // --- V1: `_xlnm.Print_Area` / `_xlnm.Print_Titles` update on rename/edit & no global leak on delete ---
    {
        let mut wb = Workbook::empty();
        let s1 = wb.add_sheet("OldName").unwrap();
        let _s2 = wb.add_sheet("KeepSheet").unwrap();
        {
            let sh1 = wb.sheet_mut(s1).unwrap();
            sh1.ensure_grid_size(10, 5).unwrap();
            let (r0, c0) = (sh1.rows.id_at(0).unwrap(), sh1.cols.id_at(0).unwrap());
            let (r9, c4) = (sh1.rows.id_at(9).unwrap(), sh1.cols.id_at(4).unwrap());
            let (r1, c1) = (sh1.rows.id_at(1).unwrap(), sh1.cols.id_at(1).unwrap());
            sh1.page_setup.print_area = Some(StableRange::new(r0, c0, r9, c4));
            sh1.page_setup.print_title_rows = Some((r0, r1));
            sh1.page_setup.print_title_cols = Some((c0, c1));
        }
        wb.set_defined_name(DefinedName::new("LocalRate", Some(s1), "0.08"));

        let initial_bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let (mut wb_loaded, _) =
            read_xlsx_bytes(&initial_bytes, &LoadOptions::default()).unwrap();
        let loaded_s1 = wb_loaded.sheet_id_by_name("OldName").unwrap();

        // Rename `"OldName"` -> `"Báo Cáo, Mới"` (with comma!) and shrink Print_Area to `A1:C5`
        wb_loaded
            .rename_sheet(loaded_s1, "Báo Cáo, Mới")
            .unwrap();
        {
            let sh1 = wb_loaded.sheet_mut(loaded_s1).unwrap();
            let (r0, c0) = (sh1.rows.id_at(0).unwrap(), sh1.cols.id_at(0).unwrap());
            let (r4, c2) = (sh1.rows.id_at(4).unwrap(), sh1.cols.id_at(2).unwrap());
            sh1.page_setup.print_area = Some(StableRange::new(r0, c0, r4, c2));
            sh1.page_setup.print_title_cols = None;
        }

        let renamed_bytes = write_xlsx_bytes(&wb_loaded, &EmptyFormulaSource).unwrap();
        assert_all_zip_xml_parts_w3c_namespace_valid(&renamed_bytes);
        let zip_ren = OpcArchive::read(&renamed_bytes).unwrap();
        let wb_xml_ren = std::str::from_utf8(zip_ren.get("xl/workbook.xml").unwrap()).unwrap();
        assert!(!wb_xml_ren.contains("OldName"));
        let wb_xml_unescaped = wb_xml_ren.replace("&apos;", "'");
        assert!(wb_xml_unescaped.contains("'Báo Cáo, Mới'!$A$1:$C$5"));
        assert!(wb_xml_unescaped.contains("'Báo Cáo, Mới'!$1:$2"));

        // Reload workbook with comma in sheet name, verify updated `A1:C5` print_area, then delete `"Báo Cáo, Mới"` -> 0 global leak!
        let (mut wb_ren_back, _) =
            read_xlsx_bytes(&renamed_bytes, &LoadOptions::default()).unwrap();
        let del_sid = wb_ren_back.sheet_id_by_name("Báo Cáo, Mới").unwrap();
        {
            let sh_check = wb_ren_back.sheet(del_sid).unwrap();
            let pa_rect = rspreadsheet_model::resolve_stable_range(
                sh_check.page_setup.print_area.as_ref().unwrap(),
                &sh_check.rows,
                &sh_check.cols,
            )
            .unwrap();
            assert_eq!(pa_rect, VisualRect::normalized(0, 0, 4, 2));
            assert!(sh_check.page_setup.print_title_rows.is_some());
            assert!(sh_check.page_setup.print_title_cols.is_none());
        }
        wb_ren_back.remove_sheet(del_sid).unwrap();

        let after_del_bytes = write_xlsx_bytes(&wb_ren_back, &EmptyFormulaSource).unwrap();
        let zip_del = OpcArchive::read(&after_del_bytes).unwrap();
        let wb_xml_del = std::str::from_utf8(zip_del.get("xl/workbook.xml").unwrap()).unwrap();
        assert!(!wb_xml_del.contains("_xlnm.Print_Area"));
        assert!(!wb_xml_del.contains("_xlnm.Print_Titles"));
        assert!(!wb_xml_del.contains("LocalRate"));
    }

    // --- V2: CSV >15 significant digits (quoted & unquoted) preserved as exact `CellValue::Text` ---
    {
        let csv_data = "AccUnquoted,AccQuoted,TrailingZero17,Dec16,PhonePlus,Exact15\r\n\
12345678901234567890,\"12345678901234567890\",19036123456789000,12345678.90123456,\"+84908123456\",123456789012345\r\n";
        let wb_csv = read_csv_streaming(csv_data.as_bytes(), &LoadOptions::default()).unwrap();
        let sh = &wb_csv.sheets[0];
        assert_eq!(
            wb_csv.strings.get(sh.get_value_at(1, 0).as_text().unwrap()),
            "12345678901234567890"
        );
        assert_eq!(
            wb_csv.strings.get(sh.get_value_at(1, 1).as_text().unwrap()),
            "12345678901234567890"
        );
        assert_eq!(
            wb_csv.strings.get(sh.get_value_at(1, 2).as_text().unwrap()),
            "19036123456789000"
        );
        assert_eq!(
            wb_csv.strings.get(sh.get_value_at(1, 3).as_text().unwrap()),
            "12345678.90123456"
        );
        assert_eq!(
            wb_csv.strings.get(sh.get_value_at(1, 4).as_text().unwrap()),
            "+84908123456"
        );
        assert_eq!(
            sh.get_value_at(1, 5),
            CellValue::Number(123_456_789_012_345.0)
        );
    }

    // --- V3: `OpcWriter` & `OpcArchive` reject exact and case-insensitive duplicate OPC paths ---
    {
        let mut w = OpcWriter::new();
        w.add_auto("xl/workbook.xml", b"<wb1/>").unwrap();
        assert!(matches!(
            w.add_auto("xl/workbook.xml", b"<wb2/>"),
            Err(OpcError::DuplicateEntry(_))
        ));
        assert!(matches!(
            w.add_auto("XL/Workbook.XML", b"<wb3/>"),
            Err(OpcError::DuplicateEntry(_))
        ));

        let spoof_zip = build_raw_two_entry_zip(
            ("xl/workbook.xml", b"<workbook/>"),
            ("XL/WORKBOOK.XML", b"<spoofed/>"),
        );
        assert!(matches!(
            OpcArchive::read(&spoof_zip),
            Err(OpcError::DuplicateEntry(_))
        ));

        let mut mem_arc = OpcArchive::new();
        mem_arc
            .insert("XL/workbook.xml", b"first".to_vec())
            .unwrap();
        mem_arc
            .insert("xl/workbook.xml", b"second".to_vec())
            .unwrap();
        assert_eq!(mem_arc.len(), 1);
        assert_eq!(mem_arc.get("xl/workbook.xml").unwrap(), b"second");
    }

    // --- V4: Preserve non-Calibri default font (`"Times New Roman"` 11pt) at `xf[0]` across round-trips ---
    {
        let tnr_styles = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">
    <font><sz val="11"/><name val="Times New Roman"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
  <cellXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellXfs>
</styleSheet>"#;
        let tnr_sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>2026</v></c></row></sheetData>
</worksheet>"#;
        let tnr_xlsx = wrap_minimal_xlsx_archive(tnr_sheet, None, Some(tnr_styles));
        let (wb_tnr1, _) = read_xlsx_bytes(&tnr_xlsx, &LoadOptions::default()).unwrap();
        let (r0, c0) = wb_tnr1.sheets[0].cell_ids_at(0, 0).unwrap();
        assert_eq!(
            wb_tnr1
                .styles
                .get(wb_tnr1.sheets[0].get_style(r0, c0))
                .font_family
                .as_deref(),
            Some("Times New Roman")
        );

        let tnr_saved1 = write_xlsx_bytes(&wb_tnr1, &EmptyFormulaSource).unwrap();
        let tnr_zip1 = OpcArchive::read(&tnr_saved1).unwrap();
        let styles_out1 = std::str::from_utf8(tnr_zip1.get("xl/styles.xml").unwrap()).unwrap();
        assert!(styles_out1.contains(r#"<name val="Times New Roman"/>"#));
        assert!(!styles_out1.contains(r#"<name val="Calibri"/>"#));

        let (wb_tnr2, _) = read_xlsx_bytes(&tnr_saved1, &LoadOptions::default()).unwrap();
        let (r0_2, c0_2) = wb_tnr2.sheets[0].cell_ids_at(0, 0).unwrap();
        assert_eq!(
            wb_tnr2
                .styles
                .get(wb_tnr2.sheets[0].get_style(r0_2, c0_2))
                .font_family
                .as_deref(),
            Some("Times New Roman")
        );
    }

    // --- V5: Removing the last external hyperlink deletes orphan `xl/worksheets/_rels/sheet1.xml.rels` ---
    {
        let mut wb_hl = Workbook::new();
        let sid = wb_hl.active_sheet;
        let s_txt = wb_hl.strings.intern("Trang chủ");
        {
            let sh = wb_hl.sheet_mut(sid).unwrap();
            let (r0, c0) = sh.set_value_at(0, 0, CellValue::Text(s_txt)).unwrap();
            sh.set_hyperlink(
                r0,
                c0,
                Some(rspreadsheet_model::Hyperlink {
                    target: "https://example.com/confidential".to_string(),
                    location: None,
                    tooltip: None,
                    display: None,
                }),
            );
        }
        let with_hl_bytes = write_xlsx_bytes(&wb_hl, &EmptyFormulaSource).unwrap();
        let zip_with = OpcArchive::read(&with_hl_bytes).unwrap();
        assert!(zip_with.get("xl/worksheets/_rels/sheet1.xml.rels").is_some());

        let (mut wb_hl_loaded, _) =
            read_xlsx_bytes(&with_hl_bytes, &LoadOptions::default()).unwrap();
        {
            let sh = &mut wb_hl_loaded.sheets[0];
            let (r0, c0) = sh.cell_ids_at(0, 0).unwrap();
            sh.set_hyperlink(r0, c0, None);
        }
        let without_hl_bytes = write_xlsx_bytes(&wb_hl_loaded, &EmptyFormulaSource).unwrap();
        let zip_without = OpcArchive::read(&without_hl_bytes).unwrap();
        assert!(
            zip_without
                .get("xl/worksheets/_rels/sheet1.xml.rels")
                .is_none(),
            "stale sheet1.xml.rels must be removed after deleting the last external hyperlink"
        );
    }

    // --- L1: `detect_csv_delimiter` decodes UTF-16LE and UTF-16BE BOMs ---
    {
        let sample = "Mã;Tên;Số tiền\r\n01;Nguyễn Ệ;50000\r\n";
        let mut u16le = vec![0xFF, 0xFE];
        let mut u16be = vec![0xFE, 0xFF];
        for u in sample.encode_utf16() {
            u16le.extend_from_slice(&u.to_le_bytes());
            u16be.extend_from_slice(&u.to_be_bytes());
        }
        assert_eq!(detect_csv_delimiter(&u16le), b';');
        assert_eq!(detect_csv_delimiter(&u16be), b';');
    }

    // --- L3: Legacy CSE `<f t="array">` with `_xlfn.IFS` (no `cm`) stays non-XLDAPR, and `<f t="array">` without `ref` keeps `t="array"` ---
    {
        let cse_sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="C1"><f t="array" ref="C1:C3">_xlfn.IFS(A1:A3&gt;0, B1:B3)</f><v>10</v></c>
      <c r="D1"><f t="array">SUM(A1:A3*B1:B3)</f><v>32</v></c>
    </row>
  </sheetData>
</worksheet>"#;
        let cse_xlsx = wrap_minimal_xlsx_archive(cse_sheet, None, None);
        let (wb_cse, f_cse) = read_xlsx_bytes(&cse_xlsx, &LoadOptions::default()).unwrap();
        assert_eq!(f_cse.len(), 2);
        assert!(
            !f_cse[0].is_dynamic_array,
            "CSE array formula with _xlfn.IFS and no cm must NOT be flagged as Dynamic Array XLDAPR"
        );
        assert_eq!(
            f_cse[0].array_ref,
            Some(VisualRect::normalized(0, 2, 2, 2))
        );
        assert!(!f_cse[1].is_dynamic_array);
        assert_eq!(
            f_cse[1].array_ref,
            Some(VisualRect::normalized(0, 3, 0, 3)),
            "single-cell <f t='array'> without ref must preserve anchor array_ref"
        );

        let cse_saved =
            write_xlsx_bytes(&wb_cse, &MapFormulaSource::from_deferred(&f_cse)).unwrap();
        let cse_zip = OpcArchive::read(&cse_saved).unwrap();
        assert!(
            cse_zip.get("xl/metadata.xml").is_none(),
            "legacy CSE formulas must NOT synthesize XLDAPR xl/metadata.xml"
        );
        let out_cse_sh =
            std::str::from_utf8(cse_zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(out_cse_sh.contains(r#"<f t="array" ref="C1:C3">_xlfn.IFS("#));
        assert!(out_cse_sh.contains(r#"<f t="array" ref="D1">SUM(A1:A3*B1:B3)</f>"#));
    }
}

#[test]
fn regression_round2_n1b_v4_n3_fixes() {
    // --- N1(b): Empty cells with non-XLDAPR `cm`/`vm` MUST survive round-trips both when styled
    // (`s="1"`) and when unstyled on a workbook whose `xf[0]` is a non-Calibri font ("Times New Roman") ---
    {
        let styles_tnr_plus_fill = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">
    <font><sz val="11"/><name val="Times New Roman"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyFill="1"/>
  </cellXfs>
</styleSheet>"#;

        let metadata_rich = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <metadataTypes count="1">
    <metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>
  </metadataTypes>
  <futureMetadata name="XLRICHVALUE" count="1">
    <bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><rvb i="0"/></ext></extLst></bk>
  </futureMetadata>
  <cellMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </cellMetadata>
  <valueMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </valueMetadata>
</metadata>"#;

        let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" cm="1" vm="2"><v>42</v></c>
      <c r="C1" cm="1" vm="7"/>
    </row>
    <row r="3">
      <c r="B3" s="1" cm="1" vm="5"/>
    </row>
  </sheetData>
</worksheet>"#;

        let mut opc = OpcWriter::new();
        opc.add_auto(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
        )
        .unwrap();
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
</Relationships>"#,
        )
        .unwrap();
        opc.add_auto("xl/styles.xml", styles_tnr_plus_fill).unwrap();
        opc.add_auto("xl/metadata.xml", metadata_rich).unwrap();
        opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml).unwrap();
        let input_bytes = opc.finish();

        // Round-trip 1
        let (wb1, _) = read_xlsx_bytes(&input_bytes, &LoadOptions::default()).unwrap();
        let saved1 = write_xlsx_bytes(&wb1, &EmptyFormulaSource).unwrap();
        assert_all_zip_xml_parts_w3c_namespace_valid(&saved1);

        // Round-trip 2 (consecutive)
        let (mut wb2, _) = read_xlsx_bytes(&saved1, &LoadOptions::default()).unwrap();
        let saved2 = write_xlsx_bytes(&wb2, &EmptyFormulaSource).unwrap();
        assert_all_zip_xml_parts_w3c_namespace_valid(&saved2);

        for (round, bytes) in [(1, &saved1), (2, &saved2)] {
            let zip = OpcArchive::read(bytes).unwrap();
            let sh_out =
                std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
            assert!(
                sh_out.contains(r#"<c r="C1" cm="1" vm="7"/>"#),
                "round {round}: empty placeholder C1 with cm/vm on Times New Roman xf[0] must survive, got: {sh_out}"
            );
            assert!(
                sh_out.contains(r#"<c r="B3" s="1" cm="1" vm="5"/>"#),
                "round {round}: styled empty cell B3 with s='1' cm='1' vm='5' must keep cm/vm, got: {sh_out}"
            );
            let st_out = std::str::from_utf8(zip.get("xl/styles.xml").unwrap()).unwrap();
            assert!(st_out.contains(r#"<name val="Times New Roman"/>"#));
            assert!(!st_out.contains(r#"<name val="Calibri"/>"#));
        }

        // Clearing previously non-empty A1 must still drop stale cm/vm on A1, while leaving B3 & C1 intact.
        let (r0, c0) = wb2.sheets[0].cell_ids_at(0, 0).unwrap();
        wb2.sheets[0].set_value(r0, c0, CellValue::Empty);
        let saved_cleared = write_xlsx_bytes(&wb2, &EmptyFormulaSource).unwrap();
        let zip_cleared = OpcArchive::read(&saved_cleared).unwrap();
        let sh_cleared =
            std::str::from_utf8(zip_cleared.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            !sh_cleared.contains(r#"r="A1""#),
            "cleared A1 must not keep stale cm/vm: {sh_cleared}"
        );
        assert!(sh_cleared.contains(r#"<c r="C1" cm="1" vm="7"/>"#));
        assert!(sh_cleared.contains(r#"<c r="B3" s="1" cm="1" vm="5"/>"#));
    }

    // --- V4: `xf[0]` default fonts `"Arial"` (10pt/11pt) and `"Aptos Narrow"` (11pt) MUST survive round-trips ---
    for &(font_name, font_size) in &[
        ("Arial", "10"),
        ("Arial", "11"),
        ("Aptos Narrow", "11"),
    ] {
        let styles_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">
    <font><sz val="{font_size}"/><name val="{font_name}"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
  <cellXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellXfs>
</styleSheet>"#
        );
        let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>1234</v></c></row></sheetData>
</worksheet>"#;
        let input_xlsx =
            wrap_minimal_xlsx_archive(sheet_xml, None, Some(styles_xml.as_bytes()));

        let (wb1, _) = read_xlsx_bytes(&input_xlsx, &LoadOptions::default()).unwrap();
        let (r0, c0) = wb1.sheets[0].cell_ids_at(0, 0).unwrap();
        let st1 = wb1.styles.get(wb1.sheets[0].get_style(r0, c0));
        assert_eq!(st1.font_family.as_deref(), Some(font_name));
        assert!((st1.font_size_pt - font_size.parse::<f32>().unwrap()).abs() < 1e-4);

        let saved1 = write_xlsx_bytes(&wb1, &EmptyFormulaSource).unwrap();
        let (wb2, _) = read_xlsx_bytes(&saved1, &LoadOptions::default()).unwrap();
        let saved2 = write_xlsx_bytes(&wb2, &EmptyFormulaSource).unwrap();

        for (round, bytes) in [(1, &saved1), (2, &saved2)] {
            let zip = OpcArchive::read(bytes).unwrap();
            let st_out = std::str::from_utf8(zip.get("xl/styles.xml").unwrap()).unwrap();
            let expected_name = format!(r#"<name val="{font_name}"/>"#);
            let expected_sz = format!(r#"<sz val="{font_size}"/>"#);
            assert!(
                st_out.contains(&expected_name),
                "round {round}: xf[0] font {font_name} {font_size}pt must be preserved, got: {st_out}"
            );
            assert!(
                st_out.contains(&expected_sz),
                "round {round}: xf[0] font size {font_size}pt must be preserved, got: {st_out}"
            );
            assert!(
                !st_out.contains(r#"<name val="Calibri"/>"#),
                "round {round}: xf[0] font {font_name} must not degrade to Calibri, got: {st_out}"
            );
        }
    }

    // --- N3: Programmatic `raw_ext_lst` with `xsi:type` resolves standard W3C XMLSchema-instance URI ---
    {
        let mut wb_xsi = Workbook::new();
        wb_xsi.sheets[0].raw_ext_lst = Some(
            br#"<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xsi:type="x14:CT_SparklineGroups"/></ext></extLst>"#
                .to_vec(),
        );
        let out_xsi = write_xlsx_bytes(&wb_xsi, &EmptyFormulaSource).unwrap();
        assert_all_zip_xml_parts_w3c_namespace_valid(&out_xsi);

        let zip_xsi = OpcArchive::read(&out_xsi).unwrap();
        let sh_xsi =
            std::str::from_utf8(zip_xsi.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            sh_xsi.contains(r#"xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance""#),
            "programmatic xsi:type must declare standard W3C XMLSchema-instance URI, got: {sh_xsi}"
        );
        assert!(
            sh_xsi.contains(
                r#"xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main""#
            ),
            "programmatic x14 prefix must declare standard MS x14 URI, got: {sh_xsi}"
        );
        assert!(
            !sh_xsi.contains("urn:schemas-microsoft-com:office:spreadsheetml:ext:xsi"),
            "xsi must not fall back to synthetic URN, got: {sh_xsi}"
        );
    }
}

fn build_raw_two_entry_zip(e1: (&str, &[u8]), e2: (&str, &[u8])) -> Vec<u8> {
    let mut buf = Vec::new();
    let mut offsets = [0u32; 2];
    let entries = [e1, e2];

    for (idx, &(name, data)) in entries.iter().enumerate() {
        offsets[idx] = buf.len() as u32;
        let crc = crc32fast::hash(data);
        buf.extend_from_slice(&0x0403_4B50u32.to_le_bytes());
        buf.extend_from_slice(&20u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0x0021u16.to_le_bytes());
        buf.extend_from_slice(&crc.to_le_bytes());
        buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
        buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
        buf.extend_from_slice(&(name.len() as u16).to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(name.as_bytes());
        buf.extend_from_slice(data);
    }

    let cd_off = buf.len() as u32;
    for (idx, &(name, data)) in entries.iter().enumerate() {
        let crc = crc32fast::hash(data);
        buf.extend_from_slice(&0x0201_4B50u32.to_le_bytes());
        buf.extend_from_slice(&20u16.to_le_bytes());
        buf.extend_from_slice(&20u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0x0021u16.to_le_bytes());
        buf.extend_from_slice(&crc.to_le_bytes());
        buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
        buf.extend_from_slice(&(data.len() as u32).to_le_bytes());
        buf.extend_from_slice(&(name.len() as u16).to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u16.to_le_bytes());
        buf.extend_from_slice(&0u32.to_le_bytes());
        buf.extend_from_slice(&offsets[idx].to_le_bytes());
        buf.extend_from_slice(name.as_bytes());
    }
    let cd_size = (buf.len() as u32) - cd_off;

    buf.extend_from_slice(&0x0605_4B50u32.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf.extend_from_slice(&2u16.to_le_bytes());
    buf.extend_from_slice(&2u16.to_le_bytes());
    buf.extend_from_slice(&cd_size.to_le_bytes());
    buf.extend_from_slice(&cd_off.to_le_bytes());
    buf.extend_from_slice(&0u16.to_le_bytes());
    buf
}

#[test]
fn csv_numbers_follow_the_separators_the_file_uses() {
    let numbers = |text: &str| -> Vec<Option<f64>> {
        let wb = read_csv_streaming(text.as_bytes(), &LoadOptions::default()).unwrap();
        let sheet = &wb.sheets[0];
        (0..sheet.rows.len() as u32)
            .flat_map(|r| (0..sheet.cols.len() as u32).map(move |c| (r, c)))
            .map(|(r, c)| match sheet.get_value_at(r, c) {
                CellValue::Number(n) => Some(n),
                _ => None,
            })
            .collect()
    };
    // One decimal comma settles how the whole file is read.
    assert_eq!(
        numbers("1.234,5;1.234;-0,25\n12;1.234.567;1.5\n"),
        [Some(1234.5), Some(1234.0), Some(-0.25), Some(12.0), Some(1_234_567.0), None]
    );
    assert_eq!(numbers("1.5;2.25\n"), [Some(1.5), Some(2.25)]);
    assert_eq!(
        numbers("\"1,234.5\",\"1,234\",\"12,34\"\n"),
        [Some(1234.5), Some(1234.0), None]
    );
    assert_eq!(numbers("1,234.5\t7\t8\n"), [Some(1234.5), Some(7.0), Some(8.0)]);
    assert_eq!(numbers("1234567890123456,5;0123;12.34,5;x\n"), [None, None, None, None]);
}

/// Rules as Excel writes them, which must come out of the writer unchanged.
const EXCEL_FORMAT_RULES: [&str; 14] = [
    r#"<cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="between"><formula>10</formula><formula>$B$1</formula></cfRule>"#,
    r#"<cfRule type="containsText" dxfId="0" priority="2" operator="containsText" text="lỗi"><formula>NOT(ISERROR(SEARCH("lỗi",A1)))</formula></cfRule>"#,
    r#"<cfRule type="notContainsText" dxfId="0" priority="3" operator="notContains" text="lỗi"><formula>ISERROR(SEARCH("lỗi",A1))</formula></cfRule>"#,
    r#"<cfRule type="beginsWith" dxfId="0" priority="4" operator="beginsWith" text="VN"><formula>LEFT(A1,LEN("VN"))="VN"</formula></cfRule>"#,
    r#"<cfRule type="endsWith" dxfId="0" priority="5" operator="endsWith" text="VN"><formula>RIGHT(A1,LEN("VN"))="VN"</formula></cfRule>"#,
    r#"<cfRule type="containsBlanks" dxfId="0" priority="6"><formula>LEN(TRIM(A1))=0</formula></cfRule>"#,
    r#"<cfRule type="notContainsErrors" dxfId="0" priority="7"><formula>NOT(ISERROR(A1))</formula></cfRule>"#,
    r#"<cfRule type="duplicateValues" dxfId="0" priority="8"/>"#,
    r#"<cfRule type="uniqueValues" dxfId="0" priority="9"/>"#,
    r#"<cfRule type="top10" dxfId="0" priority="10" percent="1" bottom="1" rank="5"/>"#,
    r#"<cfRule type="aboveAverage" dxfId="0" priority="11" aboveAverage="0" equalAverage="1"/>"#,
    r#"<cfRule type="timePeriod" dxfId="0" priority="12" timePeriod="today"><formula>FLOOR(A1,1)=TODAY()</formula></cfRule>"#,
    r#"<cfRule type="expression" dxfId="0" priority="13"><formula>MOD(ROW(),2)=0</formula></cfRule>"#,
    r##"<cfRule type="colorScale" priority="14"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule>"##,
];

#[test]
fn rules_come_back_as_excel_wrote_them() {
    let formats: String = EXCEL_FORMAT_RULES
        .iter()
        .map(|rule| format!(r#"<conditionalFormatting sqref="A1:A1048576 C3">{rule}</conditionalFormatting>"#))
        .collect();
    let sheet = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData>{formats}<dataValidations count="2"><dataValidation type="textLength" operator="lessThanOrEqual" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Sai" error="Tối đa 3 ký tự" promptTitle="Mã" prompt="Nhập mã" sqref="B1:B1048576"><formula1>3</formula1></dataValidation><dataValidation type="list" errorStyle="warning" allowBlank="1" showDropDown="1" showErrorMessage="1" sqref="D1"><formula1>"Có,Không"</formula1></dataValidation></dataValidations><extLst><ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}"><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1><xm:f>'Danh mục'!$A$1:$A$9</xm:f></x14:formula1><xm:sqref>E1:E5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>"#
    );
    let styles = r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>"##;
    let bytes = wrap_minimal_xlsx_archive(sheet.as_bytes(), None, Some(styles.as_bytes()));
    let (wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    assert!(wb.sheets[0].rows.len() < 10_000, "a whole column must not fill the grid");
    let written = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let written = OpcArchive::read(&written).unwrap();
    let written = std::str::from_utf8(written.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    let written = written.replace("&quot;", "\"").replace("&apos;", "'");
    for rule in EXCEL_FORMAT_RULES {
        // An element without content may be written either way.
        let rule = match rule.strip_suffix("/>") {
            Some(open) => format!("{open}></cfRule>"),
            None => rule.to_string(),
        };
        assert!(written.contains(&rule), "missing {rule}");
    }
    assert!(written.contains(r#"sqref="A1:A1048576 C3""#));
    for validation in [
        r#"<dataValidation type="textLength" operator="lessThanOrEqual" allowBlank="1" showInputMessage="1" showErrorMessage="1" promptTitle="Mã" prompt="Nhập mã" errorTitle="Sai" error="Tối đa 3 ký tự" sqref="B1:B1048576"><formula1>3</formula1></dataValidation>"#,
        r#"<dataValidation type="list" errorStyle="warning" allowBlank="1" showDropDown="1" showErrorMessage="1" sqref="D1"><formula1>"Có,Không"</formula1></dataValidation>"#,
        // A list on another sheet moves out of the extension Excel 2010 wrote it in.
        r#"<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="E1:E5"><formula1>'Danh mục'!$A$1:$A$9</formula1></dataValidation>"#,
    ] {
        assert!(written.contains(validation), "missing {validation}");
    }
    assert!(!written.contains("x14:dataValidation"));
}

#[test]
fn regression_r1_excel_compat_and_streaming_security() {
    use rspreadsheet_model::{
        AutoFilterState, ColumnFilter, ColumnFilterKind, ComparisonOperator,
        ConditionalFormatKind, ConditionalFormatRule, DxfStyle, FilterCondition, IconSetKind,
        RuleId, VisualRect,
    };
    use rspreadsheet_xlsx::{
        FormulaExport, IoError, MapFormulaSource, OpcError, ensure_openxml_formula_prefixes,
        strip_openxml_formula_prefixes,
    };

    // 1. #32 #1: Drop stale xl/calcChain.xml + rel + [Content_Types].xml override on export
    {
        let mut opc = OpcWriter::new();
        opc.add_auto(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
</Types>"#,
        )
        .unwrap();
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>
</Relationships>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/calcChain.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A3" i="1"/></calcChain>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/worksheets/sheet1.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>"#,
        )
        .unwrap();
        let bytes = opc.finish();

        let (wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
        let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let zip = OpcArchive::read(&saved).unwrap();
        assert!(zip.get("xl/calcChain.xml").is_none(), "calcChain.xml must be dropped");
        let rels = std::str::from_utf8(zip.get("xl/_rels/workbook.xml.rels").unwrap()).unwrap();
        assert!(!rels.contains("calcChain"), "calcChain rel must be dropped: {rels}");
        let ct = std::str::from_utf8(zip.get("[Content_Types].xml").unwrap()).unwrap();
        assert!(!ct.contains("calcChain"), "calcChain Content_Types override must be dropped: {ct}");
    }

    // 2. #32 #2: CF <dxf><fill><patternFill><bgColor .../> write + read (both Excel bgColor & legacy solid fgColor)
    {
        let mut wb = Workbook::new();
        wb.sheets[0].ensure_grid_size(3, 1).unwrap();
        let sr = wb.sheets[0]
            .stable_range(VisualRect::normalized(0, 0, 2, 0))
            .unwrap();
        wb.sheets[0].conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![sr],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::Blanks {
                blank: true,
                style: DxfStyle {
                    bg_argb: Some(0xFFFF_C7CE),
                    ..DxfStyle::default()
                },
            },
        });
        let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let zip = OpcArchive::read(&saved).unwrap();
        let styles = std::str::from_utf8(zip.get("xl/styles.xml").unwrap()).unwrap();
        assert!(
            styles.contains(r#"<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>"#),
            "CF dxf fill must emit patternFill/bgColor without solid fgColor: {styles}"
        );
        let (reloaded, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
        assert_eq!(
            reloaded.sheets[0].conditional_formats[0]
                .kind
                .style()
                .and_then(|s| s.bg_argb),
            Some(0xFFFF_C7CE)
        );

        // Legacy solid fgColor dxf fill must ALSO still be read!
        let legacy_styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellXfs count="1"><xf/></cellXfs>
  <dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/><bgColor indexed="64"/></patternFill></fill></dxf></dxfs>
</styleSheet>"#;
        let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <conditionalFormatting sqref="A1"><cfRule type="containsBlanks" dxfId="0" priority="1"><formula>LEN(TRIM(A1))=0</formula></cfRule></conditionalFormatting>
</worksheet>"#;
        let legacy_bytes = wrap_minimal_xlsx_archive(sheet, None, Some(legacy_styles.as_bytes()));
        let (legacy_wb, _) = read_xlsx_bytes(&legacy_bytes, &LoadOptions::default()).unwrap();
        assert_eq!(
            legacy_wb.sheets[0].conditional_formats[0]
                .kind
                .style()
                .and_then(|s| s.bg_argb),
            Some(0xFFC6_EFCE)
        );
    }

    // 3. #32 #3: Spilled text cells emit t="str" (not t="s"), and _xleta. prefix write + strip
    {
        assert_eq!(
            ensure_openxml_formula_prefixes("GROUPBY(A2:A5,B2:B5,SUM)"),
            "_xlfn.GROUPBY(A2:A5,B2:B5,_xleta.SUM)"
        );
        assert_eq!(
            ensure_openxml_formula_prefixes("PIVOTBY(A2:A5,B2:B5,C2:C5,PERCENTOF)"),
            "_xlfn.PIVOTBY(A2:A5,B2:B5,C2:C5,_xleta.PERCENTOF)"
        );
        assert_eq!(
            ensure_openxml_formula_prefixes("GROUPBY(A2:A5,B2:B5,HSTACK(SUM,LAMBDA(x,ROWS(x))))"),
            "_xlfn.GROUPBY(A2:A5,B2:B5,_xlfn.HSTACK(_xleta.SUM,_xlfn.LAMBDA(_xlpm.x,ROWS(_xlpm.x))))"
        );
        // Optional LAMBDA parameters are `_xlop.` in the file (ISOMITTED.xlsx saved by Excel).
        for typed in ["LAMBDA(x,[y],ISOMITTED(y))(1)", "LAMBDA(x,_xlop.y,ISOMITTED(y))(1)"] {
            assert_eq!(
                ensure_openxml_formula_prefixes(typed),
                "_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlfn.ISOMITTED(_xlpm.y))(1)"
            );
        }
        assert_eq!(
            strip_openxml_formula_prefixes("_xlfn.GROUPBY(A2:A5,B2:B5,_xleta.SUM)"),
            "GROUPBY(A2:A5,B2:B5,SUM)"
        );

        let mut wb = Workbook::new();
        let s0 = wb.sheets[0].id;
        let anchor_t = wb.strings.intern("East");
        let spill_t = wb.strings.intern("West");
        let (r0, c0) = wb.sheets[0]
            .set_value_at(0, 0, CellValue::Text(anchor_t))
            .unwrap();
        wb.sheets[0]
            .set_value_at(1, 0, CellValue::Text(spill_t))
            .unwrap();
        wb.sheets[0].set_formula(r0, c0, Some(rspreadsheet_model::FormulaId(1)));

        let mut src = MapFormulaSource::new();
        src.insert_coord(
            rspreadsheet_model::CellCoord::new(s0, r0, c0),
            FormulaExport {
                xml_formula: "GROUPBY(C1:C4,D1:D4,SUM)".to_string(),
                is_dynamic_array: true,
                spill_ref: Some("A1:A2".to_string()),
            },
        );
        let saved = write_xlsx_bytes(&wb, &src).unwrap();
        let zip = OpcArchive::read(&saved).unwrap();
        let sh = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            sh.contains(r#"<c r="A2" t="str"><v>West</v></c>"#),
            "spilled text cell must use t=\"str\", got: {sh}"
        );
        assert!(sh.contains("_xleta.SUM"), "GROUPBY SUM must emit _xleta.SUM: {sh}");
    }

    // 4. #31 #1 (<colorFilter>), #15 (customFilter whitespace), #19 (unique CF priority), #20 (<iconSet> <cfvo>), #26 (Event::Empty extLst)
    {
        let mut wb = Workbook::new();
        wb.sheets[0].ensure_grid_size(5, 4).unwrap();
        let col0 = wb.sheets[0].cols.id_at(0).unwrap();
        let col1 = wb.sheets[0].cols.id_at(1).unwrap();
        let col2 = wb.sheets[0].cols.id_at(2).unwrap();
        let col3 = wb.sheets[0].cols.id_at(3).unwrap();
        let af_range = wb.sheets[0]
            .stable_range(VisualRect::normalized(0, 0, 4, 3))
            .unwrap();
        wb.sheets[0].auto_filter = Some(AutoFilterState {
            range: af_range,
            column_filters: vec![
                ColumnFilter {
                    col: col0,
                    kind: ColumnFilterKind::Color {
                        cell_color: true,
                        color_argb: Some(0xFFFF_E066),
                    },
                },
                ColumnFilter {
                    col: col1,
                    kind: ColumnFilterKind::Color {
                        cell_color: false,
                        color_argb: Some(0xFFCC_0000),
                    },
                },
                ColumnFilter {
                    col: col2,
                    kind: ColumnFilterKind::Color {
                        cell_color: true,
                        color_argb: None,
                    },
                },
                ColumnFilter {
                    col: col3,
                    kind: ColumnFilterKind::Custom {
                        conditions: vec![
                            FilterCondition {
                                operator: ComparisonOperator::Equal,
                                value: " ".to_string(),
                            },
                            FilterCondition {
                                operator: ComparisonOperator::Equal,
                                value: " abc ".to_string(),
                            },
                        ],
                        any: true,
                    },
                },
            ],
            sort_specs: Vec::new(),
        });
        let cf_range = wb.sheets[0]
            .stable_range(VisualRect::normalized(0, 0, 4, 0))
            .unwrap();
        wb.sheets[0].conditional_formats.push(ConditionalFormatRule {
            id: RuleId(10),
            ranges: vec![cf_range],
            priority: 0,
            stop_if_true: false,
            kind: ConditionalFormatKind::Blanks {
                blank: true,
                style: DxfStyle::default(),
            },
        });
        wb.sheets[0].conditional_formats.push(ConditionalFormatRule {
            id: RuleId(20),
            ranges: vec![cf_range],
            priority: 0,
            stop_if_true: false,
            kind: ConditionalFormatKind::IconSet {
                kind: IconSetKind::Arrows3,
                thresholds: Vec::new(),
                reverse: false,
                show_value: true,
            },
        });

        let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let zip = OpcArchive::read(&saved).unwrap();
        let sh = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(sh.contains(r#"<colorFilter dxfId="#), "missing colorFilter: {sh}");
        assert!(sh.contains(r#"cellColor="0""#), "missing font colorFilter cellColor=0: {sh}");
        assert!(sh.contains(r#"val=" ""#), "single-space customFilter val lost: {sh}");
        assert!(sh.contains(r#"val=" abc ""#), "padded customFilter val lost: {sh}");
        assert!(
            sh.contains(r#"priority="1""#) && sh.contains(r#"priority="2""#),
            "duplicate/non-positive CF priorities must be normalized to unique positive 1,2: {sh}"
        );
        let cfvo_count = sh.matches("<cfvo ").count();
        assert_eq!(cfvo_count, 3, "3Arrows iconSet with empty thresholds must emit 3 <cfvo> tags: {sh}");

        let (reloaded, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
        let af_re = reloaded.sheets[0].auto_filter.as_ref().unwrap();
        assert_eq!(
            af_re.column_filters[0].kind,
            ColumnFilterKind::Color {
                cell_color: true,
                color_argb: Some(0xFFFF_E066),
            }
        );
        assert_eq!(
            af_re.column_filters[1].kind,
            ColumnFilterKind::Color {
                cell_color: false,
                color_argb: Some(0xFFCC_0000),
            }
        );
        assert_eq!(
            af_re.column_filters[2].kind,
            ColumnFilterKind::Color {
                cell_color: true,
                color_argb: None,
            }
        );
        assert_eq!(
            af_re.column_filters[3].kind,
            ColumnFilterKind::Custom {
                conditions: vec![
                    FilterCondition {
                        operator: ComparisonOperator::Equal,
                        value: " ".to_string(),
                    },
                    FilterCondition {
                        operator: ComparisonOperator::Equal,
                        value: " abc ".to_string(),
                    },
                ],
                any: true,
            }
        );

        // #31 #26: take_ext_data_validations preserves sibling <ext> containing only Event::Empty
        let ext_sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <extLst>
    <ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Sheet2!$A$1:$A$2</xm:f></x14:formula1><x14:sqref>A1</x14:sqref></x14:dataValidation></x14:dataValidations></ext>
    <ext uri="{11111111-2222-3333-4444-555555555555}"><x14:foo/></ext>
  </extLst>
</worksheet>"#;
        let ext_bytes = wrap_minimal_xlsx_archive(ext_sheet, None, None);
        let (ext_wb, _) = read_xlsx_bytes(&ext_bytes, &LoadOptions::default()).unwrap();
        let ext_saved = write_xlsx_bytes(&ext_wb, &EmptyFormulaSource).unwrap();
        let ext_zip = OpcArchive::read(&ext_saved).unwrap();
        let ext_sh =
            std::str::from_utf8(ext_zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            ext_sh.contains("x14:foo"),
            "sibling Event::Empty <ext><x14:foo/></ext> must be preserved: {ext_sh}"
        );
    }

    // 5. #32 #6 + #49 #4: Streaming XML enforces cumulative `LoadOptions::max_uncompressed_bytes`,
    //    blocks single- and multi-sheet zip bombs, and rejects corrupted CRC-32 checksums.
    {
        let mut big_sheet = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
        );
        for r in 1..=3_000u32 {
            big_sheet.push_str(&format!(
                r#"<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}"><v>{}</v></c></row>"#,
                r * 2
            ));
        }
        big_sheet.push_str("</sheetData></worksheet>");
        assert!(big_sheet.len() > 200_000);
        let big_xlsx = wrap_minimal_xlsx_archive(big_sheet.as_bytes(), None, None);

        // Under default budget (256 MiB), streamed sheet loads cleanly.
        let (big_wb, _) = read_xlsx_bytes(&big_xlsx, &LoadOptions::default())
            .expect("streaming XML entry must load cleanly within default uncompressed budget");
        assert_eq!(big_wb.sheets[0].get_value_at(2999, 1), CellValue::Number(6000.0));

        // Explicit `max_uncompressed_bytes` ceiling (64 KiB < 200 KB XML) MUST be enforced!
        let small_limit_opts = LoadOptions {
            max_uncompressed_bytes: 64 * 1024,
            ..LoadOptions::default()
        };
        let limit_err = read_xlsx_bytes(&big_xlsx, &small_limit_opts).unwrap_err();
        assert!(
            matches!(limit_err, IoError::Zip(OpcError::DecompressionLimitExceeded { .. })),
            "streamed sheet exceeding LoadOptions::max_uncompressed_bytes must fail with DecompressionLimitExceeded, got {limit_err:?}"
        );

        // Zip bomb (20 MiB of spaces compressed into ~20 KB inside sheet1.xml -> > 200x ratio after 16 MiB floor) MUST be rejected!
        let bomb_payload = vec![b' '; 20 * 1024 * 1024];
        let bomb_xlsx = wrap_minimal_xlsx_archive(&bomb_payload, None, None);
        let err = read_xlsx_bytes(&bomb_xlsx, &LoadOptions::default()).unwrap_err();
        assert!(
            matches!(err, IoError::Zip(OpcError::DecompressionLimitExceeded { .. })),
            "20 MiB whitespace zip bomb must be rejected with DecompressionLimitExceeded, got {err:?}"
        );

        // Corrupt CRC-32 inside streamed sheet1.xml MUST be rejected!
        let mut bad_crc_xlsx = big_xlsx.clone();
        if let Some(pos) = bad_crc_xlsx
            .windows(4)
            .rposition(|w| w == [0x50, 0x4B, 0x01, 0x02])
        {
            bad_crc_xlsx[pos + 16] ^= 0xFF;
        }
        let crc_err = read_xlsx_bytes(&bad_crc_xlsx, &LoadOptions::default()).unwrap_err();
        assert!(
            matches!(crc_err, IoError::Zip(OpcError::Crc32Mismatch { .. })),
            "corrupted CRC-32 on streamed sheet must fail with Crc32Mismatch, got {crc_err:?}"
        );
    }
}

#[test]
fn regression_r2_colorfilter_dxfs_auto_font_zipbomb_and_hidden_by_hand() {
    use rspreadsheet_model::{
        AutoFilterState, ColumnFilter, ColumnFilterKind, ConditionalFormatKind,
        ConditionalFormatRule, DxfStyle, RuleId, StableRange, VisualRect,
    };

    // 1. #50 #1 + #2 + #49 #6: All 4 <colorFilter> modes emit mandatory dxfId with Excel <fill><patternFill>
    //    semantics, while CF keeps <patternFill><bgColor rgb="..."/> untouched (#32 #2).
    {
        let mut wb = Workbook::new();
        let s0 = wb.sheets[0].id;
        {
            let sh = wb.sheet_mut(s0).unwrap();
            sh.ensure_grid_size(6, 5).unwrap();
            for c in 0..4u32 {
                let (r0, cc) = sh.ensure_cell_ids(0, c).unwrap();
                sh.set_value(r0, cc, CellValue::Number((c + 1) as f64));
            }
            let r_start = sh.rows.id_at(0).unwrap();
            let r_end = sh.rows.id_at(5).unwrap();
            let c0 = sh.cols.id_at(0).unwrap();
            let c1 = sh.cols.id_at(1).unwrap();
            let c2 = sh.cols.id_at(2).unwrap();
            let c3 = sh.cols.id_at(3).unwrap();
            sh.auto_filter = Some(AutoFilterState {
                range: StableRange::new(r_start, c0, r_end, c3),
                column_filters: vec![
                    ColumnFilter {
                        col: c0,
                        kind: ColumnFilterKind::Color {
                            cell_color: true,
                            color_argb: Some(0xFFFF_FF00),
                        },
                    },
                    ColumnFilter {
                        col: c1,
                        kind: ColumnFilterKind::Color {
                            cell_color: false,
                            color_argb: Some(0xFFFF_0000),
                        },
                    },
                    ColumnFilter {
                        col: c2,
                        kind: ColumnFilterKind::Color {
                            cell_color: true,
                            color_argb: None,
                        },
                    },
                    ColumnFilter {
                        col: c3,
                        kind: ColumnFilterKind::Color {
                            cell_color: false,
                            color_argb: None,
                        },
                    },
                ],
                sort_specs: Vec::new(),
            });
            let cf_range = sh.stable_range(VisualRect::normalized(1, 0, 5, 0)).unwrap();
            sh.conditional_formats.push(ConditionalFormatRule {
                id: RuleId(1),
                ranges: vec![cf_range],
                priority: 1,
                stop_if_true: false,
                kind: ConditionalFormatKind::Blanks {
                    blank: true,
                    style: DxfStyle {
                        bg_argb: Some(0xFFFF_C7CE),
                        ..DxfStyle::default()
                    },
                },
            });
        }

        let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
        let zip = OpcArchive::read(&saved).unwrap();
        let sh_xml = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        let st_xml = std::str::from_utf8(zip.get("xl/styles.xml").unwrap()).unwrap();

        // Every one of the 4 <colorFilter> tags must carry a `dxfId`.
        assert_eq!(sh_xml.matches("<colorFilter ").count(), 4, "{sh_xml}");
        assert_eq!(sh_xml.matches("<colorFilter dxfId=").count(), 4, "{sh_xml}");

        // CF keeps <patternFill><bgColor rgb="FFFFC7CE"/></patternFill> without patternType="solid".
        assert!(
            st_xml.contains(r#"<patternFill><bgColor rgb="FFFFC7CE"/></patternFill>"#),
            "CF dxf must keep bgColor-only patternFill: {st_xml}"
        );
        // CellColor & FontColor use patternType="solid" with fgColor + white bgColor.
        assert!(
            st_xml.contains(
                r#"<patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFFFF"/></patternFill>"#
            ),
            "CellColor dxf mismatch: {st_xml}"
        );
        assert!(
            st_xml.contains(
                r#"<patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/></patternFill>"#
            ),
            "FontColor dxf must live in <fill><patternFill patternType=\"solid\">: {st_xml}"
        );
        // No Fill & Auto Font emit Excel-compliant dxfs.
        assert!(
            st_xml.contains(
                r#"<patternFill patternType="none"><fgColor indexed="64"/><bgColor indexed="65"/></patternFill>"#
            ),
            "NoFill dxf mismatch: {st_xml}"
        );
        assert!(
            st_xml.contains(
                r#"<patternFill patternType="solid"><fgColor auto="1"/><bgColor indexed="65"/></patternFill>"#
            ),
            "AutoFont dxf mismatch: {st_xml}"
        );

        let (reloaded, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
        let af = reloaded.sheets[0].auto_filter.as_ref().unwrap();
        assert_eq!(af.column_filters.len(), 4);
        assert_eq!(
            af.column_filters[0].kind,
            ColumnFilterKind::Color {
                cell_color: true,
                color_argb: Some(0xFFFF_FF00),
            }
        );
        assert_eq!(
            af.column_filters[1].kind,
            ColumnFilterKind::Color {
                cell_color: false,
                color_argb: Some(0xFFFF_0000),
            }
        );
        assert_eq!(
            af.column_filters[2].kind,
            ColumnFilterKind::Color {
                cell_color: true,
                color_argb: None,
            }
        );
        assert_eq!(
            af.column_filters[3].kind,
            ColumnFilterKind::Color {
                cell_color: false,
                color_argb: None,
            }
        );
        assert_eq!(
            reloaded.sheets[0].conditional_formats[0]
                .kind
                .style()
                .unwrap()
                .bg_argb,
            Some(0xFFFF_C7CE)
        );
    }

    // 2. #49 #6 + #50 #2 + #50 #3: Solid dxf prefers fgColor over bgColor; third-party <font>
    //    colorFilter fallback works; <font><color theme="1"/></font> maps to automatic None.
    {
        let styles = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>
    <font><sz val="11"/><color theme="1" tint="0.5"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
  <dxfs count="2">
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF00AA00"/></font></dxf>
  </dxfs>
</styleSheet>"#;
        let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1" s="2"><v>3</v></c></row>
    <row r="6" hidden="1"><c r="A6"><v>100</v></c></row>
  </sheetData>
  <autoFilter ref="A1:B2">
    <filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn>
    <filterColumn colId="1"><colorFilter dxfId="1" cellColor="0"/></filterColumn>
  </autoFilter>
  <conditionalFormatting sqref="A1">
    <cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule>
  </conditionalFormatting>
</worksheet>"#;
        let bytes = wrap_minimal_xlsx_archive(sheet, None, Some(styles));
        let (wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
        let sh = &wb.sheets[0];

        // Untinted theme="1" font is automatic (`None`), explicit rgb="FF000000" stays Some(black), tinted theme="1" stays Some(gray).
        let s_auto = wb.styles.get(sh.get_style(sh.rows.id_at(0).unwrap(), sh.cols.id_at(0).unwrap()));
        let s_black = wb.styles.get(sh.get_style(sh.rows.id_at(0).unwrap(), sh.cols.id_at(1).unwrap()));
        let s_tinted = wb.styles.get(sh.get_style(sh.rows.id_at(0).unwrap(), sh.cols.id_at(2).unwrap()));
        assert_eq!(s_auto.fg_argb, None, "untinted theme=1 font must resolve to automatic None");
        assert_eq!(s_black.fg_argb, Some(0xFF00_0000), "explicit rgb=FF000000 must stay black");
        assert!(s_tinted.fg_argb.is_some(), "tinted theme=1 font must resolve to tinted color");

        // Solid dxf resolves fgColor (red), NOT bgColor (white).
        assert_eq!(sh.conditional_formats[0].kind.style().unwrap().bg_argb, Some(0xFFFF_0000));
        let af = sh.auto_filter.as_ref().unwrap();
        assert_eq!(
            af.column_filters[0].kind,
            ColumnFilterKind::Color {
                cell_color: true,
                color_argb: Some(0xFFFF_0000),
            }
        );
        assert_eq!(
            af.column_filters[1].kind,
            ColumnFilterKind::Color {
                cell_color: false,
                color_argb: Some(0xFF00_AA00),
            }
        );

        // #49 #5: hidden row starts with hidden_by_hand = true so rows outside AF stay manual.
        let r6 = sh.rows.id_at(5).unwrap();
        let m6 = sh.rows.metric_of(r6);
        assert!(m6.hidden && m6.hidden_by_hand && !m6.hidden_by_filter);
    }

    // 3. #49 #4: Multi-sheet zip-bomb (12 sheets x 15 MiB spaces < 16 MiB per-sheet floor) MUST
    //    be rejected both by cumulative max_uncompressed_bytes AND by cumulative expansion ratio.
    {
        let mut opc = OpcWriter::new();
        let mut ct = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
        );
        let mut wb_xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>"#,
        );
        let mut wb_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        let mut sheet_bomb = String::with_capacity(15 * 1024 * 1024 + 256);
        sheet_bomb.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#);
        sheet_bomb.extend(std::iter::repeat_n(' ', 15 * 1024 * 1024));
        sheet_bomb.push_str("</sheetData></worksheet>");

        for i in 1..=12u32 {
            ct.push_str(&format!(
                r#"<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
            ));
            wb_xml.push_str(&format!(
                r#"<sheet name="S{i}" sheetId="{i}" r:id="rId{i}"/>"#
            ));
            wb_rels.push_str(&format!(
                r#"<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>"#
            ));
            opc.add_auto(&format!("xl/worksheets/sheet{i}.xml"), sheet_bomb.as_bytes())
                .unwrap();
        }
        ct.push_str("</Types>");
        wb_xml.push_str("</sheets></workbook>");
        wb_rels.push_str("</Relationships>");
        opc.add_auto("[Content_Types].xml", ct.as_bytes()).unwrap();
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        )
        .unwrap();
        opc.add_auto("xl/workbook.xml", wb_xml.as_bytes()).unwrap();
        opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels.as_bytes())
            .unwrap();
        let bomb_bytes = opc.finish();

        // Rejected under 32 MiB budget.
        let err_budget = read_xlsx_bytes(
            &bomb_bytes,
            &LoadOptions {
                max_uncompressed_bytes: 32 * 1024 * 1024,
                ..LoadOptions::default()
            },
        )
        .unwrap_err();
        assert!(
            matches!(err_budget, IoError::Zip(OpcError::DecompressionLimitExceeded { .. })),
            "multi-sheet zip bomb must fail 32 MiB ceiling, got {err_budget:?}"
        );

        // ALSO rejected even under a huge 512 MiB budget because cumulative ratio > 200x after 16 MiB!
        let err_ratio = read_xlsx_bytes(
            &bomb_bytes,
            &LoadOptions {
                max_uncompressed_bytes: 512 * 1024 * 1024,
                ..LoadOptions::default()
            },
        )
        .unwrap_err();
        assert!(
            matches!(err_ratio, IoError::Zip(OpcError::DecompressionLimitExceeded { .. })),
            "multi-sheet zip bomb must fail cumulative expansion ratio guard, got {err_ratio:?}"
        );
    }
}

/// #62 #5: `OpcPackage::read_entry_buffered` (and `OpcArchive::read_with_limit`) must clamp
/// DEFLATE output at `declared_uncomp.min(remaining_budget)` so an entry that lies about a tiny
/// uncompressed size (`uncomp_size = 10` for a 4 MiB payload) aborts immediately with
/// `DecompressionLimitExceeded` rather than allocating 4 MiB and returning `SizeMismatch`.
#[test]
fn regression_62_5_read_entry_buffered_clamps_lying_declared_uncomp_size() {
    let mut opc = OpcWriter::new();
    opc.add_auto(
        "[Content_Types].xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
    )
    .unwrap();
    opc.add_auto(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/_rels/workbook.xml.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
    )
    .unwrap();
    // Valid 0-byte deflated entry must still round-trip cleanly with `max_output == 0`.
    opc.add_entry("xl/empty_valid.bin", &[], ZipCompression::Deflate)
        .unwrap();
    let valid_bytes = opc.finish();
    let valid_archive = OpcArchive::read(&valid_bytes).unwrap();
    assert_eq!(valid_archive.get("xl/empty_valid.bin"), Some(&[][..]));
    let (wb_ok, _) = read_xlsx_bytes(&valid_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(
        wb_ok
            .unknown_parts
            .raw_zip_entries
            .get("xl/empty_valid.bin")
            .map(AsRef::as_ref),
        Some(&[][..])
    );

    // Now craft a package with an unknown buffered entry whose payload decompresses to 4 MiB
    // while both its Local File Header and Central Directory lie `uncomp_size = 10`.
    let mut lied_opc = OpcWriter::new();
    for (k, v) in valid_archive.entries() {
        lied_opc.add_auto(k, v).unwrap();
    }
    let big_payload = vec![0u8; 4 * 1024 * 1024];
    lied_opc
        .add_entry("xl/custom_lied.bin", &big_payload, ZipCompression::Deflate)
        .unwrap();
    let mut lied_zip = lied_opc.finish();

    let target_name = b"xl/custom_lied.bin";
    let mut patched_lfh = 0usize;
    let mut patched_cd = 0usize;
    for i in 0..lied_zip.len().saturating_sub(46) {
        if lied_zip[i..i + 4] == 0x0403_4B50u32.to_le_bytes() {
            let nlen = u16::from_le_bytes([lied_zip[i + 26], lied_zip[i + 27]]) as usize;
            if nlen == target_name.len() && &lied_zip[i + 30..i + 30 + nlen] == target_name {
                lied_zip[i + 22..i + 26].copy_from_slice(&10u32.to_le_bytes());
                patched_lfh += 1;
            }
        } else if lied_zip[i..i + 4] == 0x0201_4B50u32.to_le_bytes() {
            let nlen = u16::from_le_bytes([lied_zip[i + 28], lied_zip[i + 29]]) as usize;
            if nlen == target_name.len() && &lied_zip[i + 46..i + 46 + nlen] == target_name {
                lied_zip[i + 24..i + 28].copy_from_slice(&10u32.to_le_bytes());
                patched_cd += 1;
            }
        }
    }
    assert_eq!(patched_lfh, 1);
    assert_eq!(patched_cd, 1);

    // Both `read_xlsx_bytes` (via `OpcPackage::read_entry_buffered`) and `OpcArchive::read_with_limit`
    // under the full 256 MiB ceiling must reject at the declared 10-byte cap with
    // `DecompressionLimitExceeded` (not `SizeMismatch { actual: 4_194_304 }`)!
    let err_pkg = read_xlsx_bytes(&lied_zip, &LoadOptions::default()).unwrap_err();
    assert!(
        matches!(
            err_pkg,
            IoError::Zip(OpcError::DecompressionLimitExceeded { ref entry, .. })
                if entry == "xl/custom_lied.bin"
        ),
        "OpcPackage::read_entry_buffered must clamp at declared_uncomp, got {err_pkg:?}"
    );

    let err_arch = OpcArchive::read_with_limit(&lied_zip, 256 * 1024 * 1024).unwrap_err();
    assert!(
        matches!(
            err_arch,
            OpcError::DecompressionLimitExceeded { ref entry, .. }
                if entry == "xl/custom_lied.bin"
        ),
        "OpcArchive::read_with_limit must clamp at declared_uncomp, got {err_arch:?}"
    );
}

#[test]
fn round2_inspect_xlsx_metadata_valid_corrupt_non_xlsx_and_zip_bomb() {
    use rspreadsheet_xlsx::{XlsxError, XlsxMetadata, inspect_xlsx_metadata};

    // 1. Valid multi-sheet workbook with activeTab = 2 ("Gamma")
    let mut wb = Workbook::new();
    let s0 = wb.sheets[0].id;
    wb.rename_sheet(s0, "Alpha").unwrap();
    let _s1 = wb.add_sheet("Beta").unwrap();
    let s2 = wb.add_sheet("Gamma").unwrap();
    wb.active_sheet = s2;
    let valid_bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();

    let meta: XlsxMetadata = inspect_xlsx_metadata(&valid_bytes).unwrap();
    assert_eq!(
        meta.sheet_names,
        vec!["Alpha".to_string(), "Beta".to_string(), "Gamma".to_string()]
    );
    assert_eq!(meta.active_sheet_index, 2);

    // 2. Empty & corrupt ZIP inputs rejected cleanly
    assert!(matches!(inspect_xlsx_metadata(&[]), Err(XlsxError::EmptyInput)));
    assert!(inspect_xlsx_metadata(b"not a zip file").is_err());
    let mut truncated = valid_bytes.clone();
    truncated.truncate(truncated.len() / 2);
    assert!(inspect_xlsx_metadata(&truncated).is_err());

    // Corrupt CRC on workbook.xml must be rejected
    let mut bad_crc = valid_bytes.clone();
    if let Some(pos) = bad_crc
        .windows(b"xl/workbook.xml".len())
        .rposition(|w| w == b"xl/workbook.xml")
    {
        // Central directory CRC-32 sits 30 bytes before the filename (offset +16 vs +46)
        if pos >= 30 {
            bad_crc[pos - 30] ^= 0xFF;
        }
    }
    assert!(inspect_xlsx_metadata(&bad_crc).is_err());

    // 3. Valid ZIP that is NOT an OpenXML workbook (missing xl/workbook.xml) rejected cleanly
    let mut non_xlsx_opc = OpcWriter::new();
    non_xlsx_opc
        .add_entry("hello.txt", b"just a normal zip", ZipCompression::Deflate)
        .unwrap();
    let non_xlsx_zip = non_xlsx_opc.finish();
    let non_xlsx_err = inspect_xlsx_metadata(&non_xlsx_zip).unwrap_err();
    assert!(
        matches!(non_xlsx_err, XlsxError::MissingRequiredPart(_)),
        "expected MissingRequiredPart for non-xlsx ZIP, got {non_xlsx_err:?}"
    );

    // 4. Zip bomb (20 MiB whitespace in sheet1.xml -> >200x ratio after 16 MiB floor) rejected
    //    without even inflating sheet1.xml!
    let bomb_payload = vec![b' '; 20 * 1024 * 1024];
    let bomb_xlsx = wrap_minimal_xlsx_archive(&bomb_payload, None, None);
    let bomb_err = inspect_xlsx_metadata(&bomb_xlsx).unwrap_err();
    assert!(
        matches!(bomb_err, XlsxError::Zip(OpcError::DecompressionLimitExceeded { .. })),
        "zip bomb must be rejected with DecompressionLimitExceeded, got {bomb_err:?}"
    );
}

#[test]
fn sheet_view_flags_xlsx_round_trip_and_default_omission() {
    // 1. Default view flags (show_gridlines = true, show_formulas = false) omit XML attributes.
    let mut wb_def = Workbook::new();
    let sid_def = wb_def.active_sheet;
    wb_def
        .sheet_mut(sid_def)
        .unwrap()
        .set_value_at(0, 0, CellValue::Number(42.0))
        .unwrap();
    let bytes_def = write_xlsx_bytes(&wb_def, &EmptyFormulaSource).unwrap();
    let arc_def = OpcArchive::read(&bytes_def).unwrap();
    let xml_def = std::str::from_utf8(arc_def.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(!xml_def.contains("showGridLines"), "default must omit showGridLines: {xml_def}");
    assert!(!xml_def.contains("showFormulas"), "default must omit showFormulas: {xml_def}");

    // 2. Non-default flags (`showGridLines="0"`, `showFormulas="1"`, with and without Freeze Panes)
    //    round-trip losslessly.
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let s1 = wb.add_sheet("FrozenFlags").unwrap();
    {
        let sh0 = wb.sheet_mut(s0).unwrap();
        sh0.show_gridlines = false;
        sh0.show_formulas = true;
        sh0.set_value_at(0, 0, CellValue::Number(10.0)).unwrap();
    }
    {
        let sh1 = wb.sheet_mut(s1).unwrap();
        sh1.show_gridlines = false;
        sh1.show_formulas = false;
        sh1.frozen_rows = 1;
        sh1.frozen_cols = 2;
        sh1.set_value_at(0, 0, CellValue::Number(20.0)).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let arc = OpcArchive::read(&bytes).unwrap();
    let xml0 = std::str::from_utf8(arc.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(xml0.contains("showGridLines=\"0\""), "{xml0}");
    assert!(xml0.contains("showFormulas=\"1\""), "{xml0}");
    let xml1 = std::str::from_utf8(arc.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
    assert!(xml1.contains("showGridLines=\"0\""), "{xml1}");
    assert!(!xml1.contains("showFormulas"), "{xml1}");

    let (reloaded, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let r0 = &reloaded.sheets[0];
    assert!(!r0.show_gridlines);
    assert!(r0.show_formulas);
    let r1 = &reloaded.sheets[1];
    assert!(!r1.show_gridlines);
    assert!(!r1.show_formulas);
    assert_eq!((r1.frozen_rows, r1.frozen_cols), (1, 2));
}
