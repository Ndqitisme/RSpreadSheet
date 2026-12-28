use rspreadsheet_model::{
    CellCoord, CellValue, CfValueObject, ConditionalFormatKind, ConditionalFormatRule,
    DataBarAxisPosition, DataBarDirection, DataBarExt, FormulaId, RuleId, StableRange, Workbook,
};
use rspreadsheet_xlsx::{
    FormulaExport, FormulaExportSource, LoadOptions, OpcArchive, XlsxStreamLoader, read_xlsx_bytes,
    write_xlsx_bytes,
};

struct NoFormulas;

impl FormulaExportSource for NoFormulas {
    fn formula_for_cell(&self, _coord: CellCoord, _id: FormulaId) -> Option<FormulaExport> {
        None
    }
}

fn extract_sheet1_xml(bytes: &[u8]) -> String {
    let arch = OpcArchive::read(bytes).expect("valid xlsx zip");
    let raw = arch.get("xl/worksheets/sheet1.xml").expect("sheet1.xml");
    String::from_utf8(raw.to_vec()).expect("utf-8 sheet1.xml")
}

#[test]
fn x14_advanced_databar_roundtrip_eager_stream_and_double_save() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.ensure_grid_size(10, 4).unwrap();
        for r in 0..5 {
            sh.set_value_at(r, 0, CellValue::Number((r as f64) * 25.0 - 40.0))
                .unwrap();
        }
        let (r0, c0) = sh.cell_ids_at(0, 0).unwrap();
        let (r4, c0b) = sh.cell_ids_at(4, 0).unwrap();
        let rule_id = RuleId(1);
        sh.conditional_formats.push(ConditionalFormatRule {
            id: rule_id,
            ranges: vec![StableRange::new(r0, c0, r4, c0b)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Number(-50.0),
                max: CfValueObject::Formula("MAX($A$1:$A$5)".to_string()),
                fill_argb: 0xFF63_8EC6,
                border_argb: Some(0xFF1F_4E79),
                negative_fill_argb: Some(0xFFFF_0000),
                show_value: false,
            },
        });
        sh.set_data_bar_ext(
            rule_id,
            DataBarExt {
                x14_id: Some("{12345678-ABCD-407D-A8EE-112233445566}".to_string()),
                gradient: false,
                border: true,
                negative_border_argb: Some(0xFF99_0000),
                axis_argb: Some(0xFF33_3333),
                axis_position: DataBarAxisPosition::Midpoint,
                direction: DataBarDirection::RightToLeft,
                min_length: 5,
                max_length: 95,
                auto_min: false,
                auto_max: false,
            },
        );
    }

    let bytes1 = write_xlsx_bytes(&wb, &NoFormulas).expect("write pass 1");
    let xml1 = extract_sheet1_xml(&bytes1);
    assert!(
        xml1.contains("x14:conditionalFormattings"),
        "must emit x14:conditionalFormattings"
    );
    assert!(
        xml1.contains("{12345678-ABCD-407D-A8EE-112233445566}"),
        "must emit GUID"
    );
    assert!(xml1.contains("gradient=\"0\""), "must emit solid fill flag");
    assert!(xml1.contains("border=\"1\""), "must emit border flag");
    assert!(
        xml1.contains("axisPosition=\"middle\""),
        "must emit canonical [MS-XLSX] middle axis position"
    );
    assert!(
        xml1.contains("direction=\"rightToLeft\""),
        "must emit RTL direction"
    );
    assert!(xml1.contains("<x14:borderColor rgb=\"FF1F4E79\"/>"));
    assert!(xml1.contains("<x14:negativeFillColor rgb=\"FFFF0000\"/>"));
    assert!(xml1.contains("<x14:negativeBorderColor rgb=\"FF990000\"/>"));
    assert!(xml1.contains("<x14:axisColor rgb=\"FF333333\"/>"));
    assert!(xml1.contains("<xm:f>MAX($A$1:$A$5)</xm:f>"));

    // Eager read-back verifies exact restoration of every x14 DataBar property.
    let (wb_eager, _) = read_xlsx_bytes(&bytes1, &LoadOptions::default()).expect("eager read");
    let sh_e = wb_eager.sheet(wb_eager.active_sheet).unwrap();
    assert_eq!(sh_e.conditional_formats.len(), 1);
    match &sh_e.conditional_formats[0].kind {
        ConditionalFormatKind::DataBar {
            min,
            max,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            assert_eq!(*min, CfValueObject::Number(-50.0));
            assert_eq!(*max, CfValueObject::Formula("MAX($A$1:$A$5)".to_string()));
            assert_eq!(*fill_argb, 0xFF63_8EC6);
            assert_eq!(*border_argb, Some(0xFF1F_4E79));
            assert_eq!(*negative_fill_argb, Some(0xFFFF_0000));
            assert!(!*show_value);
        }
        other => panic!("expected DataBar, got {other:?}"),
    }
    let ext_e = sh_e
        .data_bar_ext(sh_e.conditional_formats[0].id)
        .expect("DataBarExt restored");
    assert_eq!(
        ext_e.x14_id.as_deref(),
        Some("{12345678-ABCD-407D-A8EE-112233445566}")
    );
    assert!(!ext_e.gradient);
    assert!(ext_e.border);
    assert_eq!(ext_e.negative_border_argb, Some(0xFF99_0000));
    assert_eq!(ext_e.axis_argb, Some(0xFF33_3333));
    assert_eq!(ext_e.axis_position, DataBarAxisPosition::Midpoint);
    assert_eq!(ext_e.direction, DataBarDirection::RightToLeft);
    assert_eq!(ext_e.min_length, 5);
    assert_eq!(ext_e.max_length, 95);
    assert!(
        sh_e.raw_ext_lst.is_none(),
        "consumed x14 CF ext must not leak duplicate raw_ext_lst"
    );

    // Streaming loader parity check.
    let mut loader =
        XlsxStreamLoader::start(bytes1.clone(), LoadOptions::default()).expect("stream loader");
    while !loader.step(64).expect("stream step") {}
    let (wb_stream, _) = loader.finish().expect("stream finish");
    let sh_s = wb_stream.sheet(wb_stream.active_sheet).unwrap();
    assert_eq!(sh_s.conditional_formats, sh_e.conditional_formats);
    assert_eq!(sh_s.data_bar_exts, sh_e.data_bar_exts);

    // Double round-trip must produce zero duplicate <extLst> or <x14:conditionalFormatting>.
    let bytes2 = write_xlsx_bytes(&wb_eager, &NoFormulas).expect("write pass 2");
    let xml2 = extract_sheet1_xml(&bytes2);
    assert_eq!(xml2.matches("<x14:conditionalFormattings>").count(), 1);
    assert_eq!(xml2.matches("<x14:conditionalFormatting ").count(), 1);
    let (wb_round2, _) = read_xlsx_bytes(&bytes2, &LoadOptions::default()).expect("read pass 2");
    let sh2 = wb_round2.sheet(wb_round2.active_sheet).unwrap();
    assert_eq!(sh2.conditional_formats, sh_e.conditional_formats);
    assert_eq!(sh2.data_bar_exts, sh_e.data_bar_exts);
}

#[test]
fn x14_databar_preserves_sibling_ext_and_auto_min_max() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.ensure_grid_size(4, 2).unwrap();
        let (r0, c0) = sh.cell_ids_at(0, 0).unwrap();
        let (r3, c0b) = sh.cell_ids_at(3, 0).unwrap();
        let rule_id = RuleId(1);
        sh.conditional_formats.push(ConditionalFormatRule {
            id: rule_id,
            ranges: vec![StableRange::new(r0, c0, r3, c0b)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF00_8000,
                border_argb: None,
                negative_fill_argb: Some(0xFFCC_0000),
                show_value: true,
            },
        });
        sh.set_data_bar_ext(
            rule_id,
            DataBarExt {
                auto_min: true,
                auto_max: true,
                ..DataBarExt::default()
            },
        );
        // Simulate an unrelated preserved worksheet `<ext>` (e.g. sparklines or custom metadata).
        sh.raw_ext_lst = Some(
            br#"<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups/></ext></extLst>"#
                .to_vec(),
        );
    }

    let bytes = write_xlsx_bytes(&wb, &NoFormulas).expect("write with sibling ext");
    let xml = extract_sheet1_xml(&bytes);
    assert_eq!(
        xml.matches("</extLst>").count(),
        2,
        "one inside cfRule + one at worksheet root"
    );
    assert!(
        xml.contains("<x14:sparklineGroups/>"),
        "sibling ext must be preserved"
    );
    assert!(xml.contains("type=\"autoMin\""));
    assert!(xml.contains("type=\"autoMax\""));

    let (wb2, _) =
        read_xlsx_bytes(&bytes, &LoadOptions::default()).expect("read back with sibling ext");
    let sh2 = wb2.sheet(wb2.active_sheet).unwrap();
    let ext2 = sh2.data_bar_ext(sh2.conditional_formats[0].id).unwrap();
    assert!(ext2.auto_min);
    assert!(ext2.auto_max);
    let preserved = String::from_utf8(
        sh2.raw_ext_lst
            .clone()
            .expect("sibling raw_ext_lst must remain intact"),
    )
    .expect("utf-8");
    assert!(preserved.contains("sparklineGroups"));
    assert!(!preserved.contains("conditionalFormattings"));
}
