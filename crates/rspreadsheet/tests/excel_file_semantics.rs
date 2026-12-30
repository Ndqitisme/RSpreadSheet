//! What a formula means can depend on the file around it: old-style formulas and filtered rows.

use rspreadsheet::{CellData, LocaleId, OpenOptions, Spreadsheet};
use rspreadsheet_xlsx::OpcWriter;

const NS: &str = "http://schemas.openxmlformats.org";

fn build_xlsx(sheet: &str, table: &str) -> Vec<u8> {
    let rel = format!("{NS}/officeDocument/2006/relationships");
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{NS}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{NS}/spreadsheetml/2006/main" xmlns:r="{rel}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{NS}/spreadsheetml/2006/main" xmlns:r="{rel}">{sheet}</worksheet>"#),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            format!(
                r#"<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/table" Target="../tables/table1.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/tables/table1.xml",
            format!(
                r#"<table xmlns="{NS}/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:A4" totalsRowShown="0">{table}<tableColumns count="1"><tableColumn id="1" name="Units"/></tableColumns></table>"#
            ),
        ),
    ];
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in &parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn open_and_recalculate(bytes: &[u8]) -> Spreadsheet {
    let mut wb = Spreadsheet::open_bytes(bytes, &OpenOptions::with_locale(LocaleId::EnUs)).unwrap();
    wb.recalculate();
    wb
}

const ROWS: &str = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Units</t></is></c></row><row r="2"><c r="A2"><v>1</v></c><c r="C2"><f>A2:A4*10</f></c></row><row r="3" hidden="1"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4"><v>4</v></c></row><row r="6"><c r="A6"><f>SUBTOTAL(9,A2:A4)</f></c><c r="B6"><f>SUBTOTAL(109,A2:A4)</f></c></row></sheetData>"#;
const TABLE_PARTS: &str = r#"<tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;
const CRITERIA: &str = r#"<filterColumn colId="0"><filters><filter val="1"/><filter val="4"/></filters></filterColumn>"#;

#[test]
fn subtotal_leaves_out_the_rows_a_filter_hides() {
    let by_sheet = format!(r#"{ROWS}<autoFilter ref="A1:A4">{CRITERIA}</autoFilter>"#);
    let by_table = format!("{ROWS}{TABLE_PARTS}");
    let table_filter = format!(r#"<autoFilter ref="A1:A4">{CRITERIA}</autoFilter>"#);
    let filtered = [
        build_xlsx(&by_sheet, ""),
        build_xlsx(&by_table, &table_filter),
    ];
    for bytes in &filtered {
        let wb = open_and_recalculate(bytes);
        assert_eq!(wb.get_value_a1("A6").unwrap(), CellData::Number(5.0));
        // Saving keeps the row hidden, and the filter too where the sheet has it.
        let reopened = open_and_recalculate(&wb.to_xlsx_bytes().unwrap());
        assert_eq!(reopened.get_value_a1("B6").unwrap(), CellData::Number(5.0));
    }

    // Hidden by hand: only the 100-series leaves the row out.
    let wb = open_and_recalculate(&build_xlsx(&by_table, r#"<autoFilter ref="A1:A4"/>"#));
    assert_eq!(wb.get_value_a1("A6").unwrap(), CellData::Number(7.0));
    assert_eq!(wb.get_value_a1("B6").unwrap(), CellData::Number(5.0));
}

#[test]
fn a_formula_without_dynamic_array_metadata_does_not_spill() {
    let wb = open_and_recalculate(&build_xlsx(ROWS, ""));
    assert_eq!(wb.get_value_a1("C2").unwrap(), CellData::Number(10.0));
    assert_eq!(wb.get_value_a1("C3").unwrap(), CellData::Empty);
}

/// A Ctrl+Shift+Enter formula owns the cells of its area, so calculating it again fills them instead of
/// finding its own saved results in the way.
#[test]
fn a_ctrl_shift_enter_formula_fills_its_area_again() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"><f t="array" ref="C1:C3">A1:A2*10</f><v>7</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>7</v></c></row><row r="3"><c r="C3"><v>7</v></c></row></sheetData>"#;
    let mut wb = open_and_recalculate(&build_xlsx(sheet, ""));
    let shown = |wb: &Spreadsheet| (0..3).map(|r| wb.get_formatted(0, r, 2).unwrap()).collect::<Vec<_>>();
    assert_eq!(shown(&wb), ["10", "20", "#N/A"]);
    wb.set_value(0, 1, 0, 5.0).unwrap();
    assert_eq!(shown(&wb), ["10", "50", "#N/A"]);
}

#[test]
fn a_typed_formula_brings_the_format_of_what_it_reads() {
    let mut wb = Spreadsheet::with_locale(LocaleId::EnUs);
    wb.set_input_a1("A1", "3/5/2026").unwrap();
    wb.set_input_a1("A2", "10%").unwrap();
    wb.set_input_a1("B1", "=A1+7").unwrap();
    wb.set_input_a1("B2", "=DATE(2026,1,31)").unwrap();
    wb.set_input_a1("B3", "=B1-A1").unwrap();
    wb.set_input_a1("B4", "=MAX(A2:A3)").unwrap();
    let shown = ["B1", "B2", "B3", "B4"].map(|at| wb.get_formatted_a1(at).unwrap());
    assert_eq!(shown, ["03/12/2026", "01/31/2026", "7", "10%"]);
}
