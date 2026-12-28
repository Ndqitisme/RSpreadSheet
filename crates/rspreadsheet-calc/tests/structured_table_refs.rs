//! Tests for Excel Structured Table References in `rspreadsheet-calc`.

use rspreadsheet_calc::{CalcGraph, FormulaDialect};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    CellError, CellValue, StableRange, TableColumnDef, TableDef, TableStyleInfo, Workbook,
};

fn make_table_workbook(totals_row: bool) -> Workbook {
    let mut wb = Workbook::new();
    let s1 = wb.add_sheet("DuLieu").unwrap();
    let _s2 = wb.add_sheet("BaoCao").unwrap();
    // Use sheets[0] if Workbook::new() created a default sheet, otherwise s1.
    let s1 = if wb.sheets[0].id != s1 {
        let _ = wb.rename_sheet(wb.sheets[0].id, "DuLieu".to_string());
        wb.sheets[0].id
    } else {
        s1
    };

    {
        let sh = wb.sheet_mut(s1).unwrap();
        sh.ensure_grid_size(20, 10).unwrap();
    }
    let headers = ["SanPham", "SoLuong", "Gia", "ThanhTien", "GhiChu [A#1]"];
    for (c, &h) in headers.iter().enumerate() {
        let sid = wb.strings.intern(h);
        let _ = wb
            .sheet_mut(s1)
            .unwrap()
            .set_value_at(0, c as u32, CellValue::Text(sid));
    }
    let rows_data: &[(&str, f64, f64, &str)] = &[
        ("Thep", 2.0, 100.0, "ok"),
        ("Dong", 3.0, 200.0, "ok"),
        ("Nhom", 4.0, 50.0, "ok"),
    ];
    for (idx, &(sp, qty, price, note)) in rows_data.iter().enumerate() {
        let r = (idx + 1) as u32;
        let sp_id = wb.strings.intern(sp);
        let note_id = wb.strings.intern(note);
        let sh = wb.sheet_mut(s1).unwrap();
        let _ = sh.set_value_at(r, 0, CellValue::Text(sp_id));
        let _ = sh.set_value_at(r, 1, CellValue::Number(qty));
        let _ = sh.set_value_at(r, 2, CellValue::Number(price));
        let _ = sh.set_value_at(r, 4, CellValue::Text(note_id));
    }
    if totals_row {
        let lbl = wb.strings.intern("Tong");
        let sh = wb.sheet_mut(s1).unwrap();
        let _ = sh.set_value_at(4, 0, CellValue::Text(lbl));
        let _ = sh.set_value_at(4, 1, CellValue::Number(9.0));
        let _ = sh.set_value_at(4, 2, CellValue::Number(350.0));
        let _ = sh.set_value_at(4, 3, CellValue::Number(1000.0));
    }

    let end_row_idx = if totals_row { 4 } else { 3 };
    let sh = wb.sheet_mut(s1).unwrap();
    let range = StableRange {
        start_row: sh.rows.id_at(0).unwrap(),
        start_col: sh.cols.id_at(0).unwrap(),
        end_row: sh.rows.id_at(end_row_idx).unwrap(),
        end_col: sh.cols.id_at(4).unwrap(),
    };
    let columns = headers
        .iter()
        .enumerate()
        .map(|(i, &name)| TableColumnDef {
            id: (i + 1) as u32,
            col: sh.cols.id_at(i as u32).unwrap(),
            name: name.to_string(),
            calculated_column_formula: None,
            totals_row_label: None,
            totals_row_function: None,
            totals_row_formula: None,
        })
        .collect();
    sh.tables.push(TableDef {
        id: 1,
        name: "Bang1".to_string(),
        display_name: "Bang1".to_string(),
        range,
        header_row_count: 1,
        totals_row_count: u32::from(totals_row),
        columns,
        style_info: TableStyleInfo::default(),
        auto_filter: None,
    });
    wb
}

fn coord(wb: &Workbook, sheet_idx: usize, row: u32, col: u32) -> (rspreadsheet_model::SheetId, rspreadsheet_model::RowId, rspreadsheet_model::ColId) {
    let sh = &wb.sheets[sheet_idx];
    (sh.id, sh.rows.id_at(row).unwrap(), sh.cols.id_at(col).unwrap())
}

#[test]
fn structured_references_evaluate_all_specifiers_recalc_and_format() {
    let mut wb = make_table_workbook(true);
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);

    // Inside table calculated column D2:D4 using unqualified [@Col] and explicit [[#This Row],[Col]]
    let d2 = coord(&wb, 0, 1, 3);
    let d3 = coord(&wb, 0, 2, 3);
    let d4 = coord(&wb, 0, 3, 3);
    let fid_d2 = calc.set_cell_formula(&mut wb, d2, "=[@SoLuong]*[@Gia]").unwrap();
    let fid_d3 = calc
        .set_cell_formula(&mut wb, d3, "=Bang1[[#This Row],[SoLuong]]*Bang1[[#This Row],[Gia]]")
        .unwrap();
    calc.set_cell_formula(&mut wb, d4, "=Bang1[@SoLuong]*Bang1[@Gia]")
        .unwrap();

    // Outside table formulas covering Bang1[Col], #All, #Headers, #Data, #Totals, col spans, escaped names
    let g1 = coord(&wb, 0, 0, 6);
    let g2 = coord(&wb, 0, 1, 6);
    let g3 = coord(&wb, 0, 2, 6);
    let g4 = coord(&wb, 0, 3, 6);
    let g5 = coord(&wb, 0, 4, 6);
    let g6 = coord(&wb, 0, 5, 6);
    let g7 = coord(&wb, 0, 6, 6);
    let g8 = coord(&wb, 0, 7, 6);
    let g9 = coord(&wb, 0, 8, 6);
    let g10 = coord(&wb, 0, 9, 6);

    let fid_g1 = calc.set_cell_formula(&mut wb, g1, "=SUM(Bang1[Gia])").unwrap();
    calc.set_cell_formula(&mut wb, g2, "=SUM(Bang1[ThanhTien])").unwrap();
    calc.set_cell_formula(&mut wb, g3, "=COUNTA(Bang1[#Headers])").unwrap();
    calc.set_cell_formula(&mut wb, g4, "=SUM(Bang1[#Data])").unwrap();
    calc.set_cell_formula(&mut wb, g5, "=SUM(Bang1[#Totals])").unwrap();
    calc.set_cell_formula(&mut wb, g6, "=COUNTA(Bang1[#All])").unwrap();
    calc.set_cell_formula(&mut wb, g7, "=SUM(Bang1[[#Totals],[Gia]])").unwrap();
    calc.set_cell_formula(&mut wb, g8, "=SUM(Bang1[[#Data],[#Totals],[Gia]])").unwrap();
    calc.set_cell_formula(&mut wb, g9, "=SUM(Bang1[[SoLuong]:[Gia]])").unwrap();
    calc.set_cell_formula(&mut wb, g10, "=COUNTA(Bang1[GhiChu '[A'#1']])").unwrap();

    // Cross-sheet reference from Sheet2
    {
        let s2 = wb.sheets[1].id;
        wb.sheet_mut(s2).unwrap().ensure_grid_size(10, 5).unwrap();
    }
    let s2_a1 = coord(&wb, 1, 0, 0);
    calc.set_cell_formula(&mut wb, s2_a1, "=SUM(Bang1[ThanhTien])").unwrap();

    // #This Row outside table rows -> #VALUE!
    let g11 = coord(&wb, 0, 10, 6);
    calc.set_cell_formula(&mut wb, g11, "=Bang1[@Gia]").unwrap();

    let _ = calc.recalculate_all(&mut wb);

    let val = |wb: &Workbook, si: usize, r: u32, c: u32| wb.sheets[si].get_value_at(r, c);
    assert_eq!(val(&wb, 0, 1, 3), CellValue::Number(200.0));
    assert_eq!(val(&wb, 0, 2, 3), CellValue::Number(600.0));
    assert_eq!(val(&wb, 0, 3, 3), CellValue::Number(200.0));
    assert_eq!(val(&wb, 0, 0, 6), CellValue::Number(350.0)); // 100+200+50
    assert_eq!(val(&wb, 0, 1, 6), CellValue::Number(1000.0)); // 200+600+200
    assert_eq!(val(&wb, 0, 2, 6), CellValue::Number(5.0)); // 5 headers
    assert_eq!(val(&wb, 0, 3, 6), CellValue::Number(1359.0)); // SoLuong(9)+Gia(350)+ThanhTien(1000)
    assert_eq!(val(&wb, 0, 4, 6), CellValue::Number(1359.0)); // totals row numbers 9+350+1000
    assert_eq!(val(&wb, 0, 5, 6), CellValue::Number(24.0)); // 5 headers + 15 data + 4 totals cells
    assert_eq!(val(&wb, 0, 6, 6), CellValue::Number(350.0));
    assert_eq!(val(&wb, 0, 7, 6), CellValue::Number(700.0)); // data Gia 350 + totals Gia 350
    assert_eq!(val(&wb, 0, 8, 6), CellValue::Number(359.0)); // SoLuong 9 + Gia 350
    assert_eq!(val(&wb, 0, 9, 6), CellValue::Number(3.0)); // 3 escaped-col data cells
    assert_eq!(val(&wb, 1, 0, 0), CellValue::Number(1000.0)); // cross-sheet
    assert_eq!(val(&wb, 0, 10, 6), CellValue::Error(CellError::Value));

    // Verify exact Excel formatting round-trip: DisplayLocale keeps `[@Col]` while OpenXML `<f>` emits canonical `[#This Row]`!
    assert_eq!(
        calc.format_formula(&wb, fid_d2, FormulaDialect::DisplayLocale),
        "=[@SoLuong]*[@Gia]"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_d2, FormulaDialect::OpenXmlXlfn),
        "[[#This Row],[SoLuong]]*[[#This Row],[Gia]]"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_d3, FormulaDialect::OpenXmlXlfn),
        "Bang1[[#This Row],[SoLuong]]*Bang1[[#This Row],[Gia]]"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_g1, FormulaDialect::OpenXmlXlfn),
        "SUM(Bang1[Gia])"
    );

    // Incremental recalculation when editing a single data cell C2 (Gia: 100 -> 500)
    let c2 = coord(&wb, 0, 1, 2);
    wb.sheet_mut(c2.0).unwrap().set_value(c2.1, c2.2, CellValue::Number(500.0));
    let _ = calc.recalculate_dirty(&mut wb, &[c2]);
    assert_eq!(val(&wb, 0, 1, 3), CellValue::Number(1000.0)); // 2 * 500
    assert_eq!(val(&wb, 0, 0, 6), CellValue::Number(750.0)); // 500+200+50
    assert_eq!(val(&wb, 0, 1, 6), CellValue::Number(1800.0)); // 1000+600+200
    assert_eq!(val(&wb, 1, 0, 0), CellValue::Number(1800.0)); // cross-sheet updated!
}

#[test]
fn structured_ref_totals_without_totals_row_evaluates_to_ref_error() {
    let mut wb = make_table_workbook(false);
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);
    let g1 = coord(&wb, 0, 0, 6);
    calc.set_cell_formula(&mut wb, g1, "=SUM(Bang1[#Totals])").unwrap();
    let _ = calc.recalculate_all(&mut wb);
    assert_eq!(
        wb.sheets[0].get_value_at(0, 6),
        CellValue::Error(CellError::Ref)
    );
}

#[test]
fn unqualified_structured_ref_outside_table_and_this_row_on_header_or_totals_return_errors() {
    let mut wb = make_table_workbook(true);
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);

    // Unqualified `[@Gia]` and `[Gia]` placed outside Bang1 (col G) on a single-table sheet must error.
    let g2 = coord(&wb, 0, 1, 6);
    let h2 = coord(&wb, 0, 1, 7);
    calc.set_cell_formula(&mut wb, g2, "=[@Gia]").unwrap();
    calc.set_cell_formula(&mut wb, h2, "=SUM([Gia])").unwrap();

    // Explicit `Bang1[@Gia]` on the header row (row 0) and totals row (row 4) must return #VALUE!,
    // whereas on a data row (row 2, col G) it returns that data row's Gia value (200).
    let g1 = coord(&wb, 0, 0, 6);
    let g3 = coord(&wb, 0, 2, 6);
    let g5 = coord(&wb, 0, 4, 6);
    calc.set_cell_formula(&mut wb, g1, "=Bang1[@Gia]").unwrap();
    calc.set_cell_formula(&mut wb, g3, "=Bang1[@Gia]").unwrap();
    calc.set_cell_formula(&mut wb, g5, "=Bang1[@Gia]").unwrap();

    let _ = calc.recalculate_all(&mut wb);
    assert_eq!(wb.sheets[0].get_value_at(1, 6), CellValue::Error(CellError::Name));
    assert_eq!(wb.sheets[0].get_value_at(1, 7), CellValue::Error(CellError::Name));
    assert_eq!(wb.sheets[0].get_value_at(0, 6), CellValue::Error(CellError::Value));
    assert_eq!(wb.sheets[0].get_value_at(2, 6), CellValue::Number(200.0));
    assert_eq!(wb.sheets[0].get_value_at(4, 6), CellValue::Error(CellError::Value));
}
