use rspreadsheet_calc::CalcGraph;
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{CellError, CellValue, SheetId, Workbook};

fn set_str(wb: &mut Workbook, s: SheetId, r: u32, c: u32, text: &str) {
    let tid = wb.strings.intern(text);
    wb.sheet_mut(s)
        .unwrap()
        .set_value_at(r, c, CellValue::Text(tid))
        .unwrap();
}

fn set_num(wb: &mut Workbook, s: SheetId, r: u32, c: u32, n: f64) {
    wb.sheet_mut(s)
        .unwrap()
        .set_value_at(r, c, CellValue::Number(n))
        .unwrap();
}

fn set_formula(wb: &mut Workbook, calc: &mut CalcGraph, s: SheetId, r: u32, c: u32, f: &str) {
    let (rid, cid) = wb.sheet_mut(s).unwrap().ensure_cell_ids(r, c).unwrap();
    calc.parse_and_bind(wb, (s, rid, cid), f).unwrap();
}

#[test]
fn sumif_countif_averageif_spill_1d_and_2d_criteria() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);

    // Column A: fruits, Column B: amounts
    let rows = [
        ("Apple", 10.0),
        ("Banana", 20.0),
        ("Apple", 30.0),
        ("Cherry", 40.0),
        ("Banana", 50.0),
    ];
    for (i, &(name, val)) in rows.iter().enumerate() {
        set_str(&mut wb, s0, i as u32, 0, name);
        set_num(&mut wb, s0, i as u32, 1, val);
    }
    // Column D: vertical criteria D1:D3 = Apple, Banana, Missing
    set_str(&mut wb, s0, 0, 3, "Apple");
    set_str(&mut wb, s0, 1, 3, "Banana");
    set_str(&mut wb, s0, 2, 3, "Missing");

    // 1x2 horizontal array literal spill for SUMIF (row 0, col 5..=6)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        5,
        r#"=SUMIF(A1:A5, {"Apple","Banana"}, B1:B5)"#,
    );
    // 3x1 vertical range spill for COUNTIF (rows 0..=2, col 8)
    set_formula(&mut wb, &mut calc, s0, 0, 8, "=COUNTIF(A1:A5, D1:D3)");
    // 3x1 vertical range spill for AVERAGEIF including #DIV/0! slot (rows 0..=2, col 9)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        9,
        "=AVERAGEIF(A1:A5, D1:D3, B1:B5)",
    );
    // 2x2 criteria array spill for SUMIF with top-left resized sum_range B1 (rows 4..=5, cols 5..=6)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        4,
        5,
        r#"=SUMIF(A1:A5, {"Apple","Cherry";"Banana","Missing"}, B1)"#,
    );

    calc.recalculate_dirty(&mut wb, &[]);
    let st = wb.sheet(s0).unwrap();

    assert_eq!(st.get_value_at(0, 5), CellValue::Number(40.0));
    assert_eq!(st.get_value_at(0, 6), CellValue::Number(70.0));

    assert_eq!(st.get_value_at(0, 8), CellValue::Number(2.0));
    assert_eq!(st.get_value_at(1, 8), CellValue::Number(2.0));
    assert_eq!(st.get_value_at(2, 8), CellValue::Number(0.0));

    assert_eq!(st.get_value_at(0, 9), CellValue::Number(20.0));
    assert_eq!(st.get_value_at(1, 9), CellValue::Number(35.0));
    assert_eq!(st.get_value_at(2, 9), CellValue::Error(CellError::Div0));

    assert_eq!(st.get_value_at(4, 5), CellValue::Number(40.0));
    assert_eq!(st.get_value_at(4, 6), CellValue::Number(40.0));
    assert_eq!(st.get_value_at(5, 5), CellValue::Number(70.0));
    assert_eq!(st.get_value_at(5, 6), CellValue::Number(0.0));
}

#[test]
fn multi_ifs_2d_broadcast_and_shape_mismatch_na() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);

    // A: region, B: year, C: revenue
    let data = [
        ("VN", 2025.0, 100.0),
        ("VN", 2025.0, 150.0),
        ("VN", 2026.0, 200.0),
        ("US", 2025.0, 300.0),
        ("US", 2026.0, 400.0),
        ("US", 2026.0, 500.0),
    ];
    for (i, &(reg, yr, rev)) in data.iter().enumerate() {
        set_str(&mut wb, s0, i as u32, 0, reg);
        set_num(&mut wb, s0, i as u32, 1, yr);
        set_num(&mut wb, s0, i as u32, 2, rev);
    }

    // 2x1 x 1x2 broadcast -> 2x2 grid for SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, COUNTUNIQUEIFS
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        4,
        r#"=SUMIFS(C1:C6, A1:A6, {"VN";"US"}, B1:B6, {2025,2026})"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        3,
        4,
        r#"=COUNTIFS(A1:A6, {"VN";"US"}, B1:B6, {2025,2026})"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        6,
        4,
        r#"=AVERAGEIFS(C1:C6, A1:A6, {"VN";"US"}, B1:B6, {2025,2026})"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        9,
        4,
        r#"=MAXIFS(C1:C6, A1:A6, {"VN";"US"}, B1:B6, {2025,2026})"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        12,
        4,
        r#"=MINIFS(C1:C6, A1:A6, {"VN";"US"}, B1:B6, {2025,2026})"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        15,
        4,
        r#"=COUNTUNIQUEIFS(C1:C6, A1:A6, {"VN";"US"}, B1:B6, {2025,2026})"#,
    );

    // Shape mismatch on >1 axis: 3x1 paired with 2x1 -> row 2 yields #N/A.
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        7,
        r#"=SUMIFS(C1:C6, A1:A6, {"VN";"US";"JP"}, B1:B6, {2025;2026})"#,
    );

    calc.recalculate_dirty(&mut wb, &[]);
    let st = wb.sheet(s0).unwrap();

    // SUMIFS 2x2
    assert_eq!(st.get_value_at(0, 4), CellValue::Number(250.0));
    assert_eq!(st.get_value_at(0, 5), CellValue::Number(200.0));
    assert_eq!(st.get_value_at(1, 4), CellValue::Number(300.0));
    assert_eq!(st.get_value_at(1, 5), CellValue::Number(900.0));

    // COUNTIFS 2x2
    assert_eq!(st.get_value_at(3, 4), CellValue::Number(2.0));
    assert_eq!(st.get_value_at(3, 5), CellValue::Number(1.0));
    assert_eq!(st.get_value_at(4, 4), CellValue::Number(1.0));
    assert_eq!(st.get_value_at(4, 5), CellValue::Number(2.0));

    // AVERAGEIFS 2x2
    assert_eq!(st.get_value_at(6, 4), CellValue::Number(125.0));
    assert_eq!(st.get_value_at(6, 5), CellValue::Number(200.0));
    assert_eq!(st.get_value_at(7, 4), CellValue::Number(300.0));
    assert_eq!(st.get_value_at(7, 5), CellValue::Number(450.0));

    // MAXIFS 2x2
    assert_eq!(st.get_value_at(9, 4), CellValue::Number(150.0));
    assert_eq!(st.get_value_at(9, 5), CellValue::Number(200.0));
    assert_eq!(st.get_value_at(10, 4), CellValue::Number(300.0));
    assert_eq!(st.get_value_at(10, 5), CellValue::Number(500.0));

    // MINIFS 2x2
    assert_eq!(st.get_value_at(12, 4), CellValue::Number(100.0));
    assert_eq!(st.get_value_at(12, 5), CellValue::Number(200.0));
    assert_eq!(st.get_value_at(13, 4), CellValue::Number(300.0));
    assert_eq!(st.get_value_at(13, 5), CellValue::Number(400.0));

    // COUNTUNIQUEIFS 2x2
    assert_eq!(st.get_value_at(15, 4), CellValue::Number(2.0));
    assert_eq!(st.get_value_at(15, 5), CellValue::Number(1.0));
    assert_eq!(st.get_value_at(16, 4), CellValue::Number(1.0));
    assert_eq!(st.get_value_at(16, 5), CellValue::Number(2.0));

    // Shape mismatch 3x1 x 2x1
    assert_eq!(st.get_value_at(0, 7), CellValue::Number(250.0));
    assert_eq!(st.get_value_at(1, 7), CellValue::Number(900.0));
    assert_eq!(st.get_value_at(2, 7), CellValue::Error(CellError::NA));
}

#[test]
fn criteria_spill_wildcards_empty_errors_and_self_cycle_safety() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);

    // A1:A6: "alpha", "apricot", "", empty(A4), #N/A, "beta"
    // B1:B6: 10, 20, 30, 40, 50, #DIV/0!
    set_str(&mut wb, s0, 0, 0, "alpha");
    set_str(&mut wb, s0, 1, 0, "apricot");
    set_str(&mut wb, s0, 2, 0, "");
    // row 3 left empty
    wb.sheet_mut(s0)
        .unwrap()
        .set_value_at(4, 0, CellValue::Error(CellError::NA))
        .unwrap();
    set_str(&mut wb, s0, 5, 0, "beta");

    set_num(&mut wb, s0, 0, 1, 10.0);
    set_num(&mut wb, s0, 1, 1, 20.0);
    set_num(&mut wb, s0, 2, 1, 30.0);
    set_num(&mut wb, s0, 3, 1, 40.0);
    set_num(&mut wb, s0, 4, 1, 50.0);
    wb.sheet_mut(s0)
        .unwrap()
        .set_value_at(5, 1, CellValue::Error(CellError::Div0))
        .unwrap();

    // Wildcard, empty string, literal #N/A, and matching row with #DIV/0! in sum_range.
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        3,
        r#"=SUMIF(A1:A6, {"a*", "", #N/A, "beta"}, B1:B6)"#,
    );
    // COUNTIF with wildcard, strictly empty "=", empty "", and #N/A
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        2,
        3,
        r#"=COUNTIF(A1:A6, {"a*", "=", "", #N/A})"#,
    );
    // Circular self-reference in criteria range (cell D5 references D5:D6 as criteria!) -> #CALC!
    set_formula(&mut wb, &mut calc, s0, 4, 3, "=COUNTIF(A1:A6, D5:D6)");

    calc.recalculate_dirty(&mut wb, &[]);
    let st = wb.sheet(s0).unwrap();

    assert_eq!(st.get_value_at(0, 3), CellValue::Number(30.0)); // alpha + apricot
    assert_eq!(st.get_value_at(0, 4), CellValue::Number(70.0)); // "" + empty
    assert_eq!(st.get_value_at(0, 5), CellValue::Number(50.0)); // literal #N/A matches A5
    assert_eq!(st.get_value_at(0, 6), CellValue::Error(CellError::Div0)); // beta hits B6=#DIV/0!

    assert_eq!(st.get_value_at(2, 3), CellValue::Number(2.0));
    assert_eq!(st.get_value_at(2, 4), CellValue::Number(1.0));
    assert_eq!(st.get_value_at(2, 5), CellValue::Number(2.0));
    assert_eq!(st.get_value_at(2, 6), CellValue::Number(1.0));

    assert_eq!(st.get_value_at(4, 3), CellValue::Error(CellError::Calc));
}
