//! Core Calculation Engine Integration Tests:
//! - Lexer & Parser precedence (`-2^2=4`, `2^3^2=64`, `+C2&"-"&D2`, `%`, `{1,2;3,4}`, `D:D`, `5:5`, `'Kho hàng'!A1`, `Kho!#REF!`, `@`, `A1#`)
//! - `[MS-XLSX]` `_xlfn.` / `_xlws.` / `_xlpm.` round-trip & `formula_export` (`XLDAPR`)
//! - `StableId` coordinate shifting on row/col insert, delete (`#REF!`), move, sheet rename/delete, and `SheetReferenceResolver`
//! - Incremental DAG dirty-subgraph evaluation, value-equality propagation pruning, `INDIRECT`/`OFFSET` dynamic deps, volatile set, and circular ref safety (`#CALC!`)
//! - Dynamic Array Spill Manager (`#SPILL!`, `blocked_cells`, user overwrite protection, auto-unblock, `A1#`)
//! - IEEE 754 15-significant-digit equality (`IF(0.1+0.2=0.3,1,0)==1`) & Lotus 1-2-3 `1900-02-29 == 60`
//! - `CustomFunction` plugin SDK

use std::sync::Arc;

use rspreadsheet_calc::{
    CalcGraph, CustomEvalContext, EvalScalar, EvalValue, FormulaDialect, SheetReferenceResolver,
};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, ColId, DefinedName, FormulaId, MergedRegion, RowId, SheetId,
    SheetStore, StringInterner, Workbook,
};

fn set_num(wb: &mut Workbook, sheet: SheetId, r: u32, c: u32, n: f64) -> (SheetId, RowId, ColId) {
    let st = wb.sheet_mut(sheet).unwrap();
    let (rid, cid) = st.set_value_at(r, c, CellValue::Number(n)).unwrap();
    (sheet, rid, cid)
}

fn set_str(
    wb: &mut Workbook,
    sheet: SheetId,
    r: u32,
    c: u32,
    s: &str,
) -> (SheetId, RowId, ColId) {
    let sid = wb.strings.intern(s);
    let st = wb.sheet_mut(sheet).unwrap();
    let (rid, cid) = st.set_value_at(r, c, CellValue::Text(sid)).unwrap();
    (sheet, rid, cid)
}

fn set_formula(
    wb: &mut Workbook,
    calc: &mut CalcGraph,
    sheet: SheetId,
    r: u32,
    c: u32,
    src: &str,
) -> (FormulaId, (SheetId, RowId, ColId)) {
    let (rid, cid) = wb.sheet_mut(sheet).unwrap().ensure_cell_ids(r, c).unwrap();
    let fid = calc.parse_and_bind(wb, (sheet, rid, cid), src).unwrap();
    (fid, (sheet, rid, cid))
}

fn val_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> CellValue {
    wb.sheet(sheet).unwrap().get_value_at(r, c)
}

fn str_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> String {
    match val_at(wb, sheet, r, c) {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("expected Text at ({r},{c}), got {other:?}"),
    }
}

fn num_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> f64 {
    match val_at(wb, sheet, r, c) {
        CellValue::Number(n) => n,
        other => panic!("expected Number at ({r},{c}), got {other:?}"),
    }
}

#[test]
fn parser_precedence_chained_unary_percent_and_sheet_quotes() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    set_str(&mut wb, s0, 1, 2, "HN"); // C2
    set_str(&mut wb, s0, 1, 3, "01"); // D2
    set_num(&mut wb, s0, 15, 5, 35.0); // F16

    let s_kho = wb.add_sheet("Kho hàng").unwrap();
    set_num(&mut wb, s_kho, 0, 0, 125.0); // 'Kho hàng'!A1

    let s_quote = wb.add_sheet("A's B").unwrap();
    set_num(&mut wb, s_quote, 1, 1, 75.0); // 'A''s B'!B2

    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 0, r#"=+C2&"-"&D2"#);
    set_formula(&mut wb, &mut calc, s0, 0, 1, "=+F16+7");
    // Excel precedence: unary `-` binds tighter than `^` (`-2^2 == 4`), while `0-2^2 == -4`, and `^` is left-associative (`2^3^2 == 64`)!
    set_formula(&mut wb, &mut calc, s0, 2, 0, "=-2^2");
    set_formula(&mut wb, &mut calc, s0, 2, 1, "=0-2^2");
    set_formula(&mut wb, &mut calc, s0, 2, 2, "=2^3^2");
    set_formula(&mut wb, &mut calc, s0, 2, 3, "=10^-2");
    set_formula(&mut wb, &mut calc, s0, 2, 4, "=-50%^2");
    set_formula(&mut wb, &mut calc, s0, 2, 5, "=--+10%%*10000");
    // Cross-sheet quoted Vietnamese & escaped apostrophe + error constants `Kho!#REF!`
    set_formula(&mut wb, &mut calc, s0, 3, 0, "='Kho hàng'!A1 + 'A''s B'!B2");
    let (fid_ref_const, _) =
        set_formula(&mut wb, &mut calc, s0, 3, 1, "=IFERROR(Kho!#REF!, 999)");
    set_formula(&mut wb, &mut calc, s0, 3, 2, "=ISERROR('Kho hàng'!#REF!)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(str_at(&wb, s0, 0, 0), "HN-01");
    assert_eq!(num_at(&wb, s0, 0, 1), 42.0);
    assert_eq!(num_at(&wb, s0, 2, 0), 4.0);
    assert_eq!(num_at(&wb, s0, 2, 1), -4.0);
    assert_eq!(num_at(&wb, s0, 2, 2), 64.0);
    assert_eq!(num_at(&wb, s0, 2, 3), 0.01);
    assert_eq!(num_at(&wb, s0, 2, 4), 0.25);
    assert_eq!(num_at(&wb, s0, 2, 5), 10.0);
    assert_eq!(num_at(&wb, s0, 3, 0), 200.0);
    assert_eq!(num_at(&wb, s0, 3, 1), 999.0);
    assert_eq!(val_at(&wb, s0, 3, 2), CellValue::Bool(true));
    assert_eq!(
        calc.format_formula(&wb, fid_ref_const, FormulaDialect::DisplayLocale),
        "=IFERROR(Kho!#REF!,999)"
    );
}

#[test]
fn full_column_full_row_intersection_union_and_implicit_intersection() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    // Populate sparse numbers in column D (col 3) and row 5 (row 4)
    set_num(&mut wb, s0, 0, 3, 10.0); // D1
    set_num(&mut wb, s0, 4, 3, 25.0); // D5 (lies at intersection of D:D and 5:5!)
    set_num(&mut wb, s0, 500, 3, 65.0); // D501
    set_num(&mut wb, s0, 4, 0, 5.0); // A5
    set_num(&mut wb, s0, 4, 1, 15.0); // B5

    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 0, "=SUM(D:D)");
    // Note: row 5 (`5:5`) holds A5=5, B5=15, D5=25, AND G5=`=@D:D` (25) -> SUM(5:5) == 70, while SUM(A5:F5) == 45!
    set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(5:5)");
    set_formula(&mut wb, &mut calc, s0, 0, 4, "=SUM(A5:F5)");
    // Range intersection (`D:D 5:5` -> `D5` = 25) and disjoint intersection (`A1:A2 B1:B2` -> `#NULL!`)
    set_formula(&mut wb, &mut calc, s0, 0, 2, "=D:D 5:5");
    set_formula(&mut wb, &mut calc, s0, 1, 2, "=A1:A2 B1:B2");
    // Multi-area union `(A5:B5, D1)`
    set_formula(&mut wb, &mut calc, s0, 1, 0, "=AREAS((A5:B5, D1, D501))");
    set_formula(&mut wb, &mut calc, s0, 1, 1, "=SUM((A5:B5, D1))");
    // Implicit intersection `@D:D` placed on row 5 (visual row 4, col 6 `G5`) -> picks `D5` = 25!
    set_formula(&mut wb, &mut calc, s0, 4, 6, "=@D:D");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 0), 100.0);
    assert_eq!(num_at(&wb, s0, 0, 1), 70.0);
    assert_eq!(num_at(&wb, s0, 0, 4), 45.0);
    assert_eq!(num_at(&wb, s0, 0, 2), 25.0);
    assert_eq!(val_at(&wb, s0, 1, 2), CellValue::Error(CellError::Null));
    assert_eq!(num_at(&wb, s0, 1, 0), 3.0);
    assert_eq!(num_at(&wb, s0, 1, 1), 30.0);
    assert_eq!(num_at(&wb, s0, 4, 6), 25.0);
}

#[test]
fn openxml_xlfn_xlws_xlpm_roundtrip_and_formula_export() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    for i in 0..4u32 {
        set_num(&mut wb, s0, i, 0, (i + 1) as f64 * 10.0);
    }

    let mut calc = CalcGraph::new();

    // 1. Ingest raw OpenXML `<f>` containing `_xlfn.`, `_xlws.`, `_xlpm.`, `_xlfn.SINGLE`, `_xlfn.ANCHORARRAY`
    // Note `val1` is also a valid cell coordinate `VAL1` — `_xlpm.val1` & lexical LET binding must treat it as parameter!
    let raw_let_xml =
        "_xlfn.LET(_xlpm.val1,10,_xlpm.fn,_xlfn.LAMBDA(_xlpm.x,_xlpm.val1+_xlpm.x),_xlpm.fn(32))";
    let (fid_let, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, raw_let_xml);

    assert_eq!(
        calc.format_formula(&wb, fid_let, FormulaDialect::DisplayLocale),
        "=LET(val1,10,fn,LAMBDA(x,val1+x),fn(32))"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_let, FormulaDialect::OpenXmlXlfn),
        raw_let_xml
    );

    // 2. Dynamic array `FILTER` (`_xlfn._xlws.FILTER`) + `SORT` (`_xlfn._xlws.SORT`) + `A1#` (`_xlfn.ANCHORARRAY`) + `@` (`_xlfn.SINGLE`)
    let (fid_da, _) = set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        2,
        "=SORT(FILTER(A1:A4, A1:A4>=20), 1, -1)",
    );
    let (fid_spill_ref, _) = set_formula(&mut wb, &mut calc, s0, 0, 3, "=SUM(C1#)");
    let (fid_single, _) = set_formula(&mut wb, &mut calc, s0, 1, 3, "=@A1:A4");
    let (fid_scalar, _) = set_formula(&mut wb, &mut calc, s0, 2, 3, "=SUM(A1:A4)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 1), 42.0);
    // `C1` spills `[40; 30; 20]` into `C1:C3`
    assert_eq!(num_at(&wb, s0, 0, 2), 40.0);
    assert_eq!(num_at(&wb, s0, 1, 2), 30.0);
    assert_eq!(num_at(&wb, s0, 2, 2), 20.0);
    assert_eq!(num_at(&wb, s0, 0, 3), 90.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 20.0);

    let export_da = calc.formula_export(&wb, fid_da).unwrap();
    assert_eq!(
        export_da.xml_formula,
        "_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A4,A1:A4>=20),1,-1)"
    );
    assert!(export_da.is_dynamic_array);
    assert_eq!(export_da.spill_ref.as_deref(), Some("C1:C3"));

    assert_eq!(
        calc.format_formula(&wb, fid_spill_ref, FormulaDialect::OpenXmlXlfn),
        "SUM(_xlfn.ANCHORARRAY(C1))"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_single, FormulaDialect::OpenXmlXlfn),
        "_xlfn.SINGLE(A1:A4)"
    );

    // Round-trip OpenXML back into `parse_and_bind`
    let (fid_rt, _) = set_formula(
        &mut wb,
        &mut calc,
        s0,
        3,
        3,
        "SUM(_xlfn.ANCHORARRAY(C1))+_xlfn.SINGLE(A1:A4)",
    );
    assert_eq!(
        calc.format_formula(&wb, fid_rt, FormulaDialect::DisplayLocale),
        "=SUM(C1#)+@A1:A4"
    );

    let export_scalar = calc.formula_export(&wb, fid_scalar).unwrap();
    assert_eq!(export_scalar.xml_formula, "SUM(A1:A4)");
    assert!(!export_scalar.is_dynamic_array);
    assert_eq!(export_scalar.spill_ref, None);

    // Localized `vi-VN` display & parse round-trip
    let vi_str = calc.format_formula(
        &wb,
        fid_da,
        FormulaDialect::DisplayWithCulture(NumberCulture::VI_VN_PINNED),
    );
    assert_eq!(vi_str, "=SORT(FILTER(A1:A4;A1:A4>=20);1;-1)");
    let e1 = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 4).unwrap();
    let fid_vi = calc
        .parse_and_bind_localized(
            &wb,
            (s0, e1.0, e1.1),
            "=ROUND(12,345; 2)",
            &NumberCulture::VI_VN_PINNED,
        )
        .unwrap();
    assert_eq!(
        calc.format_formula(&wb, fid_vi, FormulaDialect::OpenXmlXlfn),
        "ROUND(12.345,2)"
    );
}

#[test]
fn stable_id_coordinate_shifting_on_insert_delete_move_and_sheet_rename() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let s1 = wb.add_sheet("Kho hàng").unwrap();

    // Populate B2..B5 = 10, 20, 30, 40 on Sheet1 and A1 = 5 on 'Kho hàng'
    set_num(&mut wb, s0, 1, 1, 10.0); // B2
    let (_, r_b3, _) = set_num(&mut wb, s0, 2, 1, 20.0); // B3
    set_num(&mut wb, s0, 3, 1, 30.0); // B4
    set_num(&mut wb, s0, 4, 1, 40.0); // B5
    set_num(&mut wb, s1, 0, 0, 5.0); // 'Kho hàng'!A1

    let mut calc = CalcGraph::new();
    let (fid_sum, _) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=SUM(B2:B5)+'Kho hàng'!$A$1");
    let (fid_pt, _) = set_formula(&mut wb, &mut calc, s0, 0, 2, "=B3*2");
    let (fid_col, _) = set_formula(&mut wb, &mut calc, s0, 0, 3, "=SUM(B:B)");

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s0, 0, 0), 105.0);
    assert_eq!(num_at(&wb, s0, 0, 2), 40.0);
    assert_eq!(num_at(&wb, s0, 0, 3), 100.0);

    // 1. Insert 2 rows at visual row 1 (above B2) and 1 column at visual col 0 (left of A)
    wb.sheet_mut(s0).unwrap().insert_rows_at(1, 2, 1).unwrap();
    wb.sheet_mut(s0).unwrap().insert_cols_at(0, 1, 1).unwrap();
    // Rename `'Kho hàng'` -> `'Kho Tổng'`
    wb.rename_sheet(s1, "Kho Tổng").unwrap();

    // `B2:B5` shifted right 1 col -> `C` and down 2 rows -> `C4:C7`!
    assert_eq!(
        calc.format_formula(&wb, fid_sum, FormulaDialect::DisplayLocale),
        "=SUM(C4:C7)+'Kho Tổng'!$A$1"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_pt, FormulaDialect::DisplayLocale),
        "=C5*2"
    );
    assert_eq!(
        calc.format_formula(&wb, fid_col, FormulaDialect::DisplayLocale),
        "=SUM(C:C)"
    );

    // 2. Insert 1 row INSIDE `C4:C7` at visual row 5 and write `50` into `C6`
    let inserted_rid = wb.sheet_mut(s0).unwrap().insert_rows_at(5, 1, 2).unwrap()[0];
    let col_c_id = wb.sheet(s0).unwrap().cols.id_at(2).unwrap();
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(inserted_rid, col_c_id, CellValue::Number(50.0));

    assert_eq!(
        calc.format_formula(&wb, fid_sum, FormulaDialect::DisplayLocale),
        "=SUM(C4:C8)+'Kho Tổng'!$A$1"
    );
    calc.recalculate_dirty(&mut wb, &[(s0, inserted_rid, col_c_id)]);
    // Formula cell itself shifted from A1 `(0,0)` to B1 `(0,1)`!
    assert_eq!(num_at(&wb, s0, 0, 1), 155.0);

    // 3. Delete the row referenced by `fid_pt` (`r_b3`) -> becomes `#REF!`!
    wb.sheet_mut(s0).unwrap().remove_row(r_b3);
    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(
        calc.format_formula(&wb, fid_pt, FormulaDialect::DisplayLocale),
        "=#REF!*2"
    );
    assert_eq!(val_at(&wb, s0, 0, 3), CellValue::Error(CellError::Ref));
}

struct MockExternalResolver {
    ext_sheet: SheetStore,
    ext_strings: StringInterner,
}

impl SheetReferenceResolver for MockExternalResolver {
    fn resolve_sheet<'a>(&'a self, name: &str) -> Option<(&'a SheetStore, &'a StringInterner)> {
        if rspreadsheet_model::excel_names_eq_ignore_case(name, &self.ext_sheet.name) {
            Some((&self.ext_sheet, &self.ext_strings))
        } else {
            None
        }
    }
}

#[test]
fn missing_sheet_evaluates_to_ref_error_and_external_resolver_works() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    set_num(&mut wb, s0, 0, 0, 999.0); // Sheet1!A1 = 999 (must NEVER be read when 'Missing'!A1 is missing!)

    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 1, "='Sổ ngoài'!A1");
    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Ref));

    // Attach external `SheetReferenceResolver` supplying `'Sổ ngoài'!A1 = 77`
    let mut ext_sheet = SheetStore::new(SheetId(99), "Sổ ngoài");
    ext_sheet.set_value_at(0, 0, CellValue::Number(77.0)).unwrap();
    calc.set_sheet_resolver(Some(Arc::new(MockExternalResolver {
        ext_sheet,
        ext_strings: StringInterner::new(),
    })));
    calc.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s0, 0, 1), 77.0);
}

#[test]
fn incremental_dag_pruning_indirect_dynamic_deps_and_circular_ref_safety() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;

    // Branch 1: A1 = -5 -> B1 = ABS(A1) -> C1 = B1 * 100
    let a1 = set_num(&mut wb, s0, 0, 0, -5.0);
    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 1, "=ABS(A1)");
    set_formula(&mut wb, &mut calc, s0, 0, 2, "=B1*100");

    // Branch 2 (completely independent): A2 = 10 -> B2 = A2 + 1
    set_num(&mut wb, s0, 1, 0, 10.0);
    set_formula(&mut wb, &mut calc, s0, 1, 1, "=A2+1");

    let rep0 = calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(rep0.evaluated_count, 3);
    assert_eq!(num_at(&wb, s0, 0, 2), 500.0);
    assert_eq!(num_at(&wb, s0, 1, 1), 11.0);

    // Change A1 from -5 to +5: ABS(A1) is STILL 5 -> value-equality pruning MUST skip C1 AND Branch 2!
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(a1.1, a1.2, CellValue::Number(5.0));
    let rep_pruned = calc.recalculate_dirty(&mut wb, &[a1]);
    assert_eq!(rep_pruned.evaluated_count, 1);
    assert!(rep_pruned.changed_cells.is_empty());
    assert_eq!(num_at(&wb, s0, 0, 2), 500.0);

    // Dynamic `INDIRECT`: D1 = 1, E1 = 100, E2 = =D1*50, F1 = =INDIRECT("E"&D1)
    let d1 = set_num(&mut wb, s0, 0, 3, 1.0);
    set_num(&mut wb, s0, 0, 4, 100.0);
    set_formula(&mut wb, &mut calc, s0, 1, 4, "=D1*50"); // E2
    set_formula(&mut wb, &mut calc, s0, 0, 5, r#"=INDIRECT("E"&D1)"#); // F1
    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s0, 0, 5), 100.0);

    // Mutate D1 -> 2: BOTH E2 (becomes 100) and F1 (switches target to E2) are dirty -> F1 MUST read fresh E2 = 100, then D1 -> 3... wait: test D1 = 2 where E2 = 2*50 = 100 vs D1 = 2 with E2 = D1*30 = 60!
    set_formula(&mut wb, &mut calc, s0, 1, 4, "=D1*30"); // E2 = 30
    calc.recalculate_dirty(&mut wb, &[]);
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(d1.1, d1.2, CellValue::Number(2.0));
    calc.recalculate_dirty(&mut wb, &[d1]);
    assert_eq!(num_at(&wb, s0, 1, 4), 60.0);
    assert_eq!(num_at(&wb, s0, 0, 5), 60.0);

    // Now replace E2 with constant 777 without touching D1: F1 dynamically depends on E2 -> updates to 777!
    let e2_ids = wb.sheet(s0).unwrap().cell_ids_at(1, 4).unwrap();
    calc.remove_formula(&mut wb, (s0, e2_ids.0, e2_ids.1));
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(e2_ids.0, e2_ids.1, CellValue::Number(777.0));
    calc.recalculate_dirty(&mut wb, &[(s0, e2_ids.0, e2_ids.1)]);
    assert_eq!(num_at(&wb, s0, 0, 5), 777.0);

    // Circular reference detection: G1 = H1 + 1, H1 = G1 + 1 -> `#CALC!`, zero stack overflow!
    let (_, g1) = set_formula(&mut wb, &mut calc, s0, 0, 6, "=H1+1");
    let (_, h1) = set_formula(&mut wb, &mut calc, s0, 0, 7, "=G1+1");
    let rep_circ = calc.recalculate_dirty(&mut wb, &[g1, h1]);
    assert_eq!(val_at(&wb, s0, 0, 6), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 0, 7), CellValue::Error(CellError::Calc));
    assert!(rep_circ.circular_cells.contains(&CellCoord::new(g1.0, g1.1, g1.2)));
}

#[test]
fn dynamic_array_spill_obstruction_user_data_preservation_and_auto_unblock() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    let (_, b2) = set_formula(&mut wb, &mut calc, s0, 1, 1, "=SEQUENCE(3, 2)"); // Spills B2:C4
    set_formula(&mut wb, &mut calc, s0, 0, 0, "=SUM(B2#)"); // A1 = SUM(1..6) = 21

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s0, 1, 1), 1.0);
    assert_eq!(num_at(&wb, s0, 3, 2), 6.0);
    assert_eq!(num_at(&wb, s0, 0, 0), 21.0);

    let c3_ids = wb.sheet(s0).unwrap().cell_ids_at(2, 2).unwrap();
    assert_eq!(
        calc.is_spill_ghost((s0, c3_ids.0, c3_ids.1)),
        Some(CellCoord::new(b2.0, b2.1, b2.2))
    );

    // 1. User types `"Vật cản"` into C3 -> B2 becomes `#SPILL!`, C3 keeps `"Vật cản"`, other ghosts clear, A1 (`=SUM(B2#)`) becomes `#SPILL!`!
    let c3 = set_str(&mut wb, s0, 2, 2, "Vật cản");
    let rep_block = calc.recalculate_dirty(&mut wb, &[c3]);
    assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Error(CellError::Spill));
    assert_eq!(str_at(&wb, s0, 2, 2), "Vật cản");
    assert_eq!(val_at(&wb, s0, 3, 2), CellValue::Empty);
    assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Spill));
    assert_eq!(
        calc.spill_blockers_of(b2),
        Some(&[CellCoord::new(c3.0, c3.1, c3.2)][..])
    );
    assert_eq!(rep_block.spill_conflicts.len(), 1);

    // 2. User clears C3 -> B2 automatically unblocks and re-spills `1..6`, A1 returns to `21`!
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(c3.1, c3.2, CellValue::Empty);
    calc.recalculate_dirty(&mut wb, &[c3]);
    assert_eq!(num_at(&wb, s0, 1, 1), 1.0);
    assert_eq!(num_at(&wb, s0, 2, 2), 4.0);
    assert_eq!(num_at(&wb, s0, 3, 2), 6.0);
    assert_eq!(num_at(&wb, s0, 0, 0), 21.0);
    assert!(calc.spill_blockers_of(b2).is_none());

    // 3. Merging cells inside target spill area also triggers `#SPILL!` cleanly
    let b3_ids = wb.sheet(s0).unwrap().cell_ids_at(2, 1).unwrap();
    let c4_ids = wb.sheet(s0).unwrap().cell_ids_at(3, 2).unwrap();
    wb.sheet_mut(s0)
        .unwrap()
        .add_merge(MergedRegion::new(b3_ids.0, b3_ids.1, c4_ids.0, c4_ids.1))
        .unwrap();
    calc.recalculate_all(&mut wb);
    assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Error(CellError::Spill));
}

#[test]
fn ieee754_15_digit_float_equality_and_1900_feb_29_leap_bug() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    set_formula(&mut wb, &mut calc, s0, 0, 0, "=IF(0.1+0.2=0.3, 1, 0)");
    set_formula(&mut wb, &mut calc, s0, 0, 1, "=(0.1+0.2)-0.3");
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        2,
        r#"=XLOOKUP(0.1+0.2, {0.1;0.2;0.3}, {"một";"hai";"ba"})"#,
    );

    // 1900 Lotus 1-2-3 fake leap day `1900-02-29 == 60`
    set_formula(&mut wb, &mut calc, s0, 1, 0, "=DATE(1900, 2, 28)");
    set_formula(&mut wb, &mut calc, s0, 1, 1, "=DATE(1900, 2, 29)");
    set_formula(&mut wb, &mut calc, s0, 1, 2, "=DATE(1900, 3, 1)");
    set_formula(&mut wb, &mut calc, s0, 1, 3, r#"=DATEVALUE("1900-02-29")"#);
    set_formula(&mut wb, &mut calc, s0, 1, 4, r#"=DATEVALUE("29/02/1900")"#);
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        1,
        5,
        "=YEAR(60)*10000 + MONTH(60)*100 + DAY(60)",
    );

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 0), 1.0);
    assert_eq!(num_at(&wb, s0, 0, 1), 0.0);
    assert_eq!(str_at(&wb, s0, 0, 2), "ba");

    assert_eq!(num_at(&wb, s0, 1, 0), 59.0);
    assert_eq!(num_at(&wb, s0, 1, 1), 60.0);
    assert_eq!(num_at(&wb, s0, 1, 2), 61.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 60.0);
    assert_eq!(num_at(&wb, s0, 1, 4), 60.0);
    assert_eq!(num_at(&wb, s0, 1, 5), 19_000_229.0);
}

#[test]
fn custom_function_plugin_and_defined_names() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    wb.set_defined_name(DefinedName::new("VAT_RATE", None, "0.08"));
    wb.set_defined_name(DefinedName::new("ADD_VAT", None, "LAMBDA(x, x * (1 + VAT_RATE))"));

    let mut calc = CalcGraph::new();
    calc.register_custom_function(
        "DOUBLE_PLUS",
        Box::new(|args: &[EvalValue], _ctx: &CustomEvalContext<'_>| {
            let n = match args.first() {
                Some(EvalValue::Scalar(EvalScalar::Number(v))) => *v,
                _ => return EvalValue::error(CellError::Value),
            };
            EvalValue::number(n * 2.0 + 5.0)
        }),
    );

    set_formula(&mut wb, &mut calc, s0, 0, 0, "=DOUBLE_PLUS(10)");
    set_formula(&mut wb, &mut calc, s0, 0, 1, "=ADD_VAT(100)");
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        2,
        "=SUM(MAP({10, 20}, DOUBLE_PLUS))",
    );

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s0, 0, 0), 25.0);
    assert_eq!(num_at(&wb, s0, 0, 1), 108.0);
    assert_eq!(num_at(&wb, s0, 0, 2), 70.0); // (10*2+5) + (20*2+5) = 25 + 45 = 70
}

#[test]
fn regression_b2_circular_and_conditional_if_formulas_are_100_percent_entry_order_independent() {
    let perms_2: &[[usize; 2]] = &[[0, 1], [1, 0]];
    let perms_3: &[[usize; 3]] = &[
        [0, 1, 2],
        [0, 2, 1],
        [1, 0, 2],
        [1, 2, 0],
        [2, 0, 1],
        [2, 1, 0],
    ];

    // 1. 2-cell latent IF cycle (and coordinate-swapped mirror) + toggle active/inactive:
    //    C1 = 0, A1 = `=IF(C1=1, B1, 10)`, B1 = `=A1+1` -> A1=10, B1=11 regardless of entry order!
    for swap_ab in [false, true] {
        for perm in perms_2 {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            let mut calc = CalcGraph::new();
            let c1 = set_num(&mut wb, s0, 0, 2, 0.0);

            let specs: [(u32, u32, &str); 2] = if !swap_ab {
                [(0, 0, "=IF(C1=1, B1, 10)"), (0, 1, "=A1+1")]
            } else {
                [(0, 0, "=B1+1"), (0, 1, "=IF(C1=1, A1, 10)")]
            };
            let mut last_rep = Default::default();
            for &idx in perm {
                let (r, c, f) = specs[idx];
                let (_, seed) = set_formula(&mut wb, &mut calc, s0, r, c, f);
                last_rep = calc.recalculate_dirty(&mut wb, &[seed]);
            }

            let (exp_a1, exp_b1) = if !swap_ab { (10.0, 11.0) } else { (11.0, 10.0) };
            assert_eq!(
                val_at(&wb, s0, 0, 0),
                CellValue::Number(exp_a1),
                "swap={swap_ab}, perm={perm:?}: A1 mismatch after incremental entry"
            );
            assert_eq!(
                val_at(&wb, s0, 0, 1),
                CellValue::Number(exp_b1),
                "swap={swap_ab}, perm={perm:?}: B1 mismatch after incremental entry"
            );
            assert!(
                last_rep.circular_cells.is_empty(),
                "swap={swap_ab}, perm={perm:?}: untaken IF branch must not report circular_cells"
            );

            // `recalculate_all` must also produce identical results!
            let rep_all = calc.recalculate_all(&mut wb);
            assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Number(exp_a1));
            assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Number(exp_b1));
            assert!(rep_all.circular_cells.is_empty());

            // Toggling C1 -> 1 activates the real cycle -> BOTH cells must become #CALC!
            wb.sheet_mut(s0)
                .unwrap()
                .set_value(c1.1, c1.2, CellValue::Number(1.0));
            let rep_active = calc.recalculate_dirty(&mut wb, &[c1]);
            assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
            assert_eq!(rep_active.circular_cells.len(), 2);

            // Toggling C1 -> 0 breaks the cycle -> BOTH cells must recover to (exp_a1, exp_b1)!
            wb.sheet_mut(s0)
                .unwrap()
                .set_value(c1.1, c1.2, CellValue::Number(0.0));
            let rep_recovered = calc.recalculate_dirty(&mut wb, &[c1]);
            assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Number(exp_a1));
            assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Number(exp_b1));
            assert!(rep_recovered.circular_cells.is_empty());
        }
    }

    // 2. 3-cell conditional chain across ALL 6 entry permutations (D1=0 inactive DAG vs D1=1 active 3-cycle):
    for d1_val in [0.0, 1.0] {
        for perm in perms_3 {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            let mut calc = CalcGraph::new();
            set_num(&mut wb, s0, 0, 3, d1_val); // D1

            let specs = [
                (0u32, 0u32, "=IF(D1=1, C1, 10)"),
                (0u32, 1u32, "=A1+1"),
                (0u32, 2u32, "=B1+1"),
            ];
            let mut rep = Default::default();
            for &idx in perm {
                let (r, c, f) = specs[idx];
                let (_, seed) = set_formula(&mut wb, &mut calc, s0, r, c, f);
                rep = calc.recalculate_dirty(&mut wb, &[seed]);
            }

            if d1_val == 0.0 {
                assert_eq!(
                    (
                        val_at(&wb, s0, 0, 0),
                        val_at(&wb, s0, 0, 1),
                        val_at(&wb, s0, 0, 2)
                    ),
                    (
                        CellValue::Number(10.0),
                        CellValue::Number(11.0),
                        CellValue::Number(12.0)
                    ),
                    "3-cell D1=0 perm={perm:?} must evaluate to (10, 11, 12)"
                );
                assert!(rep.circular_cells.is_empty());
            } else {
                assert_eq!(
                    (
                        val_at(&wb, s0, 0, 0),
                        val_at(&wb, s0, 0, 1),
                        val_at(&wb, s0, 0, 2)
                    ),
                    (
                        CellValue::Error(CellError::Calc),
                        CellValue::Error(CellError::Calc),
                        CellValue::Error(CellError::Calc)
                    ),
                    "3-cell D1=1 perm={perm:?} must evaluate all 3 cycle members to #CALC!"
                );
                assert_eq!(rep.circular_cells.len(), 3);
            }
        }
    }

    // 3. Mutual conditional DAG (`A1 = IF(C1=0, B1+5, 10)`, `B1 = IF(C1=1, A1+5, 20)`):
    for (c1_val, exp_a1, exp_b1) in [(0.0, 25.0, 20.0), (1.0, 10.0, 15.0)] {
        for perm in perms_2 {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            let mut calc = CalcGraph::new();
            set_num(&mut wb, s0, 0, 2, c1_val);
            let specs = [
                (0u32, 0u32, "=IF(C1=0, B1+5, 10)"),
                (0u32, 1u32, "=IF(C1=1, A1+5, 20)"),
            ];
            let mut rep = Default::default();
            for &idx in perm {
                let (r, c, f) = specs[idx];
                let (_, seed) = set_formula(&mut wb, &mut calc, s0, r, c, f);
                rep = calc.recalculate_dirty(&mut wb, &[seed]);
            }
            assert_eq!(
                (val_at(&wb, s0, 0, 0), val_at(&wb, s0, 0, 1)),
                (CellValue::Number(exp_a1), CellValue::Number(exp_b1)),
                "mutual conditional DAG C1={c1_val} perm={perm:?} mismatch"
            );
            assert!(rep.circular_cells.is_empty());
        }
    }

    // 4. `IFERROR` downstream observer of a real 2-cycle + `CHOOSE` / `IFS` / `SWITCH` latent branches + Cross-sheet:
    for perm in perms_3 {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();
        let specs = [
            (0u32, 0u32, "=IFERROR(B1, 99)"),
            (0u32, 1u32, "=C1+1"),
            (0u32, 2u32, "=B1+1"),
        ];
        let mut rep = Default::default();
        for &idx in perm {
            let (r, c, f) = specs[idx];
            let (_, seed) = set_formula(&mut wb, &mut calc, s0, r, c, f);
            rep = calc.recalculate_dirty(&mut wb, &[seed]);
        }
        assert_eq!(
            (
                val_at(&wb, s0, 0, 0),
                val_at(&wb, s0, 0, 1),
                val_at(&wb, s0, 0, 2)
            ),
            (
                CellValue::Number(99.0),
                CellValue::Error(CellError::Calc),
                CellValue::Error(CellError::Calc)
            ),
            "IFERROR observer perm={perm:?} mismatch"
        );
        assert_eq!(rep.circular_cells.len(), 2);
    }

    for perm in perms_2 {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let s1 = wb.add_sheet("Sheet2").unwrap();
        let mut calc = CalcGraph::new();
        set_num(&mut wb, s0, 0, 2, 2.0); // Sheet1!C1 = 2
        let specs = [
            (s0, 0u32, 0u32, "=CHOOSE(C1, Sheet2!A1, 50)"),
            (s1, 0u32, 0u32, "=Sheet1!A1*2"),
        ];
        let mut rep = Default::default();
        for &idx in perm {
            let (sid, r, c, f) = specs[idx];
            let (_, seed) = set_formula(&mut wb, &mut calc, sid, r, c, f);
            rep = calc.recalculate_dirty(&mut wb, &[seed]);
        }
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Number(50.0));
        assert_eq!(val_at(&wb, s1, 0, 0), CellValue::Number(100.0));
        assert!(rep.circular_cells.is_empty());
    }
}

#[test]
fn bug2_vi_vn_comma_arg_separator_never_silently_drops_args_or_miscalculates() {
    use rspreadsheet_locale::NumberCulture;

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    wb.sheet_mut(s0).unwrap().ensure_grid_size(20, 20).unwrap();
    let mut calc = CalcGraph::with_culture(NumberCulture::VI_VN_PINNED);

    // Setup unsorted lookup table B1:C3 = [10->100, 30->300, 20->200], A1 = 20
    set_num(&mut wb, s0, 0, 0, 20.0);
    for (r, (k, v)) in [(10.0, 100.0), (30.0, 300.0), (20.0, 200.0)]
        .into_iter()
        .enumerate()
    {
        set_num(&mut wb, s0, r as u32, 1, k);
        set_num(&mut wb, s0, r as u32, 2, v);
    }
    // D1 = "NO", E1 = 5, F1 = 99, A2 = -5
    let no_sid = wb.strings.intern("NO");
    let (r0, c_d) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 3).unwrap();
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(r0, c_d, CellValue::Text(no_sid));
    set_num(&mut wb, s0, 0, 4, 5.0);
    set_num(&mut wb, s0, 0, 5, 99.0);
    set_num(&mut wb, s0, 1, 0, -5.0);

    let bind_vi = |wb: &mut Workbook, calc: &mut CalcGraph, r: u32, c: u32, src: &str| {
        let (rid, cid) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(r, c).unwrap();
        let fid = calc
            .parse_and_bind_localized(wb, (s0, rid, cid), src, &NumberCulture::VI_VN_PINNED)
            .unwrap_or_else(|e| panic!("failed to parse {src}: {e}"));
        wb.sheet_mut(s0).unwrap().set_formula(rid, cid, Some(fid));
    };

    // 1. All #76 BUG-2 miscalculation cases:
    bind_vi(&mut wb, &mut calc, 4, 0, "=VLOOKUP(A1,B1:C3,2,0)");
    bind_vi(&mut wb, &mut calc, 4, 1, "=VLOOKUP(A1, B1:C3, 2,0)");
    bind_vi(&mut wb, &mut calc, 4, 2, "=IF(D1=\"OK\",1,0)");
    bind_vi(&mut wb, &mut calc, 4, 3, "=IF(D1=\"OK\", 1,0)");
    bind_vi(&mut wb, &mut calc, 4, 4, "=IF(E1>0,10,F1)");
    bind_vi(&mut wb, &mut calc, 4, 5, "=SUM(10,20,A2)");
    bind_vi(&mut wb, &mut calc, 4, 6, "=LOG(100;2)");
    bind_vi(&mut wb, &mut calc, 4, 7, "=INDEX(1:10,2,2)"); // row 2, col 2 -> B2 = 30
    bind_vi(&mut wb, &mut calc, 5, 0, "=SEQUENCE(5;2)"); // spills A6:B10 (5x2)
    bind_vi(&mut wb, &mut calc, 5, 3, "=SEQUENCE(3,1,10,5)"); // spills D6:D8 = 10, 15, 20

    // 2. Preserve 100% of vi-VN `;` + `,` decimal formulas and mixed `10,5, 2` / omitted args:
    bind_vi(&mut wb, &mut calc, 12, 0, "=SUM(10,5; 2)");
    bind_vi(&mut wb, &mut calc, 12, 1, "=IF(A1>0; 1,5; 0,5)");
    bind_vi(&mut wb, &mut calc, 12, 2, "=IF(A2>0; 1,5; 0,5)");
    bind_vi(&mut wb, &mut calc, 12, 3, "=,5+,5");
    bind_vi(&mut wb, &mut calc, 12, 4, "=10,5+2,5");
    bind_vi(&mut wb, &mut calc, 12, 5, "=ABS(-10,5)");
    bind_vi(&mut wb, &mut calc, 12, 6, "=SUM(10,5, 2)");
    bind_vi(&mut wb, &mut calc, 12, 7, "=INDEX(B1:C1,,2)"); // C1 = 100
    bind_vi(&mut wb, &mut calc, 12, 8, "=OFFSET(B1,,1)"); // C1 = 100
    bind_vi(&mut wb, &mut calc, 12, 9, "=IF(A2>0,,5)"); // 5

    // 3. `digits,digits` alone is always a decimal, as the app shows it (A1 = 20, E1 = 5):
    for (col, src) in [
        "=SUM(A1*0,08)",
        "=SUM((A1+E1)*0,08)",
        "=MAX(0,5)",
        "=AVERAGE(1,5)",
        "=SUM(10,20)",
        "=AND(E1>4,5)",
    ]
    .into_iter()
    .enumerate()
    {
        bind_vi(&mut wb, &mut calc, 14, col as u32, src);
    }

    calc.recalculate_all(&mut wb);

    assert_eq!(
        val_at(&wb, s0, 4, 0),
        CellValue::Number(200.0),
        "VLOOKUP exact match 2,0"
    );
    assert_eq!(
        val_at(&wb, s0, 4, 1),
        CellValue::Number(200.0),
        "VLOOKUP exact match spaced + 2,0"
    );
    assert_eq!(
        val_at(&wb, s0, 4, 2),
        CellValue::Number(0.0),
        "IF(...,1,0) false branch must be 0"
    );
    assert_eq!(
        val_at(&wb, s0, 4, 3),
        CellValue::Number(0.0),
        "IF(..., 1,0) false branch must be 0"
    );
    assert_eq!(
        val_at(&wb, s0, 4, 4),
        CellValue::Number(10.0),
        "IF(E1>0,10,F1) true branch must be 10"
    );
    assert_eq!(
        val_at(&wb, s0, 4, 5),
        CellValue::Number(25.0),
        "SUM(10,20,A2) must be 25"
    );
    match val_at(&wb, s0, 4, 6) {
        CellValue::Number(v) => assert!((v - 100.0_f64.log2()).abs() < 1e-12, "LOG(100,2) got {v}"),
        other => panic!("LOG(100,2) expected number, got {other:?}"),
    }
    assert_eq!(val_at(&wb, s0, 4, 7), CellValue::Number(30.0), "INDEX(1:10,2,2) after ':' must treat ',' as ArgSep");
    // SEQUENCE(5,2) -> 5 rows x 2 cols (A6:B10 -> row 9 col 1 = 10)
    assert_eq!(val_at(&wb, s0, 5, 0), CellValue::Number(1.0));
    assert_eq!(val_at(&wb, s0, 5, 1), CellValue::Number(2.0));
    assert_eq!(val_at(&wb, s0, 9, 1), CellValue::Number(10.0), "SEQUENCE(5,2) must be 5x2");
    // SEQUENCE(3,1,10,5) -> 10, 15, 20
    assert_eq!(val_at(&wb, s0, 5, 3), CellValue::Number(10.0));
    assert_eq!(val_at(&wb, s0, 6, 3), CellValue::Number(15.0));
    assert_eq!(val_at(&wb, s0, 7, 3), CellValue::Number(20.0));

    // Preserved vi-VN decimal & mixed cases:
    assert_eq!(val_at(&wb, s0, 12, 0), CellValue::Number(12.5));
    assert_eq!(val_at(&wb, s0, 12, 1), CellValue::Number(1.5));
    assert_eq!(val_at(&wb, s0, 12, 2), CellValue::Number(0.5));
    assert_eq!(val_at(&wb, s0, 12, 3), CellValue::Number(1.0));
    assert_eq!(val_at(&wb, s0, 12, 4), CellValue::Number(13.0));
    assert_eq!(val_at(&wb, s0, 12, 5), CellValue::Number(10.5));
    assert_eq!(val_at(&wb, s0, 12, 6), CellValue::Number(12.5));
    assert_eq!(val_at(&wb, s0, 12, 7), CellValue::Number(100.0));
    assert_eq!(val_at(&wb, s0, 12, 8), CellValue::Number(100.0));
    assert_eq!(val_at(&wb, s0, 12, 9), CellValue::Number(5.0));

    for (col, want) in [1.6, 2.0, 0.5, 1.5, 10.2].into_iter().enumerate() {
        match val_at(&wb, s0, 14, col as u32) {
            CellValue::Number(v) => assert!((v - want).abs() < 1e-9, "column {col}: {v} != {want}"),
            other => panic!("column {col}: {other:?}"),
        }
    }
    assert_eq!(val_at(&wb, s0, 14, 5), CellValue::Bool(true));
}
