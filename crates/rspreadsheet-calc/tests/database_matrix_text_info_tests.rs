use rspreadsheet_calc::{CalcGraph, EvalScalar, builtin_function_count};
use rspreadsheet_model::{
    CellError, CellProtection, CellStyle, CellValue, HorizontalAlign, SheetId, StyleId, Workbook,
};

fn read_cell(wb: &Workbook, sid: SheetId, r: u32, c: u32) -> EvalScalar {
    let sheet = wb.sheet(sid).unwrap();
    let Some((rid, cid)) = sheet.cell_ids_at(r, c) else {
        return EvalScalar::Empty;
    };
    EvalScalar::from_cell_value(&sheet.get_cell(rid, cid).value, &wb.strings)
}

fn eval_formula(wb: &mut Workbook, graph: &mut CalcGraph, r: u32, c: u32, formula: &str) -> EvalScalar {
    let sid = wb.active_sheet;
    let (rid, cid) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, c).unwrap();
    graph
        .parse_and_bind(wb, (sid, rid, cid), formula)
        .expect("formula parses");
    graph.recalculate_dirty(wb, &[(sid, rid, cid)]);
    read_cell(wb, sid, r, c)
}

fn set_num(wb: &mut Workbook, sid: SheetId, r: u32, c: u32, n: f64) {
    wb.sheet_mut(sid)
        .unwrap()
        .set_value_at(r, c, CellValue::Number(n))
        .unwrap();
}

fn set_style(wb: &mut Workbook, sid: SheetId, r: u32, c: u32, style: StyleId) {
    let (rid, cid) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, c).unwrap();
    wb.sheet_mut(sid).unwrap().set_style(rid, cid, style);
}

fn eval_single(formula: &str) -> EvalScalar {
    let mut wb = Workbook::new();
    let mut graph = CalcGraph::new();
    eval_formula(&mut wb, &mut graph, 0, 0, formula)
}

fn eval_single_zh_cn(formula: &str) -> EvalScalar {
    let mut wb = Workbook::new();
    let mut graph = CalcGraph::with_culture(rspreadsheet_locale::NumberCulture::ZH_CN);
    eval_formula(&mut wb, &mut graph, 0, 0, formula)
}

fn assert_num_close(actual: &EvalScalar, expected: f64, tol: f64, ctx: &str) {
    match actual {
        EvalScalar::Number(v) => assert!(
            (*v - expected).abs() <= tol,
            "{ctx}: expected {expected}, got {v} (diff {})",
            (*v - expected).abs()
        ),
        other => panic!("{ctx}: expected Number({expected}), got {other:?}"),
    }
}

fn build_tree_database() -> (Workbook, CalcGraph) {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    // Classic Microsoft Excel Database example table in A1:E7:
    // Tree | Height | Age | Yield | Profit
    let headers = ["Tree", "Height", "Age", "Yield", "Profit"];
    for (c, h) in headers.iter().enumerate() {
        set_text(&mut wb, sid, 0, c as u32, h);
    }

    let rows: &[(&str, f64, f64, f64, f64)] = &[
        ("Apple", 18.0, 20.0, 14.0, 105.0),
        ("Pear", 12.0, 12.0, 10.0, 96.0),
        ("Cherry", 13.0, 14.0, 9.0, 105.0),
        ("Apple", 14.0, 15.0, 10.0, 75.0),
        ("Pear", 9.0, 8.0, 8.0, 76.8),
        ("Apple Pie", 8.0, 9.0, 6.0, 45.0),
    ];
    for (i, &(tree, h, age, yld, prof)) in rows.iter().enumerate() {
        let r = (i + 1) as u32;
        set_text(&mut wb, sid, r, 0, tree);
        set_num(&mut wb, sid, r, 1, h);
        set_num(&mut wb, sid, r, 2, age);
        set_num(&mut wb, sid, r, 3, yld);
        set_num(&mut wb, sid, r, 4, prof);
    }
    (wb, CalcGraph::new())
}

fn set_text(wb: &mut Workbook, sid: SheetId, r: u32, c: u32, text: &str) {
    let id = wb.strings.intern(text);
    wb.sheet_mut(sid)
        .unwrap()
        .set_value_at(r, c, CellValue::Text(id))
        .unwrap();
}

#[test]
fn function_registry_count_reaches_at_least_341() {
    assert!(builtin_function_count() >= 341);
}

#[test]
fn database_all_12_functions_and_criteria_semantics() {
    let (mut wb, mut graph) = build_tree_database();
    let sid = wb.active_sheet;

    // Criteria 1 in G1:I3:
    // Row 1 (headers): Tree   | Height | Height
    // Row 2:           =Apple | >10    | <16
    // Row 3:           Pear   |        |
    // Row 2 matches Apple with 10 < Height < 16 -> row 5 (Apple, 14, 15, 10, 75)
    // Row 3 matches Pear -> row 3 (Pear, 12, 12, 10, 96) and row 6 (Pear, 9, 8, 8, 76.8)
    set_text(&mut wb, sid, 0, 6, "Tree");
    set_text(&mut wb, sid, 0, 7, "Height");
    set_text(&mut wb, sid, 0, 8, "Height");
    set_text(&mut wb, sid, 1, 6, "=Apple");
    set_text(&mut wb, sid, 1, 7, ">10");
    set_text(&mut wb, sid, 1, 8, "<16");
    set_text(&mut wb, sid, 2, 6, "Pear");

    // Matching Profits: 75, 96, 76.8 -> sum = 247.8, mean = 82.6, min = 75, max = 96, prod = 552960
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 0, "=DSUM(A1:E7, \"Profit\", G1:I3)"),
        247.8,
        1e-12,
        "DSUM by header",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 1, "=DSUM(A1:E7, 5, G1:I3)"),
        247.8,
        1e-12,
        "DSUM by index",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 2, "=DAVERAGE(A1:E7, \"Profit\", G1:I3)"),
        82.6,
        1e-12,
        "DAVERAGE",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 3, "=DCOUNT(A1:E7, \"Age\", G1:I3)"),
        3.0,
        1e-12,
        "DCOUNT",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 4, "=DCOUNT(A1:E7, , G1:I3)"),
        3.0,
        1e-12,
        "DCOUNT omitted field",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 5, "=DCOUNTA(A1:E7, \"Tree\", G1:I3)"),
        3.0,
        1e-12,
        "DCOUNTA",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 6, "=DMAX(A1:E7, \"Profit\", G1:I3)"),
        96.0,
        1e-12,
        "DMAX",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 7, "=DMIN(A1:E7, \"Profit\", G1:I3)"),
        75.0,
        1e-12,
        "DMIN",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 10, 8, "=DPRODUCT(A1:E7, \"Yield\", G1:I3)"),
        800.0,
        1e-12,
        "DPRODUCT (10 * 10 * 8)",
    );

    // Matching Yields: [10, 10, 8] -> mean = 28/3, sum_sq_dev = 8/3
    // var_s = 4/3, stdev_s = sqrt(4/3), var_p = 8/9, stdev_p = sqrt(8/9)
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 11, 0, "=DVAR(A1:E7, \"Yield\", G1:I3)"),
        4.0 / 3.0,
        1e-12,
        "DVAR",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 11, 1, "=DSTDEV(A1:E7, \"Yield\", G1:I3)"),
        (4.0_f64 / 3.0).sqrt(),
        1e-12,
        "DSTDEV",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 11, 2, "=DVARP(A1:E7, \"Yield\", G1:I3)"),
        8.0 / 9.0,
        1e-12,
        "DVARP",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 11, 3, "=DSTDEVP(A1:E7, \"Yield\", G1:I3)"),
        (8.0_f64 / 9.0).sqrt(),
        1e-12,
        "DSTDEVP",
    );

    // Prefix matching without leading '=': "Apple" matches "Apple" (rows 2, 5) AND "Apple Pie" (row 7)
    set_text(&mut wb, sid, 4, 6, "Tree");
    set_text(&mut wb, sid, 5, 6, "Apple");
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 12, 0, "=DCOUNT(A1:E7, \"Yield\", G5:G6)"),
        3.0,
        1e-12,
        "Database plain-text prefix match",
    );

    // DGET: unique match, multiple match (#NUM!), zero match (#VALUE!)
    set_text(&mut wb, sid, 7, 6, "Tree");
    set_text(&mut wb, sid, 8, 6, "Cherry");
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 12, 1, "=DGET(A1:E7, \"Profit\", G8:G9)"),
        105.0,
        1e-12,
        "DGET single match",
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 12, 2, "=DGET(A1:E7, \"Profit\", G5:G6)"),
        EvalScalar::Error(CellError::Num)
    );
    set_text(&mut wb, sid, 8, 6, "Mango");
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 12, 3, "=DGET(A1:E7, \"Profit\", G8:G9)"),
        EvalScalar::Error(CellError::Value)
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 12, 4, "=DAVERAGE(A1:E7, \"Profit\", G8:G9)"),
        EvalScalar::Error(CellError::Div0)
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 12, 5, "=DPRODUCT(A1:E7, \"Profit\", G8:G9)"),
        0.0,
        1e-12,
        "DPRODUCT empty match returns 0",
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 12, 6, "=DSUM(A1:E7, \"Missing\", G5:G6)"),
        EvalScalar::Error(CellError::Value)
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 12, 7, "=DSUM(A1:E1, 1, G5:G6)"),
        EvalScalar::Error(CellError::Value)
    );
}

#[test]
fn matrix_mdeterm_and_minverse_precision_and_errors() {
    assert_num_close(
        &eval_single("=MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})"),
        88.0,
        1e-10,
        "MDETERM 4x4",
    );
    assert_num_close(
        &eval_single("=MDETERM({1,2;2,4})"),
        0.0,
        1e-12,
        "MDETERM singular",
    );
    assert_num_close(
        &eval_single("=MDETERM({1E-20,0;0,1E-20})"),
        1e-40,
        1e-52,
        "MDETERM scaled small matrix not falsely singular",
    );
    assert_num_close(
        &eval_single("=MDETERM({10000000000,0;0,0.000001})"),
        10_000.0,
        1e-9,
        "MDETERM widely scaled rows preserve non-singularity",
    );
    assert_num_close(
        &eval_single("=INDEX(MINVERSE({10000000000,0;0,0.000001}),1,1)"),
        1e-10,
        1e-22,
        "MINVERSE widely scaled rows (1,1)",
    );
    assert_num_close(
        &eval_single("=INDEX(MINVERSE({10000000000,0;0,0.000001}),2,2)"),
        1_000_000.0,
        1e-6,
        "MINVERSE widely scaled rows (2,2)",
    );
    assert_eq!(
        eval_single("=MDETERM({1,2,3;4,5,6})"),
        EvalScalar::Error(CellError::Value)
    );
    assert_eq!(
        eval_single("=MDETERM({1,\"a\";2,3})"),
        EvalScalar::Error(CellError::Value)
    );

    // MINVERSE verified via MMULT(A, MINVERSE(A)) = I
    let mut wb = Workbook::new();
    let mut graph = CalcGraph::new();
    eval_formula(
        &mut wb,
        &mut graph,
        0,
        0,
        "=MMULT({4,7,2;3,6,1;2,5,3}, MINVERSE({4,7,2;3,6,1;2,5,3}))",
    );
    let sid = wb.active_sheet;
    for r in 0..3u32 {
        for c in 0..3u32 {
            let expected = if r == c { 1.0 } else { 0.0 };
            let val = read_cell(&wb, sid, r, c);
            assert_num_close(&val, expected, 1e-12, "MMULT(A, MINVERSE(A))");
        }
    }
    assert_eq!(
        eval_single("=MINVERSE({1,2;2,4})"),
        EvalScalar::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=MINVERSE({1,2,3})"),
        EvalScalar::Error(CellError::Value)
    );
}

#[test]
fn sumx_pairwise_ceilings_roman_and_seriessum() {
    // SUMX2MY2, SUMX2PY2, SUMXMY2 (official Microsoft Excel example values)
    assert_num_close(
        &eval_single("=SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})"),
        -55.0,
        1e-12,
        "SUMX2MY2",
    );
    assert_num_close(
        &eval_single("=SUMX2PY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})"),
        521.0,
        1e-12,
        "SUMX2PY2",
    );
    assert_num_close(
        &eval_single("=SUMXMY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})"),
        79.0,
        1e-12,
        "SUMXMY2",
    );
    // Skips pairs with non-numeric elements
    assert_num_close(
        &eval_single("=SUMX2MY2({2,\"text\",3},{1,100,2})"),
        8.0,
        1e-12,
        "SUMX2MY2 skips non-numeric pair",
    );
    assert_eq!(
        eval_single("=SUMX2MY2({1,2},{1,2,3})"),
        EvalScalar::Error(CellError::NA)
    );

    // ISO.CEILING & ECMA.CEILING
    assert_num_close(&eval_single("=ISO.CEILING(4.3)"), 5.0, 1e-12, "ISO.CEILING default sig");
    assert_num_close(&eval_single("=ISO.CEILING(-4.3)"), -4.0, 1e-12, "ISO.CEILING neg");
    assert_num_close(&eval_single("=ISO.CEILING(4.3, -2)"), 6.0, 1e-12, "ISO.CEILING neg sig");
    assert_num_close(&eval_single("=ISO.CEILING(-4.3, -2)"), -4.0, 1e-12, "ISO.CEILING neg/neg");
    assert_num_close(&eval_single("=ISO.CEILING(4.3, 0)"), 0.0, 1e-12, "ISO.CEILING zero sig");
    assert_num_close(&eval_single("=ECMA.CEILING(4.3, 2)"), 6.0, 1e-12, "ECMA.CEILING pos");
    assert_num_close(&eval_single("=ECMA.CEILING(-4.3, -2)"), -4.0, 1e-12, "ECMA.CEILING neg");
    assert_eq!(
        eval_single("=ECMA.CEILING(4.3)"),
        EvalScalar::Error(CellError::Value)
    );

    // ROMAN forms 0..4 + booleans + round-trip with ARABIC
    assert_eq!(eval_single("=ROMAN(0)"), EvalScalar::text(""));
    assert_eq!(eval_single("=ROMAN(499, 0)"), EvalScalar::text("CDXCIX"));
    assert_eq!(eval_single("=ROMAN(499, 1)"), EvalScalar::text("LDVLIV"));
    assert_eq!(eval_single("=ROMAN(499, 2)"), EvalScalar::text("XDIX"));
    assert_eq!(eval_single("=ROMAN(499, 3)"), EvalScalar::text("VDIV"));
    assert_eq!(eval_single("=ROMAN(499, 4)"), EvalScalar::text("ID"));
    assert_eq!(eval_single("=ROMAN(499, TRUE)"), EvalScalar::text("CDXCIX"));
    assert_eq!(eval_single("=ROMAN(499, FALSE)"), EvalScalar::text("ID"));
    assert_num_close(&eval_single("=ARABIC(ROMAN(1994))"), 1994.0, 1e-12, "ARABIC(ROMAN(1994))");
    assert_eq!(eval_single("=ROMAN(-1)"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=ROMAN(4000)"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=ROMAN(10, 5)"), EvalScalar::Error(CellError::Value));

    // SERIESSUM: exact polynomial 1*2^1 + 2*2^3 + 3*2^5 = 2 + 16 + 96 = 114
    assert_num_close(
        &eval_single("=SERIESSUM(2, 1, 2, {1, 2, 3})"),
        114.0,
        1e-12,
        "SERIESSUM exact polynomial",
    );
    // SERIESSUM: cos(pi/4) ~ 1 - x^2/2! + x^4/4! - x^6/6! + x^8/8! (truncation error ~2.45e-8)
    assert_num_close(
        &eval_single("=SERIESSUM(PI()/4, 0, 2, {1, -0.5, 0.041666666666666664, -0.001388888888888889, 0.0000248015873015873})"),
        (std::f64::consts::FRAC_PI_4).cos(),
        5e-8,
        "SERIESSUM cos(pi/4)",
    );
    assert_num_close(
        &eval_single("=SERIESSUM(0, 1, 1, {2, 3, 4})"),
        0.0,
        1e-12,
        "SERIESSUM x=0 n>0",
    );
    assert_eq!(
        eval_single("=SERIESSUM(0, 0, 1, {1, 2})"),
        EvalScalar::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=SERIESSUM(2, 1, 1, {1, \"bad\"})"),
        EvalScalar::Error(CellError::Value)
    );
}

#[test]
fn text_asc_encodeurl_findb_searchb_replaceb() {
    // ASC full-width -> half-width ASCII + ideographic space
    assert_eq!(
        eval_single("=ASC(\"ＡＢＣ　１２３！\")"),
        EvalScalar::text("ABC 123!")
    );
    assert_eq!(
        eval_single("=ASC(\"Phở bò\")"),
        EvalScalar::text("Phở bò")
    );

    // ENCODEURL
    assert_eq!(
        eval_single("=ENCODEURL(\"https://example.com/a b?q=Phở&x=1~2_3-4.5\")"),
        EvalScalar::text("https%3A%2F%2Fexample.com%2Fa%20b%3Fq%3DPh%E1%BB%9F%26x%3D1~2_3-4.5")
    );

    // FINDB / SEARCHB / REPLACEB gate DBCS 2-byte widths on DBCS locales (zh-CN),
    // while SBCS locales (en-US, vi-VN) match Excel en-US (1 byte per char).
    assert_num_close(
        &eval_single("=FINDB(\"b\", \"Phở bò\")"),
        5.0,
        1e-12,
        "FINDB en-US Latin/Vietnamese offset",
    );
    assert_eq!(
        eval_single("=FINDB(\"B\", \"Phở bò\")"),
        EvalScalar::Error(CellError::Value)
    );
    // en-US (SBCS): "a中文b" has 4 chars -> 'b' at 4, LENB = 4
    assert_num_close(
        &eval_single("=FINDB(\"b\", \"a中文b\")"),
        4.0,
        1e-12,
        "FINDB en-US SBCS CJK 1-byte offset",
    );
    assert_num_close(
        &eval_single("=LENB(\"销售订单明细\")"),
        6.0,
        1e-12,
        "LENB en-US SBCS",
    );
    assert_eq!(
        eval_single("=REPLACEB(\"Phở bò\", 3, 1, \"o\")"),
        EvalScalar::text("Pho bò")
    );
    assert_eq!(
        eval_single("=REPLACEB(\"a中文b\", 2, 2, \"X\")"),
        EvalScalar::text("aXb")
    );

    // zh-CN (DBCS CP936): CJK/full-width chars count as 2 bytes ("a中文b": 1+2+2+1 -> 'b' at byte 6)
    assert_num_close(
        &eval_single_zh_cn("=FINDB(\"b\", \"a中文b\")"),
        6.0,
        1e-12,
        "FINDB zh-CN DBCS CJK 2-byte offset",
    );
    assert_num_close(
        &eval_single_zh_cn("=LENB(\"销售订单明细\")"),
        12.0,
        1e-12,
        "LENB zh-CN DBCS",
    );
    // Start inside 2-byte '中' (byte 3) must not panic and still finds 'b' at byte 6
    assert_num_close(
        &eval_single_zh_cn("=FINDB(\"b\", \"a中文b\", 3)"),
        6.0,
        1e-12,
        "FINDB zh-CN mid-DBCS start safe",
    );
    assert_num_close(
        &eval_single("=SEARCHB(\"B?\", \"Phở bò\")"),
        5.0,
        1e-12,
        "SEARCHB case-insensitive wildcard offset",
    );
    assert_num_close(
        &eval_single_zh_cn("=SEARCHB(\"B\", \"a中文b\", 3)"),
        6.0,
        1e-12,
        "SEARCHB zh-CN mid-DBCS start safe",
    );
    // Replace '中文' (4 DBCS bytes at pos 2..6 in zh-CN) with "X" -> "aXb"
    assert_eq!(
        eval_single_zh_cn("=REPLACEB(\"a中文b\", 2, 4, \"X\")"),
        EvalScalar::text("aXb")
    );
}

#[test]
fn info_cell_and_info_functions() {
    let mut wb = Workbook::new();
    let s1 = wb.active_sheet;
    let s2 = wb.add_sheet("Data Sheet").unwrap();
    let mut graph = CalcGraph::new();

    // Styled cell at Sheet1!B3 (row 2, col 1)
    let style_id = wb.styles.intern(CellStyle {
        h_align: HorizontalAlign::Right,
        num_fmt_id: 2,
        num_fmt_code: Some("#,##0.00;[Red](#,##0.00)".to_string()),
        protection: Some(CellProtection {
            locked: false,
            hidden: false,
        }),
        ..CellStyle::default()
    });
    set_num(&mut wb, s1, 2, 1, 42.5);
    set_style(&mut wb, s1, 2, 1, style_id);
    set_text(&mut wb, s1, 3, 1, "hello");
    set_style(&mut wb, s1, 3, 1, style_id);
    set_num(&mut wb, s2, 4, 2, 99.0);

    assert_eq!(
        eval_formula(&mut wb, &mut graph, 0, 0, "=CELL(\"address\", B3)"),
        EvalScalar::text("$B$3")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 0, 1, "=CELL(\"address\", 'Data Sheet'!C5)"),
        EvalScalar::text("'Data Sheet'!$C$5")
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 0, 2, "=CELL(\"col\", B3)"),
        2.0,
        1e-12,
        "CELL col",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 0, 3, "=CELL(\"row\", B3)"),
        3.0,
        1e-12,
        "CELL row",
    );
    // Omitted reference uses caller cell (row 5, col 4 -> E6)
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 5, 4, "=CELL(\"address\")"),
        EvalScalar::text("$E$6")
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 0, 4, "=CELL(\"contents\", B3)"),
        42.5,
        1e-12,
        "CELL contents",
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 0, 5, "=CELL(\"type\", B3)"),
        EvalScalar::text("v")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 0, 6, "=CELL(\"type\", B4)"),
        EvalScalar::text("l")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 0, 7, "=CELL(\"type\", Z9)"),
        EvalScalar::text("b")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 0, 8, "=CELL(\"prefix\", B4)"),
        EvalScalar::text("\"")
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 1, 0, "=CELL(\"protect\", B3)"),
        0.0,
        1e-12,
        "CELL protect unlocked",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 1, 1, "=CELL(\"protect\", Z9)"),
        1.0,
        1e-12,
        "CELL protect default locked",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 1, 2, "=CELL(\"color\", B3)"),
        1.0,
        1e-12,
        "CELL color",
    );
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 1, 3, "=CELL(\"parentheses\", B3)"),
        // Microsoft: 1 only with parentheses "for positive or all values", not for negative ones.
        0.0,
        1e-12,
        "CELL parentheses",
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 1, 4, "=CELL(\"format\", B3)"),
        EvalScalar::text(",2-")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 1, 5, "=CELL(\"filename\", B3)"),
        EvalScalar::text("")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 1, 6, "=CELL(\"unknown\", B3)"),
        EvalScalar::Error(CellError::Value)
    );

    // INFO
    assert_num_close(
        &eval_formula(&mut wb, &mut graph, 2, 5, "=INFO(\"numfile\")"),
        2.0,
        1e-12,
        "INFO numfile",
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 2, 6, "=INFO(\"recalc\")"),
        EvalScalar::text("Automatic")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 2, 7, "=INFO(\"origin\")"),
        EvalScalar::text("$A:$A$1")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 2, 8, "=INFO(\"directory\")"),
        EvalScalar::text("")
    );
    assert_eq!(
        eval_formula(&mut wb, &mut graph, 2, 9, "=INFO(\"invalid\")"),
        EvalScalar::Error(CellError::Value)
    );
}

/// The table "CELL format codes" and the text on "parentheses", "color" and "width" of the CELL page
/// at support.microsoft.com.
#[test]
fn cell_reports_the_documented_format_codes() {
    let cases = [
        ("General", "G"),
        ("0", "F0"),
        ("#,##0", ",0"),
        ("0.00", "F2"),
        ("#,##0.00", ",2"),
        ("$#,##0_);($#,##0)", "C0"),
        ("$#,##0_);[Red]($#,##0)", "C0-"),
        ("$#,##0.00_);($#,##0.00)", "C2"),
        ("$#,##0.00_);[Red]($#,##0.00)", "C2-"),
        ("0%", "P0"),
        ("0.00%", "P2"),
        ("0.00E+00", "S2"),
        ("# ?/?", "G"),
        ("m/d/yy", "D4"),
        ("d-mmm-yy", "D1"),
        ("d-mmm", "D2"),
        ("mmm-yy", "D3"),
        ("mm/dd", "D5"),
        ("h:mm AM/PM", "D7"),
        ("h:mm:ss AM/PM", "D6"),
        ("h:mm", "D9"),
        ("h:mm:ss", "D8"),
    ];
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();
    let mut format_of = |wb: &mut Workbook, code: &str, info: &str| {
        let style = wb.styles.intern(CellStyle {
            num_fmt_code: Some(code.to_string()),
            ..CellStyle::default()
        });
        set_num(wb, sid, 0, 0, 1.0);
        set_style(wb, sid, 0, 0, style);
        eval_formula(wb, &mut graph, 0, 1, &format!("=CELL(\"{info}\",A1)"))
    };
    for (code, want) in cases {
        assert_eq!(format_of(&mut wb, code, "format"), EvalScalar::text(want), "{code}");
    }
    for (code, want) in [("(0)", 1.0), ("(0);(0)", 1.0), ("0;(0)", 0.0), ("0", 0.0)] {
        assert_eq!(format_of(&mut wb, code, "parentheses"), EvalScalar::Number(want), "{code}");
    }
    for (code, want) in [("0;[Red]-0", 1.0), ("0", 0.0)] {
        assert_eq!(format_of(&mut wb, code, "color"), EvalScalar::Number(want), "{code}");
    }

    eval_formula(&mut wb, &mut graph, 4, 0, "=CELL(\"width\",A1)");
    assert_eq!(read_cell(&wb, sid, 4, 1), EvalScalar::Bool(true), "a default width");
}
