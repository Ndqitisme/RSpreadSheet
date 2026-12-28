use rspreadsheet_model::{CellStyle, CellValue, StyleId, Workbook};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, XlsxStreamLoader, read_xlsx_bytes, write_xlsx_bytes,
};

#[test]
fn styled_10k_numeric_rows_stay_dense_and_roundtrip_losslessly() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;

    let curr_id = wb.styles.intern(CellStyle {
        num_fmt_code: Some("#,##0.00".to_string()),
        ..Default::default()
    });
    let total_id = wb.styles.intern(CellStyle {
        num_fmt_code: Some("#,##0.00".to_string()),
        bold: true,
        ..Default::default()
    });
    let pct_id = wb.styles.intern(CellStyle {
        num_fmt_code: Some("0.0%".to_string()),
        ..Default::default()
    });

    const ROWS: u32 = 10_000;
    const COLS: usize = 20;
    let mut styles = vec![curr_id; COLS];
    styles[10] = pct_id;
    styles[18] = total_id;
    styles[19] = total_id;

    {
        let sh = wb.sheet_mut(s0).unwrap();
        sh.ensure_grid_size(ROWS, COLS as u32).unwrap();
        let mut nums = vec![0.0; COLS];
        for r in 0..ROWS {
            let rid = sh.rows.id_at(r).unwrap();
            for (c, slot) in nums.iter_mut().enumerate() {
                *slot = (r as f64) * 100.0 + (c as f64) * 0.25;
            }
            sh.try_bulk_load_row_numbers_with_styles(rid, 0, &nums, &styles)
                .unwrap();
        }
    }

    let xlsx = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let (wb_read, _) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap();
    let sh_read = wb_read.sheet(wb_read.active_sheet).unwrap();

    let mut dense_rows = 0u32;
    let mut total_dense_heap_bytes = 0usize;
    for r in 0..ROWS {
        let rid = sh_read.rows.id_at(r).unwrap();
        if let Some(d) = sh_read.dense_numeric_row(rid) {
            dense_rows += 1;
            total_dense_heap_bytes += d.heap_bytes_estimate();
        }
    }
    assert_eq!(dense_rows, ROWS, "all 10,000 styled numeric rows must stay dense");

    // Sparse equivalent: 10,000 * 20 * 32 B = 6,400,000 B. Styled DenseNumericRow must cut >= 2.5x!
    let sparse_equiv_bytes = (ROWS as usize) * COLS * 32;
    let ratio = sparse_equiv_bytes as f64 / total_dense_heap_bytes as f64;
    assert!(
        ratio >= 2.5,
        "expected >= 2.5x RAM reduction, got {ratio:.2}x ({total_dense_heap_bytes} vs {sparse_equiv_bytes})"
    );

    // Spot-check exact values and resolved style semantics across rows & columns.
    for r in [0u32, 1, 5_000, 9_999] {
        let rid = sh_read.rows.id_at(r).unwrap();
        for c in [0u32, 10, 18, 19] {
            let cid = sh_read.cols.id_at(c).unwrap();
            let view = sh_read.get_cell(rid, cid);
            assert_eq!(
                view.value,
                CellValue::Number((r as f64) * 100.0 + (c as f64) * 0.25)
            );
            assert_ne!(view.style, StyleId::DEFAULT);
            let resolved = wb_read.styles.resolve(view.style).unwrap();
            match c {
                10 => assert_eq!(resolved.num_fmt_code.as_deref(), Some("0.0%")),
                18 | 19 => {
                    assert!(resolved.bold);
                    assert_eq!(resolved.num_fmt_code.as_deref(), Some("#,##0.00"));
                }
                _ => {
                    assert!(!resolved.bold);
                    assert_eq!(resolved.num_fmt_code.as_deref(), Some("#,##0.00"));
                }
            }
        }
    }

    // Streaming loader must ALSO keep all 10,000 styled rows dense with identical values/styles.
    let mut loader = XlsxStreamLoader::start(xlsx, LoadOptions::default()).unwrap();
    while !loader.step(512).unwrap() {}
    let (wb_stream, _) = loader.finish().unwrap();
    let sh_stream = wb_stream.sheet(wb_stream.active_sheet).unwrap();
    for r in [0u32, 4_999, 9_999] {
        let rid = sh_stream.rows.id_at(r).unwrap();
        assert!(sh_stream.is_row_dense_numeric(rid));
    }
    assert_eq!(wb_read.sheet(wb_read.active_sheet), wb_stream.sheet(wb_stream.active_sheet));
}
