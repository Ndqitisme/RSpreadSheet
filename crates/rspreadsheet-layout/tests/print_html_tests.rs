//! Printed pages as HTML: light paper, page breaks, repeated title rows, and escaping of workbook text.

use rspreadsheet_layout::{
    compute_print_plan, render_print_plan_to_html, PrintHtmlRenderOptions, PrintPlan,
    PrintPlanOptions,
};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    CellValue, HeaderFooterSetup, MergedRegion, PageOrientation, PageSetup, SheetId, StyleId,
    Workbook,
};

fn render(wb: &Workbook, sheet: SheetId, setup: &PageSetup, title: &str) -> (PrintPlan, String) {
    let plan = compute_print_plan(
        wb,
        sheet,
        &PrintPlanOptions {
            setup_override: Some(setup),
            area_override: None,
            ignore_print_area: false,
            spatial: None,
        },
    );
    let html = render_print_plan_to_html(
        wb,
        &plan,
        &NumberCulture::VI_VN_PINNED,
        1,
        plan.total_pages,
        None,
        &PrintHtmlRenderOptions {
            workbook_title: title,
            ..PrintHtmlRenderOptions::default()
        },
    );
    (plan, html)
}

#[test]
fn light_paper_html_with_page_breaks_fit_columns_and_vietnamese_fonts() {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Kế hoạch Quý 4 — ệộữẳ").unwrap();

    // Populate a wide 15-column × 120-row table with 2 header rows + merged banner
    {
        let header_text_ids: Vec<_> = (0..15)
            .map(|c| {
                wb.strings
                    .intern(&format!("Cột tiêu đề {} (ệộữẳ)", c + 1))
            })
            .collect();
        let sub_text_id = wb.strings.intern("Đơn vị: VNĐ — Nguyễn Đức Quý");

        let sh = wb.sheet_mut(sid).unwrap();
        sh.ensure_grid_size(120, 15).unwrap();

        for (c, &tid) in header_text_ids.iter().enumerate() {
            let (r0, cid) = sh.cell_ids_at(0, c as u32).unwrap();
            sh.set_cell(r0, cid, CellValue::Text(tid), None, StyleId::DEFAULT);
        }
        let (r1, c0) = sh.cell_ids_at(1, 0).unwrap();
        let (_, c2) = sh.cell_ids_at(1, 2).unwrap();
        sh.set_cell(r1, c0, CellValue::Text(sub_text_id), None, StyleId::DEFAULT);
        sh.add_merge(MergedRegion::new(r1, c0, r1, c2)).unwrap();

        for r in 2..120u32 {
            let rid = sh.rows.id_at(r).unwrap();
            let nums: Vec<f64> = (0..15).map(|c| f64::from(r * 100 + c)).collect();
            sh.try_bulk_load_row_numbers(rid, 0, &nums).unwrap();
        }
    }

    let sh = wb.sheet(sid).unwrap();
    let title_rows = (sh.rows.id_at(0).unwrap(), sh.rows.id_at(1).unwrap());
    let setup = PageSetup {
        use_fit_to_page: true,
        fit_to_width: Some(1),
        print_title_rows: Some(title_rows),
        print_gridlines: true,
        print_headings: true,
        ..PageSetup::default()
    };
    let (plan, html) = render(&wb, sid, &setup, "Báo cáo Tài chính 2026.xlsx");
    let page_count = plan.total_pages as usize;

    // 15 cols × 120px = 1800px + 40px heading > A4 portrait width (~659px), so FitColumns scales < 1.0
    // and fits ALL 15 columns horizontally onto 1 column-page while paginating 120 rows vertically (> 1 page)!
    assert!(plan.scale < 1.0 && plan.scale > 0.2);
    assert!(
        page_count >= 2,
        "120 rows must paginate across multiple vertical pages, got {page_count}"
    );

    // 1. Light-Paper enforcement (0 Dark Mode surface/page colors `#2B2724` or `#221F1C`)
    assert!(html.contains("data-rs-print=\"light-only\""));
    assert!(html.contains("color-scheme:light only !important"));
    assert!(html.contains("background:#FFFFFF !important"));
    assert!(html.contains("color:#22252A !important"));
    assert!(html.contains("background-color:#FFFFFF;color:#22252A"));
    assert!(!html.to_ascii_uppercase().contains("#2B2724"));
    assert!(!html.to_ascii_uppercase().contains("#221F1C"));

    // 2. `@page` geometry & multi-page `break-after:page`
    assert!(html.contains("@page{size:210mm 297mm;margin:0;}"));
    assert!(html.contains("break-after:page;page-break-after:always;"));
    assert!(html.contains("break-inside:avoid;page-break-inside:avoid;"));

    // 3. Vietnamese font stack & line-height >= 1.45
    assert!(html.contains("'Inter','Be Vietnam Pro','Segoe UI'"));
    assert!(html.contains("line-height:1.45"));
    assert!(html.contains("font-variant-numeric:tabular-nums"));
    assert!(html.contains("Kế hoạch Quý 4 — ệộữẳ"));
    assert!(html.contains("Đơn vị: VNĐ — Nguyễn Đức Quý"));

    // 4. Repeated title rows (`data-print-row="0"` and `data-print-row="1"`) appear on EVERY page!
    let row0_occurrences = html.matches("data-print-row=\"0\"").count();
    let row1_occurrences = html.matches("data-print-row=\"1\"").count();
    assert_eq!(row0_occurrences, page_count);
    assert_eq!(row1_occurrences, page_count);
    // And merged header `colspan="3"` is preserved intact on every page!
    assert_eq!(html.matches("colspan=\"3\"").count(), page_count);
}

#[test]
fn print_html_blocks_xss_in_sheet_names_cells_headers_and_fonts() {
    let mut wb = Workbook::empty();
    // Excel allows `<` and `>` in sheet names (e.g. `<svg onload=alert(1)>`), and we also
    // force `<script>alert(1)</script>` onto `sh.name` for defense-in-depth XSS testing!
    let sid = wb.add_sheet("<svg onload=alert(1)>").unwrap();
    let xss_val = wb
        .strings
        .intern("<img src=x onerror=\"alert('cell')\"><script>evil()</script>");
    let malicious_style = wb
        .styles
        .modify(StyleId::DEFAULT, |st| {
            st.font_family = Some("Inter';background:url(javascript:alert(1));\"<script>".to_string());
        });

    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.name = "<script>alert(1)</script>".to_string();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        sh.set_cell(r0, c0, CellValue::Text(xss_val), None, malicious_style);
    }

    let setup = PageSetup {
        orientation: PageOrientation::Landscape,
        header_footer: HeaderFooterSetup {
            odd_header: Some("&F — &A <script>hdr()</script>".to_string()),
            ..HeaderFooterSetup::default()
        },
        ..PageSetup::default()
    };
    let (_, html) = render(&wb, sid, &setup, "Workbook\"><script>titleXss()</script>.xlsx");

    assert!(html.contains("@page{size:297mm 210mm;margin:0;}"));
    // ZERO executable `<script` or `<img` tags may exist anywhere in the generated HTML!
    let lower = html.to_ascii_lowercase();
    assert!(
        !lower.contains("<script"),
        "XSS failure: unescaped <script tag found in print HTML:\n{html}"
    );
    assert!(
        !lower.contains("<img"),
        "XSS failure: unescaped <img tag found in print HTML"
    );
    assert!(html.contains("&lt;script&gt;alert(1)&lt;/script&gt;"));
}
