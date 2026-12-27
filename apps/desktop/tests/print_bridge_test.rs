//! Headless unit & integration tests for `print_bridge`:
//! - Generates vector HTML/CSS print documents while `ActiveUiTheme::Dark` is active -> verifies
//!   pure Light-Paper (`#FFFFFF` background, `#22252A` ink, `color-scheme:light only !important`,
//!   0 Dark Mode `#2B2724` / `#221F1C` bleed).
//! - Verifies `@page`, `break-after:page`, `FitColumns` (*Fit All Columns on One Page*) across
//!   15 columns × 120 rows + repeated header rows `1:2` (`repeat_header_rows = 2`), whole-cell
//!   pagination (`TL1`), and full Vietnamese font stack (`Inter`, `Be Vietnam Pro`, `line-height:1.45`).
//! - Verifies 0 XSS when workbook title, sheet name, cell text, header/footer, or font family
//!   contain `<script>alert(1)</script>` or attribute breakouts.

use rspreadsheet_desktop::print_bridge::{
    ActiveUiTheme, DesktopPrintFitMode, DesktopPrintOrientation, DesktopPrintPaperSize,
    DesktopPrintSetup, generate_vector_print_document,
};
use rspreadsheet_model::{CellValue, MergedRegion, StyleId, Workbook};

#[test]
fn dark_mode_still_generates_light_paper_vector_html_with_page_breaks_fit_columns_and_vietnamese_fonts() {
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

    let setup = DesktopPrintSetup {
        paper_size: DesktopPrintPaperSize::A4,
        orientation: DesktopPrintOrientation::Portrait,
        fit_mode: DesktopPrintFitMode::FitColumns,
        repeat_header_rows: 2,
        show_gridlines: true,
        show_headings: true,
        print_date_text: Some("25/12/2026".to_string()),
        ..DesktopPrintSetup::default()
    };

    // Explicitly pass `ActiveUiTheme::Dark`!
    let doc = generate_vector_print_document(
        &wb,
        "Báo cáo Tài chính 2026.xlsx",
        &setup,
        ActiveUiTheme::Dark,
    )
    .expect("vector print generation must succeed");

    // 15 cols × 120px = 1800px + 40px heading > A4 portrait width (~659px), so FitColumns scales < 1.0
    // and fits ALL 15 columns horizontally onto 1 column-page while paginating 120 rows vertically (> 1 page)!
    assert!(doc.scale_factor < 1.0 && doc.scale_factor > 0.2);
    assert!(
        doc.page_count >= 2,
        "120 rows must paginate across multiple vertical pages, got {}",
        doc.page_count
    );

    let html = &doc.html;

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

    // 3. Vietnamese font stack & line-height >= 1.45 (`GD1`)
    assert!(html.contains("'Inter','Be Vietnam Pro','Segoe UI'"));
    assert!(html.contains("line-height:1.45"));
    assert!(html.contains("font-variant-numeric:tabular-nums"));
    assert!(html.contains("Kế hoạch Quý 4 — ệộữẳ"));
    assert!(html.contains("Đơn vị: VNĐ — Nguyễn Đức Quý"));

    // 4. Repeated title rows (`data-print-row="0"` and `data-print-row="1"`) appear on EVERY page!
    let row0_occurrences = html.matches("data-print-row=\"0\"").count();
    let row1_occurrences = html.matches("data-print-row=\"1\"").count();
    assert_eq!(row0_occurrences, doc.page_count);
    assert_eq!(row1_occurrences, doc.page_count);
    // And merged header `colspan="3"` is preserved intact on every page!
    assert_eq!(html.matches("colspan=\"3\"").count(), doc.page_count);
}

#[test]
fn print_bridge_blocks_xss_in_sheet_names_cells_headers_and_fonts() {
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

    let setup = DesktopPrintSetup {
        orientation: DesktopPrintOrientation::Landscape,
        header_template: Some("&F — &A <script>hdr()</script>".to_string()),
        ..DesktopPrintSetup::default()
    };

    let doc = generate_vector_print_document(
        &wb,
        "Workbook\"><script>titleXss()</script>.xlsx",
        &setup,
        ActiveUiTheme::Dark,
    )
    .expect("print generation with hostile strings must succeed safely");

    assert!(doc.html.contains("@page{size:297mm 210mm;margin:0;}"));
    // ZERO executable `<script` or `<img` tags may exist anywhere in the generated HTML!
    let lower = doc.html.to_ascii_lowercase();
    assert!(
        !lower.contains("<script"),
        "XSS failure: unescaped <script tag found in print HTML:\n{}",
        doc.html
    );
    assert!(
        !lower.contains("<img"),
        "XSS failure: unescaped <img tag found in print HTML"
    );
    assert!(doc.html.contains("&lt;script&gt;alert(1)&lt;/script&gt;"));
}

#[test]
fn print_bridge_default_date_uses_real_current_local_date_not_hardcoded() {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Sheet1").unwrap();
    {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        sh.set_cell(r0, c0, CellValue::Number(1.0), None, StyleId::DEFAULT);
    }

    let setup = DesktopPrintSetup {
        header_template: Some("DATE=&D".to_string()),
        print_date_text: None,
        ..DesktopPrintSetup::default()
    };

    let doc = generate_vector_print_document(&wb, "Test.xlsx", &setup, ActiveUiTheme::Light)
        .expect("print generation with default date must succeed");

    let marker = "DATE=";
    let start = doc
        .html
        .find(marker)
        .expect("header template &D must expand into HTML")
        + marker.len();
    let date_slice = &doc.html[start..start + 10];
    assert_eq!(date_slice.len(), 10);
    assert_eq!(&date_slice[4..5], "-");
    assert_eq!(&date_slice[7..8], "-");
    let year: u32 = date_slice[0..4].parse().expect("valid YYYY");
    let month: u32 = date_slice[5..7].parse().expect("valid MM");
    let day: u32 = date_slice[8..10].parse().expect("valid DD");
    assert!(year >= 2024 && (1..=12).contains(&month) && (1..=31).contains(&day));

    #[cfg(windows)]
    {
        use windows::Win32::System::SystemInformation::GetLocalTime;
        let st = unsafe { GetLocalTime() };
        let expected = format!("{:04}-{:02}-{:02}", st.wYear, st.wMonth, st.wDay);
        assert_eq!(
            date_slice, expected,
            "default print date must match OS local date, not a hardcoded constant"
        );
    }
}
