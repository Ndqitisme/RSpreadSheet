//! Paper of a PDF export: the size chosen in the print dialog, or the one stored in the worksheet.

use rspreadsheet_desktop::print_bridge::{DesktopPrintOrientation, DesktopPrintSetup};
use rspreadsheet_model::{PaperSize, Workbook};

#[test]
fn pdf_paper_follows_the_dialog_and_falls_back_to_the_custom_size_of_the_sheet() {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("B5").unwrap();
    let sheet = wb.sheet_mut(sid).unwrap();
    sheet.page_setup.paper_size = PaperSize::CustomMm {
        width_mm: 182.0,
        height_mm: 257.0,
    };
    let sheet = &*sheet;
    let setup = |json: &str| serde_json::from_str::<DesktopPrintSetup>(json).unwrap();

    // As the dialog sends it, with fields that only the page layout reads.
    let legal = setup(r#"{"paperSize":"Legal","orientation":"landscape","fitMode":"actual","scalePercent":90}"#);
    assert_eq!(legal.orientation, DesktopPrintOrientation::Landscape);
    let (w, h) = legal.base_paper_mm_for_sheet(Some(sheet));
    assert!((w - 215.9).abs() < 0.01 && (h - 355.6).abs() < 0.01, "{w} x {h}");

    assert_eq!(setup(r#"{"paperSize":"Custom"}"#).base_paper_mm_for_sheet(Some(sheet)), (182.0, 257.0));
    assert_eq!(setup(r#"{"preserveSheetPaperSize":true}"#).base_paper_mm_for_sheet(Some(sheet)), (182.0, 257.0));
    assert_eq!(
        setup(r#"{"paperSize":"Custom","customPaperMm":[100,150]}"#).base_paper_mm_for_sheet(Some(sheet)),
        (100.0, 150.0)
    );
}
