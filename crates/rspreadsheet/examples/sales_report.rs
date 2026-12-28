//! Minimal headless sales report example using `rspreadsheet`.

use rspreadsheet::{
    BorderArea, BorderEdge, BorderStyle, HorizontalAlign, LocaleId, Spreadsheet, StylePatch,
};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut wb = Spreadsheet::with_locale(LocaleId::ViVn);
    wb.rename_sheet(0, "Doanh thu")?;

    wb.pause_recalc();
    wb.set_value_a1("A1", "Mã hàng")?;
    wb.set_value_a1("B1", "Số lượng")?;
    wb.set_value_a1("C1", "Đơn giá")?;
    wb.set_value_a1("D1", "Thành tiền")?;

    let rows = [("SP-01", 10.0, 125_000.0), ("SP-02", 4.0, 350_000.0)];
    for (idx, (sku, qty, price)) in rows.iter().enumerate() {
        let r = (idx as u32) + 2;
        wb.set_value_a1(&format!("A{r}"), *sku)?;
        wb.set_value_a1(&format!("B{r}"), *qty)?;
        wb.set_value_a1(&format!("C{r}"), *price)?;
        wb.set_formula_a1(&format!("D{r}"), &format!("=B{r}*C{r}"))?;
    }
    wb.set_value_a1("A4", "Tổng cộng")?;
    wb.set_formula_a1("D4", "=SUM(D2:D3)")?;
    wb.resume_recalc();

    let header = StylePatch::new()
        .with_bold(true)
        .with_fg_hex("#FFFFFF")?
        .with_bg_hex("#1F4E79")?
        .with_h_align(HorizontalAlign::Center);
    wb.set_range_style_a1("A1:D1", &header)?;

    let money = StylePatch::new().with_number_format_preset("currency", LocaleId::ViVn);
    wb.set_range_style_a1("C2:D4", &money)?;
    wb.set_range_border_a1(
        "A1:D4",
        BorderArea::All,
        BorderEdge::new(BorderStyle::Thin, Some(0xFF44_4444)),
    )?;

    let bytes = wb.to_xlsx_bytes()?;
    let reloaded = Spreadsheet::from_xlsx_bytes(&bytes)?;
    println!(
        "Total: {} ({} bytes)",
        reloaded.get_formatted_a1("'Doanh thu'!D4")?,
        bytes.len()
    );
    Ok(())
}
