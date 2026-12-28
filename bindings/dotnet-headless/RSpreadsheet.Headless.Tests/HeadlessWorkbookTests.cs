using System.Text;
using Xunit;

namespace RSpreadsheet.Headless.Tests;

public sealed class HeadlessWorkbookTests
{
    [Fact]
    public void TypedValuesFormulasAndVietnameseFormattingWork()
    {
        using HeadlessWorkbook wb = HeadlessWorkbook.Create("vi-VN");
        wb.SetNumber("Sheet1!A1", 1_500_000);
        wb.SetNumber("Sheet1!A2", 2_250_000);
        wb.SetFormula("Sheet1!A3", "=SUM(A1:A2)");
        wb.SetText("Sheet1!B1", "0518431563");
        wb.SetBool("Sheet1!B2", true);

        wb.SetRangeStyle("Sheet1!A1:A3", new StylePatch { Bold = true, NumberFormatPreset = "currency" });
        wb.SetRangeBorder("Sheet1!A1:B3", BorderArea.Outer, BorderLineStyle.Thin, "#1F4E79");

        Assert.Equal(CellValueKind.Number, wb.GetValue("Sheet1!A3").Kind);
        Assert.Equal(3_750_000.0, wb.GetValue("Sheet1!A3").NumberValue);
        Assert.Equal("3.750.000 ₫", wb.GetFormatted("Sheet1!A3"));
        Assert.Equal("=SUM(A1:A2)", wb.GetFormula("Sheet1!A3"));
        Assert.Equal("0518431563", wb.GetValue("Sheet1!B1").TextValue);
        Assert.Equal(true, wb.GetValue("Sheet1!B2").BoolValue);
        Assert.Null(wb.GetFormula("Sheet1!B1"));
    }

    [Fact]
    public void PausedRecalcBatchEvaluatesXlookupAndSum()
    {
        using HeadlessWorkbook wb = HeadlessWorkbook.Create("en-US");
        wb.PauseRecalc();
        for (int r = 1; r <= 400; r++)
        {
            wb.SetText($"Sheet1!A{r}", $"ITEM-{r:D4}");
            wb.SetNumber($"Sheet1!B{r}", r * 5.0);
        }
        wb.SetFormula("Sheet1!C1", "=XLOOKUP(\"ITEM-0200\",A1:A400,B1:B400)");
        wb.SetFormula("Sheet1!C2", "=SUM(B1:B400)");

        int evaluated = wb.ResumeRecalc();
        Assert.True(evaluated >= 2);
        Assert.Equal(1000.0, wb.GetValue("Sheet1!C1").NumberValue);
        Assert.Equal(400 * 401 * 2.5, wb.GetValue("Sheet1!C2").NumberValue);
    }

    [Fact]
    public void XlsxAndCsvRoundTripPreservesUnicodeSheetsAndStyles()
    {
        string tempPath = Path.Combine(Path.GetTempPath(), $"rspreadsheet_net_{Guid.NewGuid():N}.xlsx");
        try
        {
            byte[] memBytes;
            using (HeadlessWorkbook wb = HeadlessWorkbook.Create("vi-VN"))
            {
                int idx = wb.AddSheet("Tổng hợp");
                Assert.Equal(1, idx);
                Assert.Equal(["Sheet1", "Tổng hợp"], wb.SheetNames);

                wb.SetText("'Tổng hợp'!A1", "Hạng mục");
                wb.SetText("'Tổng hợp'!B1", "Giá trị");
                wb.SetText("'Tổng hợp'!A2", "Bản quyền");
                wb.SetNumber("'Tổng hợp'!B2", 12_000_000);
                wb.SetFormula("'Tổng hợp'!B3", "=B2*1.1");
                wb.SetRangeStyle("'Tổng hợp'!B2:B3", new StylePatch { NumberFormat = "#,##0" });

                wb.SaveXlsx(tempPath);
                memBytes = wb.ToXlsxBytes();
            }

            using (HeadlessWorkbook fromFile = HeadlessWorkbook.Open(tempPath, "vi-VN", recalculate: false))
            {
                Assert.Equal(["Sheet1", "Tổng hợp"], fromFile.SheetNames);
                Assert.Equal("13.200.000", fromFile.GetFormatted("'Tổng hợp'!B3"));
            }

            using (HeadlessWorkbook fromMem = HeadlessWorkbook.FromXlsxBytes(memBytes, "vi-VN", recalculate: true))
            {
                byte[] csv = fromMem.ToCsvBytes(1, (byte)',', utf8Bom: true);
                string csvText = Encoding.UTF8.GetString(csv);
                Assert.Contains("Bản quyền", csvText);
            }
        }
        finally
        {
            if (File.Exists(tempPath))
            {
                File.Delete(tempPath);
            }
        }
    }

    [Fact]
    public void ErrorsWarningsAndDisposeAreHandledCleanly()
    {
        HeadlessWorkbook wb = HeadlessWorkbook.Create("en-US");
        wb.SetFormula("Sheet1!A1", "=1/0");

        CellValue val = wb.GetValue("Sheet1!A1");
        Assert.Equal(CellValueKind.Error, val.Kind);
        Assert.Equal("#DIV/0!", val.ErrorCode);

        IReadOnlyList<CellErrorInfo> errors = wb.FindErrors();
        Assert.Single(errors);
        Assert.Equal("#DIV/0!", errors[0].ErrorCode);

        SaveWarnings warnings = wb.GetSaveWarnings();
        Assert.False(warnings.HasWarnings);
        Assert.Contains("\"total_error_cells\":1", wb.GetSummaryJson());

        Assert.Throws<SpreadsheetException>(() => wb.DeleteSheet(0));
        Assert.Null(wb.GetFormula("Sheet1!A2"));
        SpreadsheetException badAddrEx = Assert.Throws<SpreadsheetException>(() => wb.GetValue("Sheet1!BAD_ADDR"));
        Assert.Contains("invalid A1 address", badAddrEx.Message);

        Assert.Throws<ArgumentException>(() => wb.SetText("Sheet1!A2", "abc\0def"));
        Assert.Throws<SpreadsheetException>(() => HeadlessWorkbook.Create("bad-locale"));
        Assert.Throws<SpreadsheetException>(() => HeadlessWorkbook.FromXlsxBytes("this is not an xlsx file"u8));

        using (HeadlessWorkbook csvWb = HeadlessWorkbook.FromBytes("k,v\nA,42\n"u8, "en-US"))
        {
            Assert.Equal(42.0, csvWb.GetValue("Sheet1!B2").NumberValue);
        }

        wb.Dispose();
        wb.Dispose();
        Assert.Throws<ObjectDisposedException>(() => _ = wb.SheetNames);
    }

    [Fact]
    public void WithPausedRecalcEvaluatesOnceAndResumesAfterException()
    {
        using HeadlessWorkbook wb = HeadlessWorkbook.Create("en-US");
        int evaluated = wb.WithPausedRecalc(w =>
        {
            w.SetNumber("Sheet1!A1", 10);
            w.SetNumber("Sheet1!A2", 20);
            w.SetFormula("Sheet1!A3", "=SUM(A1:A2)");
        });
        Assert.Equal(1, evaluated);
        Assert.Equal(30.0, wb.GetValue("Sheet1!A3").NumberValue);

        Assert.Throws<InvalidOperationException>(() =>
            wb.WithPausedRecalc(w =>
            {
                w.SetNumber("Sheet1!A1", 50);
                throw new InvalidOperationException("abort batch");
            }));

        Assert.Equal(70.0, wb.GetValue("Sheet1!A3").NumberValue);
        wb.SetNumber("Sheet1!A2", 30);
        Assert.Equal(80.0, wb.GetValue("Sheet1!A3").NumberValue);
    }
}
