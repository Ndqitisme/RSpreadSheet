"""Integration tests for the zero-dependency Python ctypes RSpreadsheet SDK."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

PYTHON_BINDING_ROOT = Path(__file__).resolve().parent.parent
if str(PYTHON_BINDING_ROOT) not in sys.path:
    sys.path.insert(0, str(PYTHON_BINDING_ROOT))

from rspreadsheet import CellError, SpreadsheetError, Workbook


class WorkbookTests(unittest.TestCase):
    def test_sheet_indexing_typed_values_and_formulas(self) -> None:
        with Workbook(locale="vi-VN") as wb:
            ws = wb["Sheet1"]
            ws["A1"] = 1_250_000
            ws["A2"] = 750_000.5
            ws["A3"] = "=SUM(A1:A2)"
            ws["B1"] = "0518431563"
            ws["B2"] = True
            ws["B3"] = None

            self.assertEqual(ws["A1"], 1_250_000.0)
            self.assertEqual(ws["A3"], 2_000_000.5)
            self.assertEqual(ws.formatted("A3"), "2000000,5")
            self.assertEqual(ws.formula("A3"), "=SUM(A1:A2)")
            self.assertEqual(ws["B1"], "0518431563")
            self.assertIs(ws["B2"], True)
            self.assertIsNone(ws["B3"])
            self.assertIsNone(ws.formula("B1"))

    def test_unicode_sheet_names_styles_borders_and_xlsx_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "bao-cao.xlsx"

            with Workbook(locale="vi-VN") as wb:
                idx = wb.add_sheet("Báo cáo quý 1")
                self.assertEqual(idx, 1)
                self.assertEqual(wb.sheet_names, ["Sheet1", "Báo cáo quý 1"])

                ws = wb["Báo cáo quý 1"]
                ws["A1"] = "Sản phẩm"
                ws["B1"] = "Doanh thu"
                ws["A2"] = "Phần mềm ERP"
                ws["B2"] = 15_000_000
                ws["A3"] = "Dịch vụ triển khai"
                ws["B3"] = 5_000_000
                ws["A4"] = "Tổng cộng"
                ws["B4"] = "=SUM(B2:B3)"

                ws.set_style("A1:B1", {"bold": True, "bgColor": "#1F4E79", "fgColor": "#FFFFFF"})
                ws.set_style("B2:B4", {"numberFormatPreset": "currency"})
                ws.set_border("A1:B4", area="all", line_style="thin", color="#333333")

                self.assertEqual(ws["B4"], 20_000_000.0)
                self.assertEqual(ws.formatted("B4"), "20.000.000 ₫")
                wb.save_xlsx(out_path)
                xlsx_bytes = wb.to_xlsx_bytes()

            with Workbook.open(out_path, locale="vi-VN", recalculate=False) as reopened:
                self.assertEqual(reopened.sheet_names, ["Sheet1", "Báo cáo quý 1"])
                self.assertEqual(reopened["Báo cáo quý 1"]["B4"], 20_000_000.0)
                self.assertEqual(reopened["Báo cáo quý 1"].formatted("B4"), "20.000.000 ₫")
                self.assertGreaterEqual(reopened.evaluate(), 1)

            with Workbook.from_xlsx_bytes(xlsx_bytes, locale="en-US", recalculate=True) as from_mem:
                csv_bytes = from_mem.to_csv_bytes(1, delimiter=",", utf8_bom=True)
                self.assertTrue(csv_bytes.startswith(b"\xef\xbb\xbf"))
                self.assertIn("Phần mềm ERP".encode("utf-8"), csv_bytes)

    def test_paused_recalc_batch_and_xlookup(self) -> None:
        with Workbook(locale="en-US") as wb:
            with wb.paused_recalc():
                for row in range(1, 501):
                    wb.set_text(f"Sheet1!A{row}", f"SKU-{row:04d}")
                    wb.set_number(f"Sheet1!B{row}", float(row * 10))
                wb.set_formula("Sheet1!C1", '=XLOOKUP("SKU-0250",A1:A500,B1:B500)')
                wb.set_formula("Sheet1!C2", "=SUM(B1:B500)")

            self.assertEqual(wb.get_value("Sheet1!C1"), 2500.0)
            self.assertEqual(wb.get_value("Sheet1!C2"), 500 * 501 * 5.0)

    def test_errors_diagnostics_and_close_idempotency(self) -> None:
        wb = Workbook(locale="en-US")
        wb.set_formula("Sheet1!A1", "=1/0")
        val = wb.get_value("Sheet1!A1")
        self.assertEqual(val, CellError("#DIV/0!"))

        errors = wb.find_errors()
        self.assertEqual(len(errors), 1)
        self.assertEqual(errors[0]["error_code"], "#DIV/0!")

        warnings = wb.save_warnings()
        self.assertEqual(warnings["control_count"], 0)
        summary = wb.summary()
        self.assertEqual(summary["total_error_cells"], 1)

        with self.assertRaises(SpreadsheetError):
            wb.delete_sheet(0)

        wb.close()
        wb.close()
        with self.assertRaises(SpreadsheetError):
            _ = wb.sheet_names

    def test_invalid_inputs_raise_spreadsheet_error(self) -> None:
        with self.assertRaises(SpreadsheetError):
            Workbook(locale="invalid-locale")

        with self.assertRaises(SpreadsheetError):
            Workbook.from_xlsx_bytes(b"")

        with Workbook(locale="en-US") as wb:
            with self.assertRaises(SpreadsheetError):
                wb.get_value("Sheet1!INVALID")
            with self.assertRaises(KeyError):
                _ = wb["NonExistentSheet"]
            with self.assertRaises(TypeError):
                _ = wb[True]
            with self.assertRaises(ValueError):
                wb["Sheet1"]["A1"] = "before\x00after"

            # Failed write must not poison subsequent read calls or error messages.
            with self.assertRaises(SpreadsheetError):
                wb.delete_sheet(0)
            self.assertIsNone(wb.get_formula("Sheet1!A1"))
            with self.assertRaisesRegex(SpreadsheetError, "invalid A1 address"):
                wb.get_value("Sheet1!BAD_CELL_REF")

        # Strict from_xlsx_bytes rejects non-XLSX payloads; from_bytes supports CSV auto-detect.
        with self.assertRaises(SpreadsheetError):
            Workbook.from_xlsx_bytes(b"this is not an xlsx file")
        with Workbook.from_bytes(b"col1,col2\n10,20\n", locale="en-US") as csv_wb:
            self.assertEqual(csv_wb["Sheet1"]["B2"], 20.0)


if __name__ == "__main__":
    unittest.main()
