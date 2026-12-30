---
"@rspreadsheet/wasm": minor
"@rspreadsheet/viewer": minor
---

### Function results checked against Excel
- Every built-in function now has reference cases from outside the code base (`crates/rspreadsheet-calc/tests/conformance`); `docs/FUNCTION_ACCURACY.md` lists the result for each one.
- Statistical, financial and engineering functions spill when they are given an array or a range.
- `COUNTIF`/`SUMIF` criteria, `AGGREGATE`, `SUBTOTAL` on filtered tables, `INDIRECT` with R1C1 text, `XLOOKUP`/`XMATCH` on mixed data, `WORKDAY.INTL` weekend codes, `DATEDIF`, `COMPLEX` and `TEXT` follow Excel in more cases.
- `General` shows at most 11 characters, as in Excel (`31.66666667`).
- Text dates and numbers in formulas follow the workbook language: `"3/4/2026"` is 3 April in `vi-VN` and March 4 in `en-US`.
- In `GROUPBY` and `PIVOTBY`, and in the pivot table dialog that uses them, the total row of a group shows the key and an empty second column, and the last row reads `Grand Total` (`Tổng Cuối` in `vi-VN`).
