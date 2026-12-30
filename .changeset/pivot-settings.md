---
"@rspreadsheet/core": minor
"@rspreadsheet/embed": minor
"@rspreadsheet/wasm": minor
---

### Pivot tables that can be changed
- **Pivot Table:** up to three row and two column fields, several values with their own summary, parts of a total, dates by day, month, quarter or year, filters, sorting, subtotals and the highest or lowest groups, with a preview.
- **Edit Pivot Table:** the settings are read back from the formula, also after `.xlsx` or in a shared workbook, and changed in place.
- **Engine:** `WorkbookEngine` has `evaluate`, `tables`, `formula_area` and `format_number`, all read-only.
