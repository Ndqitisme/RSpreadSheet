---
"@rspreadsheet/wasm": minor
"@rspreadsheet/embed": patch
---

Recalculating a whole workbook takes about half the time, and inserting or deleting rows and columns no longer recalculates formulas that only read single cells. A formula typed into a General cell brings a number format, as in Excel: `=TODAY()` shows a date, and `=A1+7` or `=SUM(A1:A9)` follow the cells they read. Ctrl+Shift+Enter formulas fill their whole area, with `#N/A` where the result is too short. `PERMUT` with huge arguments no longer freezes, and `COMBIN`, `COMBINA`, `MULTINOMIAL`, `GAMMA`, `RANK`, `DATE`, `CHOOSE`, `ADDRESS`, `MATCH`, `SEQUENCE`, `RANDARRAY` and `NUMBERVALUE` follow Excel in more cases, as does `@` inside functions that need a reference.
