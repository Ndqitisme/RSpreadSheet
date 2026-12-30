---
"@rspreadsheet/wasm": minor
"@rspreadsheet/embed": patch
---

Large workbooks respond faster, with the same results. Lookups, running totals, `COUNTIF`/`SUMIFS` and `RANK` over a long column share one index of it, inserting or deleting rows and columns leaves unaffected formulas alone, and `.xlsx` files open and save about 2.5 times faster. The engine download grows by 18% (gzip), and files saved in the browser by 1 to 2%. A circular reference through a cell that a lookup or conditional sum does not look at now stays `#CALC!` after an edit.
