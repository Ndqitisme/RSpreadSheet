---
"@rspreadsheet/core": minor
"@rspreadsheet/embed": minor
"@rspreadsheet/wasm": minor
---

### Text in alphabetical order
- `SORT`, `SORTBY`, `GROUPBY`, `PIVOTBY`, `<` and `>`, and approximate lookups put accented letters where a dictionary has them, as Excel does: `Áo` before `Bát`, `Đinh` before `Gạo`. They used to come after `z`.
- A range that a formula fills has one outline instead of one around every cell.
