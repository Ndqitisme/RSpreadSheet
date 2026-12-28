---
"@rspreadsheet/wasm": patch
"@rspreadsheet/wasm-xls": patch
"@rspreadsheet/core": patch
"@rspreadsheet/react": patch
"@rspreadsheet/viewer": patch
"@rspreadsheet/embed": patch
"@rspreadsheet/collab": minor
"@rspreadsheet/server": minor
---

### External workbooks, collaboration and saving
- Formulas that read other workbooks use the values cached in the file. A value that cannot be refreshed is kept and marked as outdated.
- Collaboration rooms carry the parts of the `.xlsx` file the editor does not edit (images, tables, protection, external links). Rooms and clients must run the same version: older clients cannot read the new messages.
- A room opens when one attached part is larger than a message. The room keeps that part when it saves the file.
- The server keeps the saved results of functions it does not support, such as add-in functions, instead of writing `#NAME?`.
- Filling or pasting a formula with a reference moved off the sheet gives `#REF!` instead of the value of the source cell.
