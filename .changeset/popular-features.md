---
"@rspreadsheet/core": minor
"@rspreadsheet/embed": minor
---

### Dialogs load when they are first used
- **Startup:** the dialogs of Print Preview, formatting rules, Name Manager, Column Stats, Data Cleanup, Text to Columns, filter conditions, Filter Views, Goal Seek, Subtotal and Pivot Table are in a file of their own. The embedded editor starts no heavier than before, charts and row groups included.
- **Embed:** copy the new `rspreadsheet-editor-extras.<hash>.js` along with the other files. `setExtrasLoader` tells `@rspreadsheet/core` where the file is on a page without a bundler.
- **`openPrintPreview()`** returns before the dialog is there the first time it is used.
