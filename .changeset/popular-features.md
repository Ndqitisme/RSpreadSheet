---
"@rspreadsheet/core": minor
"@rspreadsheet/embed": minor
---

### Dialogs load when they are first used
- **Startup:** Column Stats, Data Cleanup, Text to Columns, Filter Views, Goal Seek, Subtotal and Pivot Table are in a file of their own, about 33 KB less for the embedded editor to load at the start.
- **Embed:** copy the new `rspreadsheet-editor-extras.<hash>.js` along with the other files. `setExtrasLoader` tells `@rspreadsheet/core` where the file is on a page without a bundler.
