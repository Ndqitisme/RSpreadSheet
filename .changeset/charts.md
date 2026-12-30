---
"@rspreadsheet/wasm": minor
"@rspreadsheet/core": minor
"@rspreadsheet/viewer": minor
"@rspreadsheet/embed": minor
"@rspreadsheet/server": patch
---

### Charts are drawn from the cells, and can be made and edited
- **Opened files:** column, bar, line, area, pie, doughnut, scatter and combined charts are drawn from the current values, on the sheet, on paper and in the viewer. Radar, bubble, stock, surface and the newer Excel kinds keep their placeholder.
- **References:** charts follow inserted and deleted rows and columns and renamed sheets, on screen and in the saved file. A chart nobody touched is saved byte for byte.
- **New charts:** `Alt+F1`, or Chart on the Insert tab, which asks for the kind, range, titles, legend and labels and shows the result. A double click on a chart opens the same dialog. All of it can be undone and is saved as an Excel chart.
- **Viewer and embed:** copy the new `rspreadsheet-charts.js` (`rspreadsheet-charts.<hash>.js` in the embed) along with the other files; it is loaded only for files with charts. `chartsUrl` tells the viewer where it is.
