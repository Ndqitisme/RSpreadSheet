---
"@rspreadsheet/theme": minor
"@rspreadsheet/core": minor
"@rspreadsheet/react": patch
"@rspreadsheet/viewer": patch
"@rspreadsheet/embed": patch
---

### A new layout for the editor, the desktop start screen and the viewer
- **Category rail:** when the element is at least 1,100 px wide and 560 px high, File, the six command categories and the everyday tools stand in a dark rail on the left. Smaller hosts keep them in a bar on top, and `ribbon="top"` keeps the bar at every size. The up and down keys walk the categories too.
- **Command cards:** every group of commands is a card with its name along the foot, which screen readers announce as well.
- **One sheet:** the formula bar and the grid are one card. Sheet tabs are pills, the selection's figures stand together, and dialogs, menus and side panels share one shape.
- **Desktop:** the title bar continues the frame, and the start screen leads with "Blank workbook" and "Open", then the templates, with recent files beside them.
- New tokens: `--rs-frame`, `--rs-on-frame`, `--rs-on-frame-strong`, `--rs-frame-mark`, `--rs-frame-hover`, `--rs-frame-active`, `--rs-radius-card`. Radii are now 7, 10, 12 and 16 px, and the light page background is `#EAF0F5`.
- The embed editor packs its text tables more tightly, so it starts with less than before.
