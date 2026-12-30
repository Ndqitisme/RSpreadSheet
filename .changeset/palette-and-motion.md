---
"@rspreadsheet/theme": minor
"@rspreadsheet/core": minor
"@rspreadsheet/react": patch
"@rspreadsheet/viewer": patch
"@rspreadsheet/embed": patch
---

### One colour family and motion that follows the work
- **Palette:** light and dark take every grey from the hue of one petrol-blue accent, the complement of the logo's rust. New tokens: `--rs-ember`, `--rs-desk`, `--rs-scrim`, `--rs-duration-glide`, `--rs-duration-dialog-out`, `--rs-ease-pop`. Hosts that override `--rs-*` tokens or pass theme overrides keep their colours.
- **Motion:** the ribbon and sheet tab line, the row under the pointer in a menu and the chosen suggestion slide to their new place; popups and dialogs fade out; a fill shows where it landed. Typing, selecting and scrolling stay without animation, and `prefers-reduced-motion` leaves only short fades.
- **Suggestions:** the arrow keys keep the chosen function in view while typing in the formula bar, as they already did in a cell.
