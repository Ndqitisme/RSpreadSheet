---
"@rspreadsheet/core": minor
"@rspreadsheet/wasm": minor
---

### Row and column groups
- **Buttons:** sheets with groups show brackets, `+`/`−` buttons and level buttons beside the headers, also for groups made by Subtotal.
- **Commands:** Group, Ungroup, Clear Outline, Show Detail and Hide Detail in the Data menu and the header menus; Shift+Alt+Right and Shift+Alt+Left.
- **Files:** `collapsed`, `outlineLevelRow`, `outlineLevelCol` and `<outlinePr>` are read and saved.
- **Other edits:** a row inserted inside a group belongs to it, and a second Subtotal goes one level deeper instead of flattening the first.
