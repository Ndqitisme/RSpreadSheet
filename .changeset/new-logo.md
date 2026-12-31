---
"rspreadsheet": patch
"@rspreadsheet/theme": patch
---

New logo: a white slab "R" over a slanted sheet that turns into a flying arrow, on a transparent background. `BRAND_LOGO_SVG` holds the new drawing (its `viewBox` is now `0 0 1024 1024`), `BRAND_LOGO_SMALL_SVG` is a version with a larger "R", and `renderBrandLogoSvg` picks it for sizes below 32px. The desktop app's icons, top bar and About dialog, the WinForms page and the examples show it too.
