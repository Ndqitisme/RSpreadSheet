# rspreadsheet

## 0.1.5

### Patch Changes

- `Ctrl+S` in a web page raises `rs-save-request`. A page that saves the file itself calls `preventDefault()` on it; otherwise the workbook is exported as `.xlsx`.
- The `ribbonBar` property of `<r-spreadsheet>` sets the order of the ribbon's tab row and adds buttons of the page to it.
- Opening and editing workbooks with many formulas, merged cells, defined names, conditional formats, subtotals or spilled arrays no longer slows down with the square of their number.
- In a low container the ribbon is no longer covered by the formula bar.

## 0.1.3

### Patch Changes

- LAN Share is hidden by default. Turn it on with `isShareLan: true` in `RSpreadsheetEditor.init`, the `isShareLan` prop of `<RSpreadsheet />`, or the `is-share-lan` attribute of `<r-spreadsheet>`; the Ribbon button and the File menu entry then appear, also together with `hide-app-actions`. The single-`<script>` editor now includes the LAN client, loaded only when the user connects.
- Files of up to 512 MiB open, four times the previous limit of 128 MiB. Loading grows the WebAssembly memory in larger steps, and cells and strings written with a namespace prefix, as the Open XML SDK writes them, take the fast path: a 361 MiB workbook of 951,774 rows loads about three times faster.
- Save, Export XLSX and Export CSV download the file when the page does not handle `rs-export`. A page that saves the file itself calls `preventDefault()` on the event, or uses `onExport` in React.
- The examples in the number format list match what the cell shows, in all 32 languages. Hide Sheet, Clear Column Filter and Ungroup are disabled when there is nothing to act on. Menus and dialogs scrolled past their end no longer move the page.

## 0.1.2

### Patch Changes

- Add 32 world languages (including Vietnamese `vi-VN`, English `en-US`, Simplified/Traditional Chinese, Japanese, Korean, European, South/Southeast Asian, and RTL Arabic/Hebrew/Persian/Urdu) with automatic initial locale detection: explicit `locale` on init wins, otherwise web detects browser language (`navigator.languages` / `navigator.language`) and Desktop detects OS language (`GetUserDefaultLocaleName` / `GetUserDefaultUILanguage`), falling back to `en-US`. Reorder the Ribbon right cluster to place the searchable globe language switcher (`[Globe + Current Language]`) left of `[Share]` and move the Ribbon collapse toggle (`^`) to the far right, with lazy per-locale packs keeping startup bundle size within budget.
- 2fe2d77: New logo: a white slab "R" over a slanted sheet that turns into a flying arrow, on a transparent background. `BRAND_LOGO_SVG` holds the new drawing (its `viewBox` is now `0 0 1024 1024`), `BRAND_LOGO_SMALL_SVG` is a version with a larger "R", and `renderBrandLogoSvg` picks it for sizes below 32px. The desktop app's icons, top bar and About dialog, the WinForms page and the examples show it too.

## 0.1.1

Released together with `@rspreadsheet/*` 0.1.1, without changes.

## 0.1.0

### Minor Changes

- 91e094e: Add `rspreadsheet`, one package with the editor, the React component, the viewer, and the headless SDK, and no dependencies.
