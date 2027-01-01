# RSpreadsheet Help

Help for RSpreadsheet 0.1.5: how to work in a spreadsheet, and how to put one in a web page or an application. All names of buttons and menus are those of the English interface.

**Use the spreadsheet**

1. [Get started](#1-get-started)
2. [The window](#2-the-window)
3. [Enter and edit data](#3-enter-and-edit-data)
4. [Format cells](#4-format-cells)
5. [Rows, columns and sheets](#5-rows-columns-and-sheets)
6. [Formulas](#6-formulas)
7. [Sort, filter and clean data](#7-sort-filter-and-clean-data)
8. [Pivot tables](#8-pivot-tables)
9. [Charts](#9-charts)
10. [Print and PDF](#10-print-and-pdf)
11. [Work together on a local network](#11-work-together-on-a-local-network)
12. [Files](#12-files)
13. [Desktop application](#13-desktop-application)
14. [Phones and tablets](#14-phones-and-tablets)
15. [Keyboard shortcuts](#15-keyboard-shortcuts)

**Add it to your software**

16. [Choose a package](#16-choose-a-package)
17. [Web page without a build step](#17-web-page-without-a-build-step)
18. [Web Component and React](#18-web-component-and-react)
19. [Read-only viewer](#19-read-only-viewer)
20. [WinForms](#20-winforms)
21. [Without an interface: Node.js, command line, Python, .NET](#21-without-an-interface-nodejs-command-line-python-net)
22. [Collaboration server](#22-collaboration-server)

**Reference**

23. [Troubleshooting](#23-troubleshooting)
24. [Limits](#24-limits)
25. [Function reference](FUNCTIONS.md): all 506 functions with their arguments

---

## 1. Get started

| You want to | Use |
|---|---|
| Edit files on a Windows or Mac computer | The [desktop application](#13-desktop-application) from the [releases page](https://github.com/Ndqitisme/RSpreadSheet/releases) |
| Edit spreadsheets in your own web page | [`@rspreadsheet/embed`](#17-web-page-without-a-build-step) or [`rspreadsheet`](#18-web-component-and-react) |
| Show spreadsheets without editing | The [viewer](#19-read-only-viewer) |
| Read, calculate and write files in a script | The [SDK or the command line](#21-without-an-interface-nodejs-command-line-python-net) |

To open a file, choose **File**, then **Import CSV / XLS / XLSX** in the web editor, or press `Ctrl+O` in the desktop application. To keep your work, choose **File**, then **Export XLSX**, or press `Ctrl+S`.

On a Mac, press `⌘` where this page says `Ctrl`, and `⌥` where it says `Alt`.

## 2. The window

![The editor with an order list, totals by region and a chart](images/help-editor.png)

| Part | What it does |
|---|---|
| **Ribbon** | The commands, on the tabs Home, Insert, Page Layout, Formulas, Data and View. The arrow at the right end folds it; choosing a tab unfolds it. |
| **Name box** | Shows the address of the selection. Type an address such as `B2:G25` or a defined name, then press `Enter` to go there. |
| **Formula bar** | Shows what the active cell contains: the formula, not its result. |
| **Sheet tabs** | One for each sheet. Double-click to rename, drag to move, right-click for more. |
| **Status bar** | Count, sum, average, minimum and maximum of the selected cells, the view mode and the zoom. |
| **Globe** | The language of the interface: 32 languages. It also sets how numbers and dates are written and which character separates the arguments of a function. |
| **Moon** | Light or dark colors. Paper and PDF are always light. |

A page that embeds the editor can move, add or leave out buttons, so yours may look different.

## 3. Enter and edit data

**Enter.** Select a cell, type, then press `Enter` to move down or `Tab` to move right. `Esc` restores the previous content. `Alt+Enter` starts a new line in the cell.

**Edit.** Press `F2` or double-click the cell. Typing without `F2` replaces the content.

**Fill several cells.** Select the cells, type, then press `Ctrl+Enter`.

**Continue a series.** Drag the small square at the lower right corner of the selection. Numbers and dates continue; formulas adapt their references. **Home › Insert › Fill Series…** sets the step.

**Copy and move.** `Ctrl+C`, `Ctrl+X` and `Ctrl+V` also exchange cells with other programs. `Ctrl+Shift+V` pastes values only. Drag the border of a selection to move it; hold `Ctrl` to copy it.

**Paste Special** (`Ctrl+Alt+V`) pastes one part of the copied cells: formulas, values, formats, notes, validation or column widths. It can also add, subtract, multiply or divide the values already there, skip blanks, and swap rows with columns (**Transpose**).

**Undo.** `Ctrl+Z` undoes, `Ctrl+Y` repeats.

**Find and replace.** `Ctrl+F` finds, `Ctrl+H` also replaces. `Aa` matches upper and lower case, `[ab]` matches the entire cell.

**Notes, links, checkboxes.** `Shift+F2` adds a note, `Ctrl+K` a link to a page or to a place in the workbook. To follow a link, hold `Ctrl` and click it. **Insert › Checkbox** turns the selected cells into checkboxes, and `Space` changes them.

**Keep wrong values out.** **Data › Data Validation** limits what a cell accepts: a whole number, a decimal, a list, a date, a time, a text length or a formula. A list gives the cell a menu, opened with `Alt+↓`. **Error alert** sets what happens to other values: **Stop** refuses them, **Warning** asks first, **Information** accepts them with a message.

## 4. Format cells

The common formats are on the **Home** tab: font, size, bold, borders, fill and text color, alignment, wrapping, merging and number formats. `Ctrl+1` opens **Format Cells** with all of them and a field for your own number format.

| Format code | 1234.5 shows as |
|---|---|
| `#,##0.00` | 1,234.50 |
| `0` | 1235 |
| `0.0%` | 123450.0% |
| `#,##0 "pcs"` | 1,235 pcs |

- **Copy a format.** Choose **Format Painter**, then select the cells to change. Double-click it to change several places, and press `Esc` to stop.
- **Let the value decide.** **Home › Cond. Format › New Rule…** colors cells by value, text, date, duplicates, rank, average or a formula, or draws data bars, color scales and icon sets. **Manage Rules…** changes their order and range.
- **Clear.** **Home › Clear** removes everything, only the formats, or only the contents. `Delete` removes only the contents.

## 5. Rows, columns and sheets

- **Insert and delete.** Select whole rows or columns by their headers, then press `Ctrl++` or `Ctrl+-`. Formulas, charts and rules follow.
- **Size.** Drag the edge of a header, or double-click it to fit the content. **Home › Format** sets an exact size.
- **Hide.** `Ctrl+9` hides rows and `Ctrl+0` hides columns. Add `Shift` to show them again.
- **Freeze.** **Home › Freeze Panes** keeps the top row, the first column, or everything above and left of the active cell in view.
- **Group.** Select rows or columns, then **Data › Group**. The buttons in the margin fold and unfold the group, up to 7 levels.
- **Sheets.** `+` adds a sheet. Right-click a tab to rename, duplicate, color, hide or delete it. `Ctrl+Page Down` and `Ctrl+Page Up` change the sheet; in a browser that keeps these keys for itself, use `Alt`.

## 6. Formulas

A formula starts with `=`, for example `=E2*F2` or `=SUM(G2:G25)`. Results follow every change.

![Typing SUMIFS: the ranges are colored and the hint marks the current argument](images/help-formula.png)

While you type a formula:

- the list offers matching functions: `Tab` accepts one;
- the hint explains each argument and marks the current one;
- clicking or dragging over cells inserts their address, also from another sheet;
- `F4` changes `A1` to `$A$1`, `A$1` and `$A1`. Parts with `$` stay the same when the formula is copied.

| Task | Example |
|---|---|
| Add what meets a condition | `=SUMIFS(G2:G25,B2:B25,"North")` |
| Look up a value | `=XLOOKUP("SO-1003",A2:A25,G2:G25,"Not found")` |
| Choose by condition | `=IF(G2>50,"Large","Small")` |
| List the rows that match | `=FILTER(A2:G25,B2:B25="North")` |
| List each value once, in order | `=SORT(UNIQUE(B2:B25))` |
| Total for each group | `=GROUPBY(B2:B25,G2:G25,SUM)` |
| Name a step in a long formula | `=LET(net,SUM(G2:G25),net*1.1)` |
| Refer to a cell on another sheet | `='Price list'!B2` |
| Refer to a table column | `=SUM(Orders[Total])` |

**Results that fill several cells.** `FILTER`, `SORT`, `UNIQUE` and similar functions write their result into the cells below and to the right. Keep these cells empty, otherwise the formula shows `#SPILL!`.

**Names.** `Ctrl+F3` opens **Name Manager**, where a name such as `Rate` stands for a cell, a range or a value.

**Show formulas.** `` Ctrl+` `` shows the formulas in place of their results.

**Goal Seek.** **Formulas › Goal Seek** finds the input that gives a wanted result. Enter the formula cell, the value to reach and the cell to change.

**Column Stats.** **Data › Column Stats** counts the values of a column and lists the most frequent ones.

| Error | Meaning | What to do |
|---|---|---|
| `#DIV/0!` | Division by zero or by an empty cell | Check the divisor |
| `#N/A` | A lookup found nothing | Check the value, or set the "not found" argument |
| `#NAME?` | Unknown function or name | Check the spelling, and put text in quotation marks |
| `#NUM!` | A number out of the range of the function | Check the arguments |
| `#REF!` | The formula refers to deleted cells | Undo, or enter the reference again |
| `#SPILL!` | Cells needed for the result are not empty | Clear these cells |
| `#VALUE!` | Wrong kind of value, such as text in a sum | Check the cells the formula reads |
| `#CALC!` | The formula depends on itself, or its result is empty | Change the reference |

All functions and their arguments: [Function reference](FUNCTIONS.md).

## 7. Sort, filter and clean data

![The filter menu of the Region column](images/help-filter.png)

- **Sort.** Select the data, then **A → Z** or **Z → A**. **Custom Sort** sorts by several columns, by value or by color.
- **Filter.** Press `Ctrl+Shift+L`, then use the button in a column header. Choose values, or a condition under **Text Filters…**. Hidden rows stay in the file.
- **Filter Views.** A filter that only you see, for a workbook that several people have open.
- **Flash Fill** (`Ctrl+E`). Type one or two results next to the data, such as the first name of a full name. Flash Fill finds the rule, fills the rest and tells which cells to check.
- **Split Text.** Splits one column by a character or at fixed positions, with a preview.
- **Duplicates.** Removes rows that are the same in the chosen columns. The first one is kept.
- **Data Cleanup.** Finds extra spaces, numbers stored as text and similar problems, and corrects those you accept.
- **Subtotal.** Adds a total after each group. Sort by the group column first.

If there is data next to the selection, the dialog asks whether to include it. Include it when the rows belong together.

## 8. Pivot tables

![The pivot table dialog with a preview of the totals by region](images/help-pivot.png)

1. Select the data with its header row, then choose **Insert › Pivot Table**.
2. Choose the fields for **Rows**, **Columns** and **Values**. The preview follows.
3. Choose how to summarize: sum, count, average, maximum, minimum, product, median or distinct count, as a value or as a percentage.
4. Choose **Create**.

The pivot table is a formula (`GROUPBY` or `PIVOTBY`), so it follows the data without a refresh. To change it, select it, then **Home › Insert › Edit Pivot Table…**. Pivot tables made in other programs are kept in the file but cannot be changed here.

## 9. Charts

![The Insert Chart dialog with a live preview](images/help-chart.png)

Select the data with its titles, then press `Alt+F1` for a chart at once, or **Insert › Chart** to choose between column, bar, line, area, pie, doughnut, scatter and combined charts.

Drag a chart to move it and its corners to resize it. Double-click it to change its type, range, titles, legend or labels. `Delete` removes it. The chart follows the cells and is saved in the `.xlsx` file.

## 10. Print and PDF

Press `Ctrl+P`. In the web editor the browser prints, or saves a PDF if you choose that as the printer. The desktop application has its own preview and **Export Vector PDF…**.

- **Only a part.** Select it, then **Page Layout › Print Area › Set Print Area from Selection**.
- **Page breaks.** **View › Page Break Preview** shows the pages; drag the lines to move a break.
- **On one page.** In the print settings, fit all columns, all rows or the entire sheet on one page.
- **Repeat the header.** In the print settings, set the rows to repeat on each page.

## 11. Work together on a local network

Several people can edit one workbook at the same time, without an account or an internet service.

**From the desktop application**

1. Open the workbook, then choose **File › LAN Collaboration**.
2. Choose **Start LAN Share**. The dialog shows an address, a QR code and a 6-digit PIN.
3. Send the address and the PIN to your colleagues. They open the address in a browser; nothing is installed.
4. Choose **Stop Sharing & Save .xlsx** to finish.

Everyone sees the cursors of the others. Undo affects only your own changes. If two people change the same cell, the later change stays. Without a connection, edits are kept and sent when it returns.

To run a room all the time, use the [collaboration server](#22-collaboration-server).

## 12. Files

| Format | Open | Save |
|---|---|---|
| `.xlsx` | Yes | Yes |
| `.csv` | Yes | Yes, the active sheet |
| `.xls` | Yes | As `.xlsx` |

- **Kept when you save:** formulas, formats, merged cells, images, charts, pivot tables, sheet protection, links to other workbooks and macros. Macros never run.
- **Lost when you save:** form and ActiveX controls and embedded OLE objects. A warning lists them first. Choose **Save As** to keep the original file.
- **Formulas in a `.csv` file** open as text and are not calculated, which protects you from files of unknown origin. Save workbooks with formulas as `.xlsx`.
- **Files with a password** do not open. Remove the password first.

## 13. Desktop application

**Windows.** Download `RSpreadsheet.exe` from the [releases page](https://github.com/Ndqitisme/RSpreadSheet/releases) and start it. It needs no installation and no administrator rights. It uses the Microsoft Edge WebView2 Runtime, which is part of Windows 11 and current Windows 10.

**macOS 12 or later (beta).** Open the `.dmg` file and drag RSpreadsheet to Applications. macOS blocks the first start: open System Settings › Privacy & Security, then choose **Open Anyway**.

- Each file has its own tab. A dot marks unsaved changes.
- **Start screen:** recent files, a blank workbook and templates with ready formulas.
- **Recovery:** unsaved work is copied in the background. After a crash, choose **Restore** at the next start.
- **File types:** `RSpreadsheet.exe --register-files` offers RSpreadsheet for `.xlsx`, `.xls` and `.csv` in Windows, and `--unregister-files` takes it back.

| Option | Result |
|---|---|
| `RSpreadsheet.exe report.xlsx` | Opens the file |
| `--version`, `--help` | Shows the version or the options |
| `--check-env` | Shows the paths and the environment, for support |

## 14. Phones and tablets

In a place up to 640 px wide, the editor shows one row of buttons, the formula bar, the sheet and its tabs. The `A` button opens the ribbon.

| Gesture | Result |
|---|---|
| Tap | Select the cell |
| Tap the selected cell | Edit it |
| One finger | Scroll |
| Two fingers | Zoom |
| Hold | Open the menu |
| Drag the round handle | Extend the selection |

## 15. Keyboard shortcuts

**Move and select**

| Key | Result |
|---|---|
| Arrow keys | Next cell |
| `Ctrl` + arrow key | Edge of the data |
| `Shift` + arrow key | Extend the selection |
| `Ctrl+Home`, `Ctrl+End` | First cell, last used cell |
| `Home` | First column |
| `Page Down`, `Page Up` | Next, previous screen |
| `Ctrl+Page Down`, `Ctrl+Page Up` | Next, previous sheet (also with `Alt`) |
| `Ctrl+A` | The data around the cell; again: the entire sheet |
| `Ctrl+Space`, `Shift+Space` | Entire column, entire row |

**Edit**

| Key | Result |
|---|---|
| `F2` | Edit the cell |
| `Enter`, `Tab` | Accept and go down, right; with `Shift`: up, left |
| `Ctrl+Enter` | Enter the same in all selected cells |
| `Alt+Enter` | New line in the cell |
| `Esc` | Cancel |
| `Delete` | Clear the contents |
| `Ctrl+Z`, `Ctrl+Y` | Undo, redo |
| `Ctrl+C`, `Ctrl+X`, `Ctrl+V` | Copy, cut, paste |
| `Ctrl+Shift+V`, `Ctrl+Alt+V` | Paste values, Paste Special |
| `Ctrl+D`, `Ctrl+R` | Fill down, fill right |
| `Ctrl+E` | Flash Fill |
| `Ctrl+;`, `Ctrl+Shift+;` | Date of today, time of now |
| `Ctrl+F`, `Ctrl+H` | Find, replace |
| `Ctrl+K`, `Shift+F2` | Link, note |

**Format**

| Key | Result |
|---|---|
| `Ctrl+B`, `Ctrl+I`, `Ctrl+U`, `Ctrl+5` | Bold, italic, underline, strikethrough |
| `Ctrl+1` | Format Cells |
| `Ctrl+Shift+1`, `3`, `4`, `5` | Number, date, currency, percent |
| `` Ctrl+Shift+` `` | General format |

**Formulas, data and structure**

| Key | Result |
|---|---|
| `F4` | Fix or release a reference while editing |
| `Alt+=` | Sum |
| `` Ctrl+` `` | Show formulas |
| `Ctrl+F3` | Name Manager |
| `Ctrl+Shift+L` | Filter on or off |
| `Alt+↓` | Open the list or the filter menu of the cell |
| `Alt+F1` | Chart from the selection |
| `Ctrl++`, `Ctrl+-` | Insert, delete rows, columns or cells |
| `Ctrl+9`, `Ctrl+0` | Hide rows, columns; with `Shift`: show them |
| `Alt+Shift+→`, `Alt+Shift+←` | Group, ungroup |
| `Shift+F11` | New sheet |
| `Ctrl+S` | Save |
| `Ctrl+P` | Print |

**Desktop application only**

| Key | Result |
|---|---|
| `Ctrl+N`, `Ctrl+O`, `Ctrl+W` | New, open, close the tab |
| `Ctrl+Shift+S` | Save as |
| `Ctrl+Tab` | Next file |

In a web page, `Ctrl+S` saves the way the page has set up. If it has set up nothing, the browser downloads the workbook.

---

## 16. Choose a package

| Your project | Package |
|---|---|
| A page without a build step (jQuery, Vue 2, plain HTML) | `@rspreadsheet/embed` |
| Vite, webpack 5 or another bundler | `rspreadsheet` |
| React 18 or 19 | `rspreadsheet/react` |
| Only show files, smallest download | `rspreadsheet/viewer` or `@rspreadsheet/viewer` |
| Node.js without an interface | `rspreadsheet/sdk/node` |
| .NET desktop software | `RSpreadsheet.WinForms` |

The npm packages need nothing else at run time. Everything is served from your own server, and no data leaves it.

## 17. Web page without a build step

1. Run `npm pack @rspreadsheet/embed`, or download `rspreadsheet-embed.zip` from the [releases page](https://github.com/Ndqitisme/RSpreadSheet/releases).
2. Copy all files of the bundle into one directory of your web server, for example `/lib/rspreadsheet/`. In the npm package they are in `dist/`.
3. Add the editor to the page:

```html
<div id="editor" style="height: 640px"></div>
<script src="/lib/rspreadsheet/rspreadsheet-editor.iife.js"></script>
<script>
  const editor = RSpreadsheetEditor.init('#editor', {
    locale: 'en-US',
    ribbonBar: [
      'undo', 'redo', 'locale', 'tabs', 'collapse',
      { label: 'Save', icon: 'save', run: save },
    ],
    onSave: save,
  });
  editor.load('/files/report.xlsx');

  async function save() {
    const body = new FormData();
    body.append('file', await editor.saveBlob(), 'report.xlsx');
    const answer = await fetch('/files/upload', { method: 'POST', body });
    if (answer.ok) editor.markSaved();
  }
</script>
```

Plain HTTP is enough. The styles of the page and of the editor do not affect each other.

**Options of `init`**

| Option | Meaning | Default |
|---|---|---|
| `locale` | Language, such as `en-US`, `vi-VN`, `zh-CN` | Language of the browser |
| `theme` | `light`, `dark` or `auto` | `light` |
| `ribbonCollapsed` | Show only the tabs of the ribbon at first | `true` |
| `ribbonBar` | Order of the parts and buttons beside the tabs | `['undo', 'redo', 'tabs', 'locale', 'collapse']` |
| `isShareLan` | Show the command for a collaboration room | `false` |
| `onSave` | Called on `Ctrl+S` | Downloads the workbook |
| `onChange`, `onError` | Called after an edit, after an error | |
| `onSaveWarning`, `onSaveAs` | Called before content is lost on save, and for Save As | Built-in dialog |
| `baseUrl` | Directory of the other files of the bundle | Directory of the script |

**`ribbonBar`** lists the row from left to right. What comes before `'tabs'` is on the left, what comes after is on the right, and what is not listed is not shown.

| Entry | Shows |
|---|---|
| `'file'` | File menu |
| `'undo'`, `'redo'` | Undo, redo |
| `'tabs'` | The tabs and the search for commands |
| `'locale'`, `'theme'` | Language, light or dark colors |
| `'share'` | LAN collaboration |
| `'collapse'` | Fold or unfold the ribbon |
| `{ label, icon, run }` | Your button |
| `{ label, icon, menu: [{ label, icon, run }] }` | Your button with a menu |

If the editor is narrower than 1080 px, your buttons show only their icon, and the name appears when the pointer rests on them.

**Methods**

| Method | Purpose |
|---|---|
| `load(source)` | Opens a URL, `File`, `Blob`, `ArrayBuffer` or `Uint8Array` |
| `saveBlob()`, `saveBytes()` | Returns the workbook as `.xlsx` |
| `isDirty()`, `markSaved()` | Whether there are unsaved changes; call the second after saving |
| `setLocale(tag)`, `setTheme(name)` | Changes language or colors |
| `resize()` | Measures again after a hidden container is shown |
| `on(event, fn)`, `off(event, fn)` | `change`, `error`, `saveWarning` |
| `destroy()` | Frees the memory; call it before removing the container |

If the user cancels the warning before a save, `saveBlob()` is rejected and `RSpreadsheetEditor.isSaveCancelled(error)` is `true`.

A complete integration in Chinese, with Vue 2 and an ASP.NET server, is in [`packages/embed/README.zh-CN.md`](../packages/embed/README.zh-CN.md).

## 18. Web Component and React

```bash
npm install rspreadsheet
```

```html
<r-spreadsheet id="sheet" locale="en-US" style="display: block; height: 600px"></r-spreadsheet>
```

```js
import { WasmBackendAdapter } from 'rspreadsheet';
import 'rspreadsheet/tokens.css';

const backend = new WasmBackendAdapter({ localeId: 'en-US' });
await backend.init();
document.getElementById('sheet').backend = backend;

await backend.loadBytes(new Uint8Array(await file.arrayBuffer())); // .xlsx, .xls or .csv
backend.setCellInput(0, 0, 0, '=1+2'); // sheet, row and column count from 0
const bytes = await backend.saveXlsx();
```

React:

```tsx
import { useEffect, useState } from 'react';
import { WasmBackendAdapter } from 'rspreadsheet';
import { RSpreadsheet } from 'rspreadsheet/react';
import 'rspreadsheet/tokens.css';

export function Sheet() {
  const [backend, setBackend] = useState<WasmBackendAdapter>();

  useEffect(() => {
    const adapter = new WasmBackendAdapter({ localeId: 'en-US' });
    void adapter.init().then(() => setBackend(adapter));
    return () => adapter.dispose();
  }, []);

  return <RSpreadsheet backend={backend} locale="en-US" style={{ height: 600 }} />;
}
```

- The properties `ribbonBar` and `ribbonCollapsed` of the element work as in [section 17](#17-web-page-without-a-build-step).
- `Ctrl+S` raises `rs-save-request`. Call `preventDefault()` on it to save in the page; otherwise the workbook is exported.
- `readonly` blocks edits by the user. `viewer` also hides the ribbon and the formula bar.
- All attributes and events: [README › Usage](../README.md#usage). React properties and hooks: [`packages/react`](../packages/react).
- Your own functions, menu items and themes: [Plugin guide](PLUGIN_GUIDE.md) *(Vietnamese)*.

## 19. Read-only viewer

```html
<div id="preview" style="height: 600px"></div>
<script src="/lib/rspreadsheet/rspreadsheet-viewer.iife.js"></script>
<script>
  RSpreadsheetViewer.preview('#preview', '/files/report.xlsx', { locale: 'en-US' });
</script>
```

The viewer has selection, copy, search, zoom, sheet tabs, images and charts, and downloads less than half a megabyte to show the first cell. Components for Vue 2.7 and Vue 3 are included. All options: [`packages/viewer`](../packages/viewer).

## 20. WinForms

The control runs on .NET 8 and .NET 10 and needs the Microsoft Edge WebView2 Runtime. Build the NuGet package with `dotnet pack dotnet/RSpreadsheet.WinForms -c Release`.

```csharp
using RSpreadsheet.WinForms;

var sheet = new RSpreadsheetControl { Dock = DockStyle.Fill, Culture = "en-US" };
Controls.Add(sheet);

await sheet.EnsureInitializedAsync();
await sheet.LoadFileAsync("report.xlsx");
byte[] bytes = await sheet.ExportXlsxBytesAsync();
await sheet.PrintToPdfAsync("report.pdf");
```

Call the methods on the UI thread, and deploy the `wwwroot` directory next to the executable. Example: [`examples/winforms-net10`](../examples/winforms-net10).

## 21. Without an interface: Node.js, command line, Python, .NET

**Node.js**

```js
import { Spreadsheet, openSpreadsheetFile } from 'rspreadsheet/sdk/node';

const book = await Spreadsheet.create({ locale: 'en-US', sheetName: 'Orders' });
book.fromRows('Orders', [
  ['Product', 'Quantity', 'Price', 'Total'],
  ['Label', 10, 2.5, '=B2*C2'],
  ['Ribbon', 4, 4, '=B3*C3'],
]);
await book.saveFile('orders.xlsx');

const again = await openSpreadsheetFile('orders.xlsx');
console.log(again.getValue('Orders!D2')); // 25
```

**Command line.** Build it with `cargo build --release -p rspreadsheet-cli`.

```bash
rspreadsheet-cli inspect report.xlsx --json
rspreadsheet-cli eval report.xlsx --cell "Sheet1!B2"
rspreadsheet-cli convert report.xlsx report.csv --sheet Sheet1 --bom
rspreadsheet-cli recalc report.xlsx -o result.xlsx --fail-on-error
```

The default language is `vi-VN`; add `--locale en-US` for English number formats. With `--fail-on-error`, the exit code is 2 if a cell contains an error.

**Python and .NET** use the same engine through a native library: [`bindings/python`](../bindings/python), [`bindings/dotnet-headless`](../bindings/dotnet-headless).

## 22. Collaboration server

Build the server with `cargo build --release -p rspreadsheet-server`, then start it with a PIN of your own:

```bash
RSPREADSHEET_PIN=<6 digits> ./target/release/rspreadsheet-server --port 8787 --data-dir ./data
```

The server saves each room as `.xlsx` every 30 seconds and when it stops. Without a PIN it makes one and shows it in the console. Give secrets through environment variables, not as options, and use HTTPS outside a trusted network.

If the web page has another address than the server, allow it with `--allowed-origin http://host:port`. Tokens, read-only access, Docker and a reverse proxy: [Self-hosting](SELF_HOSTING.md) *(Vietnamese)*.

---

## 23. Troubleshooting

| Problem | Cause and solution |
|---|---|
| The editor stays empty and the browser reports 404 for a `.wasm.gz` file | Copy all files of the bundle, and let the web server deliver `.gz` and `.wasm` files. |
| The browser reports a Content Security Policy error | Add `'wasm-unsafe-eval'` to `script-src`. |
| The editor has no height | Give the container a height. If it was hidden while loading, call `editor.resize()` after showing it. |
| A file from a script shows empty or old results | The file was written without results. Call `backend.loadBytes(bytes, true)` to calculate them. |
| Formulas show as text | The cell has the format Plain Text, or the file is a `.csv`. Set the format to General, then enter the formula again. |
| `1.5` becomes text or a date | The interface language uses another decimal separator. Change the language or type the separator it uses. |
| The list of a cell does not open | The cell has no list: see **Data › Data Validation**. |
| "Origin" is refused when joining a room | Start the server with `--allowed-origin` and the address of the page. |
| Windows does not start the application | Install the [WebView2 Runtime](https://developer.microsoft.com/microsoft-edge/webview2/). |

Report other problems in the [issue tracker](https://github.com/Ndqitisme/RSpreadSheet/issues) with the version, the steps and, if possible, a file without confidential data.

## 24. Limits

- A sheet has 1,048,576 rows and 16,384 columns. A file can have up to 512 MiB.
- Radar, bubble, stock and surface charts show a placeholder and stay in the file.
- Images and shapes are shown, printed and kept, but cannot be inserted or changed.
- Sheet protection is kept in the file but does not block edits.
- Macros, Power Query and Power Pivot do not run.

The complete list is in [README › Differences from Excel](../README.md#differences-from-excel), and the checks behind each function are in [Function accuracy](FUNCTION_ACCURACY.md) *(Vietnamese)*.
