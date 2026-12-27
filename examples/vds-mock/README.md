# VDS Mock Environment (`examples/vds-mock`)

Self-contained plain-HTTP mock environment mirroring the real VDS stack (**jQuery 2.1.4 + Bootstrap 3.3.7 + Vue 2.7.14** on ASP.NET Core Kestrel without HTTP compression or `Cache-Control`) for verifying the single-`<script>` RSpreadsheet embed bundle (`artifacts/embed/rspreadsheet/`).

## Pages

- `/show-file-form.html` — mirrors VDS `ShowFileForm`: `activePreviewers` (`Map`), `createPreviewer(container, filePath, index)` with `switch (ext)` (`xlsx`/`xls` -> `RSpreadsheetViewer.init(container, previewOptions['excel'])`, `docx` -> untouched `jsPreviewDocx`), `preview(blob).then(...)`, `resize`, `destroy`, and plain-HTTP clipboard verification.
- `/xlsx-file-edit-form.html` — mirrors VDS `XlsxFileEditForm`: `activeEditors` (`Map`), `#editor-container-${index}`, Bootstrap `.nav-tabs` multi-tab editing (`display: none` when inactive), `initSpreadsheet(index, arrayBuffer)`, async `getExcelBlob(index)` (distinguishing `null` empty vs `SaveCancelledError` via `RSpreadsheetEditor.isSaveCancelled`), and all 7 VDS functions (`saveToLocal` saving to VDS first then downloading, `saveToVds`, `saveCurrentFileToVds(callback)`, `hasUnsavedChanges`, `retryLoad`, `onReplaceFileSelect`, `beforeDestroy`), plus mock `ys.msgWarning`/`ys.msgError`/`ys.msgSuccess`.

## Run Locally (LAN Plain HTTP)

```bash
pnpm install
pnpm build:embed
node examples/vds-mock/server.mjs
```

Optional overrides: `--host <ip> --port 4180` (or `VDS_HOST` / `PORT`).
