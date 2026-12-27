# VDS Mock Environment (`examples/vds-mock`)

Self-contained plain-HTTP mock environment mirroring the VDS stack (**jQuery 2.1.4 + Bootstrap 3.3.7 + Vue 2.7.14** on ASP.NET Core Kestrel without HTTP compression or `Cache-Control`) for testing the single-`<script>` RSpreadsheet embed bundle (`artifacts/embed/rspreadsheet/`).

## Pages

- `/show-file-form.html` — mirrors VDS `ShowFileForm`: `createPreviewer` (`RSpreadsheetViewer.init` with legacy options like `showContextmenu`), `preview(blob).then(...)`, `resize`, `destroy`, and plain-HTTP clipboard verification.
- `/xlsx-file-edit-form.html` — mirrors VDS `XlsxFileEditForm`: Bootstrap `.nav-tabs` multi-tab editing (inactive tabs `display: none`), `initSpreadsheet`, async `getExcelBlob()` wired to `saveToLocal`, `saveToVds`, and `saveCurrentFileToVds`, `hasUnsavedChanges`, and `retryLoad`.

## Run Locally (LAN Plain HTTP)

1. Install workspace dependencies (provides local `jquery@2.1.4`, `bootstrap@3.3.7`, and `vue@2.7.14` in `e2e/node_modules`) and build the embed bundle:

```bash
pnpm install
pnpm build:embed
```

2. Start the mock server (auto-binds to your machine's non-localhost LAN IPv4 address so `window.isSecureContext === false`):

```bash
node examples/vds-mock/server.mjs
```

Optional overrides: `--host <ip> --port 4180` (or `VDS_HOST` / `PORT`).
