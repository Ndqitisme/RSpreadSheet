# `@rspreadsheet/react`

SSR-safe React 18 and React 19 wrapper component (`<RSpreadsheet />`) and hooks for the `<r-spreadsheet>` Web Component.

```bash
npm install @rspreadsheet/react
```

## Peer Dependencies

- `react >= 18.0.0`

## Usage

```tsx
import { useEffect, useState } from 'react';
import { WasmBackendAdapter } from '@rspreadsheet/core';
import { RSpreadsheet, useRSpreadsheet, useSheetSelection } from '@rspreadsheet/react';
import '@rspreadsheet/theme/tokens.css';

export function Sheet() {
  const { ref, api } = useRSpreadsheet();
  const selection = useSheetSelection(ref);
  const [backend, setBackend] = useState<WasmBackendAdapter>();

  useEffect(() => {
    const adapter = new WasmBackendAdapter({ localeId: 'en-US' });
    void adapter.init().then(() => setBackend(adapter));
    return () => adapter.dispose();
  }, []);

  return (
    <div style={{ height: 600, display: 'flex', flexDirection: 'column' }}>
      <div>Active: {selection.addressLabel}</div>
      <button onClick={() => void api.saveXlsx()}>Save .xlsx</button>
      <RSpreadsheet ref={ref} backend={backend} locale="en-US" theme="light" />
    </div>
  );
}
```

## API

- **`<RSpreadsheet />`** — Props:
  - `data`, `backend`, `locale` (one of the 32 supported tags, such as `en-US`, `vi-VN`, or `zh-CN` (default: the browser language, otherwise `en-US`)), `theme` (`'light' | 'dark' | 'auto'`)
  - `mode` (`'sheet' | 'table' | 'viewer'`), `viewer` (chromeless read-only viewer mode), `readOnly`, `compactToolbar`, `hideAppActions`, `isShareLan` (shows the LAN Share command; default `false`), `flat`
  - `plugins`, `collab`, `className`, `style`
  - Event handlers: `onCellChange`, `onSelectionChange`, `onSheetChange`, `onHyperlinkOpen`, `onPrintRequest`, `onSaveWarning`, `onExport`, `onCollabStateChange`, `onPresenceChange`, `onError`, `onReady`
- **`useRSpreadsheet()`** — Returns `{ ref, api }` with imperative methods `loadBytes`, `saveXlsx`, `saveCsv`, `getUnsupportedContent`, `setCellInput`, `undo`, `redo`, `openPrintPreview`, `setTheme`, `setAnimationsPaused`, `getElement`, `getRegistry`.
- **`useSheetSelection(ref)`** — Subscribes reactively to `{ activeCell, primaryRange, extraRanges, addressLabel, sheetIndex, sheetName }`.
- **`useSheetCollabStatus(ref)`** — Subscribes reactively to `{ state, peers, isConnected, error }`.

Subpath export `@rspreadsheet/react/hooks` exports `useRSpreadsheet`, `useSheetSelection`, and `useSheetCollabStatus` directly.

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
