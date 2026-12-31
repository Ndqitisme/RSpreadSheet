# rspreadsheet

Spreadsheet for the web, written in Rust and compiled to WebAssembly. Reads and writes `.xlsx` and `.csv`, reads `.xls`, and calculates 506 functions. The interface is available in English, Vietnamese, and Simplified Chinese.

```bash
npm install rspreadsheet
```

| To | Import |
|---|---|
| Edit spreadsheets in any web page | `rspreadsheet` |
| Edit spreadsheets in React 18 or 19 | `rspreadsheet/react` |
| Show Excel files read-only | `rspreadsheet/viewer`, `rspreadsheet/viewer/vue2`, `rspreadsheet/viewer/vue3` |
| Read, calculate, and write files without an interface | `rspreadsheet/sdk`, `rspreadsheet/sdk/node` |
| Write plugins | `rspreadsheet/plugin-sdk` |

The package has no dependencies. A bundler such as Vite or webpack 5 includes only the parts that the page imports, and needs no configuration.

## Editor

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
const bytes = await backend.saveXlsx();
```

## React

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

  return (
    <div style={{ height: 600, display: 'flex', flexDirection: 'column' }}>
      <RSpreadsheet backend={backend} locale="en-US" />
    </div>
  );
}
```

## Viewer

```js
import { preview } from 'rspreadsheet/viewer';

preview('#preview', '/reports/sample.xlsx', { locale: 'en-US' });
```

Vue 3 (use `rspreadsheet/viewer/vue2` for Vue 2.7):

```vue
<script setup>
import RSpreadsheetViewer from 'rspreadsheet/viewer/vue3';
</script>

<template>
  <RSpreadsheetViewer src="/reports/sample.xlsx" locale="en-US" style="height: 600px" />
</template>
```

## Node.js

```js
import { openSpreadsheetFile } from 'rspreadsheet/sdk/node';

const book = await openSpreadsheetFile('report.xlsx');
console.log(book.getValue('B2'));
```

## More

- [Attributes, events, and server setup](https://github.com/Ndqitisme/RSpreadSheet#usage)
- [Differences from Excel](https://github.com/Ndqitisme/RSpreadSheet#differences-from-excel)
- For a page without a bundler, use [`@rspreadsheet/embed`](https://www.npmjs.com/package/@rspreadsheet/embed). For real-time collaboration, run [`@rspreadsheet/server`](https://www.npmjs.com/package/@rspreadsheet/server).
- The parts are also published separately as `@rspreadsheet/*`. Do not install them together with this package: the page would load two copies.

## License

MIT or Apache-2.0, at your option. The icons are from Lucide ([ISC](LICENSE-LUCIDE)).
