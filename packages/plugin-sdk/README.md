# `@rspreadsheet/plugin-sdk`

Zero-dependency TypeScript contracts, SemVer helpers, and error-isolated `PluginRegistry` for extending **RSpreadsheet**.

> **Note:** `@rspreadsheet/plugin-sdk` is at version `0.1.0` and is not published to npm yet. Build from the [RSpreadsheet monorepo](https://github.com/Ndqitisme/RSpreadSheet) and pack locally with `pnpm pack`.

## Extension Points (`PluginKind`)

1. **`custom-function`** (`CustomFunctionPlugin`) — Sync or async spreadsheet functions with Formula Bar autocomplete metadata and localized documentation.
2. **`cell-decorator`** (`CellDecoratorPlugin`) — View-only cell style overrides and Canvas overlays.
3. **`ui-slot`** (`UiSlotPlugin`) — Toolbar buttons, context-menu actions, status-bar widgets, and side panels.
4. **`locale-theme`** (`LocaleThemePlugin`) — Additional locales, custom number formats, and theme token overrides.
5. **`sync-adapter`** (`SyncAdapterPlugin`) — Custom real-time synchronization protocols and sessions (`SyncAdapterSession`).

## Usage

```ts
import {
  PLUGIN_SDK_API_VERSION,
  PluginRegistry,
  type CustomFunctionPlugin,
} from '@rspreadsheet/plugin-sdk';

const fxPlugin: CustomFunctionPlugin = {
  id: 'acme.custom-math',
  name: 'Custom Math',
  version: '1.0.0',
  apiVersion: `^${PLUGIN_SDK_API_VERSION}`,
  kind: 'custom-function',
  functions: [
    {
      name: 'DOUBLE_PLUS',
      summary: 'Doubles a value and adds an optional offset.',
      syntax: 'DOUBLE_PLUS(value, [offset])',
      parameters: [
        { name: 'value', description: 'Input number', type: 'number' },
        { name: 'offset', description: 'Optional offset', type: 'number', optional: true },
      ],
      evaluate: ([val, offset = 0]) => Number(val) * 2 + Number(offset),
    },
  ],
};

const registry = new PluginRegistry();
registry.register(fxPlugin);
```

## Subpath Exports

| Subpath | Contents |
| --- | --- |
| `@rspreadsheet/plugin-sdk` | Full API (`PluginRegistry`, `PluginRegistryError`, `PLUGIN_SDK_API_VERSION`, SemVer helpers, all types) |
| `@rspreadsheet/plugin-sdk/registry` | `PluginRegistry`, `PluginRegistryError` |
| `@rspreadsheet/plugin-sdk/semver` | `PLUGIN_SDK_API_VERSION`, `parseSemVer`, `compareSemVer`, `satisfiesSemVerRange` |
| `@rspreadsheet/plugin-sdk/types` | TypeScript interfaces for all 5 plugin kinds |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
