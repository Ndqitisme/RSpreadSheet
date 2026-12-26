# `@rspreadsheet/theme`

Design tokens, Warm Stone Light/Dark WCAG 2.1 color palettes, ARGB `u32` conversion helpers, peer presence colors, and self-hosted Lucide SVG icons for **RSpreadsheet**.

> **Note:** `@rspreadsheet/theme` is at version `0.1.0` and is not published to npm yet. Build from the [RSpreadsheet monorepo](https://github.com/Ndqitisme/RSpreadSheet) and pack locally with `pnpm pack`.

## Usage

Import the CSS design tokens stylesheet once in your application:

```ts
import '@rspreadsheet/theme/tokens.css';
```

Resolve Canvas/WASM theme tokens, peer colors, or icons in TypeScript:

```ts
import {
  resolveThemeTokens,
  toRustThemeArgs,
  getPeerPresenceColor,
  renderIconSvg,
} from '@rspreadsheet/theme';

const tokens = resolveThemeTokens('dark', { accent: '#2563EB' });
const rustArgs = toRustThemeArgs(tokens);
const peerColor = getPeerPresenceColor(0);
const svg = renderIconSvg('filter', { size: 16 });
```

## Subpath Exports

| Subpath | Contents |
| --- | --- |
| `@rspreadsheet/theme` | Full palette, WCAG/ARGB utilities, and icon helpers |
| `@rspreadsheet/theme/tokens.css` | CSS custom properties for Light and Dark themes |
| `@rspreadsheet/theme/palette` | `LIGHT_CANVAS_TOKENS`, `DARK_CANVAS_TOKENS`, `PEER_PRESENCE_PALETTE`, `resolveThemeTokens`, `toRustThemeArgs`, `hexToArgb`, `argbToHex`, `argbToRgba`, `cssColorToArgb`, `wcagContrastRatio`, `meetsWcagAA` |
| `@rspreadsheet/theme/icons` | `ICONS`, `ICON_NAMES`, `getIconPath`, `hasIcon`, `renderIconSvg` |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE). Icon path geometry is derived from Lucide under the ISC license ([`LICENSE-LUCIDE`](./LICENSE-LUCIDE)).
