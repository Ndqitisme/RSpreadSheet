# `@rspreadsheet/theme`

Design tokens, Warm Stone Light/Dark WCAG 2.1 color palettes, ARGB `u32` conversion helpers, peer presence colors, self-hosted Lucide SVG icons, and the brand logo (`BRAND_LOGO_SVG`, plus `BRAND_LOGO_SMALL_SVG` for sizes below 32px) for **RSpreadsheet**.

```bash
npm install @rspreadsheet/theme
```

## Usage

Import the CSS design tokens stylesheet once in your application:

```ts
import '@rspreadsheet/theme/tokens.css';
```

Resolve Canvas/WASM theme tokens, peer colors, icons, or the brand mark in TypeScript:

```ts
import {
  resolveThemeTokens,
  toRustThemeArgs,
  getPeerPresenceColor,
  renderIconSvg,
  renderBrandLogoSvg,
  BRAND_LOGO_SVG,
} from '@rspreadsheet/theme';

const tokens = resolveThemeTokens('dark', { accent: '#2563EB' });
const rustArgs = toRustThemeArgs(tokens);
const peerColor = getPeerPresenceColor(0);
const svg = renderIconSvg('filter', { size: 16 });
const brand = renderBrandLogoSvg(28, { ariaLabel: 'RSpreadsheet' });
```

## Subpath Exports

| Subpath | Contents |
| --- | --- |
| `@rspreadsheet/theme` | Full palette, WCAG/ARGB utilities, icon helpers, and brand logo |
| `@rspreadsheet/theme/tokens.css` | CSS custom properties for Light and Dark themes |
| `@rspreadsheet/theme/palette` | `LIGHT_CANVAS_TOKENS`, `DARK_CANVAS_TOKENS`, `PEER_PRESENCE_PALETTE`, `resolveThemeTokens`, `toRustThemeArgs`, `hexToArgb`, `argbToHex`, `argbToRgba`, `cssColorToArgb`, `wcagContrastRatio`, `meetsWcagAA` |
| `@rspreadsheet/theme/icons` | `ICONS`, `ICON_NAMES`, `getIconPath`, `hasIcon`, `renderIconSvg`, `BRAND_LOGO_SVG`, `BRAND_LOGO_SMALL_SVG`, `renderBrandLogoSvg`, `RenderBrandLogoOptions` |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE). Icon path geometry is derived from Lucide under the ISC license ([`LICENSE-LUCIDE`](./LICENSE-LUCIDE)).
