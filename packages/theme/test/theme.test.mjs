import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  BRAND_LOGO_SMALL_SVG,
  BRAND_LOGO_SVG,
  DARK_CANVAS_TOKENS,
  ICONS,
  ICON_NAMES,
  LIGHT_CANVAS_TOKENS,
  PEER_PRESENCE_PALETTE,
  argbToHex,
  argbToRgba,
  cssColorToArgb,
  getIconPath,
  getPeerPresenceColor,
  hasIcon,
  hexToArgb,
  meetsWcagAA,
  packArgb,
  relativeLuminance,
  renderBrandLogoSvg,
  renderIconSvg,
  resolveThemeTokens,
  toRustThemeArgs,
  unpackArgb,
  wcagContrastRatio,
} from '../dist/index.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pkgRoot = path.resolve(__dirname, '..');

/**
 * Verifies every required WCAG 2.1 AA pair in a CanvasThemeTokens set:
 * - Normal text pairs: >= 4.5:1
 * - Interactive borders / graphic indicators: >= 3.0:1
 */
function assertPaletteMeetsWcag(tokens) {
  const normalTextPairs = [
    ['cellText on cellBg', tokens.cellText, tokens.cellBg],
    ['cellText on pageBg', tokens.cellText, tokens.pageBg],
    ['labelText on cellBg', tokens.labelText, tokens.cellBg],
    ['secondaryText on cellBg', tokens.secondaryText, tokens.cellBg],
    ['headerText on cellBg', tokens.headerText, tokens.cellBg],
    ['headerText on headerBg', tokens.headerText, tokens.headerBg],
    ['accentText on cellBg', tokens.accentText, tokens.cellBg],
    ['accentText on selectedHeaderBg', tokens.accentText, tokens.selectedHeaderBg],
    ['onAccent on accentStrong', tokens.onAccent, tokens.accentStrong],
    ['onAccent on accentStrongHover', tokens.onAccent, tokens.accentStrongHover],
    ['success on cellBg', tokens.success, tokens.cellBg],
    ['success on successSoft', tokens.success, tokens.successSoft],
    ['warning on cellBg', tokens.warning, tokens.cellBg],
    ['warning on warningSoft', tokens.warning, tokens.warningSoft],
    ['error on cellBg', tokens.error, tokens.cellBg],
    ['error on errorSoft', tokens.error, tokens.errorSoft],
    ['highlightText on highlightBg', tokens.highlightText, tokens.highlightBg],
    ['marchingAnts on marchingAntsGap', tokens.marchingAnts, tokens.marchingAntsGap],
  ];

  for (const [label, fg, bg] of normalTextPairs) {
    const ratio = wcagContrastRatio(fg, bg);
    assert.ok(
      ratio >= 4.5,
      `[${tokens.mode}] ${label} (${fg} on ${bg}) failed WCAG AA normal text: ${ratio.toFixed(2)}:1 < 4.50:1`,
    );
    assert.equal(meetsWcagAA(fg, bg, 'normal-text'), true);
  }

  const graphicPairs = [
    ['controlBorder on cellBg', tokens.controlBorder, tokens.cellBg],
    ['accent on cellBg', tokens.accent, tokens.cellBg],
    ['accentIndicator on cellBg', tokens.accentIndicator, tokens.cellBg],
    ['accentIndicator on selectedHeaderBg', tokens.accentIndicator, tokens.selectedHeaderBg],
  ];

  for (const [label, fg, bg] of graphicPairs) {
    const ratio = wcagContrastRatio(fg, bg);
    assert.ok(
      ratio >= 3.0,
      `[${tokens.mode}] ${label} (${fg} on ${bg}) failed WCAG AA UI/graphic: ${ratio.toFixed(2)}:1 < 3.00:1`,
    );
    assert.equal(meetsWcagAA(fg, bg, 'ui-component'), true);
  }
}

function assertPeerPaletteMeetsWcag(palette, lightCellBg, darkCellBg) {
  assert.equal(palette.length, 12, 'Peer presence palette must contain exactly 12 colors');
  for (const peer of palette) {
    const lightBorderRatio = wcagContrastRatio(peer.borderLight, lightCellBg);
    assert.ok(
      lightBorderRatio >= 3.0,
      `Peer #${peer.slot} (${peer.name}) borderLight ${peer.borderLight} on ${lightCellBg}: ${lightBorderRatio.toFixed(2)}:1 < 3.00:1`,
    );

    const darkBorderRatio = wcagContrastRatio(peer.borderDark, darkCellBg);
    assert.ok(
      darkBorderRatio >= 3.0,
      `Peer #${peer.slot} (${peer.name}) borderDark ${peer.borderDark} on ${darkCellBg}: ${darkBorderRatio.toFixed(2)}:1 < 3.00:1`,
    );

    const tagRatio = wcagContrastRatio(peer.tagText, peer.tagFill);
    assert.ok(
      tagRatio >= 4.5,
      `Peer #${peer.slot} (${peer.name}) tagText ${peer.tagText} on ${peer.tagFill}: ${tagRatio.toFixed(2)}:1 < 4.50:1`,
    );
  }
}

test('LIGHT_CANVAS_TOKENS passes all WCAG 2.1 AA thresholds', () => {
  assertPaletteMeetsWcag(LIGHT_CANVAS_TOKENS);
});

test('DARK_CANVAS_TOKENS passes all WCAG 2.1 AA thresholds', () => {
  assertPaletteMeetsWcag(DARK_CANVAS_TOKENS);
});

test('All 12 PEER_PRESENCE_PALETTE colors pass Light/Dark border (>=3:1) and tag (>=4.5:1)', () => {
  assertPeerPaletteMeetsWcag(
    PEER_PRESENCE_PALETTE,
    LIGHT_CANVAS_TOKENS.cellBg,
    DARK_CANVAS_TOKENS.cellBg,
  );
  const names = new Set(PEER_PRESENCE_PALETTE.map((p) => p.name));
  assert.equal(names.size, 12);
});

test('WCAG verifier MUST fail when a color in Light, Dark, or Peer palette is corrupted', () => {
  const brokenLightText = resolveThemeTokens('light', { headerText: '#CCCCCC' });
  assert.throws(() => assertPaletteMeetsWcag(brokenLightText), /failed WCAG AA normal text/);

  const brokenDarkBorder = resolveThemeTokens('dark', { controlBorder: '#35312D' });
  assert.throws(() => assertPaletteMeetsWcag(brokenDarkBorder), /failed WCAG AA UI\/graphic/);

  const brokenPeers = PEER_PRESENCE_PALETTE.map((p, idx) =>
    idx === 3 ? { ...p, tagFill: '#FFDD33' } : p,
  );
  assert.throws(
    () =>
      assertPeerPaletteMeetsWcag(
        brokenPeers,
        LIGHT_CANVAS_TOKENS.cellBg,
        DARK_CANVAS_TOKENS.cellBg,
      ),
    /tagText.*< 4\.50:1/,
  );
});

test('Hex <-> ARGB u32 conversion matches Rust CellInkMap/FrameEncoder 0xAARRGGBB layout', () => {
  assert.equal(hexToArgb('#FFFFFF'), 0xffffffff);
  assert.equal(hexToArgb('#22252A'), 0xff22252a);
  assert.equal(hexToArgb('#2B2724'), 0xff2b2724);
  assert.equal(hexToArgb('#00000000'), 0x00000000);
  assert.equal(hexToArgb('#4295F580'), 0x804295f5);
  assert.equal(hexToArgb('#abc'), 0xffaabbcc);
  assert.equal(hexToArgb('#abcd'), 0xddaabbcc);

  // Unsigned 32-bit sanity check (must not be signed negative int32)
  assert.ok(hexToArgb('#FFFFFF') > 0);
  assert.equal(hexToArgb('#FFFFFF'), 4294967295);

  assert.equal(argbToHex(0xff22252a), '#22252A');
  assert.equal(argbToHex(0xff22252a, true), '#22252AFF');
  assert.equal(argbToHex(0x804295f5), '#4295F580');
  assert.equal(argbToRgba(0xff4295f5), 'rgba(66, 149, 245, 1)');

  const unpacked = unpackArgb(packArgb(0x1a, 66, 149, 245));
  assert.deepEqual(unpacked, { a: 0x1a, r: 66, g: 149, b: 245 });

  assert.equal(cssColorToArgb('rgba(66, 149, 245, 0.10)'), 0x1a4295f5);
  assert.throws(() => hexToArgb('#12345'), RangeError);
  assert.throws(() => hexToArgb('#GGGGGG'), RangeError);
  assert.throws(() => cssColorToArgb('hsl(0, 100%, 50%)'), RangeError);

  assert.deepEqual(toRustThemeArgs(LIGHT_CANVAS_TOKENS), {
    darkMode: false,
    cellBack: 0xffffffff,
    cellText: 0xff1a2026,
    darkInk: 0xff1a2026,
    lightInk: 0xffeef0f3,
    gridLine: 0xffdce0e4,
  });

  assert.deepEqual(toRustThemeArgs(DARK_CANVAS_TOKENS), {
    darkMode: true,
    cellBack: 0xff1a1f23,
    cellText: 0xffeef0f3,
    darkInk: 0xff1a2026,
    lightInk: 0xffeef0f3,
    gridLine: 0xff2d3339,
  });
});

test('WCAG luminance and alpha-composited contrast math matches W3C reference values', () => {
  assert.equal(relativeLuminance('#000000'), 0);
  assert.equal(relativeLuminance('#FFFFFF'), 1);
  assert.equal(Number(wcagContrastRatio('#000000', '#FFFFFF').toFixed(2)), 21.0);
  assert.equal(Number(wcagContrastRatio('#22252A', '#FFFFFF').toFixed(2)), 15.37);
  assert.equal(
    Number(wcagContrastRatio(LIGHT_CANVAS_TOKENS.cellText, LIGHT_CANVAS_TOKENS.cellBg).toFixed(2)),
    16.43,
  );
  assert.equal(
    Number(wcagContrastRatio(DARK_CANVAS_TOKENS.cellText, DARK_CANVAS_TOKENS.cellBg).toFixed(2)),
    14.55,
  );
  // Translucent black (50%) over white composites to ~#808080 -> ~3.95:1
  const semiBlackRatio = wcagContrastRatio('rgba(0, 0, 0, 0.5)', '#FFFFFF');
  assert.ok(semiBlackRatio > 3.9 && semiBlackRatio < 4.1);
});

test('resolveThemeTokens merges overrides cleanly without mutating presets', () => {
  const custom = resolveThemeTokens('dark', {
    accent: '#58A6FF',
    cellBg: '#282421',
  });
  assert.equal(custom.mode, 'dark');
  assert.equal(custom.accent, '#58A6FF');
  assert.equal(custom.cellBg, '#282421');
  assert.equal(DARK_CANVAS_TOKENS.accent, '#44A2D9');
  assert.equal(DARK_CANVAS_TOKENS.cellBg, '#1A1F23');
});

test('getPeerPresenceColor wraps slots and hashes identities deterministically', () => {
  assert.equal(getPeerPresenceColor(0).name, 'Red');
  assert.equal(getPeerPresenceColor(12).name, 'Red');
  assert.equal(getPeerPresenceColor(-1).name, 'Magenta');
  const p1 = getPeerPresenceColor('nguyen.quy:win-01');
  const p2 = getPeerPresenceColor('nguyen.quy:win-01');
  assert.equal(p1.slot, p2.slot);
  assert.ok(p1.slot >= 0 && p1.slot < 12);
});

test('dist/tokens.css mirrors LIGHT/DARK tokens, Vietnamese font stack, tabular-nums, reduced-motion', () => {
  const cssPath = path.join(pkgRoot, 'dist', 'tokens.css');
  const css = fs.readFileSync(cssPath, 'utf8');

  assert.match(css, /:root,\s*\[data-rs-theme="light"\]/);
  assert.match(css, /\[data-rs-theme="dark"\]/);
  assert.match(css, /prefers-reduced-motion:\s*reduce/);
  assert.match(css, /font-variant-numeric:\s*tabular-nums/);
  assert.match(css, /'Inter'/);
  assert.match(css, /'Be Vietnam Pro'/);
  assert.match(css, /'JetBrains Mono'/);
  assert.match(css, /'Microsoft YaHei UI'/);
  assert.match(css, /font-size:\s*max\(16px,\s*1rem\)/);

  // Verify exact hex parity between tokens.css and JS palettes (single source of truth)
  const checks = [
    ['--rs-bg-page', LIGHT_CANVAS_TOKENS.pageBg, DARK_CANVAS_TOKENS.pageBg],
    ['--rs-bg-surface', LIGHT_CANVAS_TOKENS.cellBg, DARK_CANVAS_TOKENS.cellBg],
    ['--rs-bg-header', LIGHT_CANVAS_TOKENS.headerBg, DARK_CANVAS_TOKENS.headerBg],
    ['--rs-bg-subtle', LIGHT_CANVAS_TOKENS.footerBg, DARK_CANVAS_TOKENS.footerBg],
    ['--rs-bg-hover', LIGHT_CANVAS_TOKENS.hoverBg, DARK_CANVAS_TOKENS.hoverBg],
    ['--rs-bg-active', LIGHT_CANVAS_TOKENS.pressedBg, DARK_CANVAS_TOKENS.pressedBg],
    ['--rs-text-primary', LIGHT_CANVAS_TOKENS.cellText, DARK_CANVAS_TOKENS.cellText],
    ['--rs-text-label', LIGHT_CANVAS_TOKENS.labelText, DARK_CANVAS_TOKENS.labelText],
    ['--rs-text-secondary', LIGHT_CANVAS_TOKENS.secondaryText, DARK_CANVAS_TOKENS.secondaryText],
    ['--rs-text-muted', LIGHT_CANVAS_TOKENS.headerText, DARK_CANVAS_TOKENS.headerText],
    ['--rs-text-disabled', LIGHT_CANVAS_TOKENS.disabledText, DARK_CANVAS_TOKENS.disabledText],
    ['--rs-gridline', LIGHT_CANVAS_TOKENS.gridLine, DARK_CANVAS_TOKENS.gridLine],
    ['--rs-border', LIGHT_CANVAS_TOKENS.headBorder, DARK_CANVAS_TOKENS.headBorder],
    ['--rs-border-strong', LIGHT_CANVAS_TOKENS.borderStrong, DARK_CANVAS_TOKENS.borderStrong],
    ['--rs-border-control', LIGHT_CANVAS_TOKENS.controlBorder, DARK_CANVAS_TOKENS.controlBorder],
    ['--rs-accent', LIGHT_CANVAS_TOKENS.accent, DARK_CANVAS_TOKENS.accent],
    ['--rs-accent-strong', LIGHT_CANVAS_TOKENS.accentStrong, DARK_CANVAS_TOKENS.accentStrong],
    ['--rs-accent-text', LIGHT_CANVAS_TOKENS.accentText, DARK_CANVAS_TOKENS.accentText],
    ['--rs-accent-indicator', LIGHT_CANVAS_TOKENS.accentIndicator, DARK_CANVAS_TOKENS.accentIndicator],
    ['--rs-accent-soft', LIGHT_CANVAS_TOKENS.selectedHeaderBg, DARK_CANVAS_TOKENS.selectedHeaderBg],
    ['--rs-success', LIGHT_CANVAS_TOKENS.success, DARK_CANVAS_TOKENS.success],
    ['--rs-success-soft', LIGHT_CANVAS_TOKENS.successSoft, DARK_CANVAS_TOKENS.successSoft],
    ['--rs-warning', LIGHT_CANVAS_TOKENS.warning, DARK_CANVAS_TOKENS.warning],
    ['--rs-warning-soft', LIGHT_CANVAS_TOKENS.warningSoft, DARK_CANVAS_TOKENS.warningSoft],
    ['--rs-error', LIGHT_CANVAS_TOKENS.error, DARK_CANVAS_TOKENS.error],
    ['--rs-error-soft', LIGHT_CANVAS_TOKENS.errorSoft, DARK_CANVAS_TOKENS.errorSoft],
    ['--rs-highlight-bg', LIGHT_CANVAS_TOKENS.highlightBg, DARK_CANVAS_TOKENS.highlightBg],
    ['--rs-highlight-text', LIGHT_CANVAS_TOKENS.highlightText, DARK_CANVAS_TOKENS.highlightText],
    ['--rs-marching-ants', LIGHT_CANVAS_TOKENS.marchingAnts, DARK_CANVAS_TOKENS.marchingAnts],
    ['--rs-marching-ants-gap', LIGHT_CANVAS_TOKENS.marchingAntsGap, DARK_CANVAS_TOKENS.marchingAntsGap],
    ['--rs-scroll-track', LIGHT_CANVAS_TOKENS.scrollTrack, DARK_CANVAS_TOKENS.scrollTrack],
    ['--rs-scroll-track-border', LIGHT_CANVAS_TOKENS.scrollTrackBorder, DARK_CANVAS_TOKENS.scrollTrackBorder],
    ['--rs-scroll-thumb', LIGHT_CANVAS_TOKENS.scrollThumb, DARK_CANVAS_TOKENS.scrollThumb],
    ['--rs-scroll-thumb-hover', LIGHT_CANVAS_TOKENS.scrollThumbHover, DARK_CANVAS_TOKENS.scrollThumbHover],
    ['--rs-scroll-thumb-active', LIGHT_CANVAS_TOKENS.scrollThumbActive, DARK_CANVAS_TOKENS.scrollThumbActive],
  ];

  for (const [cssVar, lightVal, darkVal] of checks) {
    assert.ok(css.includes(`${cssVar}: ${lightVal};`), `Missing Light ${cssVar}: ${lightVal}`);
    assert.ok(css.includes(`${cssVar}: ${darkVal};`), `Missing Dark ${cssVar}: ${darkVal}`);
  }

  for (const peer of PEER_PRESENCE_PALETTE) {
    assert.ok(css.includes(`--rs-peer-${peer.slot}: ${peer.borderLight};`), `Missing Light peer ${peer.slot}`);
    assert.ok(css.includes(`--rs-peer-${peer.slot}: ${peer.borderDark};`), `Missing Dark peer ${peer.slot}`);
    assert.ok(css.includes(`--rs-peer-${peer.slot}-tag: ${peer.tagFill};`), `Missing Tag peer ${peer.slot}`);
    assert.ok(css.includes(`--rs-peer-${peer.slot}-fill: ${peer.selectionFill};`), `Missing Fill peer ${peer.slot}`);
  }
});

test('All 52 required Lucide SVG icons exist with valid path syntax and safe SVG rendering', () => {
  const requiredIcons = [
    'bold',
    'italic',
    'underline',
    'strikethrough',
    'align-left',
    'align-center',
    'align-right',
    'wrap',
    'merge',
    'borders',
    'fill-color',
    'text-color',
    'undo',
    'redo',
    'copy',
    'cut',
    'paste',
    'format-painter',
    'filter',
    'sort-asc',
    'sort-desc',
    'freeze',
    'sum',
    'insert-row',
    'insert-col',
    'delete',
    'search',
    'print',
    'download',
    'upload',
    'share-lan',
    'globe',
    'sun',
    'moon',
    'plus',
    'chevron-down',
    'chevron-left',
    'chevron-right',
    'x',
    'check',
    'lock',
    'comment',
    'eye',
    'eye-off',
    'arrow-left',
    'arrow-right',
    'chart',
    'list-check',
    'rule-format',
    'table',
    'settings',
    'link',
    'unlink',
    'external-link',
    'tag',
    'menu',
    'save',
    'folder-open',
    'layout-template',
    'chevron-up',
    'a-arrow-up',
    'a-arrow-down',
    'valign-top',
    'valign-middle',
    'valign-bottom',
    'indent-increase',
    'indent-decrease',
    'currency',
    'percent',
    'hash',
    'decimal-inc',
    'decimal-dec',
    'eraser',
    'check-square',
    'file-spreadsheet',
    'grid-3x3',
    'crosshair',
    'text-format',
    'calculator',
    'sparkles',
    'columns-2',
    'layers',
    'zoom-in',
    'copy-x',
    'heart',
    'pencil',
    'border-bottom',
    'border-top',
    'border-left',
    'border-right',
    'border-none',
    'border-outer',
    'border-thick-outer',
    'border-double-bottom',
    'border-top-double-bottom',
  ];

  assert.equal(requiredIcons.length, 95);
  assert.equal(ICON_NAMES.length, 95);

  for (const name of requiredIcons) {
    assert.equal(hasIcon(name), true, `Missing required icon "${name}"`);
    const d = getIconPath(name);
    assert.equal(d, ICONS[name]);
    assert.ok(d.length > 5, `Icon "${name}" path is too short`);
    assert.match(d, /^[Mm]/, `Icon "${name}" must start with SVG moveto`);
    assert.doesNotMatch(d, /[<>"']/, `Icon "${name}" path must not contain raw XML chars`);

    const svg = renderIconSvg(name);
    assert.ok(svg.startsWith('<svg ') && svg.endsWith('</svg>'));
    assert.ok(svg.includes('stroke-width="1.5"'));
    assert.ok(svg.includes('aria-hidden="true"'));
  }

  const labeledSvg = renderIconSvg('filter', {
    size: 18,
    strokeWidth: 1.75,
    className: 'rs-ico "quoted"',
    ariaLabel: 'Lọc cột <A>',
  });
  assert.ok(labeledSvg.includes('width="18" height="18"'));
  assert.ok(labeledSvg.includes('stroke-width="1.75"'));
  assert.ok(labeledSvg.includes('class="rs-ico &quot;quoted&quot;"'));
  assert.ok(labeledSvg.includes('role="img" aria-label="Lọc cột &lt;A&gt;"'));

  assert.equal(hasIcon('non-existent-icon'), false);
  assert.throws(() => renderIconSvg('non-existent-icon'), RangeError);
});

test('Regression #5: format-painter roller geometry is 16px wide (x=2..18) so arm meets edge without penetration', () => {
  const d = getIconPath('format-painter');
  assert.ok(
    d.startsWith('M4 2h12a2 2 0 0 1 2 2v2a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2Z'),
    'Roller body must use Lucide 16px width (h12 -> x=2..18), not h14 (x=2..20)',
  );
  assert.doesNotMatch(d, /^M4 2h14/, 'Old penetrating roller width h14 must not exist');
  // Verify connecting arm terminates at x=18, y=5 (M10 16 v-2 -> 14, a2 -> (12,12), h8 -> 20, a2 -> (22,10), V7 -> (22,7), a2 -> (20,5), h-2 -> (18,5))
  assert.ok(d.includes('M10 16v-2a2 2 0 0 1 2-2h8a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2'));
});

test('Regression #6: Object.hasOwn guards block prototype lookups in icons and resolveThemeTokens', () => {
  for (const protoKey of ['toString', 'valueOf', 'constructor', 'hasOwnProperty', '__proto__']) {
    assert.equal(hasIcon(protoKey), false);
    assert.throws(() => getIconPath(protoKey), RangeError);
    assert.throws(() => renderIconSvg(protoKey), RangeError);
  }

  const resolved = resolveThemeTokens('light', {
    toString: 'polluted',
    constructor: 'polluted',
    valueOf: 'polluted',
    accent: '#123456',
  });
  assert.equal(resolved.accent, '#123456');
  assert.equal(Object.hasOwn(resolved, 'toString'), false);
  assert.equal(Object.hasOwn(resolved, 'constructor'), false);
  assert.equal(Object.hasOwn(resolved, 'valueOf'), false);
  assert.equal(typeof resolved.toString, 'function');
});

test('Regression #9: cssColorToArgb requires # for hex, rejects out-of-range channels, supports transparent & CSS Color 4', () => {
  // 'transparent' keyword
  assert.equal(cssColorToArgb('transparent'), 0x00000000);
  assert.equal(cssColorToArgb('  TRANSPARENT  '), 0x00000000);

  // CSS Color 4 space/slash syntax and percentage alpha
  assert.equal(cssColorToArgb('rgb(66 149 245)'), 0xff4295f5);
  assert.equal(cssColorToArgb('rgb(66 149 245 / 0.10)'), 0x1a4295f5);
  assert.equal(cssColorToArgb('rgb(66 149 245 / 50%)'), 0x804295f5);
  assert.equal(cssColorToArgb('rgba(66 149 245 / 1)'), 0xff4295f5);
  assert.equal(cssColorToArgb('rgba(0, 0, 0, .5)'), 0x80000000);
  assert.equal(cssColorToArgb('rgba(0, 0, 0, 50%)'), 0x80000000);

  // Bare hex strings / English words without '#' must throw
  for (const bare of ['fade', 'dead', 'beef', 'ace', 'FFFFFF', '000']) {
    assert.throws(() => cssColorToArgb(bare), RangeError, `Expected "${bare}" to throw RangeError`);
  }

  // Out-of-range RGB or alpha channels must throw instead of silently clamping
  for (const outOfRange of [
    'rgb(300, 0, 0)',
    'rgb(-1, 0, 0)',
    'rgb(0, 256, 0)',
    'rgb(0, 0, 999)',
    'rgb(256 0 0 / 0.5)',
    'rgba(0, 0, 0, 1.5)',
    'rgba(0, 0, 0, -0.1)',
    'rgb(0 0 0 / 120%)',
    'rgb(0 0 0 / -10%)',
  ]) {
    assert.throws(
      () => cssColorToArgb(outOfRange),
      RangeError,
      `Expected "${outOfRange}" to throw RangeError`,
    );
  }

  // Mixed comma/space syntax must throw
  for (const mixed of ['rgb(10, 20 30)', 'rgb(10, 20, 30 / 0.5)', 'rgb(10 20 30, 0.5)']) {
    assert.throws(() => cssColorToArgb(mixed), RangeError, `Expected "${mixed}" to throw RangeError`);
  }
});

test('Regression #7 & #10: @rspreadsheet/theme package metadata, licenses, sideEffects, and clean dist', () => {
  const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
  assert.deepEqual(pkgJson.sideEffects, ['./dist/tokens.css']);
  assert.ok(pkgJson.files.includes('LICENSE-MIT'));
  assert.ok(pkgJson.files.includes('LICENSE-APACHE'));
  assert.ok(pkgJson.files.includes('LICENSE-LUCIDE'));
  assert.equal(fs.existsSync(path.join(pkgRoot, 'LICENSE-MIT')), true);
  assert.equal(fs.existsSync(path.join(pkgRoot, 'LICENSE-APACHE')), true);

  const distFiles = fs.readdirSync(path.join(pkgRoot, 'dist'));
  assert.equal(
    distFiles.filter((f) => f.endsWith('.map')).length,
    0,
    'Published dist/ must not contain broken .map files',
  );
});

test('the brand logo is self-contained, readable on light and dark, and the same in every copy', () => {
  for (const svg of [BRAND_LOGO_SVG, BRAND_LOGO_SMALL_SVG]) {
    assert.ok(svg.startsWith('<svg ') && svg.endsWith('</svg>'));
    assert.ok(svg.includes('viewBox="0 0 1024 1024"'));
    assert.ok(!svg.includes(' id="'), 'no ids: a page can hold the logo several times');
    assert.ok(svg.length < 2400, 'the logo stays small enough to inline');
    for (const color of ['#E74722', '#FE7430', '#07B1D0', '#162133', '#0F1629', '#fff']) {
      assert.ok(svg.includes(`"${color}"`), `the logo keeps its ${color}`);
    }
  }
  assert.ok(wcagContrastRatio('#FFFFFF', '#0F1629') >= 4.5, 'the R on its outline');
  assert.ok(wcagContrastRatio('#162133', LIGHT_CANVAS_TOKENS.headerBg) >= 3.0, 'the sheet on a light header');
  assert.ok(wcagContrastRatio('#E74722', DARK_CANVAS_TOKENS.headerBg) >= 3.0, 'the red on a dark header');
  assert.ok(wcagContrastRatio('#07B1D0', DARK_CANVAS_TOKENS.headerBg) >= 3.0, 'the cyan on a dark header');

  const desktopUi = path.join(pkgRoot, '../../apps/desktop/ui');
  assert.equal(fs.readFileSync(path.join(desktopUi, 'favicon.svg'), 'utf8').trim(), BRAND_LOGO_SMALL_SVG);
  const paths = (svg) => [...svg.matchAll(/ d="([^"]+)"/g)].map((m) => m[1]);
  const html = fs.readFileSync(path.join(desktopUi, 'index.html'), 'utf8');
  for (const d of paths(BRAND_LOGO_SMALL_SVG)) {
    assert.equal(html.split(d).length - 1, 2, 'the desktop top bar and About dialog show this logo');
  }

  const defaultSvg = renderBrandLogoSvg();
  assert.ok(defaultSvg.includes('width="28" height="28"'));
  assert.ok(defaultSvg.includes('aria-hidden="true"'));
  assert.deepEqual(paths(renderBrandLogoSvg(31)), paths(BRAND_LOGO_SMALL_SVG));
  assert.deepEqual(paths(renderBrandLogoSvg(32)), paths(BRAND_LOGO_SVG));

  const sizedSvg = renderBrandLogoSvg(32, {
    className: 'rs-logo "brand"',
    ariaLabel: 'RSpreadsheet <Rust>',
  });
  assert.ok(sizedSvg.includes('width="32" height="32"'));
  assert.ok(sizedSvg.includes('class="rs-logo &quot;brand&quot;"'));
  assert.ok(sizedSvg.includes('role="img" aria-label="RSpreadsheet &lt;Rust&gt;"'));

  // Invalid sizes fall back safely to 28px
  assert.ok(renderBrandLogoSvg(0).includes('width="28" height="28"'));
  assert.ok(renderBrandLogoSvg(-5).includes('width="28" height="28"'));
});
