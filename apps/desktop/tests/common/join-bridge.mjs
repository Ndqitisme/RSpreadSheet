/**
 * Joins `desktop-bridge.js` and the modules it imports into one script, because the test harnesses run it
 * in a VM without a module loader. Package imports stay, one per package, at the top.
 *
 * Usage: node join-bridge.mjs <ui folder> <output file>
 */
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const IMPORT = /^import \{([^}]*)\} from '([^']+)';\n/gm;

/** Core functions the Rust harnesses do not mock. */
const CORE_STUBS = `
const normalizeSupportedLocale = (raw) =>
  ({ vi: 'vi-VN', en: 'en-US', zh: 'zh-CN' })[String(raw).slice(0, 2).toLowerCase()] ?? String(raw);
const detectBrowserLocale = () => normalizeSupportedLocale(navigator?.language ?? 'en-US');
const shortcutText = (text) => text;
const shortcutTexts = (messages) => messages;
const formatRangeAddress = (r) => \`R\${r.startRow}C\${r.startCol}:R\${r.endRow}C\${r.endCol}\`;
`;

export function joinBridge(uiDir, prelude = '') {
  const seen = new Set();
  const packages = new Map();
  let body = '';
  (function add(file) {
    if (seen.has(file)) return;
    seen.add(file);
    const source = fs.readFileSync(path.join(uiDir, file), 'utf8').replaceAll('\r\n', '\n');
    const own = source.replace(IMPORT, (_all, names, from) => {
      if (from.startsWith('./')) add(from.slice(2));
      else packages.set(from, new Set([...(packages.get(from) ?? []), ...names.split(',').map((n) => n.trim()).filter(Boolean)]));
      return '';
    });
    body += `${own.replace(/^export /gm, '')}\n`;
  })('desktop-bridge.js');
  const imports = [...packages].map(([from, names]) => `import { ${[...names].join(', ')} } from '${from}';\n`);
  return imports.join('') + prelude + body;
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) {
  fs.writeFileSync(process.argv[3], joinBridge(process.argv[2], CORE_STUBS));
}
