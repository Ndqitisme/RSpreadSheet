#!/usr/bin/env node
/**
 * RSpreadsheet i18n Linter (`vi-VN` / `en-US` / `zh-CN`).
 * Checks key symmetry, unused `ChromeMessages` keys, inline `{ vi, en, zh }` blocks,
 * that every pack in `locales/packs` translates them, and Vietnamese copy rules (`Xoá` -> `Xóa`, spreadsheet-row `hàng` -> `dòng`).
 * Licensed under MIT OR Apache-2.0.
 */

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

// JS `\b` is ASCII-only and fails after Vietnamese diacritics, so use Unicode letter boundaries.
const FORBIDDEN_XOA_RE = /(?<![\p{L}\p{N}_])xoá(?![\p{L}\p{N}_])/iu;
const ROW_HANG_CONTEXT_RE =
  /(?<![\p{L}\p{N}_])(?:chèn|xóa|xoá|ẩn|hiện|cố định|tách|gộp|sao chép|cắt|dán|di chuyển|lọc|sắp xếp|chọn|số|tổng số|theo|từng|mỗi|các|nhiều|chiều cao|độ cao|tiêu đề)\s+hàng(?![\p{L}\p{N}_])|(?<![\p{L}\p{N}_])hàng\s+(?:trống|đầu|cuối|tiêu đề|trùng|trùng lặp|trên|dưới|kế tiếp|trước|sau|này|đã chọn|ẩn|và cột|\/cột)(?![\p{L}\p{N}_])/iu;
const BUSINESS_HANG_RE =
  /(?<![\p{L}\p{N}_])(?:kho|đơn|khách|mặt|mã|tên|cửa|gian|bán|nhập|xuất|giao|nhận|đặt|ngân|nhà|hải|thương|sản phẩm|danh mục)\s+hàng(?![\p{L}\p{N}_])|(?<![\p{L}\p{N}_])hàng\s+(?:hóa|hoá|tồn|mới|nhập|xuất)(?![\p{L}\p{N}_])/giu;

function skipString(src, start) {
  const quote = src[start];
  let i = start + 1;
  while (i < src.length) {
    const ch = src[i];
    if (ch === '\\') { i += 2; continue; }
    if (quote === '`' && ch === '$' && src[i + 1] === '{') {
      i = findMatchingBrace(src, i + 1) + 1;
      continue;
    }
    if (ch === quote) return i + 1;
    i += 1;
  }
  return src.length;
}

function skipComment(src, start) {
  if (src[start + 1] === '/') {
    const nl = src.indexOf('\n', start + 2);
    return nl < 0 ? src.length : nl + 1;
  }
  if (src[start + 1] === '*') {
    const end = src.indexOf('*/', start + 2);
    return end < 0 ? src.length : end + 2;
  }
  return start + 1;
}

function findMatchingBrace(src, openIndex) {
  let depth = 0;
  let i = openIndex;
  while (i < src.length) {
    const ch = src[i];
    if (ch === '\'' || ch === '"' || ch === '`') { i = skipString(src, i); continue; }
    if (ch === '/' && (src[i + 1] === '/' || src[i + 1] === '*')) { i = skipComment(src, i); continue; }
    if (ch === '{') depth += 1;
    else if (ch === '}') {
      depth -= 1;
      if (depth === 0) return i;
    }
    i += 1;
  }
  return -1;
}

function lineNumberAt(src, offset) {
  let line = 1;
  for (let i = 0; i < offset && i < src.length; i += 1) {
    if (src[i] === '\n') line += 1;
  }
  return line;
}

function unquoteSimpleLiteral(raw) {
  const trimmed = raw.trim();
  if (trimmed.length < 2) return '';
  const q = trimmed[0];
  if ((q !== '\'' && q !== '"' && q !== '`') || trimmed[trimmed.length - 1] !== q) return trimmed;
  return trimmed.slice(1, -1).replace(/\\n/g, '\n').replace(/\\t/g, '\t').replace(/\\'/g, '\'').replace(/\\"/g, '"');
}

function skipTrivia(src, start, end) {
  let i = start;
  while (i < end) {
    const ch = src[i];
    if (/\s|,/.test(ch)) i += 1;
    else if (ch === '/' && (src[i + 1] === '/' || src[i + 1] === '*')) i = skipComment(src, i);
    else break;
  }
  return i;
}

function scanValueEnd(src, start, limit) {
  let i = start;
  let paren = 0;
  let brace = 0;
  let bracket = 0;
  while (i < limit) {
    const ch = src[i];
    if (ch === '\'' || ch === '"' || ch === '`') { i = skipString(src, i); continue; }
    if (ch === '/' && (src[i + 1] === '/' || src[i + 1] === '*')) { i = skipComment(src, i); continue; }
    if (ch === '(') paren += 1;
    else if (ch === ')') paren -= 1;
    else if (ch === '{') brace += 1;
    else if (ch === '}') brace -= 1;
    else if (ch === '[') bracket += 1;
    else if (ch === ']') bracket -= 1;
    else if (ch === ',' && paren === 0 && brace === 0 && bracket === 0) break;
    i += 1;
  }
  return i;
}

function parseNestedIfObject(src, valStart, valEnd, rawValue) {
  const looksNested =
    (rawValue.startsWith('{') && rawValue.endsWith('}')) ||
    /Object\.freeze\(\s*\{[\s\S]*\}\s*\)$/.test(rawValue);
  if (!looksNested) return null;
  const absOpen = src.indexOf('{', valStart);
  if (absOpen < valStart || absOpen >= valEnd) return null;
  const absClose = findMatchingBrace(src, absOpen);
  return absClose > absOpen && absClose <= valEnd ? parseObjectEntries(src, absOpen, absClose) : null;
}

function parseObjectEntries(src, openBrace, closeBrace) {
  const entries = new Map();
  let i = openBrace + 1;
  while (i < closeBrace) {
    i = skipTrivia(src, i, closeBrace);
    if (i >= closeBrace) break;
    const keyStart = i;
    let key = '';
    if (src[i] === '\'' || src[i] === '"') {
      const end = skipString(src, i);
      key = unquoteSimpleLiteral(src.slice(i, end));
      i = end;
    } else if (/[A-Za-z_$]/.test(src[i])) {
      while (i < closeBrace && /[A-Za-z0-9_$]/.test(src[i])) i += 1;
      key = src.slice(keyStart, i);
    } else {
      i += 1;
      continue;
    }
    while (i < closeBrace && /\s/.test(src[i])) i += 1;
    if (src[i] !== ':') {
      while (i < closeBrace && src[i] !== ',') i += 1;
      continue;
    }
    const valStart = i + 1;
    const valEnd = scanValueEnd(src, valStart, closeBrace);
    const rawValue = src.slice(valStart, valEnd).trim();
    entries.set(key, {
      key,
      line: lineNumberAt(src, keyStart),
      rawValue,
      text: unquoteSimpleLiteral(rawValue),
      nested: parseNestedIfObject(src, valStart, valEnd, rawValue),
    });
    i = valEnd;
  }
  return entries;
}

function extractConstObject(src, constName) {
  const re = new RegExp(`(?:export\\s+)?const\\s+${constName}\\b[^=]*=\\s*(?:Object\\.freeze\\s*\\(\\s*)?\\{`);
  const match = re.exec(src);
  if (!match) return null;
  const openBrace = match.index + match[0].length - 1;
  const closeBrace = findMatchingBrace(src, openBrace);
  return closeBrace < 0 ? null : parseObjectEntries(src, openBrace, closeBrace);
}

function flattenEntries(map, prefix = '') {
  const flat = new Map();
  for (const [key, entry] of map.entries()) {
    const fullKey = prefix ? `${prefix}.${key}` : key;
    if (entry.nested && entry.nested.size > 0) {
      for (const [k, v] of flattenEntries(entry.nested, fullKey).entries()) flat.set(k, v);
    } else {
      flat.set(fullKey, entry);
    }
  }
  return flat;
}

function checkVietnameseCopy(fileRel, keyLabel, text, line, errors) {
  if (!text) return;
  if (FORBIDDEN_XOA_RE.test(text)) {
    errors.push({
      severity: 'error',
      rule: 'VI-TONE-XOA',
      file: fileRel,
      line,
      message: `${keyLabel}: old tone placement "Xoá/xoá" detected; use "Xóa/xóa" (${JSON.stringify(text)})`,
    });
  }
  const stripped = text.replace(BUSINESS_HANG_RE, '');
  if (ROW_HANG_CONTEXT_RE.test(stripped)) {
    errors.push({
      severity: 'error',
      rule: 'VI-TERM-HANG',
      file: fileRel,
      line,
      message: `${keyLabel}: use "dòng" instead of "hàng" for spreadsheet rows (${JSON.stringify(text)})`,
    });
  }
}

function compareLocaleTables(fileRel, tables, errors) {
  const localeNames = Object.keys(tables);
  const allKeys = new Set();
  for (const flat of Object.values(tables)) {
    for (const k of flat.keys()) allKeys.add(k);
  }
  for (const key of allKeys) {
    const missing = localeNames.filter((loc) => !tables[loc].has(key));
    if (missing.length > 0) {
      const presentLoc = localeNames.find((loc) => tables[loc].has(key));
      errors.push({
        severity: 'error',
        rule: 'I18N-KEY-ASYMMETRY',
        file: fileRel,
        line: presentLoc ? tables[presentLoc].get(key).line : 1,
        message: `Key "${key}" is missing in locale(s): ${missing.join(', ')}`,
      });
    }
  }
  if (tables['vi-VN']) {
    for (const [key, entry] of tables['vi-VN'].entries()) {
      checkVietnameseCopy(fileRel, key, entry.text, entry.line, errors);
    }
  }
}

function collectFilesRecursive(dir, exts) {
  const out = [];
  if (!fs.existsSync(dir)) return out;
  for (const item of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, item.name);
    if (item.isDirectory()) out.push(...collectFilesRecursive(full, exts));
    else if (exts.some((ext) => item.name.endsWith(ext))) out.push(full);
  }
  return out;
}

function checkUnusedChromeKeys(rootDir, chromeKeys, chromeRel, warnings) {
  const searchDirs = ['core', 'embed', 'react'].map((p) => path.join(rootDir, 'packages', p, 'src'));
  const files = searchDirs.flatMap((d) => collectFilesRecursive(d, ['.ts', '.tsx']));
  const combinedSources = files.map((filePath) => {
    let content = fs.readFileSync(filePath, 'utf8');
    if (path.relative(rootDir, filePath).replaceAll('\\', '/') === chromeRel) {
      content = content.replace(/export interface ChromeMessages\s*\{[\s\S]*?\n\}/, '');
      for (const name of ['VI_VN_MESSAGES', 'EN_US_MESSAGES', 'ZH_CN_MESSAGES']) {
        content = content.replace(
          new RegExp(`export const ${name}: ChromeMessages = Object\\.freeze\\(\\{[\\s\\S]*?\\n\\}\\);`),
          '',
        );
      }
    }
    return content;
  });
  const haystack = combinedSources.join('\n');
  for (const [key, entry] of chromeKeys.entries()) {
    // `messages.key`, a key passed by name ('key'), or destructured from the messages.
    if (!new RegExp(`(?:\\.${key}\\b|['"]${key}['"]|^\\s+${key},$)`, 'm').test(haystack)) {
      warnings.push({
        severity: 'warn',
        rule: 'I18N-UNUSED-KEY',
        file: chromeRel,
        line: entry.line,
        message: `ChromeMessages key "${key}" is defined but not referenced across core/embed/react`,
      });
    }
  }
}

function checkInlineFeatureObjects(rootDir, errors) {
  const featuresDir = path.join(rootDir, 'packages', 'core', 'src', 'features');
  if (!fs.existsSync(featuresDir)) return 0;
  let checkedBlocks = 0;
  for (const filePath of collectFilesRecursive(featuresDir, ['.ts'])) {
    const src = fs.readFileSync(filePath, 'utf8');
    const rel = path.relative(rootDir, filePath).replaceAll('\\', '/');
    const blockStartRe = /(?:\bsay\s*\(\s*|\blabel\s*:\s*)\{/g;
    let match;
    while ((match = blockStartRe.exec(src)) !== null) {
      const openBrace = match.index + match[0].length - 1;
      const closeBrace = findMatchingBrace(src, openBrace);
      if (closeBrace < 0) continue;
      const entries = parseObjectEntries(src, openBrace, closeBrace);
      if (!entries.has('vi') && !entries.has('en') && !entries.has('zh')) continue;
      checkedBlocks += 1;
      const missing = ['vi', 'en', 'zh'].filter((loc) => !entries.has(loc));
      if (missing.length > 0) {
        errors.push({
          severity: 'error',
          rule: 'I18N-INLINE-MISSING',
          file: rel,
          line: lineNumberAt(src, openBrace),
          message: `Inline localized object is missing locale(s): ${missing.join(', ')}`,
        });
      }
      const viEntry = entries.get('vi');
      if (viEntry) checkVietnameseCopy(rel, 'inline.vi', viEntry.text, viEntry.line, errors);
    }
  }
  return checkedBlocks;
}

/** Packs find a text by its English, so each must hold all of them, and none may be put together at run time. */
function checkPackCoverage(rootDir, errors) {
  const srcDir = path.join(rootDir, 'packages', 'core', 'src');
  const packsDir = path.join(srcDir, 'locales', 'packs');
  if (!fs.existsSync(packsDir)) return 0;
  const texts = new Map();
  for (const filePath of collectFilesRecursive(srcDir, ['.ts'])) {
    const rel = path.relative(rootDir, filePath).replaceAll('\\', '/');
    // Engine errors are found by their code.
    if (rel.includes('/locales/') || rel.endsWith('/engine-errors.ts')) continue;
    const src = fs.readFileSync(filePath, 'utf8');
    const pairRe = /(?:\bvi:|\bt\()\s*(?=['"`])/g;
    let match;
    while ((match = pairRe.exec(src)) !== null) {
      const viEnd = skipString(src, pairRe.lastIndex);
      const en = /^,\s*(?:en:\s*)?(?=['"`])/.exec(src.slice(viEnd, viEnd + 80));
      if (!en) continue;
      const start = viEnd + en[0].length;
      const raw = src.slice(start, skipString(src, start));
      const line = lineNumberAt(src, start);
      if (raw.startsWith('`') && raw.includes('${')) {
        errors.push({
          severity: 'error',
          rule: 'I18N-INTERPOLATED',
          file: rel,
          line,
          message: `Use {0} and \`values\` instead of an interpolated text: ${raw}`,
        });
      } else if (!texts.has(unquoteSimpleLiteral(raw))) {
        texts.set(unquoteSimpleLiteral(raw), { rel, line });
      }
    }
  }
  for (const filePath of collectFilesRecursive(packsDir, ['.ts'])) {
    const features = extractConstObject(fs.readFileSync(filePath, 'utf8'), 'LOCALE_PACK')?.get('features')?.nested;
    for (const [text, { rel, line }] of texts) {
      if (features?.get(text)?.text) continue;
      errors.push({
        severity: 'error',
        rule: 'I18N-PACK-MISSING',
        file: rel,
        line,
        message: `${path.basename(filePath, '.ts')} does not translate ${JSON.stringify(text)}`,
      });
    }
  }
  return texts.size;
}

export function lintI18n({ rootDir, failOnUnused = false } = {}) {
  const resolvedRoot = path.resolve(rootDir ?? process.cwd());
  const errors = [];
  const warnings = [];
  const stats = { tablesChecked: 0, keysChecked: 0, inlineBlocksChecked: 0, packTextsChecked: 0 };
  const tableSpecs = [
    {
      rel: 'packages/core/src/chrome.ts',
      consts: { 'vi-VN': 'VI_VN_MESSAGES', 'en-US': 'EN_US_MESSAGES', 'zh-CN': 'ZH_CN_MESSAGES' },
      checkUnused: true,
    },
    {
      rel: 'packages/viewer/src/i18n.ts',
      consts: { 'vi-VN': 'VI_VN', 'en-US': 'EN_US', 'zh-CN': 'ZH_CN' },
      checkUnused: false,
    },
  ];
  for (const spec of tableSpecs) {
    const absPath = path.join(resolvedRoot, spec.rel);
    if (!fs.existsSync(absPath)) continue;
    const src = fs.readFileSync(absPath, 'utf8');
    const extracted = {};
    for (const [locale, constName] of Object.entries(spec.consts)) {
      const obj = extractConstObject(src, constName);
      if (!obj) {
        errors.push({
          severity: 'error',
          rule: 'I18N-TABLE-NOT-FOUND',
          file: spec.rel,
          line: 1,
          message: `Expected locale table constant "${constName}" (${locale}) was not found`,
        });
      } else {
        extracted[locale] = flattenEntries(obj);
      }
    }
    if (Object.keys(extracted).length === Object.keys(spec.consts).length) {
      stats.tablesChecked += 1;
      stats.keysChecked += extracted['vi-VN'].size;
      compareLocaleTables(spec.rel, extracted, errors);
      if (spec.checkUnused) checkUnusedChromeKeys(resolvedRoot, extracted['vi-VN'], spec.rel, warnings);
    }
  }
  stats.inlineBlocksChecked = checkInlineFeatureObjects(resolvedRoot, errors);
  stats.packTextsChecked = checkPackCoverage(resolvedRoot, errors);
  const effectiveErrors = failOnUnused ? [...errors, ...warnings] : errors;
  return { ok: effectiveErrors.length === 0, stats, errors, warnings };
}

function main() {
  const args = process.argv.slice(2);
  let rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
  let failOnUnused = false;
  let asJson = false;
  for (let i = 0; i < args.length; i += 1) {
    if (args[i] === '--root' && args[i + 1]) { rootDir = path.resolve(args[i + 1]); i += 1; }
    else if (args[i] === '--fail-on-unused') failOnUnused = true;
    else if (args[i] === '--json') asJson = true;
    else if (args[i] === '-h' || args[i] === '--help') {
      console.log('Usage: node scripts/lint-i18n.mjs [--root <dir>] [--fail-on-unused] [--json]');
      process.exit(0);
    }
  }
  const report = lintI18n({ rootDir, failOnUnused });
  if (asJson) {
    console.log(JSON.stringify(report, null, 2));
  } else {
    console.log(
      `[lint-i18n] checked ${report.stats.tablesChecked} table set(s) (${report.stats.keysChecked} keys) + ${report.stats.inlineBlocksChecked} inline block(s) + ${report.stats.packTextsChecked} text(s) per language pack -> ${report.errors.length} error(s), ${report.warnings.length} warning(s)`,
    );
    for (const item of [...report.errors, ...report.warnings]) {
      console.log(`  [${item.severity.toUpperCase()}][${item.rule}] ${item.file}:${item.line} — ${item.message}`);
    }
  }
  process.exit(report.ok ? 0 : 1);
}

const isDirectRun =
  process.argv[1] !== undefined &&
  path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url));
if (isDirectRun) main();
