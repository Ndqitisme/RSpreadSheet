#!/usr/bin/env node
/**
 * Builds the self-contained `@rspreadsheet/embed` package (`packages/embed/dist/`) and the
 * drop-in static deployment folder `artifacts/embed/rspreadsheet/` (Viewer + Editor IIFEs,
 * content-hashed `.wasm`/`.wasm.gz` & lazy `.xls`/full loaders, licenses, README.zh-CN.md,
 * and VERSION.json with clean/dirty git commit stamping).
 *
 * Usage:
 *   node scripts/build-embed.mjs                  # Build packages/embed/dist/ AND artifacts/embed/rspreadsheet/
 *   node scripts/build-embed.mjs --package-only   # Build self-contained packages/embed/dist/ only (used by `pnpm build`)
 *   node scripts/build-embed.mjs --require-readme # Fail if packages/embed/README.zh-CN.md is missing
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { spawnSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import vm from 'node:vm';
import zlib from 'node:zlib';

import {
  REPO_ROOT,
  WASM_OPT_FLAGS,
  findWasmOpt,
  loadEsbuild,
  patchWasmGlueForTrapReset,
  resolveTscJsPath,
  runChecked,
  safeRealpath,
} from './lib/build-common.mjs';

const EMBED_PKG_DIR = path.join(REPO_ROOT, 'packages', 'embed');
const EMBED_DIST_DIR = path.join(EMBED_PKG_DIR, 'dist');
const VIEWER_PKG_DIR = path.join(REPO_ROOT, 'packages', 'viewer');
const ARTIFACT_OUT_DIR = path.join(REPO_ROOT, 'artifacts', 'embed', 'rspreadsheet');

function shortHash(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex').slice(0, 8);
}

function sha256Hex(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

/**
 * Reads short HEAD commit SHA and working-tree cleanliness via `git status --porcelain`.
 * When uncommitted or untracked changes exist, appends `-dirty` to `gitCommit` and sets `gitDirty: true`.
 */
export function readGitVersionInfo(cwd = REPO_ROOT) {
  const headRes = spawnSync('git', ['rev-parse', '--short', 'HEAD'], {
    cwd,
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', 'ignore'],
  });
  const sha = headRes.status === 0 ? headRes.stdout.trim() : 'unknown';

  const statusRes = spawnSync('git', ['status', '--porcelain'], {
    cwd,
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', 'ignore'],
  });
  const gitDirty = statusRes.status === 0 && statusRes.stdout.trim().length > 0;
  const gitCommit = gitDirty && sha !== 'unknown' ? `${sha}-dirty` : sha;
  return { gitCommit, gitDirty };
}

/**
 * esbuild plugin for browser IIFE / ESM lazy-chunk bundling:
 * 1. Injects `export function __rspreadsheet_reset()` into `rspreadsheet_wasm.js` /
 *    `rspreadsheet_viewer.js` if absent so trap recovery cleanly re-instantiates
 *    `WebAssembly.Instance` & `Memory` inside an IIFE without `import.meta.url`.
 * 2. Replaces unused dynamic fallback bare imports (`@rspreadsheet/wasm`, `@rspreadsheet/wasm-xls`,
 *    `@rspreadsheet/collab`, `node:fs/promises`, `node:zlib`) with zero-byte runtime stubs so
 *    esbuild produces 100% self-contained browser bundles with 0 B collab/xls startup weight.
 *    The LAN client ships in the editor extras file (`bundleCollab`), which `setCollabLoader` points to.
 */
const B91_ALPHABET = (() => {
  let out = '';
  for (let c = 33; c <= 126; c++) {
    if (c === 34 || c === 92 || c === 96) continue;
    out += String.fromCharCode(c);
  }
  return out;
})();

function encodeBase91(buf) {
  let bitAcc = 0;
  let bitCount = 0;
  let out = '';
  for (let i = 0; i < buf.length; i++) {
    bitAcc |= buf[i] << bitCount;
    bitCount += 8;
    if (bitCount > 13) {
      let val = bitAcc & 8191;
      if (val > 88) {
        bitAcc >>= 13;
        bitCount -= 13;
      } else {
        val = bitAcc & 16383;
        bitAcc >>= 14;
        bitCount -= 14;
      }
      out += B91_ALPHABET[val % 91] + B91_ALPHABET[(val / 91) | 0];
    }
  }
  if (bitCount > 0) {
    out += B91_ALPHABET[bitAcc % 91];
    if (bitCount > 7 || bitAcc > 90) {
      out += B91_ALPHABET[(bitAcc / 91) | 0];
    }
  }
  return out;
}

const B91_INFLATE_MODULE_ID = 'virtual:rs-b91-inflate';
const B91_INFLATE_RUNTIME_ESM = `
function buildHuffTree(lens, count) {
  const blCount = new Int32Array(16);
  const nextCode = new Int32Array(16);
  let maxBits = 0;
  for (let i = 0; i < count; i++) {
    const l = lens[i];
    if (l > 0) {
      blCount[l]++;
      if (l > maxBits) maxBits = l;
    }
  }
  if (maxBits === 0) return { table: new Int32Array(2), maxBits: 1 };
  let code = 0;
  for (let b = 1; b <= 15; b++) {
    code = (code + blCount[b - 1]) << 1;
    nextCode[b] = code;
  }
  const table = new Int32Array(1 << maxBits).fill(-1);
  for (let sym = 0; sym < count; sym++) {
    const l = lens[sym];
    if (l === 0) continue;
    let c = nextCode[l]++;
    let rev = 0;
    for (let j = 0; j < l; j++) {
      rev = (rev << 1) | (c & 1);
      c >>= 1;
    }
    const step = 1 << l;
    const packed = (sym << 4) | l;
    for (let idx = rev; idx < table.length; idx += step) table[idx] = packed;
  }
  return { table, maxBits };
}

export function unpackB91Deflate(str, rawLen) {
  const T = new Int32Array(128).fill(-1);
  for (let c = 33, i = 0; c <= 126; c++) {
    if (c !== 34 && c !== 92 && c !== 96) T[c] = i++;
  }
  const src = [];
  let v = -1;
  let b = 0;
  let n = 0;
  for (let i = 0; i < str.length; i++) {
    const c = T[str.charCodeAt(i)];
    if (c < 0) continue;
    if (v < 0) {
      v = c;
    } else {
      v += c * 91;
      b |= v << n;
      n += (v & 8191) > 88 ? 13 : 14;
      do {
        src.push(b & 255);
        b >>= 8;
        n -= 8;
      } while (n > 7);
      v = -1;
    }
  }
  if (v >= 0) src.push((b | (v << n)) & 255);

  const out = new Uint8Array(rawLen);
  let op = 0;
  let pos = 0;
  const bits = (k) => {
    let r = 0;
    for (let i = 0; i < k; i++, pos++) {
      r |= (((src[pos >> 3] || 0) >> (pos & 7)) & 1) << i;
    }
    return r;
  };
  const decodeSym = (tree) => {
    let look = 0;
    for (let i = 0; i < tree.maxBits; i++) {
      const p = pos + i;
      look |= (((src[p >> 3] || 0) >> (p & 7)) & 1) << i;
    }
    const entry = tree.table[look];
    pos += entry & 15;
    return entry >> 4;
  };

  const FIXED_LIT = new Uint8Array(288);
  FIXED_LIT.fill(8, 0, 144);
  FIXED_LIT.fill(9, 144, 256);
  FIXED_LIT.fill(7, 256, 280);
  FIXED_LIT.fill(8, 280, 288);
  const FIXED_DST = new Uint8Array(32).fill(5);
  const LEN_BASE = [3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258];
  const LEN_EXT = [0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0];
  const DST_BASE = [1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577];
  const DST_EXT = [0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13];
  const CL_ORD = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15];

  let bfinal = 0;
  while (!bfinal) {
    bfinal = bits(1);
    const btype = bits(2);
    if (btype === 0) {
      pos = (pos + 7) & ~7;
      const len = bits(16);
      bits(16);
      let byteIdx = pos >> 3;
      for (let i = 0; i < len; i++) out[op++] = src[byteIdx++];
      pos = byteIdx << 3;
      continue;
    }
    let litTree;
    let dstTree;
    if (btype === 1) {
      litTree = buildHuffTree(FIXED_LIT, 288);
      dstTree = buildHuffTree(FIXED_DST, 32);
    } else {
      const hlit = bits(5) + 257;
      const hdist = bits(5) + 1;
      const hclen = bits(4) + 4;
      const clLens = new Uint8Array(19);
      for (let i = 0; i < hclen; i++) clLens[CL_ORD[i]] = bits(3);
      const clTree = buildHuffTree(clLens, 19);
      const allLens = new Uint8Array(hlit + hdist);
      for (let i = 0; i < hlit + hdist; ) {
        const s = decodeSym(clTree);
        if (s < 16) {
          allLens[i++] = s;
        } else if (s === 16) {
          let rep = bits(2) + 3;
          const prev = allLens[i - 1];
          while (rep-- > 0) allLens[i++] = prev;
        } else if (s === 17) {
          i += bits(3) + 3;
        } else {
          i += bits(7) + 11;
        }
      }
      litTree = buildHuffTree(allLens, hlit);
      dstTree = buildHuffTree(allLens.subarray(hlit), hdist);
    }
    for (;;) {
      const sym = decodeSym(litTree);
      if (sym === 256) break;
      if (sym < 256) {
        out[op++] = sym;
      } else {
        const li = sym - 257;
        const length = LEN_BASE[li] + bits(LEN_EXT[li]);
        const di = decodeSym(dstTree);
        const dist = DST_BASE[di] + bits(DST_EXT[di]);
        for (let i = 0; i < length; i++) {
          out[op] = out[op - dist];
          op++;
        }
      }
    }
  }
  return new TextDecoder().decode(out);
}
`;

const zopfli = () => createRequire(path.join(EMBED_PKG_DIR, 'package.json'))('@gfx/zopfli');

let cachedVerifyUnpacker = null;
async function packDeflateBase91CallExpr(rawText, fnIdent = '__rsUnpackB91') {
  const rawBuf = Buffer.from(rawText, 'utf8');
  // Plain deflate to the browser, about 4% smaller than level 9.
  const deflated = Buffer.from(await zopfli().deflateAsync(rawBuf, { numiterations: 15 }));
  const encoded = encodeBase91(deflated);
  if (!cachedVerifyUnpacker) {
    const sandbox = { Uint8Array, Int32Array, TextDecoder };
    vm.runInNewContext(B91_INFLATE_RUNTIME_ESM.replace('export function ', 'function '), sandbox);
    cachedVerifyUnpacker = sandbox.unpackB91Deflate;
  }
  const restored = cachedVerifyUnpacker(encoded, rawBuf.length);
  if (restored !== rawText) {
    throw new Error('packDeflateBase91CallExpr lossless round-trip assertion failed');
  }
  return `${fnIdent}(${JSON.stringify(encoded)},${rawBuf.length})`;
}

async function packCoreChromeModule(filePath, esbuild) {
  let src = `import { unpackB91Deflate as __rsUnpackB91 } from "${B91_INFLATE_MODULE_ID}";\n` + fs.readFileSync(filePath, 'utf8');
  const chromeMod = await import(pathToFileURL(filePath).href);
  const keys = Object.keys(chromeMod.VI_VN_MESSAGES);
  const enKeys = Object.keys(chromeMod.EN_US_MESSAGES);
  const zhKeys = Object.keys(chromeMod.ZH_CN_MESSAGES);
  const mStart = src.indexOf('export const VI_VN_MESSAGES');
  const mEnd = src.indexOf('export function formatSheetNameList');
  const symmetric =
    mStart >= 0 &&
    mEnd > mStart &&
    keys.length === enKeys.length &&
    keys.length === zhKeys.length &&
    keys.every(
      (k, idx) =>
        k === enKeys[idx] &&
        k === zhKeys[idx] &&
        !k.includes('|') &&
        !String(chromeMod.VI_VN_MESSAGES[k]).includes('\0') &&
        !String(chromeMod.EN_US_MESSAGES[k]).includes('\0') &&
        !String(chromeMod.ZH_CN_MESSAGES[k]).includes('\0'),
    );
  if (symmetric) {
    const viVals = keys.map((k) => chromeMod.VI_VN_MESSAGES[k]).join('\0');
    const enVals = keys.map((k) => chromeMod.EN_US_MESSAGES[k]).join('\0');
    const zhVals = keys.map((k) => chromeMod.ZH_CN_MESSAGES[k]).join('\0');
    const combined = `${keys.join('|')}\x01${viVals}\x01${enVals}\x01${zhVals}`;
    const unpackExpr = await packDeflateBase91CallExpr(combined, '__rsUnpackB91');
    const packed =
      `const [_KS,_VS,_ES,_ZS]=${unpackExpr}.split("\\x01");` +
      `const _K=_KS.split("|");` +
      `const _M=(s)=>{const v=s.split("\\0");return Object.freeze(Object.fromEntries(_K.map((k,i)=>[k,v[i]])));};` +
      `export const VI_VN_MESSAGES=_M(_VS);` +
      `export const EN_US_MESSAGES=_M(_ES);` +
      `export const ZH_CN_MESSAGES=_M(_ZS);\n`;
    src = src.slice(0, mStart) + packed + src.slice(mEnd);
  }
  const cssIdx = src.indexOf('export function buildSpreadsheetShadowCss()');
  if (cssIdx >= 0) {
    const minCss = (
      await esbuild.transform(chromeMod.buildSpreadsheetShadowCss(), { loader: 'css', minify: true })
    ).code.trim();
    const cssExpr = await packDeflateBase91CallExpr(minCss, '__rsUnpackB91');
    src =
      src.slice(0, cssIdx) +
      `let _rsCssCache;export function buildSpreadsheetShadowCss(){return _rsCssCache??(_rsCssCache=${cssExpr});}\n`;
  }
  return { contents: src, loader: 'js' };
}

async function packFormulaCatalogModule(filePath) {
  let src = fs.readFileSync(filePath, 'utf8').replace(/\r\n/g, '\n');
  const m = src.match(/const RAW_FUNCTIONS = \[([\s\S]*?)\n\];/);
  if (m) {
    const rows = vm.runInNewContext(`[${m[1]}]`, Object.create(null));
    const safe = rows.every(
      (r) =>
        Array.isArray(r) &&
        r.length === 6 &&
        r.every((c) => typeof c === 'string' && !c.includes('\t') && !c.includes('\n')),
    );
    if (safe) {
      const cats = [...new Set(rows.map((r) => r[1]))];
      const table = rows.map((r) => `${r[0]}\t${cats.indexOf(r[1])}\t${r[2]}\t${r[3]}\t${r[4]}\t${r[5]}`).join('\n');
      const tableExpr = await packDeflateBase91CallExpr(table, '__rsUnpackB91');
      const repl =
        `const _C=${JSON.stringify(cats)};` +
        `const RAW_FUNCTIONS=${tableExpr}.split('\\n').map((l)=>{` +
        `const p=l.split('\\t');return[p[0],_C[+p[1]],p[2],p[3],p[4],p[5]];});`;
      src =
        `import { unpackB91Deflate as __rsUnpackB91 } from "${B91_INFLATE_MODULE_ID}";\n` +
        src.replace(m[0], () => repl);
    }
  }
  return { contents: src, loader: 'js' };
}

async function packEngineErrorsModule(filePath) {
  let src = fs.readFileSync(filePath, 'utf8').replace(/\r\n/g, '\n');
  const m = src.match(/const STATIC_WASM_ERRORS = (\{[\s\S]*?\n\});/);
  const errors = m ? Object.entries(vm.runInNewContext(`(${m[1]})`, Object.create(null))) : [];
  const rows = errors.map(([code, { vi, en, zh }]) => [code, vi, en, zh]);
  const safe =
    rows.length > 0 &&
    rows.every((r) => r.every((c) => typeof c === 'string' && !/[\t\n]/.test(c)));
  if (safe) {
    const table = rows.map((r) => r.join('\t')).join('\n');
    const repl =
      `const STATIC_WASM_ERRORS=Object.fromEntries(${await packDeflateBase91CallExpr(table, '__rsUnpackB91')}` +
      `.split('\\n').map((l)=>{const[c,vi,en,zh]=l.split('\\t');return[c,{vi,en,zh}];}));`;
    src =
      `import { unpackB91Deflate as __rsUnpackB91 } from "${B91_INFLATE_MODULE_ID}";\n` +
      src.replace(m[0], () => repl);
  }
  return { contents: src, loader: 'js' };
}

async function packThemeIconsModule(filePath) {
  let src = fs.readFileSync(filePath, 'utf8').replace(/\r\n/g, '\n');
  const iconsMod = await import(pathToFileURL(filePath).href);
  const start = src.indexOf('export const ICONS = Object.freeze({');
  const end = src.indexOf('export const ICON_NAMES');
  const entries = Object.entries(iconsMod.ICONS);
  const safe =
    start >= 0 &&
    end > start &&
    entries.every(([k, v]) => !k.includes('\t') && !k.includes('\n') && !String(v).includes('\n'));
  if (safe) {
    const table = entries.map(([k, v]) => `${k}\t${v}`).join('\n');
    const expr = await packDeflateBase91CallExpr(table, '__rsUnpackB91');
    const repl =
      `export const ICONS=Object.freeze(Object.fromEntries(${expr}.split('\\n').map((l)=>{` +
      `const i=l.indexOf('\\t');return[l.slice(0,i),l.slice(i+1)];})));\n`;
    src =
      `import { unpackB91Deflate as __rsUnpackB91 } from "${B91_INFLATE_MODULE_ID}";\n` +
      src.slice(0, start) +
      repl +
      src.slice(end);
  }
  return { contents: src, loader: 'js' };
}

function createBrowserIifePlugin({ stripStandaloneBackend = false, bundleCollab = false, esbuild = null } = {}) {
  const stubbedSpecifiers = new Set([
    '@rspreadsheet/wasm',
    '@rspreadsheet/wasm-xls',
    ...(bundleCollab ? [] : ['@rspreadsheet/collab']),
    'node:fs/promises',
    'node:zlib',
  ]);
  return {
    name: 'rspreadsheet-browser-iife',
    setup(build) {
      if (stripStandaloneBackend) {
        build.onResolve({ filter: /^\.\/default-backend\.js$/ }, (args) => {
          if (args.importer && /[\\/]packages[\\/]core[\\/](src|dist)[\\/]/.test(args.importer)) {
            const dir = path.dirname(args.importer);
            const jsCand = path.join(dir, 'empty-placeholder-backend.js');
            return { path: fs.existsSync(jsCand) ? jsCand : path.join(dir, 'empty-placeholder-backend.ts') };
          }
          return null;
        });
        // The rarely used dialogs are a file of their own: `setExtrasLoader` says where.
        build.onResolve({ filter: /^\.\/extras\.js$/ }, (args) =>
          args.kind === 'dynamic-import' ? { path: '@rspreadsheet/extras', namespace: 'rs-iife-no-extras' } : null,
        );
        build.onLoad({ filter: /.*/, namespace: 'rs-iife-no-extras' }, () => ({ contents: 'export {}', loader: 'js' }));
        // The 29 extra locale packs load on demand via `setLocaleLoader` in `editor-iife.ts` so startup stays <= 2.2 MiB.
        build.onLoad({ filter: /[\\/]packages[\\/]core[\\/]dist[\\/]locales[\\/]loader\.js$/ }, (args) => {
          const src = fs
            .readFileSync(args.path, 'utf8')
            .replace(/import\(`\.\/packs\/\$\{code\.toLowerCase\(\)\}\.js`\)/g, 'Promise.resolve({})');
          return { contents: src, loader: 'js' };
        });
        build.onResolve({ filter: /^\.\/smart-data-ops\.js$/ }, (args) => {
          if (args.importer && /[\\/]packages[\\/]core[\\/](src|dist)[\\/]/.test(args.importer)) {
            return { path: args.path, namespace: 'rs-iife-wasm-smart-stub' };
          }
          return null;
        });
        build.onLoad({ filter: /.*/, namespace: 'rs-iife-wasm-smart-stub' }, () => ({
          contents:
            'const w=()=>{throw new Error("WASM engine required")};' +
            'export {w as fallbackChangeCase,w as fallbackColumnStats,w as fallbackConvertTextToNumbers,' +
            'w as fallbackFlashFill,w as fallbackInspectCleanupSuggestions,w as fallbackRandomizeRange,' +
            'w as fallbackRemoveBlankRows,w as fallbackTrimWhitespace};',
          loader: 'js',
        }));
        build.onResolve({ filter: /^virtual:rs-b91-inflate$/ }, () => ({
          path: B91_INFLATE_MODULE_ID,
          namespace: 'rs-iife-b91-inflate',
        }));
        build.onLoad({ filter: /.*/, namespace: 'rs-iife-b91-inflate' }, () => ({
          contents: B91_INFLATE_RUNTIME_ESM,
          loader: 'js',
        }));
        if (esbuild) {
          build.onLoad({ filter: /[\\/]packages[\\/]core[\\/]dist[\\/]chrome\.js$/ }, (args) =>
            packCoreChromeModule(args.path, esbuild),
          );
          build.onLoad({ filter: /[\\/]packages[\\/]core[\\/]dist[\\/]formula-catalog\.js$/ }, (args) =>
            packFormulaCatalogModule(args.path),
          );
          build.onLoad({ filter: /[\\/]packages[\\/]core[\\/]dist[\\/]engine-errors\.js$/ }, (args) =>
            packEngineErrorsModule(args.path),
          );
          build.onLoad({ filter: /[\\/]packages[\\/]theme[\\/]dist[\\/]icons\.js$/ }, (args) =>
            packThemeIconsModule(args.path),
          );
        }
      }
      build.onResolve(
        { filter: /^(@rspreadsheet\/(wasm|wasm-xls|collab)|node:(fs\/promises|zlib))$/ },
        (args) => {
          if (!stubbedSpecifiers.has(args.path)) return null;
          return { path: args.path, namespace: 'rs-iife-stub' };
        },
      );
      build.onLoad({ filter: /.*/, namespace: 'rs-iife-stub' }, (args) => ({
        contents: `export default function(){throw new Error(${JSON.stringify(
          `${args.path} is not bundled in browser IIFE`,
        )});}\nexport function loadWasmModule(){throw new Error("Use IIFE WASM loader");}\nexport function convertXlsToXlsx(){throw new Error("Use lazy .xls loader");}\nexport class LanCollabClient{constructor(){throw new Error("Use the LAN collab loader");}}\nexport function readFile(){throw new Error("node:fs/promises unavailable in browser");}\nexport function gunzipSync(){throw new Error("node:zlib unavailable in browser");}\n`,
        loader: 'js',
      }));
      build.onLoad({ filter: /rspreadsheet_(wasm|viewer)\.js$/ }, (args) => ({
        contents: patchWasmGlueForTrapReset(fs.readFileSync(args.path, 'utf8')),
        loader: 'js',
      }));
    },
  };
}

function assertNoMapFiles(dir) {
  if (!fs.existsSync(dir)) return;
  const maps = fs
    .readdirSync(dir, { recursive: true })
    .map((p) => String(p))
    .filter((p) => p.endsWith('.map'));
  if (maps.length > 0) {
    throw new Error(`Unexpected .map files in ${path.relative(REPO_ROOT, dir)}: ${maps.join(', ')}`);
  }
}

async function prepareOptimizedWasm(srcPath, outDir, baseStem, wasmOpt, alreadyOpt = false) {
  if (!fs.existsSync(srcPath)) {
    throw new Error(
      `Missing required WASM binary: ${path.relative(REPO_ROOT, srcPath)}. Build WASM crates first.`,
    );
  }
  const tmpRaw = path.join(outDir, `.__tmp_${baseStem}.wasm`);
  if (!alreadyOpt && wasmOpt) {
    runChecked(wasmOpt, [...WASM_OPT_FLAGS, srcPath, '-o', tmpRaw], { cwd: REPO_ROOT });
  } else {
    fs.copyFileSync(srcPath, tmpRaw);
  }
  const rawBuf = fs.readFileSync(tmpRaw);
  const hash = shortHash(rawBuf);
  const rawName = `${baseStem}.${hash}.wasm`;
  const gzName = `${baseStem}.${hash}.wasm.gz`;
  const rawDest = path.join(outDir, rawName);
  const gzDest = path.join(outDir, gzName);
  fs.renameSync(tmpRaw, rawDest);
  // Plain gzip to the browser, about 5% smaller than level 9.
  const gzBuf = Buffer.from(await zopfli().gzipAsync(rawBuf, { numiterations: 5 }));
  fs.writeFileSync(gzDest, gzBuf);
  return { hash, rawName, gzName, rawDest, gzDest, rawBytes: rawBuf.length, gzBytes: gzBuf.length };
}

async function emitEmbedEsmAndDeclarations(esbuild, common) {
  await esbuild.build({
    ...common,
    entryPoints: [path.join(EMBED_PKG_DIR, 'src', 'index.ts')],
    outfile: path.join(EMBED_DIST_DIR, 'index.js'),
    format: 'esm',
    platform: 'neutral',
    external: [
      '@rspreadsheet/core',
      '@rspreadsheet/viewer',
      '@rspreadsheet/viewer/wasm-utils',
      '@rspreadsheet/wasm',
      '@rspreadsheet/wasm-xls',
      'node:fs/promises',
      'node:zlib',
    ],
  });

  const typesOutDir = path.join(EMBED_DIST_DIR, 'types');
  fs.rmSync(typesOutDir, { recursive: true, force: true });
  const tscJs = resolveTscJsPath([EMBED_PKG_DIR]);
  if (tscJs) {
    runChecked(
      process.execPath,
      [tscJs, '-p', path.join(EMBED_PKG_DIR, 'tsconfig.json'), '--emitDeclarationOnly'],
      { cwd: EMBED_PKG_DIR },
    );
  } else {
    runChecked(
      process.platform === 'win32' ? 'tsc.cmd' : 'tsc',
      ['-p', path.join(EMBED_PKG_DIR, 'tsconfig.json'), '--emitDeclarationOnly'],
      { cwd: EMBED_PKG_DIR },
    );
  }
  if (fs.existsSync(typesOutDir)) {
    for (const entry of fs.readdirSync(typesOutDir)) {
      if (!entry.endsWith('.d.ts')) continue;
      fs.copyFileSync(path.join(typesOutDir, entry), path.join(EMBED_DIST_DIR, entry));
    }
    fs.rmSync(typesOutDir, { recursive: true, force: true });
  }
}

async function prepareAndVerifyEmbedWasms() {
  const viewerGlue = path.join(VIEWER_PKG_DIR, 'src', 'pkg', 'rspreadsheet_viewer.js');
  const fullGlue = path.join(REPO_ROOT, 'packages', 'wasm', 'dist', 'pkg', 'rspreadsheet_wasm.js');
  const xlsGlue = path.join(REPO_ROOT, 'packages', 'wasm-xls', 'dist', 'pkg', 'rspreadsheet_xls.js');
  for (const [label, filePath, cmd] of [
    ['viewer WASM glue', viewerGlue, 'pnpm --filter @rspreadsheet/viewer run build:wasm'],
    ['full WASM glue', fullGlue, 'pnpm --filter @rspreadsheet/wasm run build:wasm'],
    ['xls WASM glue', xlsGlue, 'pnpm --filter @rspreadsheet/wasm-xls run build:wasm'],
  ]) {
    if (!fs.existsSync(filePath)) {
      throw new Error(`Missing ${label} (${path.relative(REPO_ROOT, filePath)}). Run \`${cmd}\` first.`);
    }
  }

  const wasmOpt = findWasmOpt();
  const viewerWasm = await prepareOptimizedWasm(
    path.join(VIEWER_PKG_DIR, 'dist', 'rspreadsheet_viewer_bg.wasm'),
    EMBED_DIST_DIR,
    'rspreadsheet_viewer_bg',
    wasmOpt,
    true,
  );
  const compactWasm = path.join(REPO_ROOT, 'packages', 'wasm', 'compact', 'pkg', 'rspreadsheet_wasm_bg.wasm');
  const hasCompactWasm = fs.existsSync(compactWasm);
  if (!hasCompactWasm) {
    console.warn(
      '[build-embed] WARNING: packages/wasm/compact is missing (run `pnpm --filter @rspreadsheet/wasm run build:wasm`); using the larger main engine.',
    );
  }
  const editorWasm = await prepareOptimizedWasm(
    hasCompactWasm
      ? compactWasm
      : path.join(REPO_ROOT, 'packages', 'wasm', 'dist', 'pkg', 'rspreadsheet_wasm_bg.wasm'),
    EMBED_DIST_DIR,
    'rspreadsheet_wasm_bg',
    wasmOpt,
    false,
  );
  const xlsWasm = await prepareOptimizedWasm(
    path.join(REPO_ROOT, 'packages', 'wasm-xls', 'dist', 'pkg', 'rspreadsheet_xls_bg.wasm'),
    EMBED_DIST_DIR,
    'rspreadsheet_xls_bg',
    wasmOpt,
    false,
  );

  runChecked(
    process.execPath,
    [
      path.join(REPO_ROOT, 'scripts', 'build-wasm.mjs'),
      '--verify-binaries',
      viewerWasm.rawDest,
      editorWasm.rawDest,
      xlsWasm.rawDest,
    ],
    { cwd: REPO_ROOT },
  );

  return { viewerWasm, editorWasm, xlsWasm };
}

async function bundleEmbedLoadersAndIifes(esbuild, common, { viewerWasm, editorWasm, xlsWasm }) {
  const xlsBuilt = await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'xls-loader.ts')],
    write: false,
    format: 'esm',
    platform: 'browser',
    define: {
      __RS_BROWSER_IIFE__: 'true',
      __RS_XLS_WASM_GZ__: JSON.stringify(xlsWasm.gzName),
      __RS_XLS_WASM_RAW__: JSON.stringify(xlsWasm.rawName),
    },
    plugins: [createBrowserIifePlugin()],
  });
  const xlsLoaderBuf = Buffer.from(xlsBuilt.outputFiles[0].contents);
  const xlsLoaderName = `rspreadsheet-xls-loader.${shortHash(xlsLoaderBuf)}.js`;
  fs.writeFileSync(path.join(EMBED_DIST_DIR, xlsLoaderName), xlsLoaderBuf);

  const fullBuilt = await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'full-loader.ts')],
    write: false,
    format: 'esm',
    platform: 'browser',
    define: {
      __RS_BROWSER_IIFE__: 'true',
      __RS_FULL_WASM_GZ__: JSON.stringify(editorWasm.gzName),
      __RS_FULL_WASM_RAW__: JSON.stringify(editorWasm.rawName),
    },
    plugins: [createBrowserIifePlugin()],
  });
  const fullLoaderBuf = Buffer.from(fullBuilt.outputFiles[0].contents);
  const fullLoaderName = `rspreadsheet-full-loader.${shortHash(fullLoaderBuf)}.js`;
  fs.writeFileSync(path.join(EMBED_DIST_DIR, fullLoaderName), fullLoaderBuf);

  const chartsBuilt = await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'charts-loader.ts')],
    write: false,
    format: 'esm',
    platform: 'browser',
  });
  const chartsBuf = Buffer.from(chartsBuilt.outputFiles[0].contents);
  const chartsName = `rspreadsheet-charts.${shortHash(chartsBuf)}.js`;
  fs.writeFileSync(path.join(EMBED_DIST_DIR, chartsName), chartsBuf);

  const viewerIifePath = path.join(EMBED_DIST_DIR, 'rspreadsheet-viewer.iife.js');
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'iife.ts')],
    outfile: viewerIifePath,
    format: 'iife',
    platform: 'browser',
    define: {
      'import.meta.url': '""',
      __RS_BROWSER_IIFE__: 'true',
      __RS_VIEWER_WASM_GZ__: JSON.stringify(viewerWasm.gzName),
      __RS_VIEWER_WASM_RAW__: JSON.stringify(viewerWasm.rawName),
      __RS_XLS_LOADER_JS__: JSON.stringify(xlsLoaderName),
      __RS_FULL_LOADER_JS__: JSON.stringify(fullLoaderName),
      __RS_CHARTS_JS__: JSON.stringify(chartsName),
    },
    plugins: [createBrowserIifePlugin()],
  });

  const extrasBuilt = await esbuild.build({
    ...common,
    stdin: {
      contents: `export * from './extras.js';\nexport { LanCollabClient } from '@rspreadsheet/collab';\n`,
      resolveDir: path.join(REPO_ROOT, 'packages', 'core', 'dist'),
    },
    write: false,
    format: 'esm',
    platform: 'browser',
    plugins: [createBrowserIifePlugin({ stripStandaloneBackend: true, bundleCollab: true, esbuild })],
  });
  const extrasBuf = Buffer.from(extrasBuilt.outputFiles[0].contents);
  const extrasName = `rspreadsheet-editor-extras.${shortHash(extrasBuf)}.js`;
  fs.writeFileSync(path.join(EMBED_DIST_DIR, extrasName), extrasBuf);

  const localeFilesMap = {};
  const localeRuntimeFiles = [];
  const packsDir = path.join(REPO_ROOT, 'packages', 'core', 'dist', 'locales', 'packs');
  if (fs.existsSync(packsDir)) {
    const outLocalesDir = path.join(EMBED_DIST_DIR, 'locales');
    fs.mkdirSync(outLocalesDir, { recursive: true });
    for (const file of fs.readdirSync(packsDir).filter((f) => f.endsWith('.js')).sort()) {
      const packBuilt = await esbuild.build({
        ...common,
        entryPoints: [path.join(packsDir, file)],
        write: false,
        format: 'esm',
        platform: 'browser',
      });
      const packBuf = Buffer.from(packBuilt.outputFiles[0].contents);
      const base = file.replace(/\.js$/, '');
      const packName = `locales/rspreadsheet-locale-${base}.${shortHash(packBuf)}.js`;
      fs.writeFileSync(path.join(EMBED_DIST_DIR, packName), packBuf);
      const codeMatch = packBuf.toString('utf8').match(/code:"([^"]+)"/);
      if (codeMatch) {
        localeFilesMap[codeMatch[1]] = packName;
      }
      localeRuntimeFiles.push(packName);
    }
  }

  const editorIifePath = path.join(EMBED_DIST_DIR, 'rspreadsheet-editor.iife.js');
  await esbuild.build({
    ...common,
    entryPoints: [path.join(EMBED_PKG_DIR, 'src', 'editor-iife.ts')],
    outfile: editorIifePath,
    format: 'iife',
    platform: 'browser',
    define: {
      'import.meta.url': '""',
      __RS_BROWSER_IIFE__: 'true',
      __RS_EDITOR_WASM_GZ__: JSON.stringify(editorWasm.gzName),
      __RS_EDITOR_WASM_RAW__: JSON.stringify(editorWasm.rawName),
      __RS_XLS_LOADER_JS__: JSON.stringify(xlsLoaderName),
      __RS_EXTRAS_JS__: JSON.stringify(extrasName),
      __RS_LOCALE_FILES__: JSON.stringify(localeFilesMap),
    },
    plugins: [createBrowserIifePlugin({ stripStandaloneBackend: true, esbuild })],
  });

  for (const entryPath of [viewerIifePath, editorIifePath]) {
    const code = fs.readFileSync(entryPath, 'utf8');
    if (code.includes('import.meta.url')) {
      throw new Error(`Leaked import.meta.url inside ${path.basename(entryPath)}`);
    }
    if (/import\(["']@rspreadsheet\//.test(code)) {
      throw new Error(`Unresolved bare @rspreadsheet/* dynamic import in ${path.basename(entryPath)}`);
    }
  }

  return {
    xlsLoaderBuf,
    xlsLoaderName,
    fullLoaderName,
    chartsBuf,
    chartsName,
    extrasBuf,
    extrasName,
    localeFilesMap,
    localeRuntimeFiles,
    viewerIifePath,
    editorIifePath,
  };
}

function writeEmbedAssetsAndVersionManifest({ wasms, loaders, requireReadme }) {
  const { viewerWasm, editorWasm, xlsWasm } = wasms;
  const { xlsLoaderName, fullLoaderName, chartsName, extrasName, localeRuntimeFiles = [] } = loaders;
  const runtimeFiles = [
    'rspreadsheet-viewer.iife.js',
    'rspreadsheet-editor.iife.js',
    viewerWasm.rawName,
    viewerWasm.gzName,
    editorWasm.rawName,
    editorWasm.gzName,
    xlsWasm.rawName,
    xlsWasm.gzName,
    xlsLoaderName,
    fullLoaderName,
    chartsName,
    extrasName,
    ...localeRuntimeFiles,
  ];

  for (const lic of ['LICENSE-MIT', 'LICENSE-APACHE']) {
    const src = path.join(REPO_ROOT, lic);
    if (!fs.existsSync(src)) {
      throw new Error(`Missing required license file at repo root: ${lic}`);
    }
    fs.copyFileSync(src, path.join(EMBED_DIST_DIR, lic));
    runtimeFiles.push(lic);
  }

  const readmeSrc = path.join(EMBED_PKG_DIR, 'README.zh-CN.md');
  if (fs.existsSync(readmeSrc)) {
    fs.copyFileSync(readmeSrc, path.join(EMBED_DIST_DIR, 'README.zh-CN.md'));
    runtimeFiles.push('README.zh-CN.md');
  } else if (requireReadme) {
    throw new Error(`Missing required guide: ${path.relative(REPO_ROOT, readmeSrc)}`);
  } else {
    console.warn(
      `[build-embed] Note: ${path.relative(REPO_ROOT, readmeSrc)} not present yet; skipped copying README.zh-CN.md.`,
    );
  }

  const embedPkg = JSON.parse(fs.readFileSync(path.join(EMBED_PKG_DIR, 'package.json'), 'utf8'));
  const { gitCommit, gitDirty } = readGitVersionInfo(REPO_ROOT);
  const fileInventory = {};
  for (const name of [...runtimeFiles].sort()) {
    const buf = fs.readFileSync(path.join(EMBED_DIST_DIR, name));
    fileInventory[name] = { bytes: buf.length, sha256: sha256Hex(buf) };
  }
  const versionManifest = {
    name: '@rspreadsheet/embed',
    version: embedPkg.version,
    gitCommit,
    gitDirty,
    builtAt: new Date().toISOString(),
    entries: {
      viewer: 'rspreadsheet-viewer.iife.js',
      editor: 'rspreadsheet-editor.iife.js',
    },
    sidecars: {
      viewerWasmGz: viewerWasm.gzName,
      viewerWasmRaw: viewerWasm.rawName,
      editorWasmGz: editorWasm.gzName,
      editorWasmRaw: editorWasm.rawName,
      xlsLoader: xlsLoaderName,
      xlsWasmGz: xlsWasm.gzName,
      xlsWasmRaw: xlsWasm.rawName,
      fullLoader: fullLoaderName,
      viewerCharts: chartsName,
      editorExtras: extrasName,
    },
    files: fileInventory,
  };
  fs.writeFileSync(
    path.join(EMBED_DIST_DIR, 'VERSION.json'),
    `${JSON.stringify(versionManifest, null, 2)}\n`,
    'utf8',
  );
  runtimeFiles.push('VERSION.json');
  assertNoMapFiles(EMBED_DIST_DIR);
  return runtimeFiles;
}

/**
 * Builds the complete self-contained `@rspreadsheet/embed` runtime into `packages/embed/dist/`
 * (ESM + `.d.ts` + Viewer/Editor IIFEs + content-hashed `.wasm`/`.wasm.gz`/lazy loaders +
 * licenses + `README.zh-CN.md` + `VERSION.json`), so both npm consumers and CDN/static hosts
 * loading from `packages/embed/dist/` have every required runtime sidecar.
 */
async function buildSelfContainedEmbedDist(esbuild, { requireReadme }) {
  fs.rmSync(EMBED_DIST_DIR, { recursive: true, force: true });
  fs.mkdirSync(EMBED_DIST_DIR, { recursive: true });

  const common = {
    bundle: true,
    minify: true,
    sourcemap: false,
    target: ['es2020'],
    charset: 'utf8',
    legalComments: 'none',
    logLevel: 'info',
  };

  await emitEmbedEsmAndDeclarations(esbuild, common);
  const wasms = await prepareAndVerifyEmbedWasms();
  const loaders = await bundleEmbedLoadersAndIifes(esbuild, common, wasms);
  const runtimeFiles = writeEmbedAssetsAndVersionManifest({ wasms, loaders, requireReadme });

  return {
    runtimeFiles,
    ...wasms,
    xlsLoaderBuf: loaders.xlsLoaderBuf,
    chartsBuf: loaders.chartsBuf,
    extrasBuf: loaders.extrasBuf,
    viewerIifePath: loaders.viewerIifePath,
    editorIifePath: loaders.editorIifePath,
  };
}

function mirrorDeploymentArtifact(buildResult) {
  fs.rmSync(ARTIFACT_OUT_DIR, { recursive: true, force: true });
  fs.mkdirSync(ARTIFACT_OUT_DIR, { recursive: true });
  for (const name of buildResult.runtimeFiles) {
    const dest = path.join(ARTIFACT_OUT_DIR, name);
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.copyFileSync(path.join(EMBED_DIST_DIR, name), dest);
  }
  assertNoMapFiles(ARTIFACT_OUT_DIR);

  const { viewerWasm, editorWasm, xlsWasm, xlsLoaderBuf, chartsBuf, extrasBuf, viewerIifePath, editorIifePath } =
    buildResult;
  const viewerJsBuf = fs.readFileSync(viewerIifePath);
  const viewerJsGz = zlib.gzipSync(viewerJsBuf, { level: 9 }).length;
  const editorJsBuf = fs.readFileSync(editorIifePath);
  const editorJsGz = zlib.gzipSync(editorJsBuf, { level: 9 }).length;

  const fmtKb = (b) => `${(b / 1024).toFixed(1)} KB (${b.toLocaleString('en-US')} B)`;
  const viewerUncomp = viewerJsBuf.length + viewerWasm.gzBytes;
  const viewerGzip = viewerJsGz + viewerWasm.gzBytes;
  const editorUncomp = editorJsBuf.length + editorWasm.gzBytes;
  const editorFallback = editorJsBuf.length + editorWasm.rawBytes;
  const editorGzip = editorJsGz + editorWasm.gzBytes;

  console.log('\n=== RSpreadsheet Embed Deployment Bundle (artifacts/embed/rspreadsheet/) ===');
  console.log(`  Viewer IIFE   : ${fmtKb(viewerJsBuf.length)} raw | ${fmtKb(viewerJsGz)} gz9`);
  console.log(`  Viewer WASM   : ${fmtKb(viewerWasm.rawBytes)} raw | ${fmtKb(viewerWasm.gzBytes)} .wasm.gz [${viewerWasm.gzName}]`);
  console.log(`  Viewer startup: ${fmtKb(viewerUncomp)} (uncompressed HTTP + .wasm.gz) | ${fmtKb(viewerGzip)} (gzip-9 HTTP)`);
  console.log('  --------------------------------------------------------------------------');
  console.log(`  Editor IIFE   : ${fmtKb(editorJsBuf.length)} raw | ${fmtKb(editorJsGz)} gz9`);
  console.log(`  Editor WASM   : ${fmtKb(editorWasm.rawBytes)} raw | ${fmtKb(editorWasm.gzBytes)} .wasm.gz [${editorWasm.gzName}]`);
  console.log(
    `  Editor startup: ${fmtKb(editorUncomp)} (uncompressed HTTP + .wasm.gz) [target <= 2,252.8 KB (2.2 MiB) -> ${editorUncomp <= 2.2 * 1024 * 1024 ? 'PASS' : 'OVER'}]`,
  );
  console.log(`  Editor gzip-9 : ${fmtKb(editorGzip)} (gzip-9 HTTP)`);
  console.log(`  Editor raw fb : ${fmtKb(editorFallback)} (fallback when DecompressionStream absent)`);
  console.log('  --------------------------------------------------------------------------');
  console.log(`  Lazy .xls     : ${fmtKb(xlsLoaderBuf.length)} JS + ${fmtKb(xlsWasm.gzBytes)} .wasm.gz (0 B on .xlsx startup)`);
  console.log(`  Lazy charts   : ${fmtKb(chartsBuf.length)} JS for the viewer (0 B without charts)`);
  console.log(`  Lazy dialogs  : ${fmtKb(extrasBuf.length)} JS (0 B on startup)`);
  console.log('============================================================================\n');
}

async function main() {
  const argv = process.argv.slice(2);
  const packageOnly = argv.includes('--package-only');
  const requireReadme = argv.includes('--require-readme');
  const esbuild = loadEsbuild();

  const buildResult = await buildSelfContainedEmbedDist(esbuild, { requireReadme });
  if (!packageOnly) {
    mirrorDeploymentArtifact(buildResult);
  }
}

const isDirectEntry =
  process.argv[1] && safeRealpath(process.argv[1]) === safeRealpath(fileURLToPath(import.meta.url));
if (isDirectEntry) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}
