#!/usr/bin/env node
/**
 * Builds the ultra-light `@rspreadsheet/viewer` package:
 * 1. Compiles `crates/rspreadsheet-viewer-wasm` with `--profile viewer-wasm` (opt-level="z", LTO, strip=true)
 *    and path-remapped `CARGO_ENCODED_RUSTFLAGS` (zero dev-machine paths in binaries).
 * 2. Runs real `wasm-opt -Oz --converge` (auto-discovered via WASM_OPT, PATH, or wasm-pack cache).
 * 3. Verifies 0 leaked dev paths and 0 forbidden heavy dependencies (`rspreadsheet_calc`, `rspreadsheet_collab`, `calamine`, `encoding_rs`, `regex_lite`).
 * 4. Emits pre-compressed `dist/rspreadsheet_viewer_bg.wasm.gz` (gzip level 9) alongside raw `.wasm`.
 * 5. Prepares lazy `.xls` and full-engine `.wasm.gz` + loader chunks when built.
 * 6. Bundles minified IIFE (`rspreadsheet-viewer.iife.js`), ESM (`index.js`), Vue 2.7 (`vue2.js`, `vue2.iife.js`),
 *    Vue 3 (`vue3.js`, `vue3.iife.js`), and clean `.d.ts` declarations via `esbuild` + `tsc`.
 * 7. Prints exact raw & gzip-9 HTTP transfer byte budget against the 1,831 KB raw / 478 KB gz cap.
 *
 * Usage:
 *   node scripts/build-viewer.mjs [--wasm-only] [--js-only] [--skip-opt]
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';

import { trimDebugTarget } from './trim-target.mjs';

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = fs.realpathSync(path.resolve(SCRIPT_DIR, '..'));
const VIEWER_PKG_DIR = path.join(REPO_ROOT, 'packages', 'viewer');
const VIEWER_SRC_PKG_DIR = path.join(VIEWER_PKG_DIR, 'src', 'pkg');
const VIEWER_DIST_DIR = path.join(VIEWER_PKG_DIR, 'dist');
const VIEWER_CRATE_DIR = path.join(REPO_ROOT, 'crates', 'rspreadsheet-viewer-wasm');

const WASM_OPT_FLAGS = [
  '-Oz',
  '--enable-bulk-memory',
  '--enable-nontrapping-float-to-int',
  '--enable-sign-ext',
  '--enable-mutable-globals',
  '--enable-reference-types',
  '--converge',
];

function safeRealpath(candidate) {
  if (!candidate) return null;
  try {
    return fs.realpathSync(candidate);
  } catch {
    return path.resolve(candidate);
  }
}

function stripExtendedPrefix(p) {
  if (p.startsWith('\\\\?\\UNC\\')) return `\\\\${p.slice(8)}`;
  if (p.startsWith('\\\\?\\')) return p.slice(4);
  return p;
}

function expandPlatformPathVariants(rawPath) {
  if (!rawPath) return [];
  const variants = new Set();
  const add = (val) => {
    const trimmed = val.replace(/[\\/]+$/, '');
    if (trimmed.length < 3) return;
    variants.add(trimmed);
    if (/^[A-Za-z]:/.test(trimmed)) {
      variants.add(trimmed[0].toUpperCase() + trimmed.slice(1));
      variants.add(trimmed[0].toLowerCase() + trimmed.slice(1));
    }
  };
  for (const cand of [rawPath, safeRealpath(rawPath)].filter(Boolean)) {
    const clean = stripExtendedPrefix(String(cand));
    add(clean);
    if (process.platform === 'win32') {
      add(clean.replace(/\\/g, '/'));
      add(clean.replace(/\//g, '\\'));
    }
  }
  return [...variants];
}

function resolveHostDirs() {
  const homeCandidates = [os.homedir(), process.env.USERPROFILE, process.env.HOME].filter(Boolean);
  const primaryHome = homeCandidates[0] ?? '';
  const cargoHome = process.env.CARGO_HOME || (primaryHome ? path.join(primaryHome, '.cargo') : '');
  const rustupHome =
    process.env.RUSTUP_HOME || (primaryHome ? path.join(primaryHome, '.rustup') : '');
  return { repoRoot: REPO_ROOT, cargoHome, rustupHome, homeCandidates };
}

function buildEncodedRustflags() {
  const { repoRoot, cargoHome, rustupHome, homeCandidates } = resolveHostDirs();
  const flags = [];
  if (process.env.CARGO_ENCODED_RUSTFLAGS) {
    for (const part of process.env.CARGO_ENCODED_RUSTFLAGS.split('\x1f')) {
      if (part) flags.push(part);
    }
  } else if (process.env.RUSTFLAGS) {
    for (const part of process.env.RUSTFLAGS.trim().split(/\s+/)) {
      if (part) flags.push(part);
    }
  }
  flags.push('-C', 'strip=symbols');

  const orderedMappings = [];
  for (const h of homeCandidates) {
    for (const v of expandPlatformPathVariants(h)) orderedMappings.push([v, '/home']);
  }
  for (const v of expandPlatformPathVariants(rustupHome)) orderedMappings.push([v, '/rustup']);
  for (const v of expandPlatformPathVariants(cargoHome)) orderedMappings.push([v, '/cargo']);
  for (const v of expandPlatformPathVariants(repoRoot)) orderedMappings.push([v, '/rspreadsheet']);
  orderedMappings.sort((a, b) => a[0].length - b[0].length);

  const seen = new Set();
  for (const [fromPrefix, toPrefix] of orderedMappings) {
    if (seen.has(fromPrefix) || fromPrefix === toPrefix || fromPrefix === '/') continue;
    seen.add(fromPrefix);
    flags.push(`--remap-path-prefix=${fromPrefix}=${toPrefix}`);
  }
  return flags.join('\x1f');
}

function buildChildEnv() {
  const env = { ...process.env };
  env.CARGO_ENCODED_RUSTFLAGS = buildEncodedRustflags();
  delete env.RUSTFLAGS;
  return env;
}

/**
 * Discovers `wasm-opt` from `WASM_OPT`, `PATH`, or `wasm-pack`'s local cache directories.
 */
export function findWasmOpt() {
  const exe = process.platform === 'win32' ? 'wasm-opt.exe' : 'wasm-opt';
  if (process.env.WASM_OPT && fs.existsSync(process.env.WASM_OPT)) {
    return process.env.WASM_OPT;
  }

  // 1. Check PATH
  const pathCheck = spawnSync(exe, ['--version'], { stdio: 'pipe' });
  if (!pathCheck.error && pathCheck.status === 0) {
    return exe;
  }

  // 2. Check wasm-pack caches on Windows, macOS, and Linux
  const home = os.homedir();
  const cacheRoots = [
    process.env.LOCALAPPDATA ? path.join(process.env.LOCALAPPDATA, '.wasm-pack') : null,
    process.env.LOCALAPPDATA ? path.join(process.env.LOCALAPPDATA, 'wasm-pack') : null,
    path.join(home, '.cache', '.wasm-pack'),
    path.join(home, '.cache', 'wasm-pack'),
    path.join(home, 'Library', 'Caches', '.wasm-pack'),
  ].filter(Boolean);

  for (const root of cacheRoots) {
    if (!fs.existsSync(root)) continue;
    let entries;
    try {
      entries = fs.readdirSync(root, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const ent of entries) {
      if (!ent.isDirectory() || !ent.name.startsWith('wasm-opt')) continue;
      const cand1 = path.join(root, ent.name, 'bin', exe);
      if (fs.existsSync(cand1)) return cand1;
      const cand2 = path.join(root, ent.name, exe);
      if (fs.existsSync(cand2)) return cand2;
    }
  }
  return null;
}

function runChecked(cmd, args, options = {}) {
  const result = spawnSync(cmd, args, {
    stdio: 'inherit',
    shell: process.platform === 'win32' && cmd.endsWith('.cmd'),
    ...options,
  });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exit(result.status ?? 1);
}

function verifyViewerWasmBinary(filePath) {
  const buf = fs.readFileSync(filePath);
  const latin1 = buf.toString('latin1');
  const latin1Lower = latin1.toLowerCase();
  const failures = [];

  const { repoRoot, cargoHome, homeCandidates } = resolveHostDirs();
  const forbiddenPaths = new Set();
  for (const p of [repoRoot, cargoHome, ...homeCandidates]) {
    for (const v of expandPlatformPathVariants(p)) {
      if (v.length >= 6 && v !== '/home' && v !== '/Users') forbiddenPaths.add(v);
    }
  }
  for (const needle of forbiddenPaths) {
    if (latin1Lower.includes(needle.toLowerCase())) {
      failures.push(`Leaked host path: ${JSON.stringify(needle)}`);
    }
  }
  const winMatches = latin1.match(/[A-Za-z]:[\\/]Users[\\/][^\x00-\x1f\x7f-\xff]{1,80}/g);
  if (winMatches?.length) {
    failures.push(`Windows user path: ${JSON.stringify(winMatches[0])}`);
  }

  for (const banned of [
    'calamine',
    'encoding_rs',
    'rspreadsheet_io_xls',
    'rspreadsheet_calc',
    'rspreadsheet_collab',
    'regex_lite',
  ]) {
    if (latin1Lower.includes(banned)) {
      failures.push(`Forbidden heavy dependency in viewer WASM: ${banned}`);
    }
  }

  if (failures.length > 0) {
    throw new Error(
      `Viewer WASM verification failed for ${path.relative(REPO_ROOT, filePath)}:\n  - ${failures.join('\n  - ')}`,
    );
  }
  console.log(
    `[viewer-verify] OK: ${path.relative(REPO_ROOT, filePath)} (${buf.length.toLocaleString('en-US')} B, 0 dev paths, 0 heavy deps)`,
  );
}

function loadEsbuild() {
  const require = createRequire(import.meta.url);
  try {
    return require('esbuild');
  } catch {
    const pnpmDir = path.join(REPO_ROOT, 'node_modules', '.pnpm');
    if (fs.existsSync(pnpmDir)) {
      const hit = fs.readdirSync(pnpmDir).find((d) => d.startsWith('esbuild@'));
      if (hit) {
        return require(path.join(pnpmDir, hit, 'node_modules', 'esbuild'));
      }
    }
    throw new Error('Could not locate esbuild in workspace node_modules.');
  }
}

function resolveTscJsPath() {
  const candidates = [
    path.join(VIEWER_PKG_DIR, 'node_modules', 'typescript', 'bin', 'tsc'),
    path.join(REPO_ROOT, 'packages', 'wasm', 'node_modules', 'typescript', 'bin', 'tsc'),
    path.join(REPO_ROOT, 'packages', 'core', 'node_modules', 'typescript', 'bin', 'tsc'),
    path.join(REPO_ROOT, 'node_modules', 'typescript', 'bin', 'tsc'),
  ];
  for (const c of candidates) {
    if (fs.existsSync(c)) return c;
  }
  const pnpmDir = path.join(REPO_ROOT, 'node_modules', '.pnpm');
  if (fs.existsSync(pnpmDir)) {
    const hit = fs.readdirSync(pnpmDir).find((d) => d.startsWith('typescript@'));
    if (hit) {
      const p = path.join(pnpmDir, hit, 'node_modules', 'typescript', 'bin', 'tsc');
      if (fs.existsSync(p)) return p;
    }
  }
  return null;
}

function buildViewerWasm({ skipOpt }) {
  fs.mkdirSync(VIEWER_SRC_PKG_DIR, { recursive: true });
  fs.mkdirSync(VIEWER_DIST_DIR, { recursive: true });

  trimDebugTarget();
  console.log('[viewer-wasm] Building crates/rspreadsheet-viewer-wasm (--profile viewer-wasm)...');
  runChecked(
    'wasm-pack',
    [
      'build',
      VIEWER_CRATE_DIR,
      '--target',
      'web',
      '--profile',
      'viewer-wasm',
      '--no-opt',
      '--out-dir',
      VIEWER_SRC_PKG_DIR,
      '--out-name',
      'rspreadsheet_viewer',
    ],
    {
      cwd: REPO_ROOT,
      env: buildChildEnv(),
    },
  );

  for (const extra of ['.gitignore', 'package.json', 'README.md', 'LICENSE-MIT', 'LICENSE-APACHE']) {
    fs.rmSync(path.join(VIEWER_SRC_PKG_DIR, extra), { force: true });
  }

  // Patch generated wasm-bindgen glue so trap recovery resets linear memory cleanly AND old-generation
  // FinalizationRegistry callbacks never free stale pointers into a newly instantiated WebAssembly.Instance.
  const glueFile = path.join(VIEWER_SRC_PKG_DIR, 'rspreadsheet_viewer.js');
  if (fs.existsSync(glueFile)) {
    let glueText = fs.readFileSync(glueFile, 'utf8');
    if (!glueText.includes('__rs_make_finalizer')) {
      const helper =
        `let __rs_wasm_gen = 0;\n` +
        `function __rs_make_finalizer(freeFn) {\n` +
        `    if (typeof FinalizationRegistry === 'undefined') return { register: () => {}, unregister: () => {} };\n` +
        `    const reg = new FinalizationRegistry((held) => {\n` +
        `        if (held && held.gen === __rs_wasm_gen && wasm) {\n` +
        `            try { freeFn(held.ptr, 1); } catch {}\n` +
        `        }\n` +
        `    });\n` +
        `    return {\n` +
        `        register(target, ptr, token) { reg.register(target, { ptr, gen: __rs_wasm_gen }, token); },\n` +
        `        unregister(token) { reg.unregister(token); },\n` +
        `    };\n` +
        `}\n`;
      glueText = helper + glueText.replace(
        /new FinalizationRegistry\(ptr => wasm\.(__wbg_\w+_free)\(ptr, 1\)\)/g,
        '__rs_make_finalizer((ptr, a) => wasm.$1(ptr, a))',
      );
    }
    if (!glueText.includes('__rspreadsheet_reset')) {
      const resetMatch = glueText.match(/cached\w+Memory0\s*=\s*null;/g) || [];
      const resets = [...new Set(resetMatch)].join('\n    ');
      const hook = `\nexport function __rspreadsheet_reset() {\n    __rs_wasm_gen += 1;\n    wasm = undefined;\n    wasmInstance = undefined;\n    wasmModule = undefined;\n    __wbg_init_promise = undefined;\n    ${resets}\n}\n`;
      glueText += hook;
    } else if (!glueText.includes('__rs_wasm_gen += 1')) {
      glueText = glueText.replace(
        'export function __rspreadsheet_reset() {',
        'export function __rspreadsheet_reset() {\n    __rs_wasm_gen += 1;',
      );
    }
    fs.writeFileSync(glueFile, glueText);
  }

  const rawSrcWasm = path.join(VIEWER_SRC_PKG_DIR, 'rspreadsheet_viewer_bg.wasm');
  const distWasm = path.join(VIEWER_DIST_DIR, 'rspreadsheet_viewer_bg.wasm');
  const distWasmGz = path.join(VIEWER_DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz');

  const beforeSize = fs.statSync(rawSrcWasm).size;
  const wasmOpt = skipOpt ? null : findWasmOpt();

  if (wasmOpt) {
    console.log(`[viewer-wasm] Running real wasm-opt (${wasmOpt}) with -Oz --converge...`);
    runChecked(wasmOpt, [...WASM_OPT_FLAGS, rawSrcWasm, '-o', distWasm], { cwd: REPO_ROOT });
    const afterSize = fs.statSync(distWasm).size;
    const saved = beforeSize - afterSize;
    const pct = ((saved / beforeSize) * 100).toFixed(1);
    console.log(
      `[viewer-wasm] wasm-opt -Oz --converge: ${beforeSize.toLocaleString('en-US')} B -> ${afterSize.toLocaleString('en-US')} B (-${saved.toLocaleString('en-US')} B / -${pct}%)`,
    );
  } else {
    console.warn('[viewer-wasm] WARNING: wasm-opt not found; copying unoptimized viewer WASM.');
    fs.copyFileSync(rawSrcWasm, distWasm);
  }
  // Remove duplicate .wasm from src/pkg (canonical binary + .wasm.gz live in dist/)
  fs.rmSync(rawSrcWasm, { force: true });
  fs.rmSync(path.join(VIEWER_SRC_PKG_DIR, 'rspreadsheet_viewer_bg.wasm.d.ts'), { force: true });

  verifyViewerWasmBinary(distWasm);

  const optimizedBuf = fs.readFileSync(distWasm);
  const gzBuf = zlib.gzipSync(optimizedBuf, { level: 9 });
  fs.writeFileSync(distWasmGz, gzBuf);
  console.log(
    `[viewer-wasm] Wrote ${path.relative(REPO_ROOT, distWasmGz)} (${gzBuf.length.toLocaleString('en-US')} B gz9)`,
  );

  // Prepare optional lazy-loaded sibling chunks (.xls + full engine) if already built
  const lazyBins = [
    {
      src: path.join(REPO_ROOT, 'packages', 'wasm-xls', 'dist', 'pkg', 'rspreadsheet_xls_bg.wasm'),
      dst: path.join(VIEWER_DIST_DIR, 'rspreadsheet_xls_bg.wasm'),
    },
    {
      src: path.join(REPO_ROOT, 'packages', 'wasm', 'dist', 'pkg', 'rspreadsheet_wasm_bg.wasm'),
      dst: path.join(VIEWER_DIST_DIR, 'rspreadsheet_wasm_bg.wasm'),
    },
  ];
  for (const { src, dst } of lazyBins) {
    if (!fs.existsSync(src)) continue;
    if (wasmOpt) {
      runChecked(wasmOpt, [...WASM_OPT_FLAGS, src, '-o', dst], { cwd: REPO_ROOT });
    } else {
      fs.copyFileSync(src, dst);
    }
    const buf = fs.readFileSync(dst);
    fs.writeFileSync(`${dst}.gz`, zlib.gzipSync(buf, { level: 9 }));
    console.log(
      `[viewer-lazy] Prepared ${path.basename(dst)} (${buf.length.toLocaleString('en-US')} B raw / ${fs.statSync(`${dst}.gz`).size.toLocaleString('en-US')} B gz9)`,
    );
  }
}

async function buildViewerJs() {
  const gluePath = path.join(VIEWER_SRC_PKG_DIR, 'rspreadsheet_viewer.js');
  if (!fs.existsSync(gluePath)) {
    throw new Error(
      `Missing ${path.relative(REPO_ROOT, gluePath)} — run \`node scripts/build-viewer.mjs --wasm-only\` first.`,
    );
  }

  fs.mkdirSync(VIEWER_DIST_DIR, { recursive: true });
  const esbuild = loadEsbuild();

  const common = {
    bundle: true,
    minify: true,
    sourcemap: false,
    target: ['es2020'],
    charset: 'utf8',
    legalComments: 'none',
    logLevel: 'info',
  };

  // 1. Single-<script> IIFE bundle (window.RSpreadsheetViewer + window.RSpreadsheetViewerVue2)
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'iife.ts')],
    outfile: path.join(VIEWER_DIST_DIR, 'rspreadsheet-viewer.iife.js'),
    format: 'iife',
    platform: 'browser',
    define: { 'import.meta.url': '""' },
  });

  // 2. Main ESM entry (@rspreadsheet/viewer)
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'index.ts')],
    outfile: path.join(VIEWER_DIST_DIR, 'index.js'),
    format: 'esm',
    platform: 'neutral',
    mainFields: ['module', 'main'],
  });

  // 3. Vue 2.7 ESM & IIFE
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'vue2.ts')],
    outfile: path.join(VIEWER_DIST_DIR, 'vue2.js'),
    format: 'esm',
    external: ['./index.js'],
  });
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'vue2-iife.ts')],
    outfile: path.join(VIEWER_DIST_DIR, 'vue2.iife.js'),
    format: 'iife',
    platform: 'browser',
  });

  // 4. Vue 3 ESM & IIFE
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'vue3.ts')],
    outfile: path.join(VIEWER_DIST_DIR, 'vue3.js'),
    format: 'esm',
    external: ['vue', './index.js'],
  });
  await esbuild.build({
    ...common,
    entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'vue3-iife.ts')],
    outfile: path.join(VIEWER_DIST_DIR, 'vue3.iife.js'),
    format: 'iife',
    platform: 'browser',
  });

  // 5. Lazy `.xls` loader & lazy uncached-formula full loader (ONLY fetched on demand!)
  const xlsGlue = path.join(REPO_ROOT, 'packages', 'wasm-xls', 'dist', 'pkg', 'rspreadsheet_xls.js');
  if (fs.existsSync(xlsGlue)) {
    await esbuild.build({
      ...common,
      entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'xls-loader.ts')],
      outfile: path.join(VIEWER_DIST_DIR, 'rspreadsheet-xls-loader.js'),
      format: 'esm',
      platform: 'browser',
    });
  }
  const fullGlue = path.join(REPO_ROOT, 'packages', 'wasm', 'dist', 'pkg', 'rspreadsheet_wasm.js');
  if (fs.existsSync(fullGlue)) {
    await esbuild.build({
      ...common,
      entryPoints: [path.join(VIEWER_PKG_DIR, 'src', 'full-loader.ts')],
      outfile: path.join(VIEWER_DIST_DIR, 'rspreadsheet-full-loader.js'),
      format: 'esm',
      platform: 'browser',
    });
  }

  // 6. Emit clean .d.ts files via tsc
  const typesOutDir = path.join(VIEWER_DIST_DIR, 'types');
  fs.rmSync(typesOutDir, { recursive: true, force: true });
  const tscJs = resolveTscJsPath();
  if (tscJs) {
    runChecked(
      process.execPath,
      [tscJs, '-p', path.join(VIEWER_PKG_DIR, 'tsconfig.json'), '--emitDeclarationOnly'],
      { cwd: VIEWER_PKG_DIR },
    );
  } else {
    runChecked(
      process.platform === 'win32' ? 'tsc.cmd' : 'tsc',
      ['-p', path.join(VIEWER_PKG_DIR, 'tsconfig.json'), '--emitDeclarationOnly'],
      { cwd: VIEWER_PKG_DIR },
    );
  }
  if (fs.existsSync(typesOutDir)) {
    for (const entry of fs.readdirSync(typesOutDir)) {
      if (!entry.endsWith('.d.ts') || entry === 'vue-ambient.d.ts') continue;
      fs.copyFileSync(path.join(typesOutDir, entry), path.join(VIEWER_DIST_DIR, entry));
    }
    fs.rmSync(typesOutDir, { recursive: true, force: true });
  }
}

function reportByteBudget() {
  const iifePath = path.join(VIEWER_DIST_DIR, 'rspreadsheet-viewer.iife.js');
  const wasmPath = path.join(VIEWER_DIST_DIR, 'rspreadsheet_viewer_bg.wasm');
  const wasmGzPath = path.join(VIEWER_DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz');
  if (!fs.existsSync(iifePath) || !fs.existsSync(wasmPath) || !fs.existsSync(wasmGzPath)) {
    return;
  }

  const iifeBuf = fs.readFileSync(iifePath);
  const iifeGz = zlib.gzipSync(iifeBuf, { level: 9 });
  const wasmBuf = fs.readFileSync(wasmPath);
  const wasmGz = fs.readFileSync(wasmGzPath);

  const wireRawNoServerGzip = iifeBuf.length + wasmGz.length;
  const wireRawFallbackNoDecomp = iifeBuf.length + wasmBuf.length;
  const wireGzip = iifeGz.length + wasmGz.length;

  const CAP_RAW = 1_831 * 1024;
  const CAP_GZ = 478 * 1024;

  const fmtKb = (b) => `${(b / 1024).toFixed(1)} KB (${b.toLocaleString('en-US')} B)`;

  console.log('\n=== @rspreadsheet/viewer Startup Wire Byte Budget ===');
  console.log(`  rspreadsheet-viewer.iife.js   : ${fmtKb(iifeBuf.length)} raw | ${fmtKb(iifeGz.length)} gz9`);
  console.log(`  rspreadsheet_viewer_bg.wasm   : ${fmtKb(wasmBuf.length)} raw | ${fmtKb(wasmGz.length)} .wasm.gz`);
  console.log(`  -----------------------------------------------------`);
  console.log(
    `  Uncompressed HTTP (IIFE+.wasm.gz) : ${fmtKb(wireRawNoServerGzip)}  [target < 1,831 KB -> ${wireRawNoServerGzip < CAP_RAW ? 'PASS' : 'OVER'}]`,
  );
  console.log(
    `  Uncompressed HTTP (fallback .wasm): ${fmtKb(wireRawFallbackNoDecomp)}  [target < 1,831 KB -> ${wireRawFallbackNoDecomp < CAP_RAW ? 'PASS' : 'OVER'}]`,
  );
  console.log(
    `  Gzip-9 HTTP (gz(IIFE)+.wasm.gz)   : ${fmtKb(wireGzip)}  [target < 478 KB   -> ${wireGzip < CAP_GZ ? 'PASS' : 'OVER'}]`,
  );
  console.log('=====================================================\n');
}

async function main() {
  const argv = process.argv.slice(2);
  const wasmOnly = argv.includes('--wasm-only');
  const jsOnly = argv.includes('--js-only');
  const skipOpt = argv.includes('--skip-opt');

  if (!jsOnly) {
    buildViewerWasm({ skipOpt });
  }
  if (!wasmOnly) {
    await buildViewerJs();
  }
  reportByteBudget();
}

const isDirectEntry =
  process.argv[1] && safeRealpath(process.argv[1]) === safeRealpath(fileURLToPath(import.meta.url));
if (isDirectEntry) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}
