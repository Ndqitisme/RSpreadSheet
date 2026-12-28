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
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';

import { findWasmOpt } from './build-viewer.mjs';

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = fs.realpathSync(path.resolve(SCRIPT_DIR, '..'));
const EMBED_PKG_DIR = path.join(REPO_ROOT, 'packages', 'embed');
const EMBED_DIST_DIR = path.join(EMBED_PKG_DIR, 'dist');
const VIEWER_PKG_DIR = path.join(REPO_ROOT, 'packages', 'viewer');
const ARTIFACT_OUT_DIR = path.join(REPO_ROOT, 'artifacts', 'embed', 'rspreadsheet');

const WASM_OPT_FLAGS = [
  '-Oz',
  '--enable-bulk-memory',
  '--enable-nontrapping-float-to-int',
  '--enable-sign-ext',
  '--enable-mutable-globals',
  '--enable-reference-types',
  '--converge',
];

function shortHash(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex').slice(0, 8);
}

function sha256Hex(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

function safeRealpath(candidate) {
  if (!candidate) return null;
  try {
    return fs.realpathSync(candidate);
  } catch {
    return path.resolve(candidate);
  }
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
    path.join(EMBED_PKG_DIR, 'node_modules', 'typescript', 'bin', 'tsc'),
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

function runChecked(cmd, args, options = {}) {
  const res = spawnSync(cmd, args, {
    stdio: 'inherit',
    shell: process.platform === 'win32' && cmd.endsWith('.cmd'),
    ...options,
  });
  if (res.error) throw res.error;
  if (res.status !== 0) process.exit(res.status ?? 1);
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
 */
function createBrowserIifePlugin() {
  const stubbedSpecifiers = new Set([
    '@rspreadsheet/wasm',
    '@rspreadsheet/wasm-xls',
    '@rspreadsheet/collab',
    'node:fs/promises',
    'node:zlib',
  ]);
  return {
    name: 'rspreadsheet-browser-iife',
    setup(build) {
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
        )});}\nexport function loadWasmModule(){throw new Error("Use IIFE WASM loader");}\nexport function convertXlsToXlsx(){throw new Error("Use lazy .xls loader");}\nexport class LanCollabClient{constructor(){throw new Error("LAN collab is disabled in embed IIFE");}}\nexport function readFile(){throw new Error("node:fs/promises unavailable in browser");}\nexport function gunzipSync(){throw new Error("node:zlib unavailable in browser");}\n`,
        loader: 'js',
      }));
      build.onLoad({ filter: /rspreadsheet_(wasm|viewer)\.js$/ }, (args) => {
        let text = fs.readFileSync(args.path, 'utf8');
        if (!text.includes('__rs_make_finalizer')) {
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
          text = helper + text.replace(
            /new FinalizationRegistry\(ptr => wasm\.(__wbg_\w+_free)\(ptr, 1\)\)/g,
            '__rs_make_finalizer((ptr, a) => wasm.$1(ptr, a))',
          );
        }
        if (!text.includes('__rspreadsheet_reset')) {
          const resetMatch = text.match(/cached\w+Memory0\s*=\s*null;/g) || [];
          const resets = [...new Set(resetMatch)].join('\n    ');
          text += `\nexport function __rspreadsheet_reset() {\n    __rs_wasm_gen += 1;\n    wasm = undefined;\n    wasmInstance = undefined;\n    wasmModule = undefined;\n    __wbg_init_promise = undefined;\n    ${resets}\n}\n`;
        } else if (!text.includes('__rs_wasm_gen += 1')) {
          text = text.replace(
            'export function __rspreadsheet_reset() {',
            'export function __rspreadsheet_reset() {\n    __rs_wasm_gen += 1;',
          );
        }
        return { contents: text, loader: 'js' };
      });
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

function prepareOptimizedWasm(srcPath, outDir, baseStem, wasmOpt, alreadyOpt = false) {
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
  const gzBuf = zlib.gzipSync(rawBuf, { level: 9 });
  fs.writeFileSync(gzDest, gzBuf);
  return { hash, rawName, gzName, rawDest, gzDest, rawBytes: rawBuf.length, gzBytes: gzBuf.length };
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

  // 1. ESM entry (`@rspreadsheet/embed`) — keeps `@rspreadsheet/core` external for workspace consumers
  await esbuild.build({
    ...common,
    entryPoints: [path.join(EMBED_PKG_DIR, 'src', 'index.ts')],
    outfile: path.join(EMBED_DIST_DIR, 'index.js'),
    format: 'esm',
    platform: 'neutral',
    external: [
      '@rspreadsheet/core',
      '@rspreadsheet/wasm',
      '@rspreadsheet/wasm-xls',
      'node:fs/promises',
      'node:zlib',
    ],
  });

  // 2. Emit clean `.d.ts` files via tsc
  const typesOutDir = path.join(EMBED_DIST_DIR, 'types');
  fs.rmSync(typesOutDir, { recursive: true, force: true });
  const tscJs = resolveTscJsPath();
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

  // 3. Require all 3 WASM binaries + glue packages so `packages/embed/dist/` is always 100% self-contained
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

  // 4. Optimize & emit content-hashed `.wasm` + `.wasm.gz` binaries directly into `packages/embed/dist/`
  const viewerWasm = prepareOptimizedWasm(
    path.join(VIEWER_PKG_DIR, 'dist', 'rspreadsheet_viewer_bg.wasm'),
    EMBED_DIST_DIR,
    'rspreadsheet_viewer_bg',
    wasmOpt,
    true,
  );
  const editorWasm = prepareOptimizedWasm(
    path.join(REPO_ROOT, 'packages', 'wasm', 'dist', 'pkg', 'rspreadsheet_wasm_bg.wasm'),
    EMBED_DIST_DIR,
    'rspreadsheet_wasm_bg',
    wasmOpt,
    false,
  );
  const xlsWasm = prepareOptimizedWasm(
    path.join(REPO_ROOT, 'packages', 'wasm-xls', 'dist', 'pkg', 'rspreadsheet_xls_bg.wasm'),
    EMBED_DIST_DIR,
    'rspreadsheet_xls_bg',
    wasmOpt,
    false,
  );

  // 5. Verify all 3 emitted `.wasm` binaries (0 leaked dev paths, 0 banned .xls deps in core/viewer)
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

  // 6. Bundle hashed lazy `.xls` and full-engine recalculator ESM chunks (resolved relative to script URL)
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

  // 7. Bundle stable-filename Viewer IIFE (`rspreadsheet-viewer.iife.js`) with hashed sidecar defines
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
    },
    plugins: [createBrowserIifePlugin()],
  });

  // 8. Bundle stable-filename Editor IIFE (`rspreadsheet-editor.iife.js`) with hashed sidecar defines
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
    },
    plugins: [createBrowserIifePlugin()],
  });

  // 9. Verify emitted IIFE scripts contain zero unresolved `import.meta.url` or bare `@rspreadsheet/` imports
  for (const entryPath of [viewerIifePath, editorIifePath]) {
    const code = fs.readFileSync(entryPath, 'utf8');
    if (code.includes('import.meta.url')) {
      throw new Error(`Leaked import.meta.url inside ${path.basename(entryPath)}`);
    }
    if (/import\(["']@rspreadsheet\//.test(code)) {
      throw new Error(`Unresolved bare @rspreadsheet/* dynamic import in ${path.basename(entryPath)}`);
    }
  }

  // 10. Copy LICENSE-MIT, LICENSE-APACHE, and README.zh-CN.md into both package root (licenses) & dist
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

  // 11. Emit VERSION.json manifest with clean/dirty git commit, sidecar map, sizes & SHA-256 checksums
  const embedPkg = JSON.parse(fs.readFileSync(path.join(EMBED_PKG_DIR, 'package.json'), 'utf8'));
  const { gitCommit, gitDirty } = readGitVersionInfo(REPO_ROOT);
  const fileInventory = {};
  for (const name of [...runtimeFiles].sort()) {
    const full = path.join(EMBED_DIST_DIR, name);
    const buf = fs.readFileSync(full);
    fileInventory[name] = {
      bytes: buf.length,
      sha256: sha256Hex(buf),
    };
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

  return {
    runtimeFiles,
    viewerWasm,
    editorWasm,
    xlsWasm,
    xlsLoaderBuf,
    viewerIifePath,
    editorIifePath,
  };
}

function mirrorDeploymentArtifact(buildResult) {
  fs.rmSync(ARTIFACT_OUT_DIR, { recursive: true, force: true });
  fs.mkdirSync(ARTIFACT_OUT_DIR, { recursive: true });
  for (const name of buildResult.runtimeFiles) {
    fs.copyFileSync(path.join(EMBED_DIST_DIR, name), path.join(ARTIFACT_OUT_DIR, name));
  }
  assertNoMapFiles(ARTIFACT_OUT_DIR);

  const { viewerWasm, editorWasm, xlsWasm, xlsLoaderBuf, viewerIifePath, editorIifePath } =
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
