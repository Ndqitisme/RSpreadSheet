/**
 * Shared cross-platform build infrastructure for `scripts/build-wasm.mjs`,
 * `scripts/build-viewer.mjs`, and `scripts/build-embed.mjs`.
 *
 * Single source of truth for path remapping (`--remap-path-prefix`), `wasm-opt` discovery,
 * `esbuild`/`tsc` resolution, and `wasm-bindgen` trap-recovery glue patching.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const LIB_DIR = path.dirname(fileURLToPath(import.meta.url));
export const REPO_ROOT = fs.realpathSync(path.resolve(LIB_DIR, '..', '..'));

export const WASM_OPT_FLAGS = [
  '-Oz',
  '--enable-bulk-memory',
  '--enable-nontrapping-float-to-int',
  '--enable-sign-ext',
  '--enable-mutable-globals',
  '--enable-reference-types',
  '--converge',
];

export function safeRealpath(candidate) {
  if (!candidate) return null;
  try {
    return fs.realpathSync(candidate);
  } catch {
    return path.resolve(candidate);
  }
}

export function stripExtendedPrefix(p) {
  if (p.startsWith('\\\\?\\UNC\\')) return `\\\\${p.slice(8)}`;
  if (p.startsWith('\\\\?\\')) return p.slice(4);
  return p;
}

export function expandPlatformPathVariants(rawPath) {
  if (!rawPath) return [];
  const variants = new Set();
  const addWithDriveCases = (val) => {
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
    addWithDriveCases(clean);
    if (process.platform === 'win32') {
      addWithDriveCases(clean.replace(/\\/g, '/'));
      addWithDriveCases(clean.replace(/\//g, '\\'));
    }
  }
  return [...variants];
}

export function resolveHostDirs() {
  const homeCandidates = [
    os.homedir(),
    process.env.USERPROFILE,
    process.env.HOME,
  ].filter(Boolean);
  const primaryHome = homeCandidates[0] ?? '';
  const cargoHome =
    process.env.CARGO_HOME || (primaryHome ? path.join(primaryHome, '.cargo') : '');
  const rustupHome =
    process.env.RUSTUP_HOME || (primaryHome ? path.join(primaryHome, '.rustup') : '');
  return {
    repoRoot: REPO_ROOT,
    cargoHome,
    rustupHome,
    homeCandidates,
  };
}

/**
 * Builds `\x1f`-delimited `CARGO_ENCODED_RUSTFLAGS` preserving caller flags and ordering
 * `--remap-path-prefix` rules broadest-first / most-specific-last (rustc evaluates last-to-first).
 */
export function buildEncodedRustflags({ stripMode = 'debuginfo' } = {}) {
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

  flags.push('-C', `strip=${stripMode}`);

  const orderedMappings = [];
  for (const h of homeCandidates) {
    for (const v of expandPlatformPathVariants(h)) {
      orderedMappings.push([v, '/home']);
    }
  }
  for (const v of expandPlatformPathVariants(rustupHome)) {
    orderedMappings.push([v, '/rustup']);
  }
  for (const v of expandPlatformPathVariants(cargoHome)) {
    orderedMappings.push([v, '/cargo']);
  }
  for (const v of expandPlatformPathVariants(repoRoot)) {
    orderedMappings.push([v, '/rspreadsheet']);
  }

  orderedMappings.sort((a, b) => a[0].length - b[0].length);

  const seen = new Set();
  for (const [fromPrefix, toPrefix] of orderedMappings) {
    if (seen.has(fromPrefix) || fromPrefix === toPrefix || fromPrefix === '/') {
      continue;
    }
    seen.add(fromPrefix);
    flags.push(`--remap-path-prefix=${fromPrefix}=${toPrefix}`);
  }
  return flags.join('\x1f');
}

export function buildChildEnv({ stripMode = 'debuginfo' } = {}) {
  const env = { ...process.env };
  env.CARGO_ENCODED_RUSTFLAGS = buildEncodedRustflags({ stripMode });
  delete env.RUSTFLAGS;
  return env;
}

/** Discovers `wasm-opt` from `WASM_OPT`, `PATH`, or `wasm-pack`'s local cache directories. */
export function findWasmOpt() {
  const exe = process.platform === 'win32' ? 'wasm-opt.exe' : 'wasm-opt';
  if (process.env.WASM_OPT && fs.existsSync(process.env.WASM_OPT)) {
    return process.env.WASM_OPT;
  }
  const pathCheck = spawnSync(exe, ['--version'], { stdio: 'pipe' });
  if (!pathCheck.error && pathCheck.status === 0) {
    return exe;
  }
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

export function runChecked(cmd, args, options = {}) {
  const result = spawnSync(cmd, args, {
    stdio: 'inherit',
    shell: process.platform === 'win32' && cmd.endsWith('.cmd'),
    ...options,
  });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exit(result.status ?? 1);
}

export function loadEsbuild() {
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

export function resolveTscJsPath(extraPkgDirs = []) {
  const candidates = [
    ...extraPkgDirs.map((dir) => path.join(dir, 'node_modules', 'typescript', 'bin', 'tsc')),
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

/**
 * Patches generated `wasm-bindgen` JS glue so trap recovery cleanly resets linear memory and
 * generation-guards `FinalizationRegistry` callbacks against freeing stale handles on a new instance.
 */
export function patchWasmGlueForTrapReset(glueText) {
  let text = glueText;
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
    text =
      helper +
      text.replace(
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
  return text;
}
