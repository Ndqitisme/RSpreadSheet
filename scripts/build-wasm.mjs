#!/usr/bin/env node
/**
 * Cross-platform path-remapped WASM & native release builder + zero-dev-path binary verifier.
 *
 * Configures `CARGO_ENCODED_RUSTFLAGS` dynamically on Windows, Linux, and macOS (with zero
 * hardcoded usernames or host directories) so `core::panic::Location` strings inside release
 * `.wasm` and `.exe`/native binaries map cleanly to `/rspreadsheet`, `/cargo`, `/rustup`, and `/home`.
 *
 * Usage:
 *   node scripts/build-wasm.mjs --crate crates/rspreadsheet-wasm --out-dir packages/wasm/dist/pkg --out-name rspreadsheet_wasm [--forbid-xls-deps]
 *   node scripts/build-wasm.mjs --cargo-release -p rspreadsheet-server -p rspreadsheet-desktop
 *   node scripts/build-wasm.mjs --verify-binaries packages/wasm/dist/pkg/rspreadsheet_wasm_bg.wasm ...
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { trimDebugTarget } from './trim-target.mjs';

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = fs.realpathSync(path.resolve(SCRIPT_DIR, '..'));

const WASM_OPT_FLAGS = [
  '-Oz',
  '--enable-bulk-memory',
  '--enable-nontrapping-float-to-int',
  '--enable-sign-ext',
  '--enable-mutable-globals',
  '--enable-reference-types',
  '--converge',
];

function findWasmOpt() {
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

function safeRealpath(candidate) {
  if (!candidate) return null;
  try {
    return fs.realpathSync(candidate);
  } catch {
    return path.resolve(candidate);
  }
}

function stripExtendedPrefix(p) {
  if (p.startsWith('\\\\?\\UNC\\')) {
    return `\\\\${p.slice(8)}`;
  }
  if (p.startsWith('\\\\?\\')) {
    return p.slice(4);
  }
  return p;
}

function expandPlatformPathVariants(rawPath) {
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

function resolveHostDirs() {
  const homeCandidates = [
    os.homedir(),
    process.env.USERPROFILE,
    process.env.HOME,
  ].filter(Boolean);
  const primaryHome = homeCandidates[0] ?? '';

  const cargoHome =
    process.env.CARGO_HOME ||
    (primaryHome ? path.join(primaryHome, '.cargo') : '');
  const rustupHome =
    process.env.RUSTUP_HOME ||
    (primaryHome ? path.join(primaryHome, '.rustup') : '');

  return {
    repoRoot: REPO_ROOT,
    cargoHome,
    rustupHome,
    homeCandidates,
  };
}

/**
 * Builds `\x1f`-delimited `CARGO_ENCODED_RUSTFLAGS` preserving any caller-supplied flags and
 * ordering `--remap-path-prefix` rules from most-specific to broadest.
 *
 * Note: `rustc` applies `--remap-path-prefix` arguments in reverse (last matching flag wins),
 * so we push broadest (`userHome -> /home`) FIRST and most-specific (`repoRoot -> /rspreadsheet`,
 * `cargoHome -> /cargo`) LAST!
 */
function buildEncodedRustflags({ stripMode = 'debuginfo' } = {}) {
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

  // Broadest prefixes first, most-specific prefixes last (rustc evaluates last-to-first).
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

  // Sort ascending by source length within tiers so longer (more specific) paths always come LAST.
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

function buildChildEnv({ stripMode = 'debuginfo' } = {}) {
  const env = { ...process.env };
  env.CARGO_ENCODED_RUSTFLAGS = buildEncodedRustflags({ stripMode });
  delete env.RUSTFLAGS;
  return env;
}

function encodeUtf16Le(str) {
  return Buffer.from(str, 'utf16le');
}

function bufferContainsIgnoreAsciiCase(haystackLatin1Lower, needleAscii) {
  if (!needleAscii || needleAscii.length < 4) return false;
  return haystackLatin1Lower.includes(needleAscii.toLowerCase());
}

function bufferContainsUtf16IgnoreAsciiCase(buf, needleAscii) {
  if (!needleAscii || needleAscii.length < 4) return false;
  const lower = encodeUtf16Le(needleAscii.toLowerCase());
  const upper = encodeUtf16Le(needleAscii.toUpperCase());
  if (buf.includes(lower) || buf.includes(upper)) return true;
  const exact = encodeUtf16Le(needleAscii);
  return buf.includes(exact);
}

/**
 * Scans a release binary (`.wasm`, `.exe`, `.dll`, etc.) across both ASCII/UTF-8 and UTF-16LE
 * encodings to ensure zero host/dev machine paths leaked into the artifact.
 */
function verifyZeroDevPathsInBinary(filePath, { forbidXlsDeps = false } = {}) {
  const resolved = path.resolve(REPO_ROOT, filePath);
  if (!fs.existsSync(resolved)) {
    throw new Error(`Binary verification target does not exist: ${resolved}`);
  }
  const buf = fs.readFileSync(resolved);
  const latin1 = buf.toString('latin1');
  const latin1Lower = latin1.toLowerCase();

  const { repoRoot, cargoHome, homeCandidates } = resolveHostDirs();
  const forbiddenLiterals = new Set();

  for (const p of [repoRoot, cargoHome, ...homeCandidates]) {
    for (const v of expandPlatformPathVariants(p)) {
      if (v.length >= 6 && v !== '/home' && v !== '/Users') {
        forbiddenLiterals.add(v);
      }
    }
  }

  try {
    const username = os.userInfo().username;
    if (username && username.length >= 4 && !['root', 'user', 'home', 'cargo'].includes(username.toLowerCase())) {
      forbiddenLiterals.add(`\\Users\\${username}`);
      forbiddenLiterals.add(`/Users/${username}`);
      forbiddenLiterals.add(`/home/${username}`);
    }
  } catch {
    // Container environments without /etc/passwd entry are still covered by homeCandidates/repoRoot
  }

  const failures = [];
  for (const needle of forbiddenLiterals) {
    if (bufferContainsIgnoreAsciiCase(latin1Lower, needle)) {
      failures.push(`ASCII/UTF-8 match for ${JSON.stringify(needle)}`);
    }
    if (bufferContainsUtf16IgnoreAsciiCase(buf, needle)) {
      failures.push(`UTF-16LE match for ${JSON.stringify(needle)}`);
    }
  }

  // Universal Windows user-profile directory pattern check across drive letters
  const winUsersAscii = /[A-Za-z]:[\\/]Users[\\/][^\x00-\x1f\x7f-\xff]{1,80}/g;
  const winMatches = [...new Set(latin1.match(winUsersAscii) || [])];
  for (const m of winMatches.slice(0, 5)) {
    failures.push(`Windows user path in ASCII: ${JSON.stringify(m)}`);
  }

  const utf16Decoded = buf.toString('utf16le');
  const winUsersUtf16 = /[A-Za-z]:[\\/]Users[\\/][A-Za-z0-9_.-]{1,60}/g;
  const winUtf16Matches = [...new Set(utf16Decoded.match(winUsersUtf16) || [])];
  for (const m of winUtf16Matches.slice(0, 5)) {
    failures.push(`Windows user path in UTF-16LE: ${JSON.stringify(m)}`);
  }

  if (forbidXlsDeps) {
    for (const banned of ['calamine', 'encoding_rs', 'rspreadsheet_io_xls']) {
      if (latin1Lower.includes(banned)) {
        failures.push(`Forbidden legacy .xls dependency string in core WASM: ${banned}`);
      }
    }
  }

  if (failures.length > 0) {
    throw new Error(
      `Leaked dev-machine path or forbidden symbol detected in ${path.relative(REPO_ROOT, resolved)}:\n  - ${failures.join('\n  - ')}`,
    );
  }

  console.log(
    `[verify-clean] OK: ${path.relative(REPO_ROOT, resolved)} (${buf.length.toLocaleString('en-US')} B, 0 dev paths)`,
  );
}

function runChecked(cmd, args, options = {}) {
  const result = spawnSync(cmd, args, {
    stdio: 'inherit',
    shell: process.platform === 'win32' && cmd.endsWith('.cmd'),
    ...options,
  });
  if (result.error) {
    throw result.error;
  }
  if (result.status !== 0) {
    process.exit(result.status ?? 1);
  }
}

function buildWasmPackage({ crateDir, outDir, outName, forbidXlsDeps, runWasmOpt = false }) {
  const absCrateDir = path.resolve(REPO_ROOT, crateDir);
  const absOutDir = path.resolve(REPO_ROOT, outDir);

  trimDebugTarget();
  runChecked(
    'wasm-pack',
    [
      'build',
      absCrateDir,
      '--target',
      'web',
      '--profile',
      'wasm-release',
      '--out-dir',
      absOutDir,
      '--out-name',
      outName,
    ],
    {
      cwd: REPO_ROOT,
      env: buildChildEnv({ stripMode: 'debuginfo' }),
    },
  );

  // Remove extraneous files generated by wasm-pack so `npm pack` stays strictly clean (0 .map, 0 nested package.json/.gitignore)
  for (const extra of ['.gitignore', 'package.json', 'README.md', 'LICENSE-MIT', 'LICENSE-APACHE']) {
    fs.rmSync(path.join(absOutDir, extra), { force: true });
  }
  for (const entry of fs.readdirSync(absOutDir, { recursive: true })) {
    const rel = String(entry);
    if (rel.endsWith('.map')) {
      fs.rmSync(path.join(absOutDir, rel), { force: true });
    }
  }

  const requiredFiles = [
    `${outName}_bg.wasm`,
    `${outName}.js`,
    `${outName}.d.ts`,
  ];
  for (const req of requiredFiles) {
    const reqPath = path.join(absOutDir, req);
    if (!fs.existsSync(reqPath)) {
      throw new Error(`Expected wasm-pack output missing: ${reqPath}`);
    }
  }

  const wasmFile = path.join(absOutDir, `${outName}_bg.wasm`);
  // Patch generated wasm-bindgen glue so trap recovery resets linear memory cleanly AND old-generation
  // FinalizationRegistry callbacks never free stale pointers into a newly instantiated WebAssembly.Instance.
  const glueFile = path.join(absOutDir, `${outName}.js`);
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
  if (runWasmOpt) {
    const wasmOpt = findWasmOpt();
    if (wasmOpt) {
      const before = fs.statSync(wasmFile).size;
      const tmpOut = `${wasmFile}.opt`;
      runChecked(wasmOpt, [...WASM_OPT_FLAGS, wasmFile, '-o', tmpOut], { cwd: REPO_ROOT });
      fs.renameSync(tmpOut, wasmFile);
      const after = fs.statSync(wasmFile).size;
      console.log(
        `[wasm-opt] ${path.relative(REPO_ROOT, wasmFile)}: ${before.toLocaleString('en-US')} B -> ${after.toLocaleString('en-US')} B`,
      );
    } else {
      console.warn('[wasm-opt] WARNING: wasm-opt not found; skipping post-optimization.');
    }
  }

  verifyZeroDevPathsInBinary(wasmFile, {
    forbidXlsDeps,
  });
}

function main() {
  const argv = process.argv.slice(2);
  if (argv[0] === '--cargo-release') {
    const cargoArgs = ['build', '--release', ...argv.slice(1)];
    runChecked('cargo', cargoArgs, {
      cwd: REPO_ROOT,
      env: buildChildEnv({ stripMode: 'symbols' }),
    });
    return;
  }

  if (argv[0] === '--verify-binaries') {
    const targets = argv.slice(1);
    if (targets.length === 0) {
      throw new Error('Usage: node scripts/build-wasm.mjs --verify-binaries <file1> [file2...]');
    }
    for (const target of targets) {
      const forbidXlsDeps = target.includes('rspreadsheet_wasm_bg.wasm');
      verifyZeroDevPathsInBinary(target, { forbidXlsDeps });
    }
    return;
  }

  let crateDir = '';
  let outDir = '';
  let outName = '';
  let forbidXlsDeps = false;
  let runWasmOpt = false;

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--crate' && argv[i + 1]) {
      crateDir = argv[i + 1];
      i += 1;
    } else if (arg === '--out-dir' && argv[i + 1]) {
      outDir = argv[i + 1];
      i += 1;
    } else if (arg === '--out-name' && argv[i + 1]) {
      outName = argv[i + 1];
      i += 1;
    } else if (arg === '--forbid-xls-deps') {
      forbidXlsDeps = true;
    } else if (arg === '--wasm-opt') {
      runWasmOpt = true;
    } else {
      throw new Error(`Unrecognized argument: ${arg}`);
    }
  }

  if (!crateDir || !outDir || !outName) {
    throw new Error(
      'Usage: node scripts/build-wasm.mjs --crate <dir> --out-dir <dir> --out-name <name> [--forbid-xls-deps] [--wasm-opt]',
    );
  }

  buildWasmPackage({ crateDir, outDir, outName, forbidXlsDeps, runWasmOpt });
}

main();
