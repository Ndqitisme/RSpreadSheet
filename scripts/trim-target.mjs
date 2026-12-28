#!/usr/bin/env node
/**
 * Cargo never deletes old debug builds: every new dependency, feature or profile combination leaves
 * another full copy behind. Runs `cargo clean --profile dev` once `target/debug` passes the limit.
 *
 * Called by the WASM build scripts; run it by hand with `pnpm run clean:target`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const LIMIT_BYTES = 10 * 1024 ** 3;

function dirSize(dir) {
  let total = 0;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    try {
      if (entry.isDirectory()) total += dirSize(full);
      else if (entry.isFile()) total += fs.statSync(full).size;
    } catch (err) {
      // A cargo command running at the same time may remove files under us.
      if (err.code !== 'ENOENT') throw err;
    }
  }
  return total;
}

export function trimDebugTarget() {
  const targetDir = path.resolve(REPO_ROOT, process.env.CARGO_TARGET_DIR || 'target');
  const debugDir = path.join(targetDir, 'debug');
  if (!fs.existsSync(debugDir)) return;
  const size = dirSize(debugDir);
  const gb = (size / 1024 ** 3).toFixed(1);
  if (size <= LIMIT_BYTES) {
    console.log(`[trim-target] ${debugDir}: ${gb} GB, within the ${LIMIT_BYTES / 1024 ** 3} GB limit`);
    return;
  }
  console.log(`[trim-target] ${debugDir}: ${gb} GB, removing old debug builds`);
  const res = spawnSync('cargo', ['clean', '--profile', 'dev'], { cwd: REPO_ROOT, stdio: 'inherit' });
  if (res.error || res.status !== 0) {
    // A debug program that is still running locks its .exe on Windows; the build can go on.
    console.warn('[trim-target] cargo clean did not finish; close running debug programs and retry');
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  trimDebugTarget();
}
