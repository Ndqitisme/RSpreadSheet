#!/usr/bin/env node
/**
 * Writes the version of the npm packages into the other files that state it.
 *
 * Usage: node scripts/sync-versions.mjs [--check]
 *   --check   Change nothing; exit with code 1 when a file states another version.
 */

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

/** One capture group before the version and one after it. */
const PLACES = [
  ['Cargo.toml', /(\[workspace\.package\][^[]*?\nversion = ")[^"]+(")/],
  ['bindings/ffi/Cargo.toml', /(\[package\][^[]*?\nversion = ")[^"]+(")/],
  ['bindings/python/pyproject.toml', /(\nversion = ")[^"]+(")/],
  ['bindings/python/rspreadsheet/__init__.py', /(__version__ = ")[^"]+(")/],
  ['bindings/dotnet-headless/RSpreadsheet.Headless/RSpreadsheet.Headless.csproj', /(<Version>)[^<]+(<)/],
  ['dotnet/RSpreadsheet.WinForms/RSpreadsheet.WinForms.csproj', /(<Version>)[^<]+(<)/],
  ['examples/winforms-net10/RSpreadsheetSample.csproj', /(Include="RSpreadsheet\.WinForms" Version=")[^"]+(")/],
  ['examples/winforms-net10/README.md', /(Include="RSpreadsheet\.WinForms" Version=")[^"]+(")/],
  ['apps/desktop/installer/windows-inno.iss', /(#define MyAppVersion ")[^"]+(")/],
  ['apps/desktop/ui/index.html', /(id="rs-about-version"[^>]*>v)[^<]+(<)/],
  ['packages/collab/src/client.ts', /(name: 'RSpreadsheet LAN Collaboration',\s+version: ')[^']+(')/],
];

const { version } = JSON.parse(fs.readFileSync(path.join(ROOT, 'packages/core/package.json'), 'utf8'));
const check = process.argv.includes('--check');
let stale = 0;

for (const [file, pattern] of PLACES) {
  const full = path.join(ROOT, file);
  const text = fs.readFileSync(full, 'utf8');
  if (!pattern.test(text)) throw new Error(`[sync-versions] No version found in ${file}`);
  const next = text.replace(pattern, `$1${version}$2`);
  if (next === text) continue;
  stale += 1;
  if (!check) fs.writeFileSync(full, next);
  console.log(`[sync-versions] ${file} ${check ? 'does not state' : 'set to'} ${version}`);
}

if (check && stale > 0) {
  console.error('[sync-versions] Run `node scripts/sync-versions.mjs`, then commit the changes.');
  process.exit(1);
}
console.log(`[sync-versions] ${PLACES.length} files checked against ${version}.`);
