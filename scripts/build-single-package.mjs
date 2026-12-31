/**
 * Fills packages/rspreadsheet/dist with the built @rspreadsheet/* packages, one folder each, and
 * points their imports of each other at those folders. A copy instead of dependencies: Vite's
 * development server finds the .wasm files only in a package the project itself installed.
 * Licensed under MIT OR Apache-2.0.
 */
import { cpSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';

const packagesDir = fileURLToPath(new URL('../packages/', import.meta.url));
const outDir = join(packagesDir, 'rspreadsheet', 'dist');
const readJson = (path) => JSON.parse(readFileSync(path, 'utf8'));

const names = Object.keys(readJson(join(packagesDir, 'rspreadsheet', 'package.json')).devDependencies).map((name) =>
  name.replace('@rspreadsheet/', ''),
);

rmSync(outDir, { recursive: true, force: true });
/** `@rspreadsheet/core/element` -> the copied file it stands for. */
const modules = new Map();
for (const name of names) {
  const source = join(packagesDir, name);
  cpSync(join(source, 'dist'), join(outDir, name), { recursive: true });
  for (const [path, target] of Object.entries(readJson(join(source, 'package.json')).exports)) {
    const file = typeof target === 'string' ? target : target.import;
    modules.set(`@rspreadsheet/${name}${path.slice(1)}`, join(outDir, name, file.replace('./dist/', '')));
  }
}

const IMPORT = /(\bfrom\s*|\bimport\s*\(\s*|\bimport\s*)(['"])(@rspreadsheet\/[^'"]+)\2/g;
for (const entry of readdirSync(outDir, { recursive: true })) {
  if (!/\.(js|d\.ts)$/.test(entry)) continue;
  const file = join(outDir, entry);
  const text = readFileSync(file, 'utf8');
  const local = text
    .replace(IMPORT, (_, keyword, quote, specifier) => {
      const target = modules.get(specifier);
      if (!target) throw new Error(`${entry} imports ${specifier}, which packages/rspreadsheet does not include`);
      const path = relative(dirname(file), target).replaceAll('\\', '/');
      return `${keyword}${quote}${path.startsWith('.') ? path : `./${path}`}${quote}`;
    })
    .replace(/\/node_modules\/@rspreadsheet\/([a-z-]+)\/dist\//g, '/node_modules/rspreadsheet/dist/$1/');
  if (local !== text) writeFileSync(file, local);
}
console.log(`[single-package] ${names.length} packages -> packages/rspreadsheet/dist`);
