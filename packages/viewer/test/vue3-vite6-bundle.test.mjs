/**
 * Regression tests for Bug B5:
 * `@rspreadsheet/viewer/vue3` must bundle cleanly for Vite 6 / ES2020 browser targets without
 * `@rspreadsheet/wasm` installed, without top-level `await`, without `node:*` import leaks,
 * with static `.wasm.gz` / `.wasm` asset URL patterns, and with self-contained Vue 3 `.d.ts` types.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { describe, test } from 'node:test';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DIST_DIR = path.resolve(__dirname, '..', 'dist');

describe('B5: @rspreadsheet/viewer/vue3 Vite 6 & ES2020 bundler contract', () => {
  test('dist artifacts avoid constant-folded @rspreadsheet/wasm, node:* leaks, and duplicate JS asset URLs', () => {
    const indexJs = fs.readFileSync(path.join(DIST_DIR, 'index.js'), 'utf8');
    const vue3Js = fs.readFileSync(path.join(DIST_DIR, 'vue3.js'), 'utf8');
    const vue3Dts = fs.readFileSync(path.join(DIST_DIR, 'vue3.d.ts'), 'utf8');
    const vueCoreDts = fs.readFileSync(path.join(DIST_DIR, 'vue-core.d.ts'), 'utf8');

    assert.ok(
      !/import\s*\(\s*['"]@rspreadsheet\/wasm(?:-xls)?['"]\s*\)/.test(indexJs),
      'dist/index.js must not contain constant-folded import("@rspreadsheet/wasm")',
    );
    assert.ok(
      !/import\s*\(\s*['"]node:/.test(indexJs) && !/\bfrom\s*['"]node:/.test(indexJs),
      'dist/index.js must not leak static node:* imports into browser bundles',
    );
    assert.ok(!/\bfrom\s*['"]node:/.test(vue3Js), 'dist/vue3.js must not leak node:* imports');

    assert.ok(
      /new URL\(\s*['"]\.\/rspreadsheet_viewer_bg\.wasm\.gz['"]\s*,\s*import\.meta\.url\s*\)/.test(
        indexJs,
      ),
      'dist/index.js must declare new URL("./rspreadsheet_viewer_bg.wasm.gz", import.meta.url)',
    );
    assert.ok(
      /new URL\(\s*['"]\.\/rspreadsheet_viewer_bg\.wasm['"]\s*,\s*import\.meta\.url\s*\)/.test(
        indexJs,
      ),
      'dist/index.js must declare new URL("./rspreadsheet_viewer_bg.wasm", import.meta.url)',
    );
    assert.ok(
      !/new URL\(\s*['"]\.\/['"]\s*,\s*import\.meta\.url\s*\)/.test(indexJs),
      'dist/index.js must not pass "./" directly to new URL(..., import.meta.url)',
    );

    assert.ok(!/\bfrom\s*['"]vue['"]/.test(vue3Dts) && !/import\s*\(\s*['"]vue['"]/.test(vue3Dts));
    assert.ok(vue3Dts.includes('Vue3ViewerDefinedComponent'));
    assert.ok(vueCoreDts.includes('Vue3ViewerPublicInstance'));
  });

  test('bundles dist/vue3.js cleanly for ES2020/chrome87/safari14 without @rspreadsheet/wasm or top-level await', async () => {
    const { loadEsbuild } = await import('../../../scripts/lib/build-common.mjs');
    const esbuild = loadEsbuild();
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rsv-b5-bundle-'));
    try {
      const entryFile = path.join(tmpDir, 'app.mjs');
      const vueStubFile = path.join(tmpDir, 'vue-stub.mjs');
      fs.writeFileSync(
        vueStubFile,
        'export const h = (tag, props, children) => ({ tag, props, children }); export const defineComponent = (o) => o;\n',
      );
      fs.writeFileSync(
        entryFile,
        `import Viewer, { RSpreadsheetViewerVue3 } from ${JSON.stringify(path.join(DIST_DIR, 'vue3.js'))};\nexport { Viewer, RSpreadsheetViewerVue3 };\n`,
      );
      const res = await esbuild.build({
        entryPoints: [entryFile],
        bundle: true,
        write: false,
        format: 'esm',
        platform: 'browser',
        target: ['es2020', 'chrome87', 'safari14'],
        alias: { vue: vueStubFile },
      });
      assert.equal(res.errors.length, 0);
      assert.ok(res.outputFiles.length > 0 && res.outputFiles[0].contents.byteLength > 1000);
    } finally {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  });
});
