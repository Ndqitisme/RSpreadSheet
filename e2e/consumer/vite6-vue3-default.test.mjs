/**
 * Regression test for Bug B5:
 * Standalone `@rspreadsheet/viewer/vue3` consumer using 100% DEFAULT Vite 6 config
 * (`defineConfig({ plugins: [vue()] })` — NO custom `build.target` or `rollupOptions.external`,
 * and WITHOUT `@rspreadsheet/wasm` installed) must pass `vue-tsc --noEmit`, `vite build`,
 * and render a real `.xlsx` workbook in a headless browser.
 */
import assert from 'node:assert/strict';
import { execSync } from 'node:child_process';
import { mkdir, mkdtemp, readdir, readFile, realpath, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { after, before } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { open, serve } from '../ui/harness.mjs';

const repo = fileURLToPath(new URL('../../', import.meta.url));
const dir = await mkdtemp(join(await realpath(tmpdir()), 'rspreadsheet-vite6-vue3-'));
after(() => rm(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 150 }));

const run = (command, cwd = dir) => {
  try {
    return execSync(command, { cwd, encoding: 'utf8', stdio: 'pipe' });
  } catch (error) {
    throw new Error(`${command}\n${error.stdout ?? ''}\n${error.stderr ?? ''}`);
  }
};

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c ^= buf[i];
    for (let k = 0; k < 8; k += 1) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function packZipStoreEntries(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (const [name, content] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const dataBytes = Buffer.from(content, 'utf8');
    const crc = crc32(dataBytes);

    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(dataBytes.length, 18);
    local.writeUInt32LE(dataBytes.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    nameBytes.copy(local, 30);
    localParts.push(local, dataBytes);

    const central = Buffer.alloc(46 + nameBytes.length);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(dataBytes.length, 20);
    central.writeUInt32LE(dataBytes.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt32LE(offset, 42);
    nameBytes.copy(central, 46);
    centralParts.push(central);

    offset += local.length + dataBytes.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...localParts, centralBuf, eocd]);
}

function buildMinimalXlsx() {
  return packZipStoreEntries([
    [
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ],
    [
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    ],
    [
      'xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Báo cáo" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ],
    [
      'xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    ],
    [
      'xl/worksheets/sheet1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Doanh thu quý 4</t></is></c><c r="B1"><v>2026</v></c></row></sheetData></worksheet>',
    ],
  ]);
}

before(async () => {
  run(`pnpm pack --pack-destination "${dir}"`, join(repo, 'packages', 'viewer'));
  const tarballs = (await readdir(dir)).filter((f) => f.endsWith('.tgz'));
  assert.equal(tarballs.length, 1);

  await mkdir(join(dir, 'src'), { recursive: true });
  await mkdir(join(dir, 'public'), { recursive: true });
  await writeFile(join(dir, 'public', 'sample.xlsx'), buildMinimalXlsx());

  const files = {
    'package.json': JSON.stringify({
      name: 'vite6-default-vue3-consumer',
      private: true,
      type: 'module',
      dependencies: {
        '@rspreadsheet/viewer': `file:./${tarballs[0]}`,
        vue: '^3.5.0',
      },
      devDependencies: {
        '@vitejs/plugin-vue': '^5.2.0',
        typescript: '^5.8.3',
        vite: '^6.2.0',
        'vue-tsc': '^2.2.0',
      },
    }),
    'tsconfig.json': JSON.stringify({
      compilerOptions: {
        target: 'ES2020',
        useDefineForClassFields: true,
        module: 'ESNext',
        lib: ['ES2020', 'DOM', 'DOM.Iterable'],
        skipLibCheck: true,
        moduleResolution: 'bundler',
        isolatedModules: true,
        moduleDetection: 'force',
        noEmit: true,
        jsx: 'preserve',
        strict: true,
      },
      include: ['src/**/*.ts', 'src/**/*.vue'],
    }),
    // 100% default Vite 6 config with @vitejs/plugin-vue (zero target or external workarounds!)
    'vite.config.ts': `import { defineConfig } from 'vite';
import vue from '@vitejs/plugin-vue';

export default defineConfig({
  plugins: [vue()],
});
`,
    'index.html': `<!doctype html>
<html lang="vi">
  <head><meta charset="UTF-8" /><title>Vue 3 Viewer</title></head>
  <body><div id="app"></div><script type="module" src="/src/main.ts"></script></body>
</html>
`,
    'src/App.vue': `<script setup lang="ts">
import { ref } from 'vue';
import RSpreadsheetViewer from '@rspreadsheet/viewer/vue3';
import type { ViewerError, ViewerReadyPayload } from '@rspreadsheet/viewer';

declare global {
  interface Window {
    __vueViewerReady?: number;
    __vueViewerErr?: string;
  }
}

const source = ref<string>('/sample.xlsx');
const readyCount = ref<number>(0);

function handleReady(info: ViewerReadyPayload): void {
  readyCount.value = info.visibleSheetCount;
  window.__vueViewerReady = info.visibleSheetCount;
}

function handleError(err: ViewerError): void {
  window.__vueViewerErr = \`\${err.code}:\${err.message}\`;
}
</script>

<template>
  <div id="viewer-shell" style="width: 800px; height: 500px">
    <RSpreadsheetViewer
      :src="source"
      locale="vi-VN"
      theme="light"
      :zoom="1"
      @ready="(info) => handleReady(info)"
      @error="(err) => handleError(err)"
    />
  </div>
</template>
`,
    'src/main.ts': `import { createApp } from 'vue';
import App from './App.vue';

createApp(App).mount('#app');
Object.assign(window, { ready: true });
`,
  };

  for (const [name, content] of Object.entries(files)) {
    await writeFile(join(dir, name), content);
  }
  run('npm install --no-audit --no-fund --loglevel=error');
});

test('B5: @rspreadsheet/viewer/vue3 passes vue-tsc and Vite 6 default build and renders in headless browser', async (t) => {
  run('npx vue-tsc --noEmit');
  run('npx vite build');

  const assets = await readdir(join(dir, 'dist', 'assets'));
  const jsAssets = assets.filter((f) => f.endsWith('.js'));
  const wasmAssets = assets.filter((f) => f.includes('rspreadsheet_viewer_bg'));
  assert.equal(jsAssets.length, 1, `expected single bundled JS chunk, got: ${assets.join(', ')}`);
  assert.ok(wasmAssets.length >= 1, `expected emitted viewer WASM asset(s), got: ${assets.join(', ')}`);

  const bundledCode = await readFile(join(dir, 'dist', 'assets', jsAssets[0]), 'utf8');
  assert.ok(!/\bfrom\s*["']node:/.test(bundledCode), 'Vite 6 bundle must not contain static node:* imports');

  const url = await serve(pathToFileURL(`${dir}/dist/`));
  const session = await open(t, { url, grid: null });
  await session.page.waitForFunction(
    () => window.__vueViewerReady === 1 || typeof window.__vueViewerErr === 'string',
  );
  const viewerErr = await session.page.evaluate(() => window.__vueViewerErr ?? null);
  assert.equal(viewerErr, null, `unexpected viewer error in browser: ${viewerErr}`);
  const sheetCount = await session.page.evaluate(() => window.__vueViewerReady);
  assert.equal(sheetCount, 1);
});
