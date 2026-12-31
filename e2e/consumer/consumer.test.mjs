/**
 * Someone else's project: the packed packages installed with npm into an empty folder, with the
 * code from the README. Needs the network. Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import { execSync, spawn } from 'node:child_process';
import { mkdir, mkdtemp, readFile, readdir, realpath, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test, { after, before } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { open, serve } from '../ui/harness.mjs';
import { xlsx } from '../ui/zip.mjs';

const repo = fileURLToPath(new URL('../../', import.meta.url));
const dir = await mkdtemp(join(await realpath(tmpdir()), 'rspreadsheet-consumer-'));
let viteServer;
// After the pages have closed: Vite's client reports a server that goes away as an error.
after(() => viteServer?.kill());
after(() => rm(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 150 }));
const run = (command, cwd = dir) => {
  try {
    return execSync(command, { cwd, encoding: 'utf8', stdio: 'pipe' });
  } catch (error) {
    throw new Error(`${command}\n${error.stdout}\n${error.stderr}`);
  }
};

const readme = await readFile(join(repo, 'README.md'), 'utf8');
/** The nth fenced block of a language in the README. */
const snippet = (language, n = 0) =>
  [...readme.matchAll(new RegExp('```' + language + '\\r?\\n([\\s\\S]*?)```', 'g'))][n][1];

const packages = ['theme', 'plugin-sdk', 'collab', 'wasm', 'wasm-xls', 'core', 'react', 'viewer', 'embed', 'server', 'sdk', 'rspreadsheet'];
const npmName = (name) => (name === 'rspreadsheet' ? name : `@rspreadsheet/${name}`);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rel = (kind, target) => `<Relationship Id="rId1" Type="${REL}/${kind}" Target="${target}"/>`;
const rels = (item) => ({ text: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${item}</Relationships>` });
/** Needs two of the viewer's lazy chunks: a formula saved without its result, and a chart named "Sales". */
const lazyChunksFile = xlsx(
  '<sheetData><row r="1"><c r="B1" t="inlineStr"><is><t>Units</t></is></c></row><row r="2"><c r="A2"><v>21</v></c><c r="B2"><f>A2*2</f></c></row></sheetData><drawing r:id="rId1"/>',
  {
    'xl/drawings/drawing1.xml': {
      type: 'application/vnd.openxmlformats-officedocument.drawing+xml',
      text: `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    },
    'xl/drawings/_rels/drawing1.xml.rels': rels(rel('chart', '../charts/chart1.xml')),
    'xl/charts/chart1.xml': {
      type: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
      text: '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sales</c:v></c:tx><c:val><c:numRef><c:f>Sheet1!$A$2:$B$2</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
    },
  },
  rel('drawing', '../drawings/drawing1.xml'),
);

async function viewerDrawsLazyChunks(t, url) {
  const { page } = await open(t, { url, path: '/viewer.html', grid: null });
  const drawn = () => page.evaluate(() => [...document.querySelectorAll('canvas')].flatMap((c) => c.drawn ?? []).map((d) => d.text));
  await page.waitForFunction(() => [...document.querySelectorAll('canvas')].some((c) => c.drawn?.some((d) => d.text === 'Sales'))).catch(() => {});
  const texts = await drawn();
  assert.ok(texts.includes('42'), `the formula is calculated: ${texts}`);
  assert.ok(texts.includes('Sales'), `the chart is drawn: ${texts}`);
}

before(async () => {
  const tarballs = {};
  for (const name of packages) {
    run(`pnpm pack --pack-destination "${dir}"`, join(repo, 'packages', name));
    tarballs[npmName(name)] = (await readdir(dir)).find((f) => f.endsWith('.tgz') && !Object.values(tarballs).includes(f));
  }

  await mkdir(join(dir, 'src'));
  await mkdir(join(dir, 'public'));
  const files = {
    'package.json': JSON.stringify({
      name: 'consumer',
      private: true,
      type: 'module',
      dependencies: {
        ...Object.fromEntries(Object.entries(tarballs).map(([name, f]) => [name, `file:./${f}`])),
        react: '^19.0.0',
        'react-dom': '^19.0.0',
        vue: '^3.5.0',
      },
      devDependencies: {
        '@types/react': '^19.0.0',
        '@types/react-dom': '^19.0.0',
        '@vitejs/plugin-vue': '^5.2.0',
        typescript: '^5.8.3',
        vite: '^6.2.0',
        webpack: '^5.100.0',
        'webpack-cli': '^6.0.0',
      },
    }),
    'tsconfig.json': JSON.stringify({
      compilerOptions: {
        target: 'ES2022',
        lib: ['ES2022', 'DOM', 'DOM.Iterable'],
        module: 'ESNext',
        moduleResolution: 'bundler',
        jsx: 'react-jsx',
        strict: true,
        noEmit: true,
        types: ['vite/client'],
      },
      include: ['src'],
    }),
    'index.html': `<!doctype html><title>Consumer</title><link rel="icon" href="data:,">${snippet('html')}<script type="module" src="/src/page.js"></script>`,
    'react.html': '<!doctype html><title>Consumer</title><link rel="icon" href="data:,"><div id="root"></div><script type="module" src="/src/main.tsx"></script>',
    'vite.config.js': "export default { base: './', build: { target: 'es2022', rollupOptions: { input: ['index.html', 'react.html', 'viewer.html'] } } };",
    'viewer.html': '<!doctype html><title>Consumer</title><link rel="icon" href="data:,"><div id="app"></div><script type="module" src="/src/viewer.js"></script>',
    'src/viewer.js': `import { createApp, h } from 'vue';
import Viewer from 'rspreadsheet/viewer/vue3';
createApp({ render: () => h(Viewer, { src: './lazy.xlsx', locale: 'en-US', style: 'height: 500px' }) }).mount('#app');
window.ready = true;
`,
    'public/lazy.xlsx': lazyChunksFile,
    'src/page.js': `${snippet('js')}\nwindow.ready = true;\n`,
    'src/Sheet.tsx': snippet('tsx'),
    'src/main.tsx': `import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { Sheet } from './Sheet';
createRoot(document.getElementById('root')!).render(<StrictMode><Sheet /></StrictMode>);
Object.assign(window, { ready: true });
`,
    'src/xls.js': "import { convertXlsToXlsx } from '@rspreadsheet/wasm-xls'; window.convert = convertXlsToXlsx;",
    'webpack.config.js': `export default {
  mode: 'production', entry: './src/page.js', performance: { hints: false },
  module: { rules: [{ test: /\\.css$/, type: 'asset/resource' }] },
};`,
  };
  for (const [name, text] of Object.entries(files)) await writeFile(join(dir, name), text);
  run('npm install --no-audit --no-fund --loglevel=error');
});

test('the README code passes a strict type check', () => {
  run('npx tsc -p tsconfig.json');
});

test('every entry point can be imported in Node, as a server-side renderer does', async () => {
  const entries = [];
  for (const name of packages) {
    const manifest = JSON.parse(await readFile(join(dir, 'node_modules', npmName(name), 'package.json'), 'utf8'));
    for (const [path, target] of Object.entries(manifest.exports)) {
      if (typeof target === 'object') entries.push(`${npmName(name)}${path.slice(1)}`);
    }
  }
  const script = `
    for (const e of ${JSON.stringify(entries)}) await import(e);
    const { renderToString } = await import('react-dom/server');
    const { createElement } = await import('react');
    const { RSpreadsheet } = await import('@rspreadsheet/react');
    console.log(renderToString(createElement(RSpreadsheet, { locale: 'en-US' })));`;
  await writeFile(join(dir, 'ssr.mjs'), script);
  assert.ok(entries.length > 15);
  assert.match(run('node ssr.mjs'), /^<r-spreadsheet/);
});

test('a Vite production build runs in the browser', async (t) => {
  run('npx vite build');
  const url = await serve(pathToFileURL(`${dir}/dist/`));
  const s = await open(t, { url, grid: null });
  await s.page.waitForFunction(() => document.querySelector('r-spreadsheet').backend?.kind === 'wasm');
  assert.equal(await s.show(1, 0), '20');
  await s.click(0, 0);
  await s.type('21');
  assert.ok((await s.drawnTexts()).includes('42'));

  const r = await open(t, { url, path: '/react.html', grid: null });
  await r.page.waitForFunction(() => document.querySelector('r-spreadsheet')?.backend?.engine);
  await r.settle();
  await r.click(0, 0);
  await r.type('=6*7');
  assert.equal(await r.show(0, 0), '42');

  await viewerDrawsLazyChunks(t, url);
});

test('a webpack production build runs in the browser', async (t) => {
  run('npx webpack');
  await writeFile(join(dir, 'dist/index.html'), `<!doctype html>${snippet('html')}<script src="main.js"></script>`);
  const s = await open(t, { url: await serve(pathToFileURL(`${dir}/dist/`)), grid: null });
  await s.page.waitForFunction(() => document.querySelector('r-spreadsheet').backend?.kind === 'wasm');
  assert.equal(await s.show(1, 0), '20');
});

test('the Vite development server needs no configuration', async (t) => {
  viteServer = spawn(process.execPath, ['node_modules/vite/bin/vite.js', '--port', '5199', '--host', '127.0.0.1'], { cwd: dir });
  await new Promise((started) => viteServer.stdout.on('data', (text) => /127\.0\.0\.1/.test(text) && started()));
  const s = await open(t, { url: 'http://127.0.0.1:5199', grid: null });
  await s.page.waitForFunction(() => document.querySelector('r-spreadsheet').backend?.kind === 'wasm');
  assert.equal(await s.show(1, 0), '20');

  await viewerDrawsLazyChunks(t, 'http://127.0.0.1:5199');
});
