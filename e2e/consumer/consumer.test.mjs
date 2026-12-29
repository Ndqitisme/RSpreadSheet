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

const repo = fileURLToPath(new URL('../../', import.meta.url));
const dir = await mkdtemp(join(await realpath(tmpdir()), 'rspreadsheet-consumer-'));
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

const packages = ['theme', 'plugin-sdk', 'collab', 'wasm', 'wasm-xls', 'core', 'react', 'viewer', 'embed', 'server'];

before(async () => {
  for (const name of packages) run(`pnpm pack --pack-destination "${dir}"`, join(repo, 'packages', name));
  const tarballs = (await readdir(dir)).filter((f) => f.endsWith('.tgz'));
  assert.equal(tarballs.length, packages.length);

  await mkdir(join(dir, 'src'));
  const files = {
    'package.json': JSON.stringify({
      name: 'consumer',
      private: true,
      type: 'module',
      dependencies: {
        ...Object.fromEntries(tarballs.map((f) => [`@rspreadsheet/${f.slice(13).replace(/-\d.*/, '')}`, `file:./${f}`])),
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
    'vite.config.js': "export default { base: './', build: { target: 'es2022', rollupOptions: { input: ['index.html', 'react.html'] } } };",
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
    const manifest = JSON.parse(await readFile(join(dir, 'node_modules/@rspreadsheet', name, 'package.json'), 'utf8'));
    for (const [path, target] of Object.entries(manifest.exports)) {
      if (typeof target === 'object') entries.push(`@rspreadsheet/${name}${path.slice(1)}`);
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
});

test('a webpack production build runs in the browser', async (t) => {
  run('npx webpack');
  await writeFile(join(dir, 'dist/index.html'), `<!doctype html>${snippet('html')}<script src="main.js"></script>`);
  const s = await open(t, { url: await serve(pathToFileURL(`${dir}/dist/`)), grid: null });
  await s.page.waitForFunction(() => document.querySelector('r-spreadsheet').backend?.kind === 'wasm');
  assert.equal(await s.show(1, 0), '20');
});

test('the Vite development server needs no configuration', async (t) => {
  const server = spawn(process.execPath, ['node_modules/vite/bin/vite.js', '--port', '5199', '--host', '127.0.0.1'], { cwd: dir });
  t.after(() => server.kill());
  await new Promise((started) => server.stdout.on('data', (text) => /127\.0\.0\.1/.test(text) && started()));
  const s = await open(t, { url: 'http://127.0.0.1:5199', grid: null });
  await s.page.waitForFunction(() => document.querySelector('r-spreadsheet').backend?.kind === 'wasm');
  assert.equal(await s.show(1, 0), '20');
});
