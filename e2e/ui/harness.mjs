/** Serves the built app and drives it in a real browser. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { extname } from 'node:path';
import { after } from 'node:test';
import { chromium, webkit } from 'playwright-core';
import { Sheet } from './sheet.mjs';

const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm' };
const DIST = new URL('../dist/', import.meta.url);

export async function serve(root = DIST, headers = {}) {
  const server = createServer(async (req, res) => {
    const path = new URL(req.url, 'http://x').pathname;
    if (path === '/favicon.ico') return res.writeHead(204).end();
    try {
      const body = await readFile(new URL(`.${path === '/' ? '/index.html' : path}`, root));
      res.writeHead(200, { 'content-type': TYPES[extname(path)] ?? 'text/html', ...headers });
      res.end(body);
    } catch {
      res.writeHead(404).end();
    }
  });
  await new Promise((listening) => server.listen(0, '127.0.0.1', listening));
  after(() => server.close());
  return `http://127.0.0.1:${server.address().port}`;
}

/** Set `E2E_BROWSER` to a Playwright channel, or to `chromium` or `webkit` for a downloaded build. */
const channel = process.env.E2E_BROWSER ?? (process.platform === 'win32' ? 'msedge' : 'chrome');
const onWebKit = channel === 'webkit';
export const browser = await (onWebKit ? webkit.launch() : chromium.launch(channel === 'chromium' ? {} : { channel }));
after(() => browser.close());
const origin = await serve();

/** Records what is drawn on canvases: the grid has no text in the DOM to look at. */
function recordDrawing() {
  const protos = [CanvasRenderingContext2D.prototype];
  if (typeof OffscreenCanvasRenderingContext2D !== 'undefined') {
    protos.push(OffscreenCanvasRenderingContext2D.prototype);
  }
  const coversCanvas = (ctx, w, h) => {
    const t = typeof ctx.getTransform === 'function' ? ctx.getTransform() : { a: 1, b: 0, c: 0, d: 1 };
    const area = Math.abs(w * h) * Math.abs(t.a * t.d - t.b * t.c);
    const total =
      (ctx.canvas.width || ctx.canvas.clientWidth || 1) * (ctx.canvas.height || ctx.canvas.clientHeight || 1);
    return area > 0.8 * total;
  };
  for (const proto of protos) {
    const { fillText, clearRect, fillRect, drawImage } = proto;
    proto.clearRect = function (x, y, w, h) {
      if (coversCanvas(this, w, h)) this.canvas.drawn = [];
      return clearRect.call(this, x, y, w, h);
    };
    proto.fillRect = function (x, y, w, h) {
      if (coversCanvas(this, w, h)) this.canvas.drawn = [];
      return fillRect.call(this, x, y, w, h);
    };
    proto.fillText = function (text, x, y, ...rest) {
      (this.canvas.drawn ??= []).push({ text, x, y, font: this.font, color: this.fillStyle });
      return fillText.call(this, text, x, y, ...rest);
    };
    proto.drawImage = function (image, ...args) {
      if (image && typeof image === 'object') {
        const dw = args.length >= 8 ? args[6] : args.length >= 4 ? args[2] : (image.width ?? 0);
        const dh = args.length >= 8 ? args[7] : args.length >= 4 ? args[3] : (image.height ?? 0);
        const srcCtx = typeof image.getContext === 'function' ? image.getContext('2d') : null;
        // WebKit leaves `alpha` out.
        const opaque =
          srcCtx && typeof srcCtx.getContextAttributes === 'function' && !srcCtx.getContextAttributes()?.alpha;
        if (opaque && coversCanvas(this, dw, dh)) {
          this.canvas.drawn = [];
        }
        if (Array.isArray(image.drawn) && image.drawn.length > 0) {
          (this.canvas.drawn ??= []).push(...image.drawn);
        }
      }
      return drawImage.call(this, image, ...args);
    };
  }
}

/** Saves a screenshot when `SHOTS` names a folder. */
export const snap = (s, name) =>
  process.env.SHOTS ? s.page.screenshot({ path: `${process.env.SHOTS}/${name}.png` }) : undefined;

/** Opens a page with one grid. The test fails on any uncaught error or console error. */
export async function open(t, { url = origin, path = '/', grid = {}, context = {}, allow = /$^/ } = {}) {
  const ctx = await browser.newContext({
    viewport: { width: 1100, height: 720 },
    locale: 'vi-VN',
    permissions: onWebKit ? [] : ['clipboard-read', 'clipboard-write'],
    ...context,
  });
  ctx.setDefaultTimeout(10_000);
  const page = await ctx.newPage();
  const problems = [];
  page.on('pageerror', (e) => problems.push(String(e.stack ?? e)));
  page.on('console', (m) => m.type() === 'error' && problems.push(m.text()));
  t.after(async () => {
    await ctx.close();
    assert.deepEqual(problems.filter((p) => !allow.test(p)), [], 'the page reported errors');
  });
  await page.addInitScript(recordDrawing);
  await page.goto(url + path);
  await page.waitForFunction(() => window.ready);
  if (grid) await page.evaluate((g) => window.rs.add(g).then(() => {}), grid);
  return new Sheet(page, page.locator('r-spreadsheet').first());
}
