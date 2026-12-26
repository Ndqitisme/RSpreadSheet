/** Starts a WebView2 application out of sight and connects to its page. Licensed under MIT OR Apache-2.0. */
import { spawn } from 'node:child_process';
import { mkdirSync, rmSync } from 'node:fs';
import { createServer } from 'node:net';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright-core';
import { Sheet } from '../ui/sheet.mjs';

const here = (path) => fileURLToPath(new URL(path, import.meta.url));

async function freePort() {
  const server = createServer();
  await new Promise((listening) => server.listen(0, '127.0.0.1', listening));
  const { port } = server.address();
  await new Promise((closed) => server.close(closed));
  return port;
}

export const dataDir = (name) => {
  const dir = here(`../.data/${name}`);
  rmSync(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
  mkdirSync(dir, { recursive: true });
  return dir;
};

/** `data` stands in for `%LOCALAPPDATA%`, so the test never touches the user's own files. */
export async function startApp(t, command, data) {
  const port = await freePort();
  const app = spawn('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', here('hidden.ps1'), '-Command', command], {
    stdio: ['pipe', 'inherit', 'inherit'],
    env: { ...process.env, LOCALAPPDATA: data, WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: `--remote-debugging-port=${port}` },
  });
  let browser;
  const stop = async () => {
    await browser?.close().catch(() => {});
    const exited = new Promise((done) => (app.exitCode === null ? app.once('exit', done) : done()));
    app.stdin.end();
    await exited;
  };
  t.after(stop);
  for (let left = 120; !browser; left--) {
    try {
      browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`);
    } catch (error) {
      if (left === 0) throw error;
      await new Promise((r) => setTimeout(r, 250));
    }
  }
  const page = browser.contexts()[0].pages()[0] ?? (await browser.contexts()[0].waitForEvent('page'));
  await page.waitForFunction(() => document.querySelector('r-spreadsheet')?.backend?.engine, null, { timeout: 30_000 });
  return Object.assign(new Sheet(page, page.locator('r-spreadsheet').first()), { stop });
}
