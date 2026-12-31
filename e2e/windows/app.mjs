/** Starts a WebView2 application out of sight and connects to its page. Licensed under MIT OR Apache-2.0. */
import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs';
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

function dumpLogIfPresent(data, reason) {
  const logPath = `${data}/log.jsonl`;
  if (!existsSync(logPath)) return;
  try {
    const content = readFileSync(logPath, 'utf8').trim();
    if (content) {
      console.error(`[e2e/windows] ${reason} — ${logPath}:\n${content}`);
    }
  } catch (readErr) {
    console.error(`[e2e/windows] failed to read ${logPath}: ${readErr}`);
  }
}

/** `data` stands in for `%LOCALAPPDATA%`, so the test never touches the user's own files. */
export async function startApp(t, command, data, options = {}) {
  const port = Number(process.env.WEBVIEW2_DEBUG_PORT) || (await freePort());
  const isCi = Boolean(process.env.CI) && !/^(0|false)$/i.test(String(process.env.CI).trim());
  const psArgs = ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', here('hidden.ps1'), '-Command', command];
  if (isCi) {
    psArgs.push('-CurrentDesktop');
  }
  let exitInfo = null;
  const app = spawn('powershell', psArgs, {
    stdio: ['pipe', 'inherit', 'inherit'],
    env: { ...process.env, LOCALAPPDATA: data, WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: `--remote-debugging-port=${port}` },
  });
  app.once('error', (error) => {
    exitInfo ??= { code: null, signal: null, error };
  });
  app.once('exit', (code, signal) => {
    exitInfo ??= { code, signal, error: null };
  });

  const formatEarlyExit = () =>
    exitInfo.error
      ? `failed to spawn (${exitInfo.error.message})`
      : `exited prematurely before CDP connected (code=${exitInfo.code}, signal=${exitInfo.signal})`;

  let browser;
  const stop = async () => {
    await browser?.close().catch(() => {});
    const exited = new Promise((done) =>
      app.exitCode === null && app.signalCode === null && !exitInfo ? app.once('exit', done) : done(),
    );
    if (!app.stdin.destroyed) app.stdin.end();
    await exited;
  };
  t.after(stop);

  for (let left = 120; !browser; left--) {
    if (exitInfo) {
      const detail = formatEarlyExit();
      dumpLogIfPresent(data, detail);
      throw new Error(`Windows app ${detail}: ${command}`);
    }
    try {
      browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`);
    } catch (error) {
      if (exitInfo) {
        const detail = formatEarlyExit();
        dumpLogIfPresent(data, detail);
        throw new Error(`Windows app ${detail}: ${command}`, { cause: error });
      }
      if (left === 0) {
        dumpLogIfPresent(data, `CDP connection timed out on port ${port}`);
        throw error;
      }
      await new Promise((resolveWait) => {
        const onEarlyExit = () => {
          clearTimeout(timer);
          app.off('exit', onEarlyExit);
          app.off('error', onEarlyExit);
          resolveWait();
        };
        const timer = setTimeout(() => {
          app.off('exit', onEarlyExit);
          app.off('error', onEarlyExit);
          resolveWait();
        }, 250);
        app.once('exit', onEarlyExit);
        app.once('error', onEarlyExit);
      });
    }
  }

  try {
    const page = browser.contexts()[0].pages()[0] ?? (await browser.contexts()[0].waitForEvent('page'));
    if (options.stayOnStartScreen) {
      await page.waitForFunction(
        () =>
          document.documentElement?.dataset?.rsDesktopReady === 'true' ||
          Boolean(document.querySelector('r-spreadsheet')?.backend?.engine),
        null,
        { timeout: 30_000 },
      );
    } else {
      await page.waitForFunction(
        () =>
          Boolean(document.querySelector('r-spreadsheet')?.backend?.engine) ||
          document.documentElement?.dataset?.rsDesktopReady === 'true',
        null,
        { timeout: 30_000 },
      );
      const actionNeeded = await page.evaluate(() => {
        if (document.querySelector('r-spreadsheet')?.backend?.engine) return 'ready';
        const recBanner = document.getElementById('rs-recovery-banner');
        const lanBanner = document.getElementById('rs-lan-recovery-banner');
        if ((recBanner && !recBanner.hidden) || (lanBanner && !lanBanner.hidden)) {
          return 'recovery-visible';
        }
        return document.getElementById('rs-template-card-blank') ? 'click-blank' : 'wait-engine';
      });
      if (actionNeeded === 'click-blank') {
        await page.locator('#rs-template-card-blank').click();
        await page.waitForFunction(
          () => Boolean(document.querySelector('r-spreadsheet')?.backend?.engine),
          null,
          { timeout: 30_000 },
        );
      } else if (actionNeeded === 'wait-engine') {
        await page.waitForFunction(
          () => Boolean(document.querySelector('r-spreadsheet')?.backend?.engine),
          null,
          { timeout: 30_000 },
        );
      }
    }
    return Object.assign(new Sheet(page, page.locator('r-spreadsheet').first()), { stop });
  } catch (error) {
    dumpLogIfPresent(data, 'WebView2 page initialization failed');
    throw error;
  }
}
