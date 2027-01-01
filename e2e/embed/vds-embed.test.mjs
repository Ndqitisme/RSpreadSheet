/**
 * End-to-end tests for the VDS single-<script> embed bundle (`artifacts/embed/rspreadsheet/` and
 * packed `@rspreadsheet/embed` npm tarball), running against the real jQuery 2.1.4 + Bootstrap 3.3.7
 * + Vue 2.7.14 mock pages served over non-localhost plain HTTP (`isSecureContext === false`,
 * zero HTTP compression, zero Cache-Control).
 *
 * Run standalone:
 *   pnpm --filter rspreadsheet-e2e run embed
 * Run across both Chrome & Edge with screenshots:
 *   VDS_BROWSERS=chrome,msedge VDS_SCREENSHOT_DIR=... pnpm --filter rspreadsheet-e2e run embed
 *
 * Licensed under MIT OR Apache-2.0.
 */

import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { after, before, describe } from 'node:test';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';
import { chromium } from 'playwright-core';

import { startVdsMockServer } from '../../examples/vds-mock/server.mjs';
import { startRSpreadsheetServer } from '../../packages/server/dist/index.js';
import { unzip } from '../ui/zip.mjs';

const TEST_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(TEST_DIR, '..', '..');
const EMBED_DIR = path.join(REPO_ROOT, 'artifacts', 'embed', 'rspreadsheet');
const EMBED_PKG_DIR = path.join(REPO_ROOT, 'packages', 'embed');
const SCREENSHOT_DIR = process.env.VDS_SCREENSHOT_DIR || '';

function resolveBrowserChannels() {
  if (process.env.VDS_BROWSERS) {
    return process.env.VDS_BROWSERS.split(',').map((s) => s.trim()).filter(Boolean);
  }
  const single = process.env.E2E_BROWSER ?? (process.platform === 'win32' ? 'msedge' : 'chrome');
  return [single];
}

function ensureEmbedBundleBuilt() {
  const viewerEntry = path.join(EMBED_DIR, 'rspreadsheet-viewer.iife.js');
  const editorEntry = path.join(EMBED_DIR, 'rspreadsheet-editor.iife.js');
  if (fs.existsSync(viewerEntry) && fs.existsSync(editorEntry)) return;
  execFileSync(process.execPath, [path.join(REPO_ROOT, 'scripts', 'build-embed.mjs')], {
    cwd: REPO_ROOT,
    stdio: 'inherit',
  });
}

function listFilesRecursive(dir) {
  const out = [];
  for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, ent.name);
    if (ent.isDirectory()) out.push(...listFilesRecursive(full));
    else out.push(full);
  }
  return out;
}

/**
 * Pure-Node `.tgz` extractor (POSIX ustar + PAX + GNU LongName, 0 external subprocesses).
 * Avoids MSYS/Git Bash `tar` treating `C:\...` Windows drive letters as remote hosts.
 */
function parseTarSize(buf, offset) {
  // GNU base-256 binary size encoding if high bit set
  if ((buf[offset] & 0x80) !== 0) {
    let n = 0;
    for (let i = 1; i < 12; i += 1) n = n * 256 + buf[offset + i];
    return n;
  }
  const raw = buf.subarray(offset, offset + 12).toString('ascii').replace(/\0.*$/, '').trim();
  return raw ? parseInt(raw, 8) : 0;
}

function readTarString(buf, offset, length) {
  const slice = buf.subarray(offset, offset + length);
  const nul = slice.indexOf(0);
  return (nul >= 0 ? slice.subarray(0, nul) : slice).toString('utf8');
}

function parsePaxRecords(data) {
  const map = {};
  const text = data.toString('utf8');
  let pos = 0;
  while (pos < text.length) {
    const sp = text.indexOf(' ', pos);
    if (sp < 0) break;
    const recLen = parseInt(text.slice(pos, sp), 10);
    if (!Number.isFinite(recLen) || recLen <= 0) break;
    const rec = text.slice(sp + 1, pos + recLen - 1);
    const eq = rec.indexOf('=');
    if (eq > 0) map[rec.slice(0, eq)] = rec.slice(eq + 1);
    pos += recLen;
  }
  return map;
}

function extractTgz(tgzPath, destDir) {
  const tarBuf = zlib.gunzipSync(fs.readFileSync(tgzPath));
  const rootAbs = path.resolve(destDir);
  let offset = 0;
  let paxNext = null;
  let gnuLongName = null;

  while (offset + 512 <= tarBuf.length) {
    const header = tarBuf.subarray(offset, offset + 512);
    let allZero = true;
    for (let i = 0; i < 512; i += 1) {
      if (header[i] !== 0) { allZero = false; break; }
    }
    if (allZero) break;

    const rawName = readTarString(header, 0, 100);
    const prefix = readTarString(header, 345, 155);
    const typeFlag = String.fromCharCode(header[156] || 0x30);
    let size = parseTarSize(header, 124);
    if (typeFlag !== 'x' && typeFlag !== 'g' && typeFlag !== 'L' && paxNext?.size) {
      size = parseInt(paxNext.size, 10);
    }
    offset += 512;

    const data = tarBuf.subarray(offset, offset + size);
    offset += Math.ceil(size / 512) * 512;

    if (typeFlag === 'x') {
      paxNext = parsePaxRecords(data);
      continue;
    }
    if (typeFlag === 'g') {
      continue;
    }
    if (typeFlag === 'L') {
      gnuLongName = data.toString('utf8').replace(/\0.*$/, '');
      continue;
    }

    let entryName = gnuLongName ?? paxNext?.path ?? (prefix ? `${prefix}/${rawName}` : rawName);
    paxNext = null;
    gnuLongName = null;

    entryName = entryName.replace(/^\/+/, '');
    if (!entryName) continue;
    const target = path.resolve(rootAbs, entryName);
    if (target !== rootAbs && !target.startsWith(rootAbs + path.sep)) {
      throw new Error(`Tarball entry escapes destination: ${entryName}`);
    }

    if (typeFlag === '5') {
      fs.mkdirSync(target, { recursive: true });
    } else if (typeFlag === '0' || typeFlag === '\0') {
      fs.mkdirSync(path.dirname(target), { recursive: true });
      fs.writeFileSync(target, data.subarray(0, size));
    }
  }
}

/** Clicks a cell inside a specific `<r-spreadsheet>` host locator. */
async function clickEditorCell(page, hostLocator, row, col) {
  const box = await hostLocator.evaluate(
    (el, [r, c]) => {
      const b = el.backend;
      const s = b.getActiveSheetIndex();
      const m = b.getSheetMetrics(s);
      const { scrollX, scrollY, zoom = 1 } = el.renderer.viewport;
      const at = el.canvasElement.getBoundingClientRect();
      return {
        x: at.x + zoom * (m.rowHeaderWidthPx + b.getColOffsetPx(s, c) - (c < m.frozenCols ? 0 : scrollX)),
        y: at.y + zoom * (m.colHeaderHeightPx + b.getRowOffsetPx(s, r) - (r < m.frozenRows ? 0 : scrollY)),
        width: zoom * b.getColWidthPx(s, c),
        height: zoom * b.getRowHeightPx(s, r),
      };
    },
    [row, col],
  );
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
}

async function settleFrames(page) {
  await page.evaluate(
    () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r, 30)))),
  );
}

async function getEditorCell(hostLocator, row, col, sheetIdx) {
  return hostLocator.evaluate(
    (el, [r, c, s]) => el.backend.getCellSnapshot(s ?? el.backend.getActiveSheetIndex(), r, c),
    [row, col, sheetIdx],
  );
}

ensureEmbedBundleBuilt();

describe('VDS embed artifact hygiene', () => {
  test('artifacts/embed/rspreadsheet contains viewer, editor, hashed sidecars, docs, licenses, VERSION.json dirty metadata, and 0 .map files', () => {
    assert.ok(fs.existsSync(EMBED_DIR), `embed dir must exist: ${EMBED_DIR}`);
    const files = listFilesRecursive(EMBED_DIR).map((f) => path.relative(EMBED_DIR, f).replace(/\\/g, '/'));

    const maps = files.filter((f) => f.endsWith('.map'));
    assert.deepEqual(maps, [], `embed bundle must contain 0 .map files, found: ${maps.join(', ')}`);

    for (const req of [
      'rspreadsheet-viewer.iife.js',
      'rspreadsheet-editor.iife.js',
      'LICENSE-MIT',
      'LICENSE-APACHE',
      'VERSION.json',
      'README.zh-CN.md',
    ]) {
      assert.ok(files.includes(req), `missing required embed file: ${req}`);
    }

    const patterns = [
      /^rspreadsheet_viewer_bg\.[0-9a-f]{8}\.wasm\.gz$/,
      /^rspreadsheet_viewer_bg\.[0-9a-f]{8}\.wasm$/,
      /^rspreadsheet_wasm_bg\.[0-9a-f]{8}\.wasm\.gz$/,
      /^rspreadsheet_wasm_bg\.[0-9a-f]{8}\.wasm$/,
      /^rspreadsheet-xls-loader\.[0-9a-f]{8}\.js$/,
      /^rspreadsheet-charts\.[0-9a-f]{8}\.js$/,
      /^rspreadsheet_xls_bg\.[0-9a-f]{8}\.wasm\.gz$/,
    ];
    for (const re of patterns) {
      assert.ok(files.some((f) => re.test(f)), `expected hashed sidecar matching ${re}`);
    }

    const versionInfo = JSON.parse(fs.readFileSync(path.join(EMBED_DIR, 'VERSION.json'), 'utf8'));
    assert.ok(typeof versionInfo.version === 'string' && versionInfo.version.length > 0);
    assert.equal(typeof versionInfo.gitDirty, 'boolean', 'VERSION.json must include boolean gitDirty');
    if (versionInfo.gitDirty) {
      assert.match(versionInfo.gitCommit, /-dirty$/, 'dirty tree must stamp -dirty suffix on gitCommit');
    }

    const readme = fs.readFileSync(path.join(EMBED_DIR, 'README.zh-CN.md'), 'utf8');
    assert.equal(readme.includes('完整保留'), false, 'README.zh-CN.md must not claim 完整保留');
    assert.equal(readme.includes('self.tabs['), false, 'README.zh-CN.md must not invent self.tabs[]');
    assert.equal(
      readme.includes('updateFileState(index, { loading: 0'),
      false,
      'README.zh-CN.md must NOT reset loading: 0 at end of initSpreadsheet (v-show="file.loading === 1" hides editor!)',
    );
    const loadPos = readme.indexOf('await editor.load(arrayBuffer)');
    const setPos = readme.indexOf('this.activeEditors.set(index, editor)');
    assert.ok(
      loadPos > 0 && setPos > loadPos,
      'L3-1c: README.zh-CN.md must register activeEditors.set(index, editor) ONLY AFTER await editor.load(arrayBuffer)',
    );
    assert.ok(
      /const editor = this\.activeEditors\.get\(index\);\s+if \(!editor\) \{/.test(readme),
      'L3-1c: README.zh-CN.md uploadToVds must stop before saveBlob() while no loaded editor is registered',
    );
    assert.deepEqual(
      [readme.split('{ loading: 2').length - 1, /editor\.destroy\(\);\s+this\.updateFileState\(index, \{ loading: 2/.test(readme)],
      [1, true],
      'L3-2: README.zh-CN.md must flip loading: 2 only when load() fails, never after the workbook has loaded',
    );
    for (const token of [
      'wwwroot/lib/rspreadsheet/',
      'ShowFileForm',
      'jsPreviewDocx',
      'activePreviewers',
      'return RSpreadsheetViewer.init',
      "case 'csv':",
      'XlsxFileEditForm',
      'activeEditors',
      'editor-container-',
      'updateFileState',
      'v-show="file.loading === 1"',
      'this.files',
      '/VDSManage/VDSFiles/SaveFileBlob',
      'getExcelBlob',
      'isSaveCancelled',
      'saveToLocal',
      'saveToVds',
      'saveCurrentFileToVds',
      'hasUnsavedChanges',
      'retryLoad',
      'onReplaceFileSelect',
      'beforeDestroy',
      'FileExtensionContentTypeProvider',
      'application/x-gzip',
      '.wasm',
      '.gz',
    ]) {
      assert.ok(readme.includes(token), `README.zh-CN.md must document "${token}"`);
    }
  });
});

let mockServer;

before(async () => {
  mockServer = await startVdsMockServer({ port: 0, embedDir: EMBED_DIR });
});

after(async () => {
  if (mockServer) await mockServer.close();
});

for (const channel of resolveBrowserChannels()) {
  describe(`VDS embed E2E [${channel}]`, { concurrency: false }, () => {
    let browser;

    before(async () => {
      browser = await chromium.launch(channel === 'chromium' ? {} : { channel });
    });

    after(async () => {
      if (browser) await browser.close();
    });

    async function newTrackedPage(t, { allowErrors = false, timezoneId, context = {} } = {}) {
      const ctx = await browser.newContext({
        viewport: { width: 1280, height: 800 },
        ...(timezoneId ? { timezoneId } : {}),
        ...context,
      });
      ctx.setDefaultTimeout(20_000);
      const page = await ctx.newPage();
      const pageErrors = [];
      const consoleErrors = [];
      const embedResponses = [];

      page.on('pageerror', (err) => pageErrors.push(String(err.stack ?? err)));
      page.on('console', (msg) => {
        if (msg.type() === 'error') consoleErrors.push(msg.text());
      });
      page.on('response', (resp) => {
        const u = new URL(resp.url());
        if (u.pathname.startsWith('/lib/rspreadsheet/')) {
          embedResponses.push({
            pathname: u.pathname,
            status: resp.status(),
            contentType: resp.headers()['content-type'] ?? '',
            contentEncoding: resp.headers()['content-encoding'] ?? '',
            cacheControl: resp.headers()['cache-control'] ?? '',
          });
        }
      });

      t.after(async () => {
        await ctx.close();
        if (!allowErrors) {
          assert.deepEqual(pageErrors, [], `[${channel}] uncaught pageerror`);
          assert.deepEqual(consoleErrors, [], `[${channel}] console.error`);
        }
      });

      return { ctx, page, embedResponses, pageErrors, consoleErrors };
    }

    test('Scenario 1: ShowFileForm viewer (activePreviewers, .xlsx, lazy .xls, untouched docx, corrupt, encrypted, plain HTTP, 20x leak check)', async (t) => {
      const { ctx, page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/show-file-form.html`);

      const envInfo = await page.evaluate(() => ({
        isSecureContext: window.isSecureContext,
        host: window.location.hostname,
        jquery: window.jQuery?.fn?.jquery ?? null,
        vue: window.Vue?.version ?? null,
        hasBootstrapModal: typeof window.jQuery?.fn?.modal === 'function',
        hasViewerInit: typeof window.RSpreadsheetViewer?.init === 'function',
        hasViewerMount: typeof window.RSpreadsheetViewer?.mount === 'function',
        hasViewerStaticPreview: typeof window.RSpreadsheetViewer?.preview === 'function',
      }));
      assert.equal(envInfo.jquery, '2.1.4');
      assert.equal(envInfo.vue, '2.7.14');
      assert.equal(envInfo.hasBootstrapModal, true);
      assert.equal(envInfo.hasViewerInit, true);
      assert.equal(envInfo.hasViewerMount, true);
      assert.equal(envInfo.hasViewerStaticPreview, true);
      if (envInfo.host !== '127.0.0.1' && envInfo.host !== 'localhost') {
        assert.equal(envInfo.isSecureContext, false, 'LAN plain HTTP must have window.isSecureContext === false');
      }

      // 1a. Open .xlsx via createPreviewer switch(ext) -> RSpreadsheetViewer.init + .preview(blob)
      const xlsxPayload = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/rich-edit.xlsx', '订单明细.xlsx', 0),
      );
      assert.equal(xlsxPayload.sheetCount, 3);
      assert.equal(xlsxPayload.visibleSheetCount, 2, 'hidden sheet must stay hidden');
      assert.equal(xlsxPayload.convertedFromXls, false);
      assert.equal(await page.evaluate(() => window.__vdsShowFile.getPreviewerCount()), 1);

      assert.ok(embedResponses.length >= 2, 'viewer script + wasm must be fetched');
      for (const r of embedResponses) {
        assert.equal(r.status, 200, `embed asset must return 200: ${r.pathname}`);
        assert.equal(r.contentEncoding, '', `must have NO Content-Encoding: ${r.pathname}`);
        assert.equal(r.cacheControl, '', `must have NO Cache-Control: ${r.pathname}`);
      }
      assert.equal(
        embedResponses.some((r) => r.pathname.includes('xls')),
        false,
        '.xls converter must NOT be downloaded when opening .xlsx',
      );

      const viewerState = await page.evaluate(() => {
        const canvas = document.querySelector('#excel-preview-container canvas');
        const tabs = [...document.querySelectorAll('#excel-preview-container .rsv-tab')].map((el) =>
          el.textContent?.trim(),
        );
        return {
          w: canvas?.getBoundingClientRect().width ?? 0,
          h: canvas?.getBoundingClientRect().height ?? 0,
          tabs,
        };
      });
      assert.ok(viewerState.w > 400 && viewerState.h > 250, `viewer canvas size invalid: ${JSON.stringify(viewerState)}`);
      assert.deepEqual(viewerState.tabs, ['订单明细', '汇总表']);

      if (SCREENSHOT_DIR) {
        fs.mkdirSync(SCREENSHOT_DIR, { recursive: true });
        await page.screenshot({ path: path.join(SCREENSHOT_DIR, `vds_show_file_form_${channel}_zh.png`) });
      }

      // 1a-ii. Plain-HTTP Ctrl+C from Viewer -> Ctrl+V into host #paste-check textarea
      const viewerBox = await page.locator('#excel-preview-container canvas').boundingBox();
      assert.ok(viewerBox && viewerBox.width > 400);
      await page.mouse.click(viewerBox.x + 80, viewerBox.y + 92);
      await page.keyboard.press('Control+c');
      await page.click('#paste-check');
      await page.keyboard.press('Control+v');
      const viewerPasted = (await page.locator('#paste-check').inputValue()).trim();
      assert.ok(viewerPasted.length > 0, `expected non-empty plain-HTTP copy from viewer, got "${viewerPasted}"`);

      // 1a-iii. Verify backend-converted .csv routes through same Excel switch branch & untouched docx branch works
      const csvPayload = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/backend-converted.csv', '导出数据.csv', 0),
      );
      assert.equal(csvPayload.visibleSheetCount, 1);
      assert.equal(csvPayload.convertedFromXls, false);

      const docxPayload = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/sample-notice.docx', '通知单.docx', 0),
      );
      assert.equal(docxPayload.kind, 'docx');
      assert.match(await page.locator('.vds-docx-stub').textContent(), /jsPreviewDocx/);

      // 1b. Open .xls (OLE2 BIFF8) -> lazy .xls chunk MUST now load and succeed
      const xlsPayload = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/legacy-biff8.xls', '旧版订单.xls', 0),
      );
      assert.equal(xlsPayload.convertedFromXls, true);
      assert.equal(xlsPayload.visibleSheetCount, 1);
      assert.equal(
        embedResponses.some((r) => r.pathname.includes('rspreadsheet-xls-loader') && r.status === 200),
        true,
        'lazy .xls loader script must be fetched on .xls open',
      );
      assert.equal(
        embedResponses.some((r) => r.pathname.includes('rspreadsheet_xls_bg') && r.status === 200),
        true,
        'lazy .xls WASM must be fetched on .xls open',
      );

      // 1c. Corrupt .xlsx -> clean CORRUPT_ZIP error + Chinese message
      const corruptErr = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/corrupt.xlsx', '损坏文件.xlsx', 0).then(
          () => null,
          (e) => ({ code: e?.code, message: e?.message }),
        ),
      );
      assert.equal(corruptErr?.code, 'CORRUPT_ZIP');
      assert.ok(/[\u4e00-\u9fff]/.test(corruptErr?.message ?? ''), `expected zh-CN error: ${corruptErr?.message}`);

      // 1d. Encrypted .xlsx & .xls -> clean ENCRYPTED_FILE error + Chinese message
      for (const [url, label] of [
        ['/api/files/encrypted.xlsx', '加密文件.xlsx'],
        ['/api/files/encrypted.xls', '加密文件.xls'],
      ]) {
        const encErr = await page.evaluate(
          ([u, n]) => window.__vdsShowFile.openFile(u, n, 0).then(() => null, (e) => ({ code: e?.code, message: e?.message })),
          [url, label],
        );
        assert.equal(encErr?.code, 'ENCRYPTED_FILE', `expected ENCRYPTED_FILE for ${label}, got ${JSON.stringify(encErr)}`);
        assert.ok(/[\u4e00-\u9fff]/.test(encErr?.message ?? ''), `expected zh-CN encrypted error: ${encErr?.message}`);
      }

      // 1e. 20x open/close memory/DOM/listener leak check
      const cdp = await ctx.newCDPSession(page);
      const measure = async () => {
        await cdp.send('HeapProfiler.collectGarbage');
        const counters = await cdp.send('Memory.getDOMCounters');
        await cdp.send('Performance.enable');
        const { metrics } = await cdp.send('Performance.getMetrics');
        const jsHeap = metrics.find((m) => m.name === 'JSHeapUsedSize')?.value ?? 0;
        return { nodes: counters.nodes, listeners: counters.jsEventListeners, jsHeap };
      };

      await page.evaluate(() => window.__vdsShowFile.runOpenCloseCycles(5, '/api/files/rich-edit.xlsx'));
      const before20 = await measure();
      await page.evaluate(() => window.__vdsShowFile.runOpenCloseCycles(20, '/api/files/rich-edit.xlsx'));
      const after20 = await measure();

      assert.ok(after20.nodes - before20.nodes < 300, `DOM nodes leaked: ${JSON.stringify({ before20, after20 })}`);
      assert.ok(after20.listeners - before20.listeners < 100, `listeners leaked: ${JSON.stringify({ before20, after20 })}`);
      assert.ok(after20.jsHeap - before20.jsHeap < 15 * 1024 * 1024, `JS heap grew >15 MiB: ${JSON.stringify({ before20, after20 })}`);
    });

    test('Scenario 2: XlsxFileEditForm rich .xlsx (activeEditors, all 7 VDS methods, ZIP XML diff, CSS/zh-CN isolation)', async (t) => {
      const { page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      const tab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/rich-edit.xlsx', '订单明细.xlsx', { fileId: 'rich-edit' }),
      );

      for (const r of embedResponses) {
        assert.equal(r.status, 200, `embed asset must return 200: ${r.pathname}`);
        assert.equal(r.contentEncoding, '', `must have NO Content-Encoding: ${r.pathname}`);
        assert.equal(r.cacheControl, '', `must have NO Cache-Control: ${r.pathname}`);
      }
      assert.equal(embedResponses.some((r) => r.pathname.includes('xls')), false, 'editor must NOT fetch .xls on .xlsx');

      const audit = await page.evaluate((idx) => {
        const ed = window.__vdsEditForm.getEditor(idx);
        const host = document.querySelector(`#editor-container-${idx} r-spreadsheet`);
        const sr = host?.shadowRoot;
        const toolbar = sr?.querySelector('.rs-toolbar');
        const canvas = sr?.querySelector('canvas');
        const visibleButtons = [...(sr?.querySelectorAll('button') ?? [])]
          .filter((b) => getComputedStyle(b).display !== 'none')
          .map((b) => (b.textContent || b.getAttribute('aria-label') || b.title || '').trim())
          .filter(Boolean);
        return {
          isDirty: ed.isDirty(),
          hasUnsaved: window.__vdsEditForm.hasUnsavedChanges(),
          toolbarDisplay: toolbar ? getComputedStyle(toolbar).display : null,
          canvasBorder: canvas ? getComputedStyle(canvas).borderTopWidth : null,
          canvasRect: canvas ? { w: canvas.getBoundingClientRect().width, h: canvas.getBoundingClientRect().height } : null,
          hasHideAppActions: host?.hasAttribute('hide-app-actions') ?? false,
          visibleButtons,
        };
      }, tab.index);

      assert.equal(audit.isDirty, false);
      assert.equal(audit.hasUnsaved, false);
      assert.equal(audit.hasHideAppActions, true);
      assert.equal(audit.toolbarDisplay, 'flex');
      assert.equal(audit.canvasBorder, '0px');
      assert.ok(audit.canvasRect && audit.canvasRect.w > 500 && audit.canvasRect.h > 250);

      const joinedButtons = audit.visibleButtons.join(' | ');
      assert.doesNotMatch(joinedButtons, /打开文件|保存文件|局域网共享|Chia sẻ|Định dạng|Chèn/);
      assert.match(joinedButtons, /插入|格式|数据|撤消|撤销|字号|加粗|居中|对齐/);

      if (SCREENSHOT_DIR) {
        fs.mkdirSync(SCREENSHOT_DIR, { recursive: true });
        await page.screenshot({ path: path.join(SCREENSHOT_DIR, `vds_xlsx_edit_form_${channel}_zh.png`) });
      }

      // Edit D3 (row 2, col 3): 1200 -> 2500
      const hostLocator = page.locator(`#editor-container-${tab.index} r-spreadsheet`);
      await clickEditorCell(page, hostLocator, 2, 3);
      await page.keyboard.type('2500');
      await page.keyboard.press('Enter');
      await settleFrames(page);

      assert.equal((await getEditorCell(hostLocator, 2, 3)).rawValue, 2500);
      assert.equal((await getEditorCell(hostLocator, 2, 5)).formula, '=D3*E3');
      assert.equal((await getEditorCell(hostLocator, 2, 5)).rawValue, 38750);
      assert.equal((await getEditorCell(hostLocator, 5, 5)).rawValue, 71650);
      assert.equal(await page.evaluate(() => window.__vdsEditForm.hasUnsavedChanges()), true);

      // saveCurrentFileToVds(callback) — verifies callback parameter is preserved and invoked!
      const cbOut = await page.evaluate(
        () =>
          new Promise((resolve) => {
            window.__vdsEditForm.saveCurrentFileToVds((ok, detail) => {
              resolve({ ok, bytes: detail?.result?.bytes ?? 0 });
            });
          }),
      );
      assert.equal(cbOut.ok, true);
      assert.ok(cbOut.bytes > 2000);
      assert.equal(await page.evaluate(() => window.__vdsEditForm.hasUnsavedChanges()), false);

      // saveToLocal(index) — verifies it saves to VDS FIRST, then produces local blob
      mockServer.savedStore.delete('rich-edit');
      const localRes = await page.evaluate(
        (idx) => window.__vdsEditForm.saveToLocal(idx, { skipDownload: true }),
        tab.index,
      );
      assert.equal(localRes.ok, true);
      assert.ok(mockServer.savedStore.has('rich-edit'), 'saveToLocal must save to VDS before local download');

      // Inspect raw saved .xlsx ZIP XML
      const savedBuf = mockServer.savedStore.get('rich-edit');
      const parts = unzip(savedBuf);
      assert.match(parts['xl/workbook.xml'], /订单明细/);
      assert.match(parts['xl/workbook.xml'], /内部核算/);
      assert.match(parts['xl/workbook.xml'], /汇总表/);
      const sheet1 = parts['xl/worksheets/sheet1.xml'];
      assert.match(sheet1, /<v>2500<\/v>/);
      assert.match(sheet1, /D3\*E3/);
      assert.match(sheet1, /SUM\(D3:D5\)/);
      assert.match(sheet1, /A1:F1/);
      assert.match(sheet1, /<drawing /);
      assert.ok(parts['xl/drawings/drawing1.xml']);
      assert.ok(parts['xl/media/image1.png'] && parts['xl/media/image1.png'].length > 100);
      assert.match(parts['xl/styles.xml'], /#,##0\.00/);

      // Reopen saved .xlsx & verify cells/formulas/cross-sheet recalc
      const reopenedTab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/vds/saved/rich-edit', '已保存校验.xlsx', { fileId: 'reopened' }),
      );
      const reopenedHost = page.locator(`#editor-container-${reopenedTab.index} r-spreadsheet`);
      assert.equal((await getEditorCell(reopenedHost, 2, 3)).rawValue, 2500);
      assert.equal((await getEditorCell(reopenedHost, 2, 5)).rawValue, 38750);
      assert.equal((await getEditorCell(reopenedHost, 1, 1, 2)).rawValue, 71650);

      // onReplaceFileSelect(e) — MUST upload replacement file to /VDSManage/VDSFiles/SaveFileBlob AND refresh editor!
      mockServer.savedStore.delete('reopened');
      await page.locator('#replace-file-input').setInputFiles({
        name: 'replaced-b.xlsx',
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buffer: mockServer.fixtures['tab-b.xlsx'],
      });
      await page.waitForFunction(
        (idx) => {
          const el = document.querySelector(`#editor-container-${idx} r-spreadsheet`);
          return (
            el?.backend?.getCellSnapshot(0, 0, 0)?.displayText === 'TAB-B-标题' &&
            window.__vdsEditForm.vm.lastReplaceUploadResult?.endpoint === '/VDSManage/VDSFiles/SaveFileBlob'
          );
        },
        reopenedTab.index,
      );
      assert.ok(
        mockServer.savedStore.has('reopened'),
        'onReplaceFileSelect must upload replacement file to /VDSManage/VDSFiles/SaveFileBlob',
      );
      assert.deepEqual(
        mockServer.savedStore.get('reopened'),
        mockServer.fixtures['tab-b.xlsx'],
        'uploaded replacement file bytes must match selected file',
      );
      const replacedState = await page.evaluate((idx) => {
        const entry = window.__vdsEditForm.vm.files.find((f) => f.index === idx);
        const mount = document.getElementById(`editor-container-${idx}`);
        return {
          loading: entry?.loading,
          error: entry?.error,
          visible: mount ? getComputedStyle(mount).display !== 'none' : false,
          dirty: window.__vdsEditForm.hasUnsavedChanges(),
        };
      }, reopenedTab.index);
      assert.equal(replacedState.loading, 1, 'real VDS file.loading === 1 means loaded & visible');
      assert.equal(replacedState.visible, true, 'editor container must be visible via v-show="file.loading === 1"');
      assert.equal(replacedState.error, null);
      assert.equal(replacedState.dirty, false);

      // beforeDestroy() cleans all activeEditors cleanly
      await page.evaluate(() => window.__vdsEditForm.destroyVm());
      assert.equal(await page.evaluate(() => window.__vdsEditForm.getEditorCount()), 0);
    });

    test('Scenario 3: 3 tabs open (with hidden display:none containers), edit each, close middle tab', async (t) => {
      const { page } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      const [tab1, tab2, tab3] = await page.evaluate(async () => {
        const t1 = await window.__vdsEditForm.openTab('/api/files/tab-a.xlsx', '订单A.xlsx', { fileId: 'multi-a' });
        const t2 = await window.__vdsEditForm.openTab('/api/files/tab-b.xlsx', '采购B.xlsx', {
          fileId: 'multi-b',
          background: true,
        });
        const t3 = await window.__vdsEditForm.openTab('/api/files/tab-c.xlsx', '库存C.xlsx', {
          fileId: 'multi-c',
          background: true,
        });
        return [t1, t2, t3];
      });
      assert.equal(await page.evaluate(() => window.__vdsEditForm.getEditorCount()), 3);

      const host1 = page.locator(`#editor-container-${tab1.index} r-spreadsheet`);
      await clickEditorCell(page, host1, 1, 1);
      await page.keyboard.type('111');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      assert.equal((await getEditorCell(host1, 1, 2)).rawValue, 222);

      await page.evaluate((idx) => window.__vdsEditForm.activateTab(idx), tab2.index);
      await settleFrames(page);
      const host2 = page.locator(`#editor-container-${tab2.index} r-spreadsheet`);
      assert.ok((await host2.evaluate((el) => el.canvasElement.getBoundingClientRect().height)) > 200);
      await clickEditorCell(page, host2, 1, 1);
      await page.keyboard.type('222');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      assert.equal((await getEditorCell(host2, 1, 2)).rawValue, 444);

      await page.evaluate((idx) => window.__vdsEditForm.activateTab(idx), tab3.index);
      await settleFrames(page);
      const host3 = page.locator(`#editor-container-${tab3.index} r-spreadsheet`);
      assert.ok((await host3.evaluate((el) => el.canvasElement.getBoundingClientRect().height)) > 200);
      await clickEditorCell(page, host3, 1, 1);
      await page.keyboard.type('333');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      assert.equal((await getEditorCell(host3, 1, 2)).rawValue, 666);

      const dirty3 = await page.evaluate(
        (idxs) => idxs.map((i) => window.__vdsEditForm.getEditor(i).isDirty()),
        [tab1.index, tab2.index, tab3.index],
      );
      assert.deepEqual(dirty3, [true, true, true]);

      // Close middle Tab 2 (`destroy()`)
      await page.evaluate((idx) => window.__vdsEditForm.closeTab(idx), tab2.index);
      await settleFrames(page);
      assert.equal(await page.evaluate(() => window.__vdsEditForm.getEditorCount()), 2);

      await page.evaluate((idx) => window.__vdsEditForm.activateTab(idx), tab1.index);
      await settleFrames(page);
      assert.equal((await getEditorCell(host1, 1, 1)).rawValue, 111);
      await page.evaluate(() => window.__vdsEditForm.saveCurrentFileToVds());

      await page.evaluate((idx) => window.__vdsEditForm.activateTab(idx), tab3.index);
      await settleFrames(page);
      assert.equal((await getEditorCell(host3, 1, 1)).rawValue, 333);
      await page.evaluate(() => window.__vdsEditForm.saveCurrentFileToVds());

      const partsA = unzip(mockServer.savedStore.get('multi-a'));
      const partsC = unzip(mockServer.savedStore.get('multi-c'));
      assert.match(partsA['xl/workbook.xml'], /订单A/);
      assert.match(partsA['xl/worksheets/sheet1.xml'], /<v>111<\/v>/);
      assert.match(partsC['xl/workbook.xml'], /库存C/);
      assert.match(partsC['xl/worksheets/sheet1.xml'], /<v>333<\/v>/);
    });

    test('Scenario 4: Vietnamese & Chinese IME, plain-HTTP Ctrl+C/Ctrl+V, formula shift, lazy .xls, and retryLoad', async (t) => {
      const { ctx, page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      const tab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/tab-a.xlsx', '订单A.xlsx', { fileId: 'ime-clip' }),
      );
      const host = page.locator(`#editor-container-${tab.index} r-spreadsheet`);

      const clipEnv = await page.evaluate(() => ({
        host: window.location.hostname,
        isSecureContext: window.isSecureContext,
        hasNavigatorClipboard: Boolean(navigator.clipboard),
      }));
      if (clipEnv.host !== '127.0.0.1' && clipEnv.host !== 'localhost') {
        assert.equal(clipEnv.isSecureContext, false);
        assert.equal(clipEnv.hasNavigatorClipboard, false);
      }

      const cdp = await ctx.newCDPSession(page);
      await clickEditorCell(page, host, 3, 0);
      for (const text of ['t', 'ti', 'tiế', 'tiếng']) {
        await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
      }
      await cdp.send('Input.insertText', { text: 'tiếng Việt' });
      await page.keyboard.press('Enter');

      await clickEditorCell(page, host, 4, 0);
      for (const text of ['d', 'ding', '订单']) {
        await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
      }
      await cdp.send('Input.insertText', { text: '订单明细' });
      await page.keyboard.press('Enter');
      await settleFrames(page);

      assert.equal((await getEditorCell(host, 3, 0)).displayText, 'tiếng Việt');
      assert.equal((await getEditorCell(host, 4, 0)).displayText, '订单明细');

      await clickEditorCell(page, host, 3, 0);
      await page.keyboard.press('Control+c');
      await clickEditorCell(page, host, 3, 2);
      await page.keyboard.press('Control+v');
      await settleFrames(page);
      assert.equal((await getEditorCell(host, 3, 2)).displayText, 'tiếng Việt');

      await clickEditorCell(page, host, 4, 0);
      await page.keyboard.press('Control+c');
      await page.click('#host-clipboard-box');
      await page.keyboard.press('Control+v');
      assert.equal((await page.locator('#host-clipboard-box').inputValue()).trim(), '订单明细');

      await clickEditorCell(page, host, 1, 2);
      await page.keyboard.press('Control+c');
      await clickEditorCell(page, host, 2, 2);
      await page.keyboard.press('Control+v');
      await settleFrames(page);
      assert.equal((await getEditorCell(host, 2, 2)).formula, '=B3*2');

      const unsup = await page.evaluate((idx) => window.__vdsEditForm.getEditor(idx).getUnsupportedContent(), tab.index);
      assert.equal(unsup.hasUnsupported, false);

      // Lazy .xls in editor
      const xlsTab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/legacy-biff8.xls', '旧版订单.xls', { fileId: 'edit-xls' }),
      );
      assert.equal(
        embedResponses.some((r) => r.pathname.includes('rspreadsheet-xls-loader') && r.status === 200),
        true,
      );
      const xlsHost = page.locator(`#editor-container-${xlsTab.index} r-spreadsheet`);
      assert.match((await getEditorCell(xlsHost, 0, 0)).displayText, /旧版XLS汇总/);

      // Corrupt file -> updateFileState(loading: 2, error) -> retryLoad recovery (loading: 1, error: null, visible)
      const badErr = await page.evaluate(() =>
        window.__vdsEditForm
          .openTab('/api/files/corrupt.xlsx', '损坏.xlsx', { fileId: 'bad-tab' })
          .then(() => null, (e) => String(e?.message ?? e)),
      );
      assert.ok(badErr && badErr.length > 0);
      const failedState = await page.evaluate(() => {
        const entry = window.__vdsEditForm.vm.files.find((x) => x.fileId === 'bad-tab');
        const mount = entry ? document.getElementById(`editor-container-${entry.index}`) : null;
        return {
          loading: entry?.loading,
          error: entry?.error,
          visible: mount ? getComputedStyle(mount).display !== 'none' : false,
        };
      });
      assert.equal(failedState.loading, 2, 'corrupt load must set updateFileState loading=2');
      assert.equal(failedState.visible, false, 'loading=2 hides editor via v-show="file.loading === 1"');
      assert.ok(failedState.error && failedState.error.length > 0);

      await page.evaluate(async () => {
        const badEntry = window.__vdsEditForm.vm.files.find((x) => x.fileId === 'bad-tab');
        badEntry.url = '/api/files/tab-b.xlsx';
        await window.__vdsEditForm.retryLoad(badEntry.index);
      });
      const recoveredState = await page.evaluate(() => {
        const entry = window.__vdsEditForm.vm.files.find((x) => x.fileId === 'bad-tab');
        const mount = entry ? document.getElementById(`editor-container-${entry.index}`) : null;
        return {
          loading: entry?.loading,
          error: entry?.error,
          visible: mount ? getComputedStyle(mount).display !== 'none' : false,
        };
      });
      assert.equal(recoveredState.loading, 1, 'retryLoad success must keep updateFileState loading=1 (visible)');
      assert.equal(recoveredState.visible, true, 'editor must be visible via v-show="file.loading === 1" after retryLoad');
      assert.equal(recoveredState.error, null);
    });

    test('Scenario 5 (A1 + B3): sheetProtection & [1]Sheet!A1 save cleanly with 0 warnings; controls/oleObjects warn only on those 2 items with Cancel/Continue/onSaveWarning/onSaveAs', async (t) => {
      const { page } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      // 5a. Genuine empty tab triggers ys.msgWarning('表格数据为空')
      const emptyRes = await page.evaluate(() => window.__vdsEditForm.saveToVds(999));
      assert.equal(emptyRes.empty, true);
      const emptyMsgs = await page.evaluate(() => window.ys.messages.slice());
      assert.ok(emptyMsgs.some((m) => m.level === 'warning' && m.text === '表格数据为空'));
      await page.evaluate(() => window.ys.clearMessages());

      // 5a-ii (Part B3): File with ONLY <sheetProtection>, xf <protection>, and [1]PriceList!B2
      // MUST have hasUnsupported === false, trigger 0 warnings on saveBlob(), and preserve all 3 in saved XML!
      mockServer.savedStore.delete('preserved-b3');
      const presTab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/protected-ext-preserved.xlsx', '受保护外部引用.xlsx', {
          fileId: 'preserved-b3',
        }),
      );
      const presHost = page.locator(`#editor-container-${presTab.index} r-spreadsheet`);
      const presReport = await page.evaluate((idx) => window.__vdsEditForm.getEditor(idx).getUnsupportedContent(), presTab.index);
      assert.equal(presReport.hasUnsupported, false, `sheetProtection + [1]PriceList!B2 must NOT warn: ${JSON.stringify(presReport)}`);
      await clickEditorCell(page, presHost, 1, 1);
      await page.keyboard.type('60');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      const presSave = await page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), presTab.index);
      assert.equal(presSave.ok, true);
      assert.equal(await presHost.locator('[role="alertdialog"]').count(), 0, 'preserved features must NOT open warning dialog');
      const presParts = unzip(mockServer.savedStore.get('preserved-b3'));
      assert.match(presParts['xl/worksheets/sheet1.xml'], /<sheetProtection\b/, 'saved .xlsx must preserve <sheetProtection>');
      assert.match(presParts['xl/worksheets/sheet1.xml'], /\[1\]PriceList!B2/, 'saved .xlsx must preserve external formula');
      assert.match(presParts['xl/worksheets/sheet1.xml'], /<v>128\.5<\/v>/, 'saved .xlsx must preserve cached external value');
      assert.match(presParts['xl/worksheets/sheet1.xml'], /<v>60<\/v>/, 'saved .xlsx must contain edited B2 value');
      assert.match(presParts['xl/workbook.xml'], /<externalReferences>/, 'saved .xlsx must preserve <externalReferences>');
      assert.match(presParts['xl/styles.xml'], /applyProtection="1"/, 'saved .xlsx must preserve xf protection');
      await page.evaluate(() => window.ys.clearMessages());

      // 5b. Open lossy-warning.xlsx (has sheetProtection, [1]PriceList!B2, controls, oleObjects)
      // Under B3, ONLY controls & oleObjects remain flagged (protectedSheets=[] and externalFormulaCount=0)!
      const tab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/lossy-warning.xlsx', '受保护报价单.xlsx', { fileId: 'lossy-a1' }),
      );
      const host = page.locator(`#editor-container-${tab.index} r-spreadsheet`);
      const report = await page.evaluate((idx) => window.__vdsEditForm.getEditor(idx).getUnsupportedContent(), tab.index);
      assert.equal(report.hasUnsupported, true, 'lossy-warning.xlsx must report unsupported controls/oleObjects');
      assert.deepEqual(report.protectedSheets, [], 'B3: sheetProtection must no longer be reported as unsupported');
      assert.equal(report.externalFormulaCount, 0, 'B3: external formulas must no longer be reported as unsupported');
      assert.equal(report.controlCount, 1);
      assert.equal(report.oleObjectCount, 1);

      await clickEditorCell(page, host, 1, 1);
      await page.keyboard.type('75');
      await page.keyboard.press('Enter');
      await settleFrames(page);

      // Trigger saveCurrentFileToVds(cb) -> built-in Shadow DOM alertdialog MUST list ONLY controls + oleObjects & hide Save As!
      mockServer.savedStore.delete('lossy-a1');
      const cancelPromise = page.evaluate(
        () =>
          new Promise((resolve) => {
            window.__vdsEditForm.saveCurrentFileToVds((ok, detail) => resolve({ ok, detail }));
          }),
      );

      const dialog = host.locator('[role="alertdialog"]');
      await dialog.waitFor({ state: 'visible' });
      const dialogText = (await dialog.textContent()) ?? '';
      assert.match(dialogText, /控件/, 'warning dialog must list controls');
      assert.match(dialogText, /OLE/, 'warning dialog must list OLE objects');
      assert.doesNotMatch(dialogText, /工作表保护|外部工作簿公式/, `B3 warning dialog must NOT mention preserved features: ${dialogText}`);
      assert.equal(await dialog.locator('[data-save-warning-choice="continue"]').count(), 1);
      assert.equal(await dialog.locator('[data-save-warning-choice="cancel"]').count(), 1);
      assert.equal(
        await dialog.locator('[data-save-warning-choice="save-as"]').count(),
        0,
        'embed built-in dialog must hide Save As by default when onSaveAs is not provided',
      );
      if (SCREENSHOT_DIR) {
        fs.mkdirSync(SCREENSHOT_DIR, { recursive: true });
        await page.waitForTimeout(250);
        await page.screenshot({ path: path.join(SCREENSHOT_DIR, `vds_a1_save_warning_${channel}_zh.png`) });
      }

      // Click Cancel -> MUST NOT upload, MUST NOT call ys.msgWarning('表格数据为空'), MUST NOT emit error
      await dialog.locator('[data-save-warning-choice="cancel"]').click();
      const cancelResult = await cancelPromise;
      assert.equal(cancelResult.ok, false);
      assert.equal(cancelResult.detail.cancelled, true);
      assert.equal(mockServer.savedStore.has('lossy-a1'), false, 'canceled save must NOT upload to VDS');
      assert.equal(await page.evaluate(() => window.__vdsEditForm.hasUnsavedChanges()), true);
      const cancelMsgs = await page.evaluate(() => window.ys.messages.slice());
      assert.deepEqual(cancelMsgs, [], 'user Cancel must NOT trigger ys.msgWarning(表格数据为空) or ys.msgError');

      // 5c. Trigger saveToLocal (saves to VDS first, then local blob) -> click Continue -> succeeds with ONE prompt
      // AND still preserves <sheetProtection> + [1]PriceList!B2 in the saved .xlsx!
      const continuePromise = page.evaluate(
        (idx) => window.__vdsEditForm.saveToLocal(idx, { skipDownload: true }),
        tab.index,
      );
      await dialog.waitFor({ state: 'visible' });
      await dialog.locator('[data-save-warning-choice="continue"]').click();
      const contResult = await continuePromise;
      assert.equal(contResult.ok, true);
      assert.ok(mockServer.savedStore.has('lossy-a1'), 'Continue must save to VDS');
      const lossySavedSheet = unzip(mockServer.savedStore.get('lossy-a1'))['xl/worksheets/sheet1.xml'];
      assert.match(lossySavedSheet, /<v>75<\/v>/);
      assert.match(lossySavedSheet, /<sheetProtection\b/, 'B3: Continue save still preserves <sheetProtection>');
      assert.match(lossySavedSheet, /\[1\]PriceList!B2/, 'B3: Continue save still preserves external formula');
      assert.equal(await page.evaluate(() => window.__vdsEditForm.hasUnsavedChanges()), false);

      // 5d. Custom host onSaveWarning interception via ev.respondWith(Promise) (no built-in dialog!)
      const customTab = await page.evaluate(() => {
        window.__customWarningChoice = false;
        window.__customWarningCalls = 0;
        return window.__vdsEditForm.openTab('/api/files/lossy-warning.xlsx', '自定义提示.xlsx', {
          fileId: 'lossy-custom',
          editorOptions: {
            onSaveWarning: (ev) => {
              window.__customWarningCalls += 1;
              ev.respondWith(Promise.resolve(window.__customWarningChoice));
            },
          },
        });
      });
      const customHost = page.locator(`#editor-container-${customTab.index} r-spreadsheet`);

      // Host cancels asynchronously -> SaveCancelledError, 0 built-in dialogs
      const customCancel = await page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), customTab.index);
      assert.equal(customCancel.ok, false);
      assert.equal(customCancel.cancelled, true);
      assert.equal(await page.evaluate(() => window.__customWarningCalls), 1);
      assert.equal(await customHost.locator('[role="alertdialog"]').count(), 0);

      // Host proceeds asynchronously -> saves cleanly, 0 built-in dialogs
      await page.evaluate(() => { window.__customWarningChoice = true; });
      const customOk = await page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), customTab.index);
      assert.equal(customOk.ok, true);
      assert.equal(await page.evaluate(() => window.__customWarningCalls), 2);
      assert.equal(await customHost.locator('[role="alertdialog"]').count(), 0);

      // 5e. Optional onSaveAs callback enables Save As button, delivers blob to onSaveAs, and cancels VDS overwrite
      mockServer.savedStore.delete('lossy-saveas');
      const saveAsTab = await page.evaluate(() => {
        window.__saveAsBlobSize = 0;
        return window.__vdsEditForm.openTab('/api/files/lossy-warning.xlsx', '另存为回调.xlsx', {
          fileId: 'lossy-saveas',
          editorOptions: {
            onSaveAs: async (blob) => {
              window.__saveAsBlobSize = blob.size;
            },
          },
        });
      });
      const saveAsHost = page.locator(`#editor-container-${saveAsTab.index} r-spreadsheet`);
      const saveAsPromise = page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), saveAsTab.index);
      const saveAsDialog = saveAsHost.locator('[role="alertdialog"]');
      await saveAsDialog.waitFor({ state: 'visible' });
      assert.equal(await saveAsDialog.locator('[data-save-warning-choice="save-as"]').count(), 1);
      await saveAsDialog.locator('[data-save-warning-choice="save-as"]').click();
      const saveAsRes = await saveAsPromise;
      assert.equal(saveAsRes.ok, false);
      assert.equal(saveAsRes.cancelled, true);
      assert.equal(saveAsRes.reason, 'save-as');
      assert.ok((await page.evaluate(() => window.__saveAsBlobSize)) > 1000, 'onSaveAs must receive valid .xlsx Blob');
      assert.equal(mockServer.savedStore.has('lossy-saveas'), false, 'Save As must NOT overwrite original VDS file');
    });

    test('Scenario 6 (A3): npm-packed @rspreadsheet/embed tarball unpacked to temp dir runs .xlsx and .xls with 0 WASM_LOAD_FAILED', async (t) => {
      const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rspreadsheet-embed-pack-'));
      t.after(() => fs.rmSync(tmpDir, { recursive: true, force: true, maxRetries: 5 }));

      // Pack packages/embed into tmpDir and extract the tarball
      if (process.platform === 'win32') {
        execFileSync(process.env.ComSpec || 'cmd.exe', ['/d', '/s', '/c', 'pnpm', 'pack', '--pack-destination', tmpDir], {
          cwd: EMBED_PKG_DIR,
          stdio: 'pipe',
        });
      } else {
        execFileSync('pnpm', ['pack', '--pack-destination', tmpDir], {
          cwd: EMBED_PKG_DIR,
          stdio: 'pipe',
        });
      }
      const tgz = fs.readdirSync(tmpDir).find((f) => f.endsWith('.tgz'));
      assert.ok(tgz, 'pnpm pack must emit a .tgz tarball');
      extractTgz(path.join(tmpDir, tgz), tmpDir);

      const unpackedPkgDir = path.join(tmpDir, 'package');
      const unpackedDistDir = path.join(unpackedPkgDir, 'dist');
      assert.ok(fs.existsSync(path.join(unpackedPkgDir, 'LICENSE-MIT')), 'packed package must include LICENSE-MIT');
      assert.ok(fs.existsSync(path.join(unpackedPkgDir, 'LICENSE-APACHE')), 'packed package must include LICENSE-APACHE');
      assert.ok(fs.existsSync(path.join(unpackedDistDir, 'rspreadsheet-viewer.iife.js')));
      assert.ok(fs.existsSync(path.join(unpackedDistDir, 'rspreadsheet-editor.iife.js')));
      assert.ok(fs.existsSync(path.join(unpackedDistDir, 'VERSION.json')));
      assert.ok(fs.existsSync(path.join(unpackedDistDir, 'README.zh-CN.md')));
      const distMaps = listFilesRecursive(unpackedDistDir).filter((f) => f.endsWith('.map'));
      assert.deepEqual(distMaps, [], 'packed dist/ must contain 0 .map files');

      // Serve ONLY the unpacked `package/dist/` directory over LAN plain HTTP and test .xlsx + .xls in Viewer & Editor!
      const packedServer = await startVdsMockServer({ port: 0, embedDir: unpackedDistDir });
      t.after(() => packedServer.close());

      const { page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${packedServer.origin}/show-file-form.html`);
      const vXlsx = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/rich-edit.xlsx', 'packed.xlsx', 0),
      );
      assert.equal(vXlsx.visibleSheetCount, 2);
      const vXls = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/legacy-biff8.xls', 'packed.xls', 0),
      );
      assert.equal(vXls.convertedFromXls, true);

      await page.goto(`${packedServer.origin}/xlsx-file-edit-form.html`);
      const eXlsx = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/tab-a.xlsx', 'packed-edit.xlsx', { fileId: 'packed-a' }),
      );
      const saveRes = await page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), eXlsx.index);
      assert.equal(saveRes.ok, true);

      const eXls = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/legacy-biff8.xls', 'packed-edit.xls', { fileId: 'packed-xls' }),
      );
      const xlsHost = page.locator(`#editor-container-${eXls.index} r-spreadsheet`);
      assert.match((await getEditorCell(xlsHost, 0, 0)).displayText, /旧版XLS汇总/);

      for (const r of embedResponses) {
        assert.equal(r.status, 200, `packed dist asset must return 200 (0 WASM_LOAD_FAILED): ${r.pathname}`);
      }
    });

    test('Scenario 7 (Loop 3 regressions): L3-1a/1b/1c save safety, L3-2 recoverable edit error, L3-3/L3-4 local TZ volatile & TimePeriod CF, L3-6 BS3 modal Escape, L3-7 openFile race, L3-10 bare relative baseUrl', async (t) => {
      // 7a/7b/7c/7d: L3-1a, L3-1b, L3-1c, L3-2 in XlsxFileEditForm
      {
        const { page } = await newTrackedPage(t);
        await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

        // L3-1a: async onSaveWarning (ev.respondWith) + destroy() while confirm dialog open
        // MUST reject with SAVE_FAILED and NEVER resolve with a blank 2,486 B .xlsx!
        const l3_1a = await page.evaluate(async () => {
          let resolveWarn;
          let notifyWarnOpened;
          const warnOpened = new Promise((r) => {
            notifyWarnOpened = r;
          });
          const entry = await window.__vdsEditForm.openTab('/api/files/lossy-warning.xlsx', 'L3-1a.xlsx', {
            fileId: 'l3-1a',
            editorOptions: {
              onSaveWarning: (ev) => {
                ev.respondWith(
                  new Promise((r) => {
                    resolveWarn = r;
                    notifyWarnOpened();
                  }),
                );
              },
            },
          });
          const ed = window.__vdsEditForm.getEditor(entry.index);
          const savePromise = ed.saveBlob();
          await warnOpened;
          window.__vdsEditForm.closeTab(entry.index);
          resolveWarn(true);
          try {
            const blob = await savePromise;
            return { resolved: true, size: blob?.size ?? -1 };
          } catch (err) {
            return { resolved: false, code: err?.code ?? null, message: String(err?.message ?? err) };
          }
        });
        assert.equal(l3_1a.resolved, false, `L3-1a: saveBlob after destroy() must reject, got: ${JSON.stringify(l3_1a)}`);
        assert.equal(l3_1a.code, 'SAVE_FAILED', `L3-1a expected SAVE_FAILED, got: ${JSON.stringify(l3_1a)}`);

        // L3-1b (i): built-in save-warning modal open + closeTab(tab0) must settle saveToVds cleanly (no deadlock!)
        const tab0 = await page.evaluate(() =>
          window.__vdsEditForm.openTab('/api/files/lossy-warning.xlsx', 'L3-1b-warn.xlsx', { fileId: 'l3-1b-0' }),
        );
        const tab1 = await page.evaluate(() =>
          window.__vdsEditForm.openTab('/api/files/tab-a.xlsx', 'L3-1b-ok.xlsx', {
            fileId: 'l3-1b-1',
            background: true,
          }),
        );
        const host0 = page.locator(`#editor-container-${tab0.index} r-spreadsheet`);
        const saveTab0Promise = page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), tab0.index);
        await host0.locator('[role="alertdialog"]').waitFor({ state: 'visible' });
        assert.equal(await page.evaluate(() => window.__vdsEditForm.vm.saving), true);

        await page.evaluate((idx) => window.__vdsEditForm.closeTab(idx), tab0.index);
        const saveTab0Res = await saveTab0Promise;
        assert.equal(saveTab0Res.ok, false);
        assert.match(
          String(saveTab0Res.error ?? ''),
          /已销毁/,
          `L3-1b + L4-9: closing tab in zh-CN must settle cleanly with localized destroyed SAVE_FAILED (no deadlock or raw English): ${JSON.stringify(saveTab0Res)}`,
        );
        assert.equal(mockServer.savedStore.has('l3-1b-0'), false, 'L3-1b: destroyed tab must NOT upload to VDS');
        assert.equal(await page.evaluate(() => window.__vdsEditForm.vm.saving), false, 'L3-1b: vm.saving must NOT deadlock');
        assert.equal(await page.locator('#btn-save-vds').isDisabled(), false, 'L3-1b: Save button must stay enabled');
        const saveTab1Res = await page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), tab1.index);
        assert.equal(saveTab1Res.ok, true, 'L3-1b: remaining tab must save cleanly after closing warned tab');

        // L3-1b (ii): concurrent saveBlob() calls -> cancelling modal settles BOTH promises
        const tabConc = await page.evaluate(() =>
          window.__vdsEditForm.openTab('/api/files/lossy-warning.xlsx', 'L3-1b-conc.xlsx', { fileId: 'l3-1b-conc' }),
        );
        const hostConc = page.locator(`#editor-container-${tabConc.index} r-spreadsheet`);
        const concPromise = page.evaluate((idx) => {
          const ed = window.__vdsEditForm.getEditor(idx);
          const settle = (p) =>
            p.then(
              () => ({ ok: true }),
              (err) => ({ ok: false, cancelled: window.RSpreadsheetEditor.isSaveCancelled(err), code: err?.code ?? null }),
            );
          return Promise.all([settle(ed.saveBlob()), settle(ed.saveBlob())]);
        }, tabConc.index);
        const concDialog = hostConc.locator('[role="alertdialog"]');
        await concDialog.waitFor({ state: 'visible' });
        await concDialog.locator('[data-save-warning-choice="cancel"]').click();
        const [r1, r2] = await concPromise;
        assert.equal(r1.ok, false);
        assert.equal(r1.cancelled, true, `L3-1b concurrent p1 must settle cancelled: ${JSON.stringify(r1)}`);
        assert.equal(r2.ok, false);
        assert.equal(r2.cancelled, true, `L3-1b concurrent p2 must settle cancelled: ${JSON.stringify(r2)}`);

        // L3-1c: failed retryLoad on corrupt.xlsx -> getExcelBlob() returns null & saveToVds uploads NOTHING;
        // AND uninitialized editor.saveBlob() rejects with SAVE_FAILED.
        mockServer.savedStore.delete('l3-1c-fail');
        const tab1c = await page.evaluate(() =>
          window.__vdsEditForm.openTab('/api/files/tab-a.xlsx', 'L3-1c.xlsx', { fileId: 'l3-1c-fail' }),
        );
        const l3_1c = await page.evaluate(async (idx) => {
          const entry = window.__vdsEditForm.vm.files.find((f) => f.index === idx);
          entry.url = '/api/files/corrupt.xlsx';
          let retryFailed = false;
          try {
            await window.__vdsEditForm.retryLoad(idx);
          } catch {
            retryFailed = true;
          }
          const blob = await window.__vdsEditForm.getExcelBlob(idx);
          const saveRes = await window.__vdsEditForm.saveToVds(idx);

          // Direct editor.saveBlob() before load() must also reject with SAVE_FAILED
          const tmp = document.createElement('div');
          tmp.style.cssText = 'width:300px;height:200px;';
          document.body.appendChild(tmp);
          const freshEd = window.RSpreadsheetEditor.init(tmp, { locale: 'zh-CN' });
          let freshSaveCode = null;
          let freshResolved = false;
          try {
            await freshEd.saveBlob();
            freshResolved = true;
          } catch (err) {
            freshSaveCode = err?.code ?? null;
          } finally {
            freshEd.destroy();
            tmp.remove();
          }

          return {
            retryFailed,
            loading: entry.loading,
            ready: entry.ready,
            blobIsNull: blob === null,
            saveEmpty: Boolean(saveRes?.empty),
            freshResolved,
            freshSaveCode,
          };
        }, tab1c.index);
        assert.equal(l3_1c.retryFailed, true);
        assert.equal(l3_1c.loading, 2);
        assert.equal(l3_1c.ready, false);
        assert.equal(l3_1c.blobIsNull, true, 'L3-1c: getExcelBlob on failed tab must return null');
        assert.equal(l3_1c.saveEmpty, true);
        assert.equal(mockServer.savedStore.has('l3-1c-fail'), false, 'L3-1c: failed tab must NEVER upload blank .xlsx');
        assert.equal(l3_1c.freshResolved, false, 'L3-1c: saveBlob() before load() must reject');
        assert.equal(l3_1c.freshSaveCode, 'SAVE_FAILED');

        // L3-2: recoverable edit validation error (duplicate sheet rename) MUST keep file.loading === 1,
        // keep editor visible, show .rs-error-banner, and preserve unsaved edits!
        mockServer.savedStore.delete('l3-2-rich');
        const tab2 = await page.evaluate(() =>
          window.__vdsEditForm.openTab('/api/files/rich-edit.xlsx', 'L3-2.xlsx', { fileId: 'l3-2-rich' }),
        );
        const host2 = page.locator(`#editor-container-${tab2.index} r-spreadsheet`);
        await clickEditorCell(page, host2, 2, 3); // D3
        await page.keyboard.type('9999');
        await page.keyboard.press('Enter');
        await settleFrames(page);
        assert.equal((await getEditorCell(host2, 2, 3)).displayText, '9,999.00');

        // Double-click sheet tab '订单明细' (sheetIdx 0) and try renaming it to existing '汇总表'
        const sheetTab0 = host2.locator('.rs-sheet-tab[data-sheet-idx="0"]');
        await sheetTab0.dblclick();
        await page.keyboard.press('Control+a');
        await page.keyboard.type('汇总表');
        await page.keyboard.press('Enter');
        await settleFrames(page);

        const l3_2 = await page.evaluate((idx) => {
          const entry = window.__vdsEditForm.vm.files.find((f) => f.index === idx);
          const mount = document.getElementById(`editor-container-${idx}`);
          const rs = mount?.querySelector('r-spreadsheet');
          const banner = rs?.shadowRoot?.querySelector('.rs-error-banner');
          return {
            loading: entry?.loading,
            ready: entry?.ready,
            dirty: window.__vdsEditForm.getEditor(idx)?.isDirty?.() ?? false,
            mountVisible: mount ? getComputedStyle(mount).display !== 'none' : false,
            bannerHidden: banner ? banner.hidden : true,
            bannerText: banner?.textContent?.trim() ?? '',
          };
        }, tab2.index);
        assert.equal(l3_2.loading, 1, `L3-2: recoverable edit error must keep loading=1, got ${JSON.stringify(l3_2)}`);
        assert.equal(l3_2.ready, true);
        assert.equal(l3_2.mountVisible, true, 'L3-2: editor container must stay visible');
        assert.equal(l3_2.dirty, true, 'L3-2: unsaved edits must remain intact');
        assert.equal(l3_2.bannerHidden, false, 'L3-2: dismissible .rs-error-banner must show validation message');
        assert.equal((await getEditorCell(host2, 2, 3)).displayText, '9,999.00');

        const l3_2Save = await page.evaluate((idx) => window.__vdsEditForm.saveToVds(idx), tab2.index);
        assert.equal(l3_2Save.ok, true);
        assert.match(unzip(mockServer.savedStore.get('l3-2-rich'))['xl/worksheets/sheet1.xml'], /<v>9999<\/v>/);
      }

      // 7e: L3-3 (uncached TODAY()/NOW() in Editor) & L3-4 (TimePeriod CF "today" in Viewer)
      // Verified across TWO distinct IANA timezones (Asia/Ho_Chi_Minh +07:00 and America/New_York -05/-04)
      for (const tz of ['Asia/Ho_Chi_Minh', 'America/New_York']) {
        const { page } = await newTrackedPage(t, { timezoneId: tz });

        // L3-3: Editor loads uncached TODAY()/NOW() -> must match browser local TZ & clock, NOT 2026-12-25 UTC!
        await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);
        const l3_3 = await page.evaluate(async () => {
          const fmtYmd = (d) =>
            String(d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate());
          const before = new Date();
          const entry = await window.__vdsEditForm.openTab('/api/files/uncached-volatile.xlsx', '时钟测试.xlsx', {
            fileId: 'l3-3-tz',
          });
          const after = new Date();
          const rs = document.querySelector(`#editor-container-${entry.index} r-spreadsheet`);
          const b1 = rs.backend.getCellSnapshot(0, 0, 1).displayText;
          const d1 = rs.backend.getCellSnapshot(0, 0, 3).displayText;
          return {
            b1,
            d1,
            expectedYmds: [...new Set([fmtYmd(before), fmtYmd(after)])],
            expectedHours: [...new Set([String(before.getHours()), String(after.getHours())])],
          };
        });
        assert.notEqual(l3_3.b1, '20261225', `L3-3 [${tz}]: TODAY() must not freeze at 2026-12-25`);
        assert.ok(
          l3_3.expectedYmds.includes(l3_3.b1),
          `L3-3 [${tz}]: B1=${l3_3.b1} must match local YYYYMMDD ${JSON.stringify(l3_3.expectedYmds)}`,
        );
        assert.ok(
          l3_3.expectedHours.includes(l3_3.d1),
          `L3-3 [${tz}]: D1=${l3_3.d1} must match local hour ${JSON.stringify(l3_3.expectedHours)}`,
        );

        // L3-4: Viewer renders TimePeriod CF timePeriod="today" (#FFCC00 gold fill) ONLY on local today's row (A2)
        await page.goto(`${mockServer.origin}/show-file-form.html`);
        const l3_4 = await page.evaluate(async () => {
          const now = new Date();
          const localSerial =
            Math.floor(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86_400_000) + 25569;
          await window.__vdsShowFile.openFile(
            `/api/files/timeperiod-today.xlsx?serial=${localSerial}`,
            '日期条件格式.xlsx',
            0,
          );
          await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
          const canvas = document.querySelector('#excel-preview-container canvas');
          const ctx2d = canvas.getContext('2d');
          const rect = canvas.getBoundingClientRect();
          const scaleX = canvas.width / rect.width;
          const scaleY = canvas.height / rect.height;

          const countGoldInRow = (rowIdx) => {
            // colHeaderHeightPx=28, rowHeaderWidthPx=44, row ht=24pt (=32 CSS px)
            const x0 = Math.round(52 * scaleX);
            const w = Math.max(1, Math.round(90 * scaleX));
            const y0 = Math.round((28 + rowIdx * 32 + 6) * scaleY);
            const h = Math.max(1, Math.round(20 * scaleY));
            const data = ctx2d.getImageData(x0, y0, w, h).data;
            let gold = 0;
            for (let i = 0; i < data.length; i += 4) {
              const r = data[i];
              const g = data[i + 1];
              const b = data[i + 2];
              if (r >= 240 && g >= 190 && g <= 220 && b <= 30) gold += 1;
            }
            return gold;
          };
          return {
            row0Yesterday: countGoldInRow(0),
            row1Today: countGoldInRow(1),
            row2Tomorrow: countGoldInRow(2),
          };
        });
        assert.equal(l3_4.row0Yesterday, 0, `L3-4 [${tz}]: yesterday A1 must have 0 gold pixels: ${JSON.stringify(l3_4)}`);
        assert.ok(l3_4.row1Today > 100, `L3-4 [${tz}]: today A2 must render #FFCC00 CF fill: ${JSON.stringify(l3_4)}`);
        assert.equal(l3_4.row2Tomorrow, 0, `L3-4 [${tz}]: tomorrow A3 must have 0 gold pixels: ${JSON.stringify(l3_4)}`);
      }

      // 7f: L3-6 (Bootstrap 3.3.7 modal + Escape inside Editor inline edit & Viewer Find bar)
      {
        // Editor inside Bootstrap 3.3.7 modal
        const { page } = await newTrackedPage(t);
        await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);
        await page.evaluate(async () => {
          const modalHtml = `
            <div id="l3-bs-modal" class="modal" tabindex="-1" role="dialog">
              <div class="modal-dialog modal-lg" role="document">
                <div class="modal-content">
                  <div class="modal-body" style="padding: 8px;">
                    <div id="l3-modal-editor-mount" style="width: 760px; height: 420px;"></div>
                  </div>
                </div>
              </div>
            </div>`;
          document.body.insertAdjacentHTML('beforeend', modalHtml);
          window.__l3ModalHiddenCount = 0;
          window.jQuery('#l3-bs-modal').on('hidden.bs.modal', () => {
            window.__l3ModalHiddenCount += 1;
          });
          window.jQuery('#l3-bs-modal').modal('show');
          const mount = document.getElementById('l3-modal-editor-mount');
          window.__l3ModalEd = window.RSpreadsheetEditor.init(mount, { locale: 'zh-CN' });
          await window.__l3ModalEd.load('/api/files/tab-a.xlsx');
        });
        const modalEdHost = page.locator('#l3-modal-editor-mount r-spreadsheet');
        await clickEditorCell(page, modalEdHost, 1, 0); // A2 = 'TAB-A-初始值'
        await page.keyboard.type('editing-draft');
        await settleFrames(page);
        await page.keyboard.press('Escape');
        await settleFrames(page);

        const edModalState = await page.evaluate(() => ({
          shown: window.jQuery('#l3-bs-modal').hasClass('in'),
          hiddenCount: window.__l3ModalHiddenCount,
        }));
        assert.equal(edModalState.shown, true, 'L3-6: Escape cancelling Editor inline edit must NOT close Bootstrap 3.3.7 modal');
        assert.equal(edModalState.hiddenCount, 0);
        assert.equal((await getEditorCell(modalEdHost, 1, 0)).displayText, 'TAB-A-初始值');
        await page.evaluate(() => {
          window.__l3ModalEd?.destroy();
          window.jQuery('#l3-bs-modal').modal('hide');
        });

        // Viewer inside Bootstrap 3.3.7 modal
        await page.goto(`${mockServer.origin}/show-file-form.html`);
        await page.evaluate(async () => {
          const modalHtml = `
            <div id="l3-bs-viewer-modal" class="modal" tabindex="-1" role="dialog">
              <div class="modal-dialog modal-lg" role="document">
                <div class="modal-content">
                  <div class="modal-body" style="padding: 8px;">
                    <div id="l3-modal-viewer-mount" style="width: 760px; height: 420px;"></div>
                  </div>
                </div>
              </div>
            </div>`;
          document.body.insertAdjacentHTML('beforeend', modalHtml);
          window.__l3ViewerModalHiddenCount = 0;
          window.jQuery('#l3-bs-viewer-modal').on('hidden.bs.modal', () => {
            window.__l3ViewerModalHiddenCount += 1;
          });
          window.jQuery('#l3-bs-viewer-modal').modal('show');
          const mount = document.getElementById('l3-modal-viewer-mount');
          window.__l3ModalViewer = window.RSpreadsheetViewer.init(mount, { locale: 'zh-CN' });
          const blob = await (await fetch('/api/files/tab-a.xlsx')).blob();
          await window.__l3ModalViewer.preview(blob);
        });
        const vCanvas = page.locator('#l3-modal-viewer-mount canvas');
        const vBox = await vCanvas.boundingBox();
        assert.ok(vBox && vBox.width > 300);
        await page.mouse.click(vBox.x + 80, vBox.y + 60);
        await page.keyboard.press('Control+f');
        await page.locator('#l3-modal-viewer-mount .rsv-find[data-open="true"]').waitFor({ state: 'visible' });
        await page.keyboard.press('Escape');
        await settleFrames(page);

        const vModalState = await page.evaluate(() => ({
          findOpen: document.querySelector('#l3-modal-viewer-mount .rsv-find')?.getAttribute('data-open') ?? null,
          shown: window.jQuery('#l3-bs-viewer-modal').hasClass('in'),
          hiddenCount: window.__l3ViewerModalHiddenCount,
        }));
        assert.notEqual(vModalState.findOpen, 'true', 'L3-6: Escape must close Viewer Find bar');
        assert.equal(vModalState.shown, true, 'L3-6: Escape closing Viewer Find bar must NOT close Bootstrap 3.3.7 modal');
        assert.equal(vModalState.hiddenCount, 0);
        await page.evaluate(() => {
          window.__l3ModalViewer?.destroy();
          window.jQuery('#l3-bs-viewer-modal').modal('hide');
        });
      }

      // 7g (L3-7): Overlapping openFile() in ShowFileForm keeps newer file
      // 7h (L3-10): Bare relative baseUrl: 'lib/rspreadsheet' loads BOTH .xlsx and .xls in Viewer & Editor
      {
        const { page } = await newTrackedPage(t);
        await page.goto(`${mockServer.origin}/show-file-form.html`);

        const l3_7 = await page.evaluate(async () => {
          const pSlow = window.__vdsShowFile.openFile('/api/files/tab-a.xlsx?delayMs=350', '慢表A.xlsx', 0);
          await new Promise((r) => setTimeout(r, 30));
          const pFast = window.__vdsShowFile.openFile('/api/files/rich-edit.xlsx', '快表订单明细.xlsx', 0);
          await Promise.all([pSlow, pFast]);
          await new Promise((r) => setTimeout(r, 100));
          const tabs = [...document.querySelectorAll('#excel-preview-container .rsv-tab')].map((el) =>
            el.textContent?.trim(),
          );
          return {
            fileName: document.getElementById('current-file-name')?.textContent?.trim(),
            tabs,
          };
        });
        assert.equal(l3_7.fileName, '快表订单明细.xlsx', `L3-7: title must stay on newer file: ${JSON.stringify(l3_7)}`);
        assert.deepEqual(l3_7.tabs, ['订单明细', '汇总表'], `L3-7: slow response must not overwrite viewer: ${JSON.stringify(l3_7)}`);

        // L3-10 Viewer bare relative baseUrl: 'lib/rspreadsheet'
        const l3_10Viewer = await page.evaluate(async () => {
          const mount = document.createElement('div');
          mount.style.cssText = 'width:600px;height:300px;';
          document.body.appendChild(mount);
          const v = window.RSpreadsheetViewer.init(mount, { baseUrl: 'lib/rspreadsheet', locale: 'zh-CN' });
          try {
            const b1 = await (await fetch('/api/files/tab-a.xlsx')).blob();
            const p1 = await v.preview(b1);
            const b2 = await (await fetch('/api/files/legacy-biff8.xls')).blob();
            const p2 = await v.preview(b2);
            return { xlsxSheets: p1.visibleSheetCount, xlsConverted: p2.convertedFromXls };
          } finally {
            v.destroy();
            mount.remove();
          }
        });
        assert.equal(l3_10Viewer.xlsxSheets, 1);
        assert.equal(l3_10Viewer.xlsConverted, true, 'L3-10: Viewer with bare relative baseUrl must load .xls');

        // L3-10 Editor bare relative baseUrl: 'lib/rspreadsheet'
        await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);
        const l3_10Editor = await page.evaluate(async () => {
          const mount = document.createElement('div');
          mount.style.cssText = 'width:600px;height:300px;';
          document.body.appendChild(mount);
          const ed = window.RSpreadsheetEditor.init(mount, { baseUrl: 'lib/rspreadsheet', locale: 'zh-CN' });
          try {
            await ed.load('/api/files/tab-a.xlsx');
            const rs = mount.querySelector('r-spreadsheet');
            const a1Xlsx = rs.backend.getCellSnapshot(0, 0, 0).displayText;
            await ed.load('/api/files/legacy-biff8.xls');
            const a1Xls = rs.backend.getCellSnapshot(0, 0, 0).displayText;
            return { a1Xlsx, a1Xls };
          } finally {
            ed.destroy();
            mount.remove();
          }
        });
        assert.equal(l3_10Editor.a1Xlsx, 'TAB-A-标题');
        assert.match(l3_10Editor.a1Xls, /旧版XLS汇总/, 'L3-10: Editor with bare relative baseUrl must load .xls');
      }
    });

    test('Scenario 8: LAN Share is hidden by default; with isShareLan it joins a room on the real server', async (t) => {
      const { page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);
      const init = (id, options) =>
        page.evaluate(
          ([mountId, extra]) => {
            const mount = document.createElement('div');
            mount.id = mountId;
            mount.style.cssText = 'width:1200px;height:500px;';
            document.body.prepend(mount);
            window[mountId] = window.RSpreadsheetEditor.init(mount, { locale: 'en-US', ...extra });
          },
          [id, options],
        );
      const share = (id) => page.locator(`#${id} r-spreadsheet .rs-ribbon-share`);

      await init('lanOff', {});
      await page.locator('#lanOff r-spreadsheet .rs-ribbon-bar').waitFor();
      assert.equal(await share('lanOff').count(), 0, 'LAN Share must stay hidden without isShareLan');
      await page.evaluate(() => {
        window.lanOff.destroy();
        document.getElementById('lanOff').remove();
      });

      const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rs-embed-lan-'));
      let server = null;
      t.after(async () => {
        if (server) await server.stop();
        fs.rmSync(dataDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 150 });
      });
      server = await startRSpreadsheetServer({
        bind: '127.0.0.1',
        port: 0,
        room: 'embed-lan',
        pin: '482910',
        dataDir,
        allowedOrigins: [mockServer.origin],
      });

      await init('lanOn', { isShareLan: true });
      await share('lanOn').click();
      const dialog = page.locator('#lanOn r-spreadsheet [role="dialog"]');
      const inputs = dialog.locator('input');
      for (const [i, value] of [server.wsUrls.at(-1), 'embed-lan', '482910', 'Embed'].entries()) {
        await inputs.nth(i).fill(value);
      }
      if (SCREENSHOT_DIR) await page.screenshot({ path: path.join(SCREENSHOT_DIR, `${channel}-lan-share.png`), animations: 'disabled' });
      await dialog.locator('.rs-btn-primary').click();
      await page.waitForFunction(
        () => document.querySelector('#lanOn r-spreadsheet').controller.syncState === 'connected',
      );
      assert.ok(
        embedResponses.some((r) => /\/rspreadsheet-editor-extras\.[0-9a-f]{8}\.js$/.test(r.pathname)),
        'the LAN client must come from the lazy extras file',
      );
      await page.evaluate(() => window.lanOn.destroy());
    });

    test('Scenario 9: on a phone the viewer scrolls with one finger, zooms with two, and a tap selects', async (t) => {
      const { ctx, page } = await newTrackedPage(t, {
        context: { viewport: { width: 390, height: 780 }, hasTouch: true, isMobile: true },
      });
      await page.goto(`${mockServer.origin}/show-file-form.html`);
      await page.evaluate(async () => {
        const mount = document.createElement('div');
        mount.id = 'phoneViewer';
        mount.style.cssText = 'position:fixed;inset:0;z-index:99999;background:#fff';
        document.body.append(mount);
        document.head.insertAdjacentHTML('beforeend', '<meta name="viewport" content="width=device-width, initial-scale=1">');
        window.phoneViewer = window.RSpreadsheetViewer.init(mount, { locale: 'en-US' });
        await window.phoneViewer.preview(await (await fetch('/api/files/rich-edit.xlsx')).blob());
      });
      const box = await page.locator('#phoneViewer canvas').first().boundingBox();
      const cdp = await ctx.newCDPSession(page);
      const swipe = async (from, to) => {
        const points = (i) => from.map((p, id) => ({ id, x: box.x + p[0] + ((to[id][0] - p[0]) * i) / 8, y: box.y + p[1] + ((to[id][1] - p[1]) * i) / 8 }));
        await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: points(0) });
        for (let i = 1; i <= 8; i++) await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: points(i) });
        await page.waitForTimeout(150);
        await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
      };
      const textAt = async (x, y) => {
        await page.touchscreen.tap(box.x + x, box.y + y);
        return page.evaluate(() => {
          const event = new ClipboardEvent('copy', { clipboardData: new DataTransfer(), bubbles: true, cancelable: true });
          document.querySelector('#phoneViewer .rsv-root').dispatchEvent(event);
          return event.clipboardData.getData('text/plain');
        });
      };

      const lower = await textAt(80, 190);
      const upper = await textAt(80, 100);
      assert.ok(lower && upper && lower !== upper, `two cells with text: ${upper} / ${lower}`);
      await swipe([[200, 400]], [[200, 310]]);
      assert.equal(await textAt(80, 100), lower, 'the sheet moved up by the 90px of the finger');

      await swipe([[150, 300], [230, 300]], [[110, 300], [270, 300]]);
      assert.equal(await page.locator('#phoneViewer .rsv-btn', { hasText: '%' }).textContent(), '200%');
      const small = await page.locator('#phoneViewer .rsv-footer button').evaluateAll((all) =>
        all.filter((b) => b.getBoundingClientRect().height < 36).map((b) => b.textContent),
      );
      assert.deepEqual(small, [], 'every button is large enough for a finger');
      if (SCREENSHOT_DIR) await page.screenshot({ path: path.join(SCREENSHOT_DIR, `${channel}-phone-viewer.png`) });
      await page.evaluate(() => window.phoneViewer.destroy());
    });
  });
}
