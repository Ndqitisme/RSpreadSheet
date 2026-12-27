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
import { chromium } from 'playwright-core';

import { startVdsMockServer } from '../../examples/vds-mock/server.mjs';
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
    for (const token of [
      'wwwroot/lib/rspreadsheet/',
      'ShowFileForm',
      'jsPreviewDocx',
      'activePreviewers',
      'XlsxFileEditForm',
      'activeEditors',
      'editor-container-',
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

    async function newTrackedPage(t, { allowErrors = false } = {}) {
      const ctx = await browser.newContext({ viewport: { width: 1280, height: 800 } });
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

      // 1a-iii. Verify untouched docx branch (`jsPreviewDocx`) still works in switch(ext)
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

      // onReplaceFileSelect(e) — replace active tab with tab-b.xlsx via real file input
      await page.locator('#replace-file-input').setInputFiles({
        name: 'replaced-b.xlsx',
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buffer: mockServer.fixtures['tab-b.xlsx'],
      });
      await page.waitForFunction(
        (idx) => {
          const el = document.querySelector(`#editor-container-${idx} r-spreadsheet`);
          return el?.backend?.getCellSnapshot(0, 0, 0)?.displayText === 'TAB-B-标题';
        },
        reopenedTab.index,
      );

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

      // Corrupt file -> error event -> retryLoad recovery
      const badErr = await page.evaluate(() =>
        window.__vdsEditForm
          .openTab('/api/files/corrupt.xlsx', '损坏.xlsx', { fileId: 'bad-tab' })
          .then(() => null, (e) => String(e?.message ?? e)),
      );
      assert.ok(badErr && badErr.length > 0);
      await page.evaluate(async () => {
        const badTab = window.__vdsEditForm.vm.tabs.find((x) => x.fileId === 'bad-tab');
        badTab.url = '/api/files/tab-b.xlsx';
        await window.__vdsEditForm.retryLoad(badTab.index);
      });
      const recoveredError = await page.evaluate(
        () => window.__vdsEditForm.vm.tabs.find((x) => x.fileId === 'bad-tab').loadError,
      );
      assert.equal(recoveredError, '');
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
      execFileSync('tar', ['-xzf', path.join(tmpDir, tgz), '-C', tmpDir], { stdio: 'pipe' });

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
  });
}
