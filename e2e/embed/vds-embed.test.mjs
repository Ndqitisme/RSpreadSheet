/**
 * End-to-end tests for the VDS single-<script> embed bundle (`artifacts/embed/rspreadsheet/`),
 * running against the real jQuery 2.1.4 + Bootstrap 3.3.7 + Vue 2.7.14 mock pages served over
 * non-localhost plain HTTP (zero HTTP compression, zero Cache-Control, `isSecureContext === false`).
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
import path from 'node:path';
import test, { after, before, describe } from 'node:test';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright-core';

import { startVdsMockServer } from '../../examples/vds-mock/server.mjs';
import { unzip } from '../ui/zip.mjs';

const TEST_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(TEST_DIR, '..', '..');
const EMBED_DIR = path.join(REPO_ROOT, 'artifacts', 'embed', 'rspreadsheet');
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
  test('artifacts/embed/rspreadsheet contains viewer, editor, hashed sidecars, docs, licenses, and 0 .map files', () => {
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

    const readme = fs.readFileSync(path.join(EMBED_DIR, 'README.zh-CN.md'), 'utf8');
    for (const token of [
      'wwwroot/lib/rspreadsheet/',
      'ShowFileForm',
      'XlsxFileEditForm',
      'getExcelBlob',
      'saveToLocal',
      'saveToVds',
      'saveCurrentFileToVds',
      'FileExtensionContentTypeProvider',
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

    test('Scenario 1: ShowFileForm viewer (.xlsx, lazy .xls, corrupt, encrypted, plain HTTP, 20x open/close leak check)', async (t) => {
      const { ctx, page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/show-file-form.html`);

      // Verify genuine plain-HTTP LAN environment & exact VDS vendor stack versions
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

      // 1a. Open .xlsx via RSpreadsheetViewer.init + .preview(blob) (with legacy showContextmenu option)
      const xlsxPayload = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/rich-edit.xlsx', '订单明细.xlsx'),
      );
      assert.equal(xlsxPayload.sheetCount, 3);
      assert.equal(xlsxPayload.visibleSheetCount, 2, 'hidden sheet must stay hidden');
      assert.equal(xlsxPayload.convertedFromXls, false);

      // Verify HTTP headers: zero compression, zero Cache-Control, 200 status, 0 lazy .xls fetched on .xlsx!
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

      // Verify canvas rendered non-zero and zh-CN sheet tabs visible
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
      await page.mouse.click(viewerBox.x + 80, viewerBox.y + 92); // A3 ("0010482")
      await page.keyboard.press('Control+c');
      await page.click('#paste-check');
      await page.keyboard.press('Control+v');
      const viewerPasted = (await page.locator('#paste-check').inputValue()).trim();
      assert.ok(viewerPasted.length > 0, `expected non-empty plain-HTTP copy from viewer, got "${viewerPasted}"`);

      // 1b. Open .xls (OLE2 BIFF8) -> lazy .xls chunk MUST now load and succeed
      const xlsPayload = await page.evaluate(() =>
        window.__vdsShowFile.openFile('/api/files/legacy-biff8.xls', '旧版订单.xls'),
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
        window.__vdsShowFile.openFile('/api/files/corrupt.xlsx', '损坏文件.xlsx').then(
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
          ([u, n]) => window.__vdsShowFile.openFile(u, n).then(() => null, (e) => ({ code: e?.code, message: e?.message })),
          [url, label],
        );
        assert.equal(encErr?.code, 'ENCRYPTED_FILE', `expected ENCRYPTED_FILE for ${label}, got ${JSON.stringify(encErr)}`);
        assert.ok(/[\u4e00-\u9fff]/.test(encErr?.message ?? ''), `expected zh-CN encrypted error: ${encErr?.message}`);
      }

      // 1e. Recovery after errors + 20x open/close memory/DOM/listener leak check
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

      assert.ok(
        after20.nodes - before20.nodes < 300,
        `DOM nodes leaked across 20 open/close cycles: ${JSON.stringify({ before20, after20 })}`,
      );
      assert.ok(
        after20.listeners - before20.listeners < 100,
        `JS event listeners leaked across 20 open/close cycles: ${JSON.stringify({ before20, after20 })}`,
      );
      assert.ok(
        after20.jsHeap - before20.jsHeap < 15 * 1024 * 1024,
        `JS heap grew >15 MiB across 20 open/close cycles: ${JSON.stringify({ before20, after20 })}`,
      );
    });

    test('Scenario 2: XlsxFileEditForm rich .xlsx edit -> async saveBlob -> reopen & ZIP XML diff + CSS/zh-CN isolation', async (t) => {
      const { page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      const tab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/rich-edit.xlsx', '订单明细.xlsx', { fileId: 'rich-edit' }),
      );

      // Verify 0 .xls requests on .xlsx open + zero HTTP compression / Cache-Control
      for (const r of embedResponses) {
        assert.equal(r.status, 200, `embed asset must return 200: ${r.pathname}`);
        assert.equal(r.contentEncoding, '', `must have NO Content-Encoding: ${r.pathname}`);
        assert.equal(r.cacheControl, '', `must have NO Cache-Control: ${r.pathname}`);
      }
      assert.equal(
        embedResponses.some((r) => r.pathname.includes('xls')),
        false,
        'editor must NOT fetch .xls WASM when opening .xlsx',
      );

      // Verify initial clean state, hidden host-app buttons, Bootstrap 3 CSS isolation, and zh-CN chrome
      const audit = await page.evaluate((tabId) => {
        const ed = window.__vdsEditForm.getEditor(tabId);
        const host = document.querySelector(`[data-mount-id="${tabId}"] r-spreadsheet`);
        const sr = host?.shadowRoot;
        const toolbar = sr?.querySelector('.rs-toolbar');
        const canvas = sr?.querySelector('canvas');
        const visibleButtons = [...(sr?.querySelectorAll('button') ?? [])]
          .filter((b) => getComputedStyle(b).display !== 'none')
          .map((b) => (b.textContent || b.getAttribute('aria-label') || b.title || '').trim())
          .filter(Boolean);
        return {
          isDirty: ed.isDirty(),
          toolbarDisplay: toolbar ? getComputedStyle(toolbar).display : null,
          canvasBorder: canvas ? getComputedStyle(canvas).borderTopWidth : null,
          canvasRect: canvas ? { w: canvas.getBoundingClientRect().width, h: canvas.getBoundingClientRect().height } : null,
          hasHideAppActions: host?.hasAttribute('hide-app-actions') ?? false,
          visibleButtons,
        };
      }, tab.id);

      assert.equal(audit.isDirty, false);
      assert.equal(audit.hasHideAppActions, true, 'embed editor must hide host-app buttons');
      assert.equal(audit.toolbarDisplay, 'flex');
      assert.equal(audit.canvasBorder, '0px');
      assert.ok(audit.canvasRect && audit.canvasRect.w > 500 && audit.canvasRect.h > 250);

      // Ensure host-app buttons (Open / Save / Share LAN) are hidden and chrome is zh-CN (no Vietnamese leaks)
      const joinedButtons = audit.visibleButtons.join(' | ');
      assert.doesNotMatch(joinedButtons, /打开文件|保存文件|局域网共享|Chia sẻ|Định dạng|Chèn/, `unexpected host/vi button in zh-CN embed: ${joinedButtons}`);
      assert.match(joinedButtons, /插入|格式|数据|撤消|撤销|字号|加粗|居中|对齐/, `expected zh-CN chrome labels, got: ${joinedButtons}`);

      if (SCREENSHOT_DIR) {
        fs.mkdirSync(SCREENSHOT_DIR, { recursive: true });
        await page.screenshot({ path: path.join(SCREENSHOT_DIR, `vds_xlsx_edit_form_${channel}_zh.png`) });
      }

      // Edit 1 cell (D3: row 2, col 3) from 1200 -> 2500 via real click & typing
      const hostLocator = page.locator(`[data-mount-id="${tab.id}"] r-spreadsheet`);
      await clickEditorCell(page, hostLocator, 2, 3);
      await page.keyboard.type('2500');
      await page.keyboard.press('Enter');
      await settleFrames(page);

      const editedD3 = await getEditorCell(hostLocator, 2, 3);
      const recalcF3 = await getEditorCell(hostLocator, 2, 5);
      const recalcF6 = await getEditorCell(hostLocator, 5, 5);
      assert.equal(editedD3.rawValue, 2500);
      assert.equal(recalcF3.formula, '=D3*E3');
      assert.equal(recalcF3.rawValue, 38750);
      assert.equal(recalcF6.rawValue, 71650);

      // Verify dirty state propagated via editor.on('change') -> Vue tab.hasUnsavedChanges
      const dirtyState = await page.evaluate((tabId) => ({
        editorDirty: window.__vdsEditForm.getEditor(tabId).isDirty(),
        vueDirty: window.__vdsEditForm.vm.currentTab.hasUnsavedChanges,
      }), tab.id);
      assert.equal(dirtyState.editorDirty, true);
      assert.equal(dirtyState.vueDirty, true);

      // Save via async saveCurrentFileToVds() -> getExcelBlob() -> saveBlob() -> markSaved()
      const saveResult = await page.evaluate(() => window.__vdsEditForm.saveCurrentFileToVds());
      assert.equal(saveResult.ok, true);
      assert.ok(saveResult.bytes > 2000);

      const postSaveDirty = await page.evaluate((tabId) => ({
        editorDirty: window.__vdsEditForm.getEditor(tabId).isDirty(),
        vueDirty: window.__vdsEditForm.vm.currentTab.hasUnsavedChanges,
      }), tab.id);
      assert.equal(postSaveDirty.editorDirty, false);
      assert.equal(postSaveDirty.vueDirty, false);

      // Also verify saveToLocal async caller produces a valid non-empty Blob
      const localSize = await page.evaluate(async () => {
        const blob = await window.__vdsEditForm.saveToLocal(undefined, { skipDownload: true });
        return blob.size;
      });
      assert.equal(localSize, saveResult.bytes);

      // Inspect saved .xlsx ZIP XML directly to verify lossless preservation
      const savedBuf = mockServer.savedStore.get('rich-edit');
      assert.ok(savedBuf && savedBuf.length === saveResult.bytes);
      const parts = unzip(savedBuf);
      assert.ok(parts['xl/workbook.xml'], 'xl/workbook.xml present');
      assert.match(parts['xl/workbook.xml'], /订单明细/);
      assert.match(parts['xl/workbook.xml'], /内部核算/);
      assert.match(parts['xl/workbook.xml'], /汇总表/);

      const sheet1 = parts['xl/worksheets/sheet1.xml'];
      assert.match(sheet1, /<v>2500<\/v>/, 'edited D3 value persisted');
      assert.match(sheet1, /D3\*E3/, 'formula D3*E3 preserved');
      assert.match(sheet1, /SUM\(D3:D5\)/, 'SUM formula preserved');
      assert.match(sheet1, /A1:F1/, 'merged cell A1:F1 preserved');
      assert.match(sheet1, /<drawing /, 'drawing ref preserved');
      assert.ok(parts['xl/drawings/drawing1.xml'], 'drawing1.xml preserved');
      assert.ok(parts['xl/media/image1.png'] && parts['xl/media/image1.png'].length > 100, 'embedded PNG preserved');
      assert.match(parts['xl/styles.xml'], /#,##0\.00/, 'number format style preserved');

      // Reopen the saved .xlsx from /api/vds/saved/rich-edit in a brand-new tab & verify values/formulas
      const reopenedTab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/vds/saved/rich-edit', '已保存校验.xlsx', { fileId: 'reopened' }),
      );
      const reopenedHost = page.locator(`[data-mount-id="${reopenedTab.id}"] r-spreadsheet`);
      const reD3 = await getEditorCell(reopenedHost, 2, 3);
      const reF3 = await getEditorCell(reopenedHost, 2, 5);
      const reSummaryB2 = await getEditorCell(reopenedHost, 1, 1, 2);
      assert.equal(reD3.rawValue, 2500);
      assert.equal(reF3.formula, '=D3*E3');
      assert.equal(reF3.rawValue, 38750);
      assert.equal(reSummaryB2.rawValue, 71650);
    });

    test('Scenario 3: 3 tabs open (with hidden display:none containers), edit each, close middle tab', async (t) => {
      const { page } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      // Open Tab 1 active, Tab 2 & Tab 3 initialized while their containers are `display: none`!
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

      // Edit Tab 1 B2 -> 111
      const host1 = page.locator(`[data-mount-id="${tab1.id}"] r-spreadsheet`);
      await clickEditorCell(page, host1, 1, 1);
      await page.keyboard.type('111');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      assert.equal((await getEditorCell(host1, 1, 2)).rawValue, 222);

      // Reveal Tab 2 (from display: none -> visible) & edit B2 -> 222
      await page.evaluate((id) => window.__vdsEditForm.activateTab(id), tab2.id);
      await settleFrames(page);
      const host2 = page.locator(`[data-mount-id="${tab2.id}"] r-spreadsheet`);
      const h2 = await host2.evaluate((el) => el.canvasElement.getBoundingClientRect().height);
      assert.ok(h2 > 200, `Tab 2 canvas must auto-size after display:none reveal, got ${h2}`);
      await clickEditorCell(page, host2, 1, 1);
      await page.keyboard.type('222');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      assert.equal((await getEditorCell(host2, 1, 2)).rawValue, 444);

      // Reveal Tab 3 (from display: none -> visible) & edit B2 -> 333
      await page.evaluate((id) => window.__vdsEditForm.activateTab(id), tab3.id);
      await settleFrames(page);
      const host3 = page.locator(`[data-mount-id="${tab3.id}"] r-spreadsheet`);
      const h3 = await host3.evaluate((el) => el.canvasElement.getBoundingClientRect().height);
      assert.ok(h3 > 200, `Tab 3 canvas must auto-size after display:none reveal, got ${h3}`);
      await clickEditorCell(page, host3, 1, 1);
      await page.keyboard.type('333');
      await page.keyboard.press('Enter');
      await settleFrames(page);
      assert.equal((await getEditorCell(host3, 1, 2)).rawValue, 666);

      // Verify all 3 tabs independently dirty
      const dirty3 = await page.evaluate(
        (ids) => ids.map((id) => window.__vdsEditForm.getEditor(id).isDirty()),
        [tab1.id, tab2.id, tab3.id],
      );
      assert.deepEqual(dirty3, [true, true, true]);

      // Close middle Tab 2 (`destroy()`)
      await page.evaluate((id) => window.__vdsEditForm.closeTab(id), tab2.id);
      await settleFrames(page);
      assert.equal(await page.evaluate(() => window.__vdsEditForm.getEditorCount()), 2);

      // Verify Tab 1 and Tab 3 remain intact, independent, and save their own edits cleanly
      await page.evaluate((id) => window.__vdsEditForm.activateTab(id), tab1.id);
      await settleFrames(page);
      assert.equal((await getEditorCell(host1, 1, 1)).rawValue, 111);
      assert.equal((await getEditorCell(host1, 1, 2)).rawValue, 222);
      await page.evaluate(() => window.__vdsEditForm.saveCurrentFileToVds());

      await page.evaluate((id) => window.__vdsEditForm.activateTab(id), tab3.id);
      await settleFrames(page);
      assert.equal((await getEditorCell(host3, 1, 1)).rawValue, 333);
      assert.equal((await getEditorCell(host3, 1, 2)).rawValue, 666);
      await page.evaluate(() => window.__vdsEditForm.saveCurrentFileToVds());

      const partsA = unzip(mockServer.savedStore.get('multi-a'));
      const partsC = unzip(mockServer.savedStore.get('multi-c'));
      assert.match(partsA['xl/workbook.xml'], /订单A/);
      assert.match(partsA['xl/worksheets/sheet1.xml'], /<v>111<\/v>/);
      assert.match(partsC['xl/workbook.xml'], /库存C/);
      assert.match(partsC['xl/worksheets/sheet1.xml'], /<v>333<\/v>/);
    });

    test('Scenario 4: Vietnamese & Chinese IME, plain-HTTP Ctrl+C/Ctrl+V, lazy .xls in editor, and error retry', async (t) => {
      const { ctx, page, embedResponses } = await newTrackedPage(t);
      await page.goto(`${mockServer.origin}/xlsx-file-edit-form.html`);

      const tab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/tab-a.xlsx', '订单A.xlsx', { fileId: 'ime-clip' }),
      );
      const host = page.locator(`[data-mount-id="${tab.id}"] r-spreadsheet`);

      // Confirm plain-HTTP non-secure context (navigator.clipboard unavailable over LAN IP)
      const clipEnv = await page.evaluate(() => ({
        host: window.location.hostname,
        isSecureContext: window.isSecureContext,
        hasNavigatorClipboard: Boolean(navigator.clipboard),
      }));
      if (clipEnv.host !== '127.0.0.1' && clipEnv.host !== 'localhost') {
        assert.equal(clipEnv.isSecureContext, false);
        assert.equal(clipEnv.hasNavigatorClipboard, false, 'plain HTTP LAN origin should not have navigator.clipboard');
      }

      // Vietnamese + Simplified Chinese IME composition via CDP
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

      // Plain-HTTP Ctrl+C / Ctrl+V inside editor (grid -> grid)
      await clickEditorCell(page, host, 3, 0);
      await page.keyboard.press('Control+c');
      await clickEditorCell(page, host, 3, 2);
      await page.keyboard.press('Control+v');
      await settleFrames(page);
      assert.equal((await getEditorCell(host, 3, 2)).displayText, 'tiếng Việt');

      // Plain-HTTP Ctrl+C from editor -> Ctrl+V into host <textarea> (cross-ShadowDOM)
      await clickEditorCell(page, host, 4, 0);
      await page.keyboard.press('Control+c');
      await page.click('#host-clipboard-box');
      await page.keyboard.press('Control+v');
      const pastedHost = await page.locator('#host-clipboard-box').inputValue();
      assert.equal(pastedHost.trim(), '订单明细');

      // Plain-HTTP formula copy/paste inside editor (C2 = "=B2*2" -> C3 shifts to "=B3*2")
      await clickEditorCell(page, host, 1, 2);
      await page.keyboard.press('Control+c');
      await clickEditorCell(page, host, 2, 2);
      await page.keyboard.press('Control+v');
      await settleFrames(page);
      assert.equal((await getEditorCell(host, 2, 2)).formula, '=B3*2');

      // Verify getUnsupportedContent() clean report on standard workbook
      const unsup = await page.evaluate((id) => window.__vdsEditForm.getEditor(id).getUnsupportedContent(), tab.id);
      assert.equal(unsup.hasUnsupported, false);

      // Lazy .xls loading inside editor
      const xlsTab = await page.evaluate(() =>
        window.__vdsEditForm.openTab('/api/files/legacy-biff8.xls', '旧版订单.xls', { fileId: 'edit-xls' }),
      );
      assert.equal(
        embedResponses.some((r) => r.pathname.includes('rspreadsheet-xls-loader') && r.status === 200),
        true,
        'editor must lazy-load .xls converter only when opening .xls',
      );
      const xlsHost = page.locator(`[data-mount-id="${xlsTab.id}"] r-spreadsheet`);
      const xlsA1 = await getEditorCell(xlsHost, 0, 0);
      assert.match(xlsA1.displayText, /旧版XLS汇总/);

      // Corrupt file triggers error event cleanly and retryLoad recovers when pointed to a valid file
      const badErr = await page.evaluate(() =>
        window.__vdsEditForm
          .openTab('/api/files/corrupt.xlsx', '损坏.xlsx', { fileId: 'bad-tab' })
          .then(() => null, (e) => String(e?.message ?? e)),
      );
      assert.ok(badErr && badErr.length > 0, 'corrupt file must reject with error');
      await page.evaluate(async () => {
        const badTab = window.__vdsEditForm.vm.tabs.find((x) => x.fileId === 'bad-tab');
        badTab.url = '/api/files/tab-b.xlsx';
        await window.__vdsEditForm.retryLoad(badTab);
      });
      const recoveredError = await page.evaluate(
        () => window.__vdsEditForm.vm.tabs.find((x) => x.fileId === 'bad-tab').loadError,
      );
      assert.equal(recoveredError, '');
    });
  });
}
