import assert from 'node:assert/strict';
import test from 'node:test';

import { initWasm } from '@rspreadsheet/wasm';
import { joinBridge } from '../../../apps/desktop/tests/common/join-bridge.mjs';
import {
  RSpreadsheetController,
  SpreadsheetInputController,
  WasmBackendAdapter,
} from '../dist/index.js';

function createMockTextarea() {
  let value = '';
  let selStart = 0;
  let selEnd = 0;
  return {
    get value() {
      return value;
    },
    set value(next) {
      value = String(next);
      selStart = value.length;
      selEnd = value.length;
    },
    get selectionStart() {
      return selStart;
    },
    set selectionStart(n) {
      selStart = n;
    },
    get selectionEnd() {
      return selEnd;
    },
    set selectionEnd(n) {
      selEnd = n;
    },
    style: {},
    focus() {},
    select() {
      selStart = 0;
      selEnd = value.length;
    },
    setSelectionRange(start, end) {
      selStart = start;
      selEnd = end;
    },
    addEventListener() {},
    removeEventListener() {},
  };
}

test('Bug 2 Multi-Tab: independent WasmBackendAdapters preserve edits, Undo/Redo, selection, uncommitted edit draft, and dispose/free idempotently', async () => {
  const wasmBinding = await initWasm();

  const tab1Backend = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: wasmBinding });
  const tab2Backend = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: wasmBinding });
  await tab1Backend.init();
  await tab2Backend.init();

  // Seed Tab 1 with two edits so it has live Undo history
  tab1Backend.setCellInput(0, 0, 0, '100');
  tab1Backend.setCellInput(0, 1, 0, '250');
  assert.equal(tab1Backend.getCellSnapshot(0, 0, 0).displayText, '100');
  assert.equal(tab1Backend.getCellSnapshot(0, 1, 0).displayText, '250');

  // Seed Tab 2 from a completely separate workbook payload without touching Tab 1!
  const seedForTab2 = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: wasmBinding });
  await seedForTab2.init();
  seedForTab2.setCellInput(0, 0, 0, '88000000');
  seedForTab2.setCellInput(0, 0, 1, '=A1*2');
  const rswbBytes = await seedForTab2.exportRswb();
  seedForTab2.dispose();
  assert.equal(seedForTab2.isDisposed, true);
  // Idempotent second dispose() must NEVER double-free or throw:
  seedForTab2.dispose();

  await tab2Backend.loadBytes(rswbBytes, false);
  // Tab 1 must remain 100% untouched after Tab 2 loaded its RSWB bundle!
  assert.equal(tab1Backend.getCellSnapshot(0, 0, 0).displayText, '100');
  assert.equal(tab1Backend.getCellSnapshot(0, 1, 0).displayText, '250');
  assert.equal(tab2Backend.getCellSnapshot(0, 0, 1).displayText, '176000000');

  const controller = new RSpreadsheetController({ systemPrefersDark: false });
  controller.backend = tab1Backend;

  const mirror = createMockTextarea();
  let latestDraft = '';
  let latestIsEditing = false;
  const input = new SpreadsheetInputController({
    backend: tab1Backend,
    textarea: mirror,
    callbacks: {
      onEditDraftChange: (draftText, isEditing) => {
        latestDraft = draftText;
        latestIsEditing = isEditing;
      },
    },
  });

  // Select C4:D6 on Tab 1 and start typing an uncommitted formula `"=A1+A2"`
  input.selectRange({ startRow: 3, startCol: 2, endRow: 5, endCol: 3 }, { row: 3, col: 2 });
  mirror.value = '=A1+A2';
  mirror.setSelectionRange(3, 3);
  input.handleInput({ inputType: 'insertText', data: '=A1+A2' });
  assert.equal(input.isEditing, true);

  // Capture Tab 1 snapshot BEFORE switching to Tab 2 (must NOT commit or cancel C4's draft!)
  const tab1Snap = input.captureStateSnapshot();
  assert.equal(tab1Snap.editing?.draftText, '=A1+A2');
  assert.equal(tab1Snap.editing?.selectionStart, 3);
  assert.equal(tab1Backend.getCellSnapshot(0, 3, 2).displayText, '');

  // Switch controller + inputController to Tab 2 in < 5 ms
  const t0 = performance.now();
  controller.backend = tab2Backend;
  input.setBackend(tab2Backend);
  input.restoreStateSnapshot(null);
  const switchToTab2Ms = performance.now() - t0;
  assert.ok(switchToTab2Ms < 50, `Expected instant tab attach, took ${switchToTab2Ms.toFixed(2)} ms`);
  assert.equal(input.isEditing, false);
  assert.equal(latestIsEditing, false);

  // Edit & select on Tab 2
  input.selectCell(4, 1);
  tab2Backend.setCellInput(0, 4, 1, '999');
  const tab2Snap = input.captureStateSnapshot();

  // Switch right back to Tab 1 and restore Tab 1's snapshot:
  controller.backend = tab1Backend;
  input.setBackend(tab1Backend);
  input.restoreStateSnapshot(tab1Snap);
  assert.equal(input.isEditing, true);
  assert.equal(latestDraft, '=A1+A2');
  assert.deepEqual(input.currentActiveCell, { row: 3, col: 2 });
  assert.deepEqual(input.currentPrimaryRange, { startRow: 3, startCol: 2, endRow: 5, endCol: 3 });

  // Press Enter on Tab 1 to commit the preserved draft `=A1+A2` -> evaluates `100 + 250 = 350`!
  input.handleKeyDown({ key: 'Enter' });
  assert.equal(input.isEditing, false);
  assert.equal(tab1Backend.getCellSnapshot(0, 3, 2).displayText, '350');

  // Undo twice on Tab 1: reverts C4 (`350 -> ""`), then A2 (`250 -> ""`), proving Tab 1's pre-switch Undo stack stayed intact!
  assert.equal(tab1Backend.undo(), true);
  assert.equal(tab1Backend.getCellSnapshot(0, 3, 2).displayText, '');
  assert.equal(tab1Backend.undo(), true);
  assert.equal(tab1Backend.getCellSnapshot(0, 1, 0).displayText, '');

  // Close Tab 2 while viewing Tab 1: frees Tab 2's WASM WorkbookEngine without affecting Tab 1!
  assert.deepEqual(tab2Snap.activeCell, { row: 4, col: 1 });
  tab2Backend.dispose();
  tab2Backend.dispose(); // Idempotent!
  assert.equal(tab2Backend.isDisposed, true);
  assert.equal(tab1Backend.getCellSnapshot(0, 0, 0).displayText, '100');

  tab1Backend.dispose();
});

test('Bug 2 Regressions B2.1 & B2.2: setBackend(..., false) emits 0 phantom selection events on attach, and closing mounted tab into cold shared-buffer tab disposes outgoing WasmBackendAdapter', async () => {
  const fs = await import('node:fs');
  const path = await import('node:path');
  const vm = await import('node:vm');
  const { fileURLToPath } = await import('node:url');
  const { LanCollabClient } = await import('@rspreadsheet/collab');
  const coreMod = await import('../dist/index.js');

  const wasmBinding = await initWasm();
  const tabA = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: wasmBinding });
  const tabB = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: wasmBinding });
  await tabA.init();
  await tabB.init();

  // --- Regression B2.1: Tab A at Z501 (row=500, col=25) -> attach Tab B (null snapshot) MUST fire onSelectionChange ONLY ONCE with A1 ---
  tabA.ensureGridSize(0, 1000, 30);
  const selectionEvents = [];
  const mirror = createMockTextarea();
  const input = new SpreadsheetInputController({
    backend: tabA,
    textarea: mirror,
    callbacks: {
      onSelectionChange: (info) => {
        selectionEvents.push(info.activeCell);
      },
    },
  });
  input.selectCell(500, 25);
  assert.deepEqual(input.currentActiveCell, { row: 500, col: 25 });
  selectionEvents.length = 0;

  input.setBackend(tabB, false);
  input.restoreStateSnapshot(null);
  assert.deepEqual(
    selectionEvents,
    [{ row: 0, col: 0 }],
    'switching from Tab A (Z501) to Tab B (A1) MUST NOT fire a phantom selection event with Tab A coordinates',
  );
  tabA.dispose();
  tabB.dispose();

  // --- Regression B2.2: Execute real apps/desktop/ui/desktop-bridge.js in VM: close active Tab #1 into cold Tab #2 (`delivery: 'shared-buffer'`) ---
  const seed = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: wasmBinding });
  await seed.init();
  seed.setCellInput(0, 0, 0, 'ColdTab2SharedBuffer');
  const tab2Rswb = await seed.exportRswb();
  seed.dispose();

  const testDir = path.dirname(fileURLToPath(import.meta.url));
  const rawBridgeSrc = joinBridge(path.resolve(testDir, '../../../apps/desktop/ui'));
  const strippedSrc = rawBridgeSrc
    .replace(/^import\s+[\s\S]*?from\s+['"][^'"]+['"];\s*$/gm, '')
    .replace(/await\s+import\(['"]@rspreadsheet\/wasm['"]\)/g, 'globalThis.__rsWasmMod')
    .replace(/import\(['"]@rspreadsheet\/wasm-xls['"]\)/g, 'Promise.resolve(null)');

  const makeMockEl = (id = '') => ({
    id,
    dataset: {},
    style: {},
    classList: { add() {}, remove() {}, toggle() {}, contains: () => false },
    children: [],
    hidden: true,
    value: 'vi-VN',
    textContent: '',
    innerHTML: '',
    setAttribute() {},
    getAttribute: () => null,
    appendChild(c) {
      this.children.push(c);
      return c;
    },
    append(...cs) {
      this.children.push(...cs);
    },
    addEventListener(type, fn) {
      (this._listeners ??= new Map());
      if (!this._listeners.has(type)) this._listeners.set(type, []);
      this._listeners.get(type).push(fn);
    },
    removeEventListener() {},
    focus() {},
    close() {},
    showModal() {},
  });

  const elementsById = new Map();
  const hostEl = Object.assign(makeMockEl('rs-host'), {
    locale: 'vi-VN',
    theme: 'light',
    backend: null,
    loadSharedBufferChunks: async () => {},
    captureViewState: () => ({
      activeSheetIndex: 0,
      scrollX: 0,
      scrollY: 0,
      zoom: 1,
      sheetScrolls: {},
      inputState: null,
    }),
    attachBackend(next) {
      this.backend = next;
    },
  });
  elementsById.set('rs-host', hostEl);
  const tabListEl = makeMockEl('rs-doc-tabs');
  elementsById.set('rs-doc-tabs', tabListEl);

  const webviewListeners = new Map();
  let nextColdSharedBufPayload = tab2Rswb;
  let lanReloadFails = false;
  const mockWindow = {
    location: { protocol: 'rspreadsheet:', host: 'localhost', pathname: '/' },
    localStorage: { getItem: () => 'vi-VN', setItem() {} },
    navigator: { language: 'vi-VN' },
    matchMedia: () => ({ matches: false, addEventListener() {} }),
    addEventListener() {},
    removeEventListener() {},
    requestAnimationFrame: (cb) => setTimeout(cb, 0),
    cancelAnimationFrame: (id) => clearTimeout(id),
    setTimeout,
    clearTimeout,
    setInterval,
    clearInterval,
    __rsWasmBinding: wasmBinding,
    chrome: {
      webview: {
        addEventListener(type, fn) {
          if (!webviewListeners.has(type)) webviewListeners.set(type, []);
          webviewListeners.get(type).push(fn);
        },
        releaseBuffer() {},
      },
    },
    ipc: {
      postMessage(rawJson) {
        const msg = JSON.parse(rawJson);
        const reply = (result) => {
          setTimeout(() => {
            mockWindow.__RS_DESKTOP_ON_HOST_MESSAGE__?.({
              type: 'response',
              requestId: msg.requestId,
              ok: true,
              result,
            });
          }, 1);
        };
        if (msg.method === 'app.getEnv') {
          reply({
            locale: 'vi-VN',
            theme: 'light',
            activeTabId: 1,
            tabs: [
              { tabId: 1, title: 'Big80MB.xlsx', formatBadge: 'XLSX', dirty: false },
              { tabId: 2, title: 'ColdTab2.xlsx', formatBadge: 'XLSX', dirty: false },
            ],
            hasInitialOpenFile: false,
            recoverableSessions: [],
            lanStatus: { active: false },
          });
        } else if (msg.method === 'tab.close') {
          reply({
            closed: true,
            activeTabId: 2,
            tabs: [{ tabId: 2, title: 'ColdTab2.xlsx', formatBadge: 'XLSX', dirty: false }],
            delivery: 'shared-buffer',
          });
          setTimeout(() => {
            const buf = nextColdSharedBufPayload.buffer.slice(
              nextColdSharedBufPayload.byteOffset,
              nextColdSharedBufPayload.byteOffset + nextColdSharedBufPayload.byteLength,
            );
            for (const fn of webviewListeners.get('sharedbufferreceived') ?? []) {
              fn({
                additionalData: JSON.stringify({
                  transferId: 'tx-cold-2',
                  tabId: 2,
                  byteLength: buf.byteLength,
                }),
                getBuffer: () => buf,
              });
            }
          }, 15);
        } else if (msg.method === 'lan.start') {
          reply({ active: true, tabId: msg.params.tabId });
        } else if (msg.method === 'lan.stop') {
          reply({ active: false, reloadFailed: lanReloadFails });
        } else {
          reply({});
        }
      },
    },
  };

  const mockDocument = {
    hidden: false,
    documentElement: makeMockEl('html'),
    body: makeMockEl('body'),
    activeElement: null,
    getElementById(id) {
      if (!elementsById.has(id)) elementsById.set(id, makeMockEl(id));
      return elementsById.get(id);
    },
    createElement: (tag) => makeMockEl(tag),
    querySelector: () => null,
    querySelectorAll: () => [],
    execCommand: () => false,
    addEventListener() {},
    removeEventListener() {},
  };

  const sandbox = {
    window: mockWindow,
    document: mockDocument,
    navigator: mockWindow.navigator,
    localStorage: mockWindow.localStorage,
    setTimeout,
    clearTimeout,
    performance,
    setInterval,
    clearInterval,
    queueMicrotask,
    btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
    atob: (s) => Buffer.from(s, 'base64').toString('binary'),
    AbortController,
    URLSearchParams,
    Promise,
    JSON,
    Map,
    Set,
    Uint8Array,
    ArrayBuffer,
    Error,
    Number,
    String,
    Boolean,
    Math,
    Object,
    Array,
    Date,
    console,
    URL,
    TextEncoder,
    TextDecoder,
    CustomEvent: class CustomEvent {
      constructor(type, init) {
        this.type = type;
        this.detail = init?.detail;
      }
    },
    WasmBackendAdapter: coreMod.WasmBackendAdapter,
    defineSpreadsheetElement: () => {},
    formatCollabProtocolMismatchError: coreMod.formatCollabProtocolMismatchError,
    getChromeMessages: coreMod.getChromeMessages,
    normalizeSupportedLocale: coreMod.normalizeSupportedLocale,
    detectBrowserLocale: coreMod.detectBrowserLocale,
    shortcutText: coreMod.shortcutText,
    shortcutTexts: coreMod.shortcutTexts,
    formatRangeAddress: coreMod.formatRangeAddress,
    LanCollabClient,
    __rsWasmMod: {
      default: async () => wasmBinding,
      initWasm: async () => wasmBinding,
      WorkbookEngine: wasmBinding.WorkbookEngine,
      WorkbookLoadSession: wasmBinding.WorkbookLoadSession,
      memory: wasmBinding.memory,
    },
  };
  sandbox.globalThis = sandbox;
  vm.runInNewContext(strippedSrc, sandbox, { filename: 'desktop-bridge.js' });

  // Wait for bootstrap() + desktop.getEnvironment RPC to mount Tab #1's live WasmBackendAdapter & register session 1
  for (
    let i = 0;
    i < 40 &&
    (!hostEl.backend || (mockWindow.__rsGetMultiTabDiagnostics?.().liveSessionTabIds?.length ?? 0) === 0);
    i++
  ) {
    await new Promise((r) => setTimeout(r, 10));
  }
  const tab1LiveBackend = hostEl.backend;
  assert.ok(tab1LiveBackend, 'Tab #1 live WasmBackendAdapter must be mounted');
  assert.equal(tab1LiveBackend.isDisposed, false);
  const diagBefore = mockWindow.__rsGetMultiTabDiagnostics();
  assert.deepEqual([...diagBefore.liveSessionTabIds], [1]);

  // Simulate clicking the close button on Tab #1 -> Host delivers cold Tab #2 via `shared-buffer` after 15 ms!
  const tab1Btn = tabListEl.children[0];
  const closeBtn = tab1Btn.children.at(-1);
  const clickHandlers = closeBtn._listeners?.get('click') ?? [];
  assert.equal(clickHandlers.length, 1);
  clickHandlers[0]({ stopPropagation() {} });

  for (let i = 0; i < 60 && hostEl.backend === tab1LiveBackend; i++) {
    await new Promise((r) => setTimeout(r, 10));
  }
  await new Promise((r) => setTimeout(r, 25));

  const diagAfter = mockWindow.__rsGetMultiTabDiagnostics();
  assert.equal(diagAfter.activeTabId, 2);
  assert.deepEqual([...diagAfter.liveSessionTabIds], [2]);
  assert.equal(
    tab1LiveBackend.isDisposed,
    true,
    'outgoing Tab #1 WasmBackendAdapter must be disposed once cold Tab #2 shared-buffer attaches',
  );
  assert.equal(
    diagAfter.disposedTabEngineCount,
    diagBefore.disposedTabEngineCount + 1,
    'disposedTabEngineCount must increment by 1 when outgoing mounted Tab #1 is freed',
  );
  assert.equal(hostEl.backend.getCellSnapshot(0, 0, 0).displayText, 'ColdTab2SharedBuffer');

  // LAN sharing of a tab in the background: its session holds the only copy when the host cannot reload the workbook.
  const settle = () => new Promise((r) => setTimeout(r, 60));
  const click = (id) => mockDocument.getElementById(id)._listeners.get('click').forEach((fn) => fn({}));
  const showTab = async (tabId) => {
    mockWindow.__RS_DESKTOP_ON_HOST_MESSAGE__({
      type: 'event',
      event: 'desktop-tabs-changed',
      payload: {
        activeTabId: tabId,
        tabs: [2, 3].map((id) => ({ tabId: id, title: `T${id}.xlsx`, formatBadge: 'XLSX', dirty: false })),
      },
    });
    for (const fn of webviewListeners.get('sharedbufferreceived')) {
      await fn({
        additionalData: JSON.stringify({ transferId: `tx-${tabId}`, tabId, byteLength: tab2Rswb.byteLength }),
        getBuffer: () => tab2Rswb.slice().buffer,
      });
    }
    await settle();
  };
  const liveTabs = () => [...mockWindow.__rsGetMultiTabDiagnostics().liveSessionTabIds].sort();
  for (lanReloadFails of [true, false]) {
    await showTab(2);
    click('btn-lan-start');
    await settle();
    await showTab(3);
    assert.deepEqual(liveTabs(), [2, 3]);
    click('btn-lan-stop');
    await settle();
    assert.deepEqual(liveTabs(), lanReloadFails ? [2, 3] : [3]);
  }
  hostEl.backend.dispose();
});

test('D6a & D2: Ctrl+; and Ctrl+Shift+; insert current date/time with Undo (grid & editor), and StandaloneLightBackend aggregates skip hidden rows', async () => {
  const { StandaloneLightBackend } = await import('../dist/index.js');
  const backend = new StandaloneLightBackend({ localeId: 'en-US' });
  backend.setCellInput(0, 0, 0, 'Brand');
  backend.setCellInput(0, 0, 1, 'Amount');
  backend.setCellInput(0, 1, 0, 'NIKE');
  backend.setCellInput(0, 1, 1, '100');
  backend.setCellInput(0, 2, 0, 'ADIDAS');
  backend.setCellInput(0, 2, 1, '250');
  backend.setCellInput(0, 3, 0, 'NIKE');
  backend.setCellInput(0, 3, 1, '400');

  // D2: Filtering Brand == 'NIKE' hides row 2 (ADIDAS=250) -> Status Bar aggregates must return count=2, sum=500!
  backend.setAutoFilterRange(0, { startRow: 0, startCol: 0, endRow: 3, endCol: 1 });
  backend.applyColumnFilter(0, 0, new Set(['NIKE']));
  const agg = backend.getSelectionAggregates(0, [{ startRow: 1, startCol: 1, endRow: 3, endCol: 1 }]);
  assert.equal(agg.count, 2);
  assert.equal(agg.numericCount, 2);
  assert.equal(agg.sum, 500);

  // D6a: Ctrl+; on selected cell C1 writes YYYY-MM-DD and is undoable in 1 step
  const mirror = createMockTextarea();
  const input = new SpreadsheetInputController({
    backend,
    textarea: mirror,
  });
  input.selectCell(0, 2);
  assert.equal(
    input.handleKeyDown({ key: ';', code: 'Semicolon', ctrlKey: true, shiftKey: false }),
    true,
  );
  const dateText = backend.getCellSnapshot(0, 0, 2).displayText;
  assert.match(dateText, /^\d{4}-\d{2}-\d{2}$/);
  assert.equal(backend.undo(), true);
  assert.equal(backend.getCellSnapshot(0, 0, 2).displayText, '');

  // Ctrl+Shift+; (browser emits key=':' with code='Semicolon', shiftKey=true) writes HH:MM
  assert.equal(
    input.handleKeyDown({ key: ':', code: 'Semicolon', ctrlKey: true, shiftKey: true }),
    true,
  );
  const timeText = backend.getCellSnapshot(0, 0, 2).displayText;
  assert.match(timeText, /^\d{2}:\d{2}$/);

  // Inside active editor (`F2`), Ctrl+; splices date into draft at caret without closing edit
  input.selectCell(0, 3);
  backend.setCellInput(0, 0, 3, 'Ngày: ');
  input.handleKeyDown({ key: 'F2' });
  assert.equal(input.isEditing, true);
  mirror.setSelectionRange(mirror.value.length, mirror.value.length);
  assert.equal(
    input.handleKeyDown({ key: ';', code: 'Semicolon', ctrlKey: true, shiftKey: false }),
    true,
  );
  assert.equal(input.isEditing, true);
  assert.match(mirror.value, /^Ngày: \d{4}-\d{2}-\d{2}$/);
  input.handleKeyDown({ key: 'Enter' });
  assert.match(backend.getCellSnapshot(0, 0, 3).displayText, /^Ngày: \d{4}-\d{2}-\d{2}$/);
});
