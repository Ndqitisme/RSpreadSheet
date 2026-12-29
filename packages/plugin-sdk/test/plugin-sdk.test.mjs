import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  PLUGIN_SDK_API_VERSION,
  PluginRegistry,
  PluginRegistryError,
  compareSemVer,
  parseSemVer,
  satisfiesSemVerRange,
} from '../dist/index.js';

function createMockCanvas() {
  const ops = [];
  let saveDepth = 0;
  return {
    ops,
    get saveDepth() {
      return saveDepth;
    },
    fillStyle: '#000000',
    strokeStyle: '#000000',
    lineWidth: 1,
    globalAlpha: 1,
    save() {
      saveDepth++;
      ops.push('save');
    },
    restore() {
      saveDepth--;
      ops.push('restore');
    },
    beginPath() {
      ops.push('beginPath');
    },
    closePath() {
      ops.push('closePath');
    },
    moveTo(x, y) {
      ops.push(`moveTo:${x},${y}`);
    },
    lineTo(x, y) {
      ops.push(`lineTo:${x},${y}`);
    },
    rect(x, y, w, h) {
      ops.push(`rect:${x},${y},${w},${h}`);
    },
    arc() {
      ops.push('arc');
    },
    fill() {
      ops.push('fill');
    },
    stroke() {
      ops.push('stroke');
    },
    fillRect(x, y, w, h) {
      ops.push(`fillRect:${x},${y},${w},${h}`);
    },
    strokeRect(x, y, w, h) {
      ops.push(`strokeRect:${x},${y},${w},${h}`);
    },
    clip() {
      ops.push('clip');
    },
  };
}

const sampleEvalCtx = {
  sheetId: 0,
  row: 2,
  col: 3,
  localeId: 'vi-VN',
};

const sampleLookCtx = {
  sheetId: 0,
  row: 1,
  col: 1,
  value: 75,
  formattedText: '75%',
  themeMode: 'light',
  isSelected: false,
  isActive: false,
};

const sampleUiCtx = {
  sheetId: 0,
  activeCell: { row: 0, col: 0 },
  selection: { startRow: 0, startCol: 0, endRow: 2, endCol: 2 },
  themeMode: 'light',
  localeId: 'vi-VN',
  executeCommand() {},
};

test('SemVer parsing, comparison, and range matching work accurately', () => {
  assert.deepEqual(parseSemVer('1.2.3'), { major: 1, minor: 2, patch: 3 });
  assert.deepEqual(parseSemVer('1.2.3-beta.1+build.42'), {
    major: 1,
    minor: 2,
    patch: 3,
    prerelease: 'beta.1',
    build: 'build.42',
  });
  assert.equal(parseSemVer('1.2'), null);
  assert.equal(parseSemVer('v1.0.0'), null);

  assert.equal(compareSemVer(parseSemVer('1.0.0-alpha.1'), parseSemVer('1.0.0')), -1);
  assert.equal(compareSemVer(parseSemVer('1.0.0-alpha.2'), parseSemVer('1.0.0-alpha.10')), -1);
  assert.equal(compareSemVer(parseSemVer('1.2.0'), parseSemVer('1.2.0')), 0);

  assert.equal(satisfiesSemVerRange('1.3.0', '^1.0.0'), true);
  assert.equal(satisfiesSemVerRange('2.0.0', '^1.0.0'), false);
  assert.equal(satisfiesSemVerRange('1.0.5', '~1.0.0'), true);
  assert.equal(satisfiesSemVerRange('1.1.0', '~1.0.0'), false);
  assert.equal(satisfiesSemVerRange('1.5.0', '>=1.0.0 <2.0.0'), true);
  assert.equal(satisfiesSemVerRange('2.0.0', '>=1.0.0 <2.0.0'), false);
  assert.equal(satisfiesSemVerRange('1.0.0', '*'), true);
  assert.equal(PLUGIN_SDK_API_VERSION, '1.0.0');
});

test('CustomFunctionPlugin: sync, async, Formula Bar autocomplete i18n, and error isolation', async () => {
  const errors = [];
  const registry = new PluginRegistry({
    getLocaleId: () => 'vi-VN',
    onError: (ev) => errors.push(ev),
  });

  let activated = false;
  let deactivated = false;

  const res = registry.register({
    id: 'bdt.erp-functions',
    name: 'BDT ERP Functions',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    activate(ctx) {
      activated = ctx.sdkApiVersion === '1.0.0' && ctx.getLocaleId() === 'vi-VN';
    },
    deactivate() {
      deactivated = true;
    },
    functions: [
      {
        name: 'double_val',
        category: 'Math',
        summary: 'Doubles a numeric input',
        syntax: 'DOUBLE_VAL(x)',
        parameters: [{ name: 'x', description: 'Number to double', type: 'number' }],
        i18n: {
          'vi-VN': {
            summary: 'Nhân đôi giá trị số',
            paramDescriptions: ['Số cần nhân đôi'],
          },
        },
        evaluate(args) {
          return Number(args[0]) * 2;
        },
      },
      {
        name: 'FETCH_RATE',
        category: 'Finance',
        summary: 'Fetches FX rate asynchronously',
        syntax: 'FETCH_RATE(pair)',
        parameters: [{ name: 'pair', description: 'Currency pair', type: 'string' }],
        isAsync: true,
        async evaluate(args) {
          return args[0] === 'USD/VND' ? 25450 : 1;
        },
      },
      {
        name: 'CRASH_FN',
        summary: 'Intentionally throws to test isolation',
        syntax: 'CRASH_FN()',
        parameters: [],
        evaluate() {
          throw new Error('simulated plugin boom');
        },
      },
    ],
  });

  assert.equal(res.ok, true);
  assert.equal(activated, true);

  // Case-insensitive lookup + localized Formula Bar autocomplete
  assert.ok(registry.getFunction('DOUBLE_VAL'));
  const suggestions = registry.listFunctionAutocomplete('DOU');
  assert.equal(suggestions.length, 1);
  assert.equal(suggestions[0].name, 'DOUBLE_VAL');
  assert.equal(suggestions[0].summary, 'Nhân đôi giá trị số');
  assert.equal(suggestions[0].parameters[0].description, 'Số cần nhân đôi');

  // Sync evaluation
  assert.deepEqual(registry.evaluateFunctionSync('double_val', [21], sampleEvalCtx), {
    ok: true,
    value: 42,
  });

  // Calling async function via sync path fails cleanly without throwing
  const asyncOnSync = registry.evaluateFunctionSync('FETCH_RATE', ['USD/VND'], sampleEvalCtx);
  assert.equal(asyncOnSync.ok, false);
  assert.equal(asyncOnSync.error, '#VALUE!');

  // Async evaluation
  assert.deepEqual(await registry.evaluateFunction('FETCH_RATE', ['USD/VND'], sampleEvalCtx), {
    ok: true,
    value: 25450,
  });

  // Throwing function is isolated into #VALUE! and logged to onError
  const crashed = registry.evaluateFunctionSync('CRASH_FN', [], sampleEvalCtx);
  assert.equal(crashed.ok, false);
  assert.equal(crashed.error, '#VALUE!');
  assert.match(crashed.message, /simulated plugin boom/);
  assert.equal(errors.length, 1);
  assert.equal(errors[0].pluginId, 'bdt.erp-functions');

  // Healthy functions still run after crash
  assert.deepEqual(registry.evaluateFunctionSync('DOUBLE_VAL', [5], sampleEvalCtx), {
    ok: true,
    value: 10,
  });

  // Clean unregister removes all functions and runs deactivate()
  assert.equal(registry.unregister('bdt.erp-functions'), true);
  assert.equal(deactivated, true);
  assert.equal(registry.getFunction('DOUBLE_VAL'), undefined);
  assert.equal(registry.listFunctionAutocomplete('').length, 0);
});

test('CellDecoratorPlugin: priority merging, textIndentLeft/hideText, and canvas error isolation', () => {
  const errors = [];
  const registry = new PluginRegistry({ onError: (ev) => errors.push(ev) });

  registry.register({
    id: 'deco.base-bar',
    name: 'Data Bar Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 10,
    getLook() {
      return {
        backColor: '#E3F3E9',
        addFontStyles: { bold: true },
        hasDecoration: true,
        textIndentLeft: 18,
      };
    },
    paintDecoration(canvas, rect) {
      canvas.fillStyle = '#1F7A48';
      canvas.fillRect(rect.x, rect.y, rect.width * 0.75, rect.height);
    },
  });

  // Faulty decorator between two healthy decorators
  registry.register({
    id: 'deco.crasher',
    name: 'Broken Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 15,
    getLook() {
      return { hasDecoration: true, hideText: false };
    },
    paintDecoration() {
      throw new Error('canvas paint explosion');
    },
  });

  registry.register({
    id: 'deco.icon-badge',
    name: 'Icon Badge Decorator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 20,
    getLook() {
      return {
        textColor: '#1F7A48',
        addFontStyles: { italic: true },
        hasDecoration: true,
        textIndentLeft: 22,
        hideText: true,
      };
    },
    paintDecoration(canvas, rect) {
      canvas.strokeRect(rect.x + 2, rect.y + 2, 14, 14);
    },
  });

  const merged = registry.resolveCellLook(sampleLookCtx);
  assert.ok(merged);
  assert.equal(merged.backColor, '#E3F3E9');
  assert.equal(merged.textColor, '#1F7A48');
  assert.deepEqual(merged.addFontStyles, { bold: true, italic: true });
  assert.equal(merged.textIndentLeft, 22);
  assert.equal(merged.hideText, true);
  assert.equal(merged.hasDecoration, true);

  const canvas = createMockCanvas();
  const rect = { x: 10, y: 20, width: 100, height: 30, dpr: 2 };
  registry.paintCellDecorations(canvas, rect, sampleLookCtx);

  // Canvas save/restore stack stayed balanced (0) even after deco.crasher threw!
  assert.equal(canvas.saveDepth, 0);
  // Both healthy decorators painted!
  assert.ok(canvas.ops.includes('fillRect:10,20,75,30'));
  assert.ok(canvas.ops.includes('strokeRect:12,22,14,14'));
  assert.equal(errors.length, 1);
  assert.equal(errors[0].pluginId, 'deco.crasher');
});

test('UiSlotPlugin, LocaleThemePlugin, and SyncAdapterPlugin register, execute, and unregister cleanly', async () => {
  const errors = [];
  const registry = new PluginRegistry({ onError: (ev) => errors.push(ev) });

  let toolbarRan = false;
  registry.register({
    id: 'ui.tools',
    name: 'Production Tools UI',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    toolbarItems: [
      {
        id: 'tb.export-erp',
        label: 'Xuất ERP',
        icon: 'upload',
        group: 'io',
        order: 10,
        onExecute() {
          toolbarRan = true;
        },
      },
      {
        id: 'tb.broken',
        label: 'Broken Action',
        group: 'io',
        order: 20,
        onExecute() {
          throw new Error('toolbar failure');
        },
      },
    ],
    contextMenuItems: [
      {
        id: 'cm.lock-range',
        label: 'Khóa vùng chọn',
        target: 'cell',
        onExecute() {},
      },
      {
        id: 'cm.hide-row',
        label: 'Ẩn dòng',
        target: 'row-header',
        onExecute() {},
      },
    ],
    sidePanels: [
      {
        id: 'panel.audit',
        title: 'Lịch sử chỉnh sửa',
        position: 'right',
        defaultWidthPx: 320,
        mount() {
          return () => {};
        },
      },
    ],
    statusBarWidgets: [
      {
        id: 'sb.sync',
        align: 'right',
        order: 1,
        render() {
          return { text: 'Đã đồng bộ LAN', tone: 'success', tabularNums: true };
        },
      },
      {
        id: 'sb.broken',
        align: 'right',
        order: 2,
        render() {
          throw new Error('status widget crash');
        },
      },
    ],
  });

  registry.register({
    id: 'locale.vi-custom',
    name: 'Vietnamese Accounting Pack',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'locale-theme',
    locales: [
      {
        id: 'vi-VN',
        displayName: 'Tiếng Việt (Kế toán)',
        decimalSeparator: ',',
        groupSeparator: '.',
        listSeparator: ';',
        currencySymbol: '₫',
        currencyPosition: 'suffix',
        dateOrder: 'dmy',
        dateSeparator: '/',
        customFormats: [
          { id: 'vnd', label: 'VND', formatCode: '#,##0 "₫"', category: 'currency' },
        ],
      },
    ],
    themes: [
      {
        id: 'warm-stone-high-contrast',
        displayName: 'Warm Stone High Contrast',
        baseMode: 'light',
        canvasTokens: { accentStrong: '#134FA1' },
      },
    ],
  });

  const sentDeltas = [];
  registry.register({
    id: 'sync.rsws-lan',
    name: 'LAN WebSocket Sync',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'sync-adapter',
    protocolId: 'rsws-lan',
    displayName: 'RSpreadsheet LAN WebSocket',
    createSession() {
      let state = 'disconnected';
      return {
        get state() {
          return state;
        },
        async connect() {
          state = 'connected';
        },
        async disconnect() {
          state = 'disconnected';
        },
        async sendDelta(delta) {
          sentDeltas.push(delta);
        },
        sendPresence() {},
        subscribe() {
          return () => {};
        },
      };
    },
  });

  assert.equal(await registry.executeToolbarItem('tb.export-erp', sampleUiCtx), true);
  assert.equal(toolbarRan, true);
  assert.equal(await registry.executeToolbarItem('tb.broken', sampleUiCtx), false);

  assert.equal(registry.getContextMenuItems('cell').length, 1);
  assert.equal(registry.getContextMenuItems('row-header').length, 1);
  assert.equal(registry.getSidePanels().length, 1);

  const widgets = registry.renderStatusBarWidgets(sampleUiCtx);
  assert.equal(widgets.length, 1);
  assert.equal(widgets[0].widgetId, 'sb.sync');
  assert.equal(errors.length, 2); // tb.broken + sb.broken

  assert.equal(registry.getLocale('vi-VN')?.currencySymbol, '₫');
  assert.equal(registry.getThemeOverride('warm-stone-high-contrast')?.baseMode, 'light');

  const session = registry.createSyncSession('rsws-lan', {
    endpointUrl: 'ws://127.0.0.1:8787',
    roomId: 'sheet-01',
    displayName: 'Nguyễn Quý',
  });
  assert.ok(session);
  await session.connect(new Uint8Array([1, 2, 3]));
  assert.equal(session.state, 'connected');
  await session.sendDelta(new Uint8Array([9, 8]));
  assert.equal(sentDeltas.length, 1);
  await session.disconnect();

  // Clear unregisters everything cleanly
  registry.clear();
  assert.equal(registry.list().length, 0);
  assert.equal(registry.getToolbarItems().length, 0);
  assert.equal(registry.getLocale('vi-VN'), undefined);
  assert.equal(registry.getSyncAdapter('rsws-lan'), undefined);
});

test('Conflict checks, SemVer enforcement, and atomic rollback on activate() / deactivate() errors', () => {
  const errors = [];
  const registry = new PluginRegistry({ onError: (ev) => errors.push(ev) });

  // Invalid manifest / SemVer rejected cleanly
  assert.throws(
    () =>
      registry.register({
        id: 'bad id with spaces',
        name: 'Bad',
        version: '1.0.0',
        apiVersion: '^1.0.0',
        kind: 'ui-slot',
      }),
    (err) => err instanceof PluginRegistryError && err.code === 'INVALID_MANIFEST',
  );

  assert.throws(
    () =>
      registry.register({
        id: 'future.plugin',
        name: 'Future Plugin',
        version: '1.0.0',
        apiVersion: '^2.0.0',
        kind: 'ui-slot',
      }),
    (err) => err instanceof PluginRegistryError && err.code === 'INCOMPATIBLE_API',
  );

  // Failing activate() must roll back all contributions atomically
  const failedAct = registry.register({
    id: 'bad.activate',
    name: 'Broken Activator',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    activate() {
      throw new Error('init exploded');
    },
    functions: [
      {
        name: 'ORPHAN_FN',
        summary: 'Should not remain registered',
        syntax: 'ORPHAN_FN()',
        parameters: [],
        evaluate: () => 1,
      },
    ],
  });
  assert.equal(failedAct.ok, false);
  assert.equal(failedAct.error?.code, 'ACTIVATION_FAILED');
  assert.equal(registry.has('bad.activate'), false);
  assert.equal(registry.getFunction('ORPHAN_FN'), undefined);

  // Register valid function plugin, then verify conflict check is atomic
  registry.register({
    id: 'fn.owner',
    name: 'Owner',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    deactivate() {
      throw new Error('deactivate exploded');
    },
    functions: [
      {
        name: 'SHARED_NAME',
        summary: 'Owned fn',
        syntax: 'SHARED_NAME()',
        parameters: [],
        evaluate: () => 'ok',
      },
    ],
  });

  assert.throws(
    () =>
      registry.register({
        id: 'fn.challenger',
        name: 'Challenger',
        version: '1.0.0',
        apiVersion: '^1.0.0',
        kind: 'custom-function',
        functions: [
          {
            name: 'UNIQUE_FIRST',
            summary: 'Should not leak on conflict',
            syntax: 'UNIQUE_FIRST()',
            parameters: [],
            evaluate: () => 1,
          },
          {
            name: 'shared_name',
            summary: 'Case-insensitive conflict',
            syntax: 'shared_name()',
            parameters: [],
            evaluate: () => 2,
          },
        ],
      }),
    (err) => err instanceof PluginRegistryError && err.code === 'CONFLICT',
  );
  assert.equal(registry.has('fn.challenger'), false);
  assert.equal(registry.getFunction('UNIQUE_FIRST'), undefined);

  // Even when deactivate() throws, unregister() still cleans up completely
  assert.equal(registry.unregister('fn.owner'), true);
  assert.equal(registry.has('fn.owner'), false);
  assert.equal(registry.getFunction('SHARED_NAME'), undefined);
  assert.ok(errors.some((e) => e.code === 'DEACTIVATION_FAILED' && e.pluginId === 'fn.owner'));
});

test('Async function rejection, throwing getLook(), and throwing event listeners are all isolated', async () => {
  const errors = [];
  const registry = new PluginRegistry({ onError: (ev) => errors.push(ev) });

  let secondListenerCalled = false;
  registry.on('registered', () => {
    throw new Error('listener boom');
  });
  registry.on('registered', () => {
    secondListenerCalled = true;
  });

  registry.register({
    id: 'async.rejector',
    name: 'Async Rejector',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      {
        name: 'FAIL_ASYNC',
        summary: 'Rejects asynchronously',
        syntax: 'FAIL_ASYNC()',
        parameters: [],
        isAsync: true,
        async evaluate() {
          throw new Error('upstream timeout');
        },
      },
    ],
  });
  assert.equal(secondListenerCalled, true);

  const asyncRes = await registry.evaluateFunction('FAIL_ASYNC', [], sampleEvalCtx);
  assert.equal(asyncRes.ok, false);
  assert.equal(asyncRes.error, '#VALUE!');
  assert.match(asyncRes.message, /upstream timeout/);

  registry.register({
    id: 'deco.bad-look',
    name: 'Bad Look',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 1,
    getLook() {
      throw new Error('getLook boom');
    },
  });
  registry.register({
    id: 'deco.good-look',
    name: 'Good Look',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 2,
    getLook() {
      return { backColor: '#EAF3FE', textIndentLeft: 12 };
    },
  });

  const look = registry.resolveCellLook(sampleLookCtx);
  assert.deepEqual(look, { backColor: '#EAF3FE', textIndentLeft: 12 });
  assert.ok(errors.some((e) => e.pluginId === 'deco.bad-look' && e.hook === 'cell-decorator:getLook'));
});

test('Regression #1: trimmed slot IDs prevent permanent leaks across all 6 slot maps and sync adapters', async () => {
  const registry = new PluginRegistry();
  let executedToolbar = false;
  let executedContext = false;

  registry.register({
    id: 'ui.padded',
    name: 'Padded UI Slots',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    toolbarItems: [
      {
        id: '  btn-1  ',
        label: 'Btn 1',
        group: 'g',
        onExecute() {
          executedToolbar = true;
        },
      },
    ],
    contextMenuItems: [
      {
        id: '  cm-1  ',
        label: 'CM 1',
        target: 'cell',
        onExecute() {
          executedContext = true;
        },
      },
    ],
    sidePanels: [
      {
        id: '  panel-1  ',
        title: 'Panel 1',
        position: 'right',
        mount() {
          return () => {};
        },
      },
    ],
    statusBarWidgets: [
      {
        id: '  sb-1  ',
        align: 'left',
        render() {
          return { text: 'OK' };
        },
      },
    ],
  });

  registry.register({
    id: 'lt.padded',
    name: 'Padded Locale Theme',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'locale-theme',
    locales: [
      {
        id: '  vi-VN  ',
        displayName: 'VN',
        decimalSeparator: ',',
        groupSeparator: '.',
        listSeparator: ';',
        currencySymbol: '₫',
        currencyPosition: 'suffix',
        dateOrder: 'dmy',
        dateSeparator: '/',
      },
    ],
    themes: [
      {
        id: '  warm-stone-alt  ',
        displayName: 'Alt',
        baseMode: 'light',
      },
    ],
  });

  registry.register({
    id: 'sync.padded',
    name: 'Padded Sync',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'sync-adapter',
    protocolId: '  ws-lan  ',
    displayName: 'WS LAN',
    createSession() {
      return {
        state: 'disconnected',
        async connect() {},
        async disconnect() {},
        async sendDelta() {},
        sendPresence() {},
        subscribe() {
          return () => {};
        },
      };
    },
  });

  // Lookup & execution work with normalized trimmed IDs
  assert.equal(await registry.executeToolbarItem('btn-1', sampleUiCtx), true);
  assert.equal(executedToolbar, true);
  assert.equal(await registry.executeContextMenuItem('cm-1', sampleUiCtx), true);
  assert.equal(executedContext, true);
  const renderedWidgets = registry.renderStatusBarWidgets(sampleUiCtx);
  assert.equal(renderedWidgets.length, 1);
  assert.equal(renderedWidgets[0].widgetId, 'sb-1');
  assert.ok(registry.getLocale('vi-VN'));
  assert.ok(registry.getThemeOverride('warm-stone-alt'));
  assert.ok(registry.getSyncAdapter('ws-lan'));
  assert.ok(registry.getSyncAdapter('  ws-lan  '));

  // Conflict detection blocks a second plugin claiming the same trimmed slot ID
  assert.throws(
    () =>
      registry.register({
        id: 'ui.conflict',
        name: 'Conflict UI',
        version: '1.0.0',
        apiVersion: '^1.0.0',
        kind: 'ui-slot',
        toolbarItems: [{ id: 'btn-1', label: 'Dup', group: 'g', onExecute() {} }],
      }),
    (err) => err instanceof PluginRegistryError && err.code === 'CONFLICT',
  );

  // Unregister cleans up every single slot without leaking
  assert.equal(registry.unregister('ui.padded'), true);
  assert.equal(registry.unregister('lt.padded'), true);
  assert.equal(registry.unregister('sync.padded'), true);
  assert.equal(registry.getToolbarItems().length, 0);
  assert.equal(registry.getContextMenuItems().length, 0);
  assert.equal(registry.getSidePanels().length, 0);
  assert.equal(registry.getStatusBarWidgets().length, 0);
  assert.equal(registry.listLocales().length, 0);
  assert.equal(registry.listThemeOverrides().length, 0);
  assert.equal(registry.listSyncAdapters().length, 0);

  // Rollback after activate() throw also cleans padded slot IDs
  const failed = registry.register({
    id: 'ui.fail-act',
    name: 'Fail Act',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    toolbarItems: [{ id: '  ghost-btn  ', label: 'Ghost', group: 'g', onExecute() {} }],
    activate() {
      throw new Error('boom');
    },
  });
  assert.equal(failed.ok, false);
  assert.equal(registry.getToolbarItems().length, 0);
});

test('Regression #2: async activate()/deactivate()/sync-fn reject cleanly without UnhandledPromiseRejection', async () => {
  const unhandled = [];
  const onUnhandled = (reason) => unhandled.push(reason);
  process.on('unhandledRejection', onUnhandled);

  try {
    const errors = [];
    const registeredEvents = [];
    const registry = new PluginRegistry({ onError: (ev) => errors.push(ev) });
    registry.on('registered', (summary) => registeredEvents.push(summary));

    // Immediate async throw in activate()
    const res1 = registry.register({
      id: 'async.bad-act-1',
      name: 'Async Bad Activate 1',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'custom-function',
      async activate() {
        throw new Error('async activate boom');
      },
      functions: [
        {
          name: 'LEAKED_ASYNC_FN',
          summary: 'Must be rolled back',
          syntax: 'LEAKED_ASYNC_FN()',
          parameters: [],
          evaluate: () => 1,
        },
      ],
    });
    assert.equal(res1.ok, false);
    assert.equal(res1.error?.code, 'ACTIVATION_FAILED');
    assert.equal(registry.has('async.bad-act-1'), false);
    assert.equal(registry.getFunction('LEAKED_ASYNC_FN'), undefined);
    assert.equal(registeredEvents.length, 0);

    // Delayed async throw in activate()
    const res2 = registry.register({
      id: 'async.bad-act-2',
      name: 'Async Bad Activate 2',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'ui-slot',
      async activate() {
        await Promise.resolve();
        throw new Error('delayed async activate boom');
      },
    });
    assert.equal(res2.ok, false);
    assert.equal(res2.error?.code, 'ACTIVATION_FAILED');
    assert.equal(registry.has('async.bad-act-2'), false);

    // Async reject in deactivate() is recorded and never unhandled
    registry.register({
      id: 'async.bad-deact',
      name: 'Async Bad Deactivate',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'custom-function',
      async deactivate() {
        throw new Error('async deactivate boom');
      },
      functions: [
        {
          name: 'UNFLAGGED_ASYNC',
          summary: 'Accidental async fn',
          syntax: 'UNFLAGGED_ASYNC()',
          parameters: [],
          async evaluate() {
            throw new Error('unflagged async reject');
          },
        },
      ],
    });

    // Calling unflagged async function synchronously returns #VALUE! without unhandled rejection
    const syncRes = registry.evaluateFunctionSync('UNFLAGGED_ASYNC', [], sampleEvalCtx);
    assert.equal(syncRes.ok, false);
    assert.equal(syncRes.error, '#VALUE!');

    assert.equal(registry.unregister('async.bad-deact'), true);

    // Flush microtasks and a timer tick to catch any delayed UnhandledPromiseRejection
    await new Promise((resolve) => setTimeout(resolve, 15));

    assert.equal(unhandled.length, 0, `Unexpected UnhandledPromiseRejection: ${String(unhandled[0])}`);
    assert.ok(
      errors.some((e) => e.pluginId === 'async.bad-deact' && e.code === 'DEACTIVATION_FAILED'),
    );
  } finally {
    process.off('unhandledRejection', onUnhandled);
  }
});

test('Regression #3: mid-iteration unregister() does not skip decorators, status bar widgets, or event listeners', () => {
  const registry = new PluginRegistry();
  const lookOrder = [];

  registry.register({
    id: 'deco.d1',
    name: 'D1',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 1,
    getLook() {
      lookOrder.push('d1');
      registry.unregister('deco.d1');
      return { backColor: '#111111' };
    },
  });
  registry.register({
    id: 'deco.d2',
    name: 'D2',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 2,
    getLook() {
      lookOrder.push('d2');
      return { textColor: '#222222' };
    },
  });
  registry.register({
    id: 'deco.d3',
    name: 'D3',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 3,
    getLook() {
      lookOrder.push('d3');
      return { addFontStyles: { bold: true } };
    },
  });

  const merged = registry.resolveCellLook(sampleLookCtx);
  assert.deepEqual(lookOrder, ['d1', 'd2', 'd3']);
  assert.equal(merged?.backColor, '#111111');
  assert.equal(merged?.textColor, '#222222');
  assert.equal(registry.has('deco.d1'), false);

  // Also test paintCellDecorations mid-iteration unregister
  registry.clear();
  const paintOrder = [];
  registry.register({
    id: 'paint.p1',
    name: 'P1',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 1,
    getLook: () => ({ hasDecoration: true }),
    paintDecoration() {
      paintOrder.push('p1');
      registry.unregister('paint.p1');
    },
  });
  registry.register({
    id: 'paint.p2',
    name: 'P2',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 2,
    getLook: () => ({ hasDecoration: true }),
    paintDecoration() {
      paintOrder.push('p2');
    },
  });
  registry.register({
    id: 'paint.p3',
    name: 'P3',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'cell-decorator',
    priority: 3,
    getLook: () => ({ hasDecoration: true }),
    paintDecoration() {
      paintOrder.push('p3');
    },
  });
  registry.paintCellDecorations(
    createMockCanvas(),
    { x: 0, y: 0, width: 50, height: 20, dpr: 1 },
    sampleLookCtx,
  );
  assert.deepEqual(paintOrder, ['p1', 'p2', 'p3']);

  // Also test statusBarWidgets mid-iteration unregister
  const widgetOrder = [];
  registry.register({
    id: 'sb.w1',
    name: 'W1',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    statusBarWidgets: [
      {
        id: 'w1',
        align: 'left',
        order: 1,
        render() {
          widgetOrder.push('w1');
          registry.unregister('sb.w1');
          return { text: 'W1' };
        },
      },
    ],
  });
  registry.register({
    id: 'sb.w2',
    name: 'W2',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    statusBarWidgets: [
      {
        id: 'w2',
        align: 'left',
        order: 2,
        render() {
          widgetOrder.push('w2');
          return { text: 'W2' };
        },
      },
    ],
  });
  registry.renderStatusBarWidgets(sampleUiCtx);
  assert.deepEqual(widgetOrder, ['w1', 'w2']);

  // Also test event listener snapshot isolation
  const listenerCalls = [];
  const off1 = registry.on('registered', () => {
    listenerCalls.push('l1');
    off1();
    registry.on('registered', () => listenerCalls.push('l3-late'));
  });
  registry.on('registered', () => {
    listenerCalls.push('l2');
  });
  registry.register({
    id: 'ev.probe',
    name: 'Probe',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
  });
  assert.deepEqual(listenerCalls, ['l1', 'l2']);
});

test('Regression #4: SemVer rejects breaking upper-bound prereleases and leading-zero numeric prereleases', () => {
  // Breaking prereleases at upper bounds MUST NOT match
  assert.equal(satisfiesSemVerRange('2.0.0-alpha.1', '^1.0.0'), false);
  assert.equal(satisfiesSemVerRange('1.1.0-alpha.1', '~1.0.0'), false);
  assert.equal(satisfiesSemVerRange('0.0.2-alpha.1', '^0.0.1'), false);
  assert.equal(satisfiesSemVerRange('0.2.0-alpha.1', '^0.1.0'), false);
  assert.equal(satisfiesSemVerRange('2.0.0-alpha.1', '>=1.0.0 <2.0.0'), false);
  assert.equal(satisfiesSemVerRange('1.2.0-alpha.1', '^1.0.0'), false);
  assert.equal(satisfiesSemVerRange('1.0.0-alpha.1', '*'), false);

  // Explicit prerelease opt-in on matching [major, minor, patch] tuple works
  assert.equal(satisfiesSemVerRange('1.0.0-alpha.2', '^1.0.0-alpha.1'), true);
  assert.equal(satisfiesSemVerRange('1.0.0', '^1.0.0-alpha.1'), true);
  assert.equal(satisfiesSemVerRange('2.0.0-alpha.1', '^1.0.0-alpha.1'), false);
  assert.equal(satisfiesSemVerRange('1.1.0-alpha.1', '^1.0.0-alpha.1'), false);

  // Leading-zero numeric prerelease identifiers MUST be rejected per SemVer 2.0.0
  assert.equal(parseSemVer('1.0.0-01'), null);
  assert.equal(parseSemVer('1.0.0-alpha.01'), null);
  assert.equal(parseSemVer('1.0.0-00'), null);

  // Valid zero, alphanumeric prerelease, and numeric build metadata remain accepted
  assert.deepEqual(parseSemVer('1.0.0-0'), { major: 1, minor: 0, patch: 0, prerelease: '0' });
  assert.deepEqual(parseSemVer('1.0.0-0a'), { major: 1, minor: 0, patch: 0, prerelease: '0a' });
  assert.deepEqual(parseSemVer('1.0.0+001'), { major: 1, minor: 0, patch: 0, build: '001' });
});

test('Regression #8: malformed manifests throw PluginRegistryError(INVALID_MANIFEST) instead of raw TypeError', () => {
  const registry = new PluginRegistry();
  const assertInvalid = (plugin, label) => {
    assert.throws(
      () => registry.register(plugin),
      (err) => err instanceof PluginRegistryError && err.code === 'INVALID_MANIFEST',
      `Expected INVALID_MANIFEST for ${label}`,
    );
  };

  assertInvalid(null, 'null plugin');
  assertInvalid(
    {
      id: 'fn.missing-arr',
      name: 'No Functions Array',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'custom-function',
    },
    'missing functions array',
  );
  assertInvalid(
    {
      id: 'fn.missing-eval',
      name: 'No Evaluate',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'custom-function',
      functions: [{ name: 'NO_EVAL', summary: 's', syntax: 'NO_EVAL()', parameters: [] }],
    },
    'missing fn.evaluate',
  );
  assertInvalid(
    {
      id: 'fn.missing-params',
      name: 'No Params',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'custom-function',
      functions: [{ name: 'NO_PARAMS', summary: 's', syntax: 'NO_PARAMS()', evaluate: () => 1 }],
    },
    'missing fn.parameters array',
  );
  assertInvalid(
    {
      id: 'sync.missing-session',
      name: 'No CreateSession',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'sync-adapter',
      protocolId: 'proto-x',
      displayName: 'Proto X',
    },
    'missing sync createSession',
  );
  assertInvalid(
    {
      id: 'ui.bad-toolbar',
      name: 'Bad Toolbar',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'ui-slot',
      toolbarItems: [{ id: 'tb1', label: 'TB', group: 'g' }],
    },
    'missing toolbar onExecute',
  );
  assertInvalid(
    {
      id: 'ui.bad-panel',
      name: 'Bad Panel',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'ui-slot',
      sidePanels: [{ id: 'p1', title: 'P', position: 'left' }],
    },
    'missing sidePanel mount',
  );
  assertInvalid(
    {
      id: 'ui.bad-sb',
      name: 'Bad StatusBar',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'ui-slot',
      statusBarWidgets: [{ id: 'w1', align: 'left' }],
    },
    'missing statusBar render',
  );
  assertInvalid(
    {
      id: 'deco.bad-priority',
      name: 'Bad Priority',
      version: '1.0.0',
      apiVersion: '^1.0.0',
      kind: 'cell-decorator',
      priority: Number.NaN,
      getLook: () => null,
    },
    'non-finite decorator priority',
  );

  // Prototype-safe i18n lookup in listFunctionAutocomplete
  registry.register({
    id: 'fn.i18n-proto',
    name: 'I18n Proto',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      {
        name: 'PROTO_TEST',
        summary: 'Default summary',
        syntax: 'PROTO_TEST()',
        parameters: [],
        i18n: { 'vi-VN': { summary: 'Tóm tắt' } },
        evaluate: () => 1,
      },
    ],
  });
  const list = registry.listFunctionAutocomplete('PROTO', 'toString');
  assert.equal(list.length, 1);
  assert.equal(list[0].summary, 'Default summary');
});

test('Regression #7: @rspreadsheet/plugin-sdk includes LICENSE files and excludes broken .map files', () => {
  const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
  const pkgJson = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
  assert.ok(pkgJson.files.includes('LICENSE-MIT'));
  assert.ok(pkgJson.files.includes('LICENSE-APACHE'));
  assert.equal(fs.existsSync(path.join(pkgRoot, 'LICENSE-MIT')), true);
  assert.equal(fs.existsSync(path.join(pkgRoot, 'LICENSE-APACHE')), true);

  const distFiles = fs.readdirSync(path.join(pkgRoot, 'dist'));
  assert.equal(
    distFiles.filter((f) => f.endsWith('.map')).length,
    0,
    'Published dist/ must not contain broken .map files',
  );
});

test('Phase 4 Part D2: zh-CN i18n autocomplete lookup (exact, case-insensitive, base-lang fallback) & locale registry', () => {
  const registry = new PluginRegistry({ getLocaleId: () => 'zh-CN' });
  registry.register({
    id: 'acme.zh-fn',
    name: 'Chinese Custom Functions',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    functions: [
      {
        name: 'CN_TAX',
        category: 'Finance',
        summary: 'Calculates tax',
        syntax: 'CN_TAX(amount)',
        parameters: [{ name: 'amount', description: 'Taxable amount', type: 'number' }],
        i18n: {
          'vi-VN': { summary: 'Tính thuế', paramDescriptions: ['Số tiền tính thuế'] },
          'zh-CN': { summary: '计算税额', paramDescriptions: ['应税金额'] },
        },
        evaluate: (args) => Number(args[0] ?? 0) * 0.13,
      },
      {
        name: 'CN_DISC',
        summary: 'Discount rate',
        syntax: 'CN_DISC(v)',
        parameters: [{ name: 'v', description: 'Value', type: 'number' }],
        i18n: {
          zh: { summary: '按中文回退计算折扣' },
        },
        evaluate: (args) => Number(args[0] ?? 0) * 0.9,
      },
    ],
  });
  registry.register({
    id: 'locale.zh-cn',
    name: 'Simplified Chinese Pack',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'locale-theme',
    locales: [
      {
        id: 'zh-CN',
        displayName: '简体中文',
        decimalSeparator: '.',
        groupSeparator: ',',
        listSeparator: ',',
        currencySymbol: '¥',
        currencyPosition: 'prefix',
        dateOrder: 'ymd',
        dateSeparator: '/',
      },
    ],
  });

  const exact = registry.listFunctionAutocomplete('CN_TAX', 'zh-CN');
  assert.equal(exact[0].summary, '计算税额');
  assert.equal(exact[0].parameters[0].description, '应税金额');

  const ci = registry.listFunctionAutocomplete('CN_TAX', 'zh-cn');
  assert.equal(ci[0].summary, '计算税额');

  const baseFallback = registry.listFunctionAutocomplete('CN_DISC', 'zh-CN');
  assert.equal(baseFallback[0].summary, '按中文回退计算折扣');

  assert.equal(registry.getLocale('zh-CN')?.currencySymbol, '¥');
  assert.equal(registry.getLocale('zh-cn')?.currencySymbol, '¥');

  // Default host context locale without explicit getLocaleId stays vi-VN
  let defaultHostLocale = '';
  const defaultReg = new PluginRegistry();
  defaultReg.register({
    id: 'acme.default-loc',
    name: 'Default Locale Probe',
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'ui-slot',
    activate(ctx) {
      defaultHostLocale = ctx.getLocaleId();
    },
  });
  assert.equal(defaultHostLocale, 'vi-VN');
});

