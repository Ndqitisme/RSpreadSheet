/**
 * @rspreadsheet/react — Comprehensive Unit & Integration Test Suite (`node --test`)
 *
 * Covers:
 * 1. Pure Node SSR (`renderToStaticMarkup` with zero DOM globals) for `<RSpreadsheet />` & all 3 hooks
 * 2. Client mount & prop synchronization (`theme`, `mode`, `locale`, `compactToolbar`, `readOnly`, `className`, `style`, `backend`)
 * 3. `data` prop reference deduplication (`Uint8Array` & `ArrayBuffer`), async race guard & error boundary
 * 4. React `<StrictMode>` double-mount (`mount -> unmount -> remount`) cleanup for plugins, backend proxy, listeners & collab
 * 5. All 10 imperative `RSpreadsheetHandle` methods & `useRSpreadsheet()` `{ ref, api }`
 * 6. Event forwarding (`onCellChange`, `onSelectionChange`, `onSheetChange`, `onCollabStateChange`, `onPresenceChange`, `onError`, `onReady`) + CustomEvent bridge
 * 7. Incremental plugin reconciliation, error isolation & preservation of imperatively registered plugins
 * 8. Collaboration (`SyncAdapterPlugin` + `LanCollabOptions` via `@rspreadsheet/collab` `LanCollabClient` + RSWS v1 mock socket)
 * 9. Reactive hooks `useSheetSelection(ref)` & `useSheetCollabStatus(ref)` (conditional mount & plain `useRef`)
 *
 * Licensed under MIT OR Apache-2.0.
 */

import test, { describe, before, after } from 'node:test';
import assert from 'node:assert/strict';

import React, { StrictMode, act, createElement, useRef } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

import { StandaloneLightBackend } from '@rspreadsheet/core';
import {
  RswsFrameType,
  createLanCollabPlugin,
  decodeRswsFrame,
  encodeRswsFrame,
} from '@rspreadsheet/collab';

import {
  RSpreadsheet,
  useRSpreadsheet,
  useSheetCollabStatus,
  useSheetSelection,
} from '../dist/index.js';
import { installMockDom } from './dom-harness.mjs';

/* ============================================================================
 * 1. Pure Node SSR Tests (MUST execute while `window` & `HTMLElement` are absent)
 * ============================================================================ */

describe('SSR compatibility (pure Node without window/HTMLElement)', () => {
  test('renders <RSpreadsheet /> with renderToStaticMarkup without DOM globals', () => {
    assert.equal(typeof globalThis.window, 'undefined');
    assert.equal(typeof globalThis.document, 'undefined');
    assert.equal(typeof globalThis.HTMLElement, 'undefined');

    const html = renderToStaticMarkup(
      createElement(RSpreadsheet, {
        theme: 'dark',
        mode: 'table',
        locale: 'vi-VN',
        compactToolbar: true,
        readOnly: true,
        className: 'erp-grid',
        style: { height: '540px', width: '100%' },
      }),
    );

    assert.match(html, /^<r-spreadsheet\b/);
    assert.match(html, /\bclass="erp-grid"/);
    assert.match(html, /\btheme="dark"/);
    assert.match(html, /\bmode="table"/);
    assert.match(html, /\blocale="vi-VN"/);
    assert.match(html, /\bcompact-toolbar=""/);
    assert.match(html, /\breadonly=""/);
    assert.match(html, /\bstyle="height:540px;width:100%"/);
    assert.match(html, /<\/r-spreadsheet>$/);
  });

  test('omits optional boolean attributes when false or undefined during SSR', () => {
    const html = renderToStaticMarkup(
      createElement(RSpreadsheet, {
        theme: 'light',
        compactToolbar: false,
        readOnly: false,
      }),
    );

    assert.equal(html, '<r-spreadsheet theme="light"></r-spreadsheet>');
  });

  test('renders viewer boolean attribute, mode="viewer", and locale="zh-CN" cleanly during SSR', () => {
    const htmlViewerBool = renderToStaticMarkup(
      createElement(RSpreadsheet, {
        viewer: true,
        locale: 'zh-CN',
      }),
    );
    assert.match(htmlViewerBool, /\bviewer=""/);
    assert.match(htmlViewerBool, /\blocale="zh-CN"/);

    const htmlViewerMode = renderToStaticMarkup(
      createElement(RSpreadsheet, {
        mode: 'viewer',
        locale: 'zh-CN',
      }),
    );
    assert.match(htmlViewerMode, /\bmode="viewer"/);
    assert.match(htmlViewerMode, /\blocale="zh-CN"/);
    assert.doesNotMatch(htmlViewerMode, /\bviewer=""/);
  });

  test('hooks (useRSpreadsheet, useSheetSelection, useSheetCollabStatus) are 100% SSR-safe', async () => {
    let captured;

    function SsrApp() {
      const { ref, api } = useRSpreadsheet();
      const selection = useSheetSelection(ref);
      const collab = useSheetCollabStatus(ref);
      captured = { api, selection, collab };
      return createElement(
        'section',
        null,
        createElement('span', { 'data-state': collab.state }, selection.addressLabel || 'none'),
        createElement(RSpreadsheet, { ref, locale: 'vi-VN' }),
      );
    }

    const html = renderToStaticMarkup(createElement(SsrApp));
    assert.match(html, /data-state="disconnected"/);
    assert.match(html, /<r-spreadsheet locale="vi-VN"><\/r-spreadsheet>/);

    assert.equal(captured.selection.activeCell, null);
    assert.equal(captured.selection.primaryRange, null);
    assert.equal(captured.collab.state, 'disconnected');
    assert.equal(captured.collab.isConnected, false);
    assert.deepEqual(captured.collab.peers, []);
    assert.equal(captured.api.getElement(), null);
    assert.equal(captured.api.getRegistry(), null);
    assert.equal(captured.api.undo(), false);
    assert.equal(captured.api.redo(), false);
    await assert.rejects(() => captured.api.saveXlsx(), /not mounted/i);
    await assert.rejects(() => captured.api.saveCsv(), /not mounted/i);
    await assert.rejects(() => captured.api.loadBytes(new Uint8Array([1, 2])), /not mounted/i);
  });
});

/* ============================================================================
 * Helpers for Client-Side React 18 `createRoot` Tests
 * ============================================================================ */

async function flushMicrotasks(ticks = 4) {
  for (let i = 0; i < ticks; i++) {
    await Promise.resolve();
  }
}

function makeFunctionPlugin(id, fnName, onActivate, onDeactivate) {
  return {
    id,
    name: `Plugin ${id}`,
    version: '1.0.0',
    apiVersion: '^1.0.0',
    kind: 'custom-function',
    activate(ctx) {
      onActivate?.(ctx);
    },
    deactivate() {
      onDeactivate?.();
    },
    functions: [
      {
        name: fnName,
        summary: `Custom ${fnName}`,
        syntax: `${fnName}(x)`,
        parameters: [{ name: 'x', description: 'input', type: 'number' }],
        evaluate(args) {
          return Number(args[0] ?? 0) * 2;
        },
      },
    ],
  };
}

function createMockRswsWebSocketFactory({ onClientHello, peers = [] } = {}) {
  const sockets = [];
  const factory = (url) => {
    const ws = {
      url,
      readyState: 0,
      binaryType: 'arraybuffer',
      onopen: null,
      onmessage: null,
      onerror: null,
      onclose: null,
      sentFrames: [],
      closeCalls: 0,
      send(data) {
        const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
        const frame = decodeRswsFrame(bytes);
        ws.sentFrames.push(frame);
        if (frame.type === RswsFrameType.ClientHello) {
          onClientHello?.(frame, ws);
          queueMicrotask(() => {
            if (ws.readyState !== 1) return;
            const welcome = encodeRswsFrame({
              type: RswsFrameType.ServerWelcome,
              assignedPeerId: 7,
              colorSlot: 2,
              missingDelta: new Uint8Array(0),
              activePeers: peers,
            });
            ws.onmessage?.({ data: welcome });
          });
        }
      },
      close(code = 1000, reason = '') {
        ws.closeCalls += 1;
        ws.readyState = 3;
        ws.onclose?.({ code, reason, wasClean: true });
      },
    };
    sockets.push(ws);
    queueMicrotask(() => {
      if (ws.readyState === 0) {
        ws.readyState = 1;
        ws.onopen?.({});
      }
    });
    return ws;
  };
  return { factory, sockets };
}

/* ============================================================================
 * 2. Client-Side Component, StrictMode, Ref Handle, Plugins, Collab & Hooks Tests
 * ============================================================================ */

describe('Client-side <RSpreadsheet /> & hooks', () => {
  let dom;
  let createRoot;

  before(async () => {
    dom = installMockDom();
    ({ createRoot } = await import('react-dom/client'));
  });

  after(() => {
    dom.cleanup();
  });

  async function mount(element) {
    const container = dom.createContainer();
    const root = createRoot(container);
    await act(async () => {
      root.render(element);
    });
    return {
      container,
      async rerender(nextElement) {
        await act(async () => {
          root.render(nextElement);
        });
      },
      async unmount() {
        await act(async () => {
          root.unmount();
        });
      },
    };
  }

  test('synchronizes declarative props and preserves imperative setTheme across unrelated re-renders', async () => {
    const handleRef = { current: null };
    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        theme: 'light',
        mode: 'sheet',
        locale: 'vi-VN',
        compactToolbar: false,
        readOnly: false,
        className: 'grid-a',
      }),
    );

    const el = handleRef.current.getElement();
    assert.ok(el);
    assert.equal(el.getAttribute('theme'), 'light');
    assert.equal(el.controller.themePreference, 'light');
    assert.equal(el.controller.mode, 'sheet');
    assert.equal(el.controller.locale, 'vi-VN');
    assert.equal(el.hasAttribute('compact-toolbar'), false);
    assert.equal(el.hasAttribute('readonly'), false);
    assert.equal(el.getAttribute('class'), 'grid-a');

    // Imperative theme override must NOT be clobbered when only `locale` changes!
    handleRef.current.setTheme('dark');
    assert.equal(el.getAttribute('theme'), 'dark');
    assert.equal(el.controller.themePreference, 'dark');

    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        theme: 'light',
        mode: 'table',
        locale: 'en-US',
        compactToolbar: true,
        readOnly: true,
        className: 'grid-b',
      }),
    );

    assert.equal(el.getAttribute('theme'), 'dark');
    assert.equal(el.controller.mode, 'table');
    assert.equal(el.controller.locale, 'en-US');
    assert.equal(el.hasAttribute('compact-toolbar'), true);
    assert.equal(el.hasAttribute('readonly'), true);
    assert.equal(el.getAttribute('class'), 'grid-b');

    // Explicit `theme` prop change updates theme cleanly.
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        theme: 'auto',
        mode: 'table',
        locale: 'en-US',
        compactToolbar: false,
        readOnly: false,
      }),
    );
    assert.equal(el.getAttribute('theme'), 'auto');
    assert.equal(el.controller.themePreference, 'auto');
    assert.equal(el.hasAttribute('compact-toolbar'), false);
    assert.equal(el.hasAttribute('readonly'), false);

    await tree.unmount();
  });

  test('data prop avoids redundant reload on same reference, supports ArrayBuffer, and guards async load races', async () => {
    const handleRef = { current: null };
    const errors = [];
    const csv1 = new TextEncoder().encode('Ten,Gia\nSản phẩm A,150000\n');
    const csv2Buf = new TextEncoder().encode('Ten,Gia\nKế hoạch ệộữẳ,250000\n').buffer;

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        data: csv1,
        theme: 'light',
        onError: (err) => errors.push(err),
      }),
    );
    await flushMicrotasks();

    const el = handleRef.current.getElement();
    assert.equal(el.loadBytesCalls, 1);
    assert.equal(el.backend.getCellSnapshot(0, 1, 0).displayText, 'Sản phẩm A');

    // Re-render with the SAME `csv1` reference -> MUST NOT reload!
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        data: csv1,
        theme: 'dark',
        onError: (err) => errors.push(err),
      }),
    );
    await flushMicrotasks();
    assert.equal(el.loadBytesCalls, 1);

    // Re-render with a new ArrayBuffer reference -> reloads cleanly!
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        data: csv2Buf,
        theme: 'dark',
        onError: (err) => errors.push(err),
      }),
    );
    await flushMicrotasks();
    assert.equal(el.loadBytesCalls, 2);
    assert.equal(el.backend.getCellSnapshot(0, 1, 0).displayText, 'Kế hoạch ệộữẳ');

    // Async race test: slow first load rejects AFTER fast second load succeeds -> stale error ignored!
    const customBackend = new StandaloneLightBackend();
    let rejectSlow;
    let loadCount = 0;
    const origLoad = customBackend.loadBytes.bind(customBackend);
    customBackend.loadBytes = (bytes, recalc) => {
      loadCount += 1;
      if (loadCount === 1) {
        return new Promise((_resolve, reject) => {
          rejectSlow = reject;
        });
      }
      return origLoad(bytes, recalc);
    };

    const dataA = new TextEncoder().encode('A,1\n');
    const dataB = new TextEncoder().encode('B,2\n');
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: customBackend,
        data: dataA,
        onError: (err) => errors.push(err),
      }),
    );
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: customBackend,
        data: dataB,
        onError: (err) => errors.push(err),
      }),
    );
    rejectSlow(new Error('stale slow network failure'));
    await flushMicrotasks();

    assert.equal(errors.length, 0);
    assert.equal(customBackend.getCellSnapshot(0, 0, 0).displayText, 'B');

    // Genuine error on latest data load is forwarded to onError without crashing.
    const failingBackend = new StandaloneLightBackend();
    failingBackend.loadBytes = () => Promise.reject(new Error('corrupt binary workbook'));
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: failingBackend,
        data: new Uint8Array([0xde, 0xad]),
        onError: (err) => errors.push(err),
      }),
    );
    await flushMicrotasks();
    assert.equal(errors.length, 1);
    assert.equal(errors[0].source, 'data');
    assert.match(errors[0].message, /corrupt binary workbook/);

    await tree.unmount();
  });

  test('StrictMode double-mount cleans up plugins, listeners, backend proxy, and data without leaks or conflicts', async () => {
    const handleRef = { current: null };
    const rawBackend = new StandaloneLightBackend();
    let activateCount = 0;
    let deactivateCount = 0;
    const pluginA = makeFunctionPlugin(
      'acme.double',
      'ACME_DOUBLE',
      () => {
        activateCount += 1;
      },
      () => {
        deactivateCount += 1;
      },
    );
    const errors = [];
    const cellEvents = [];
    const csvData = new TextEncoder().encode('K,V\nStrict,42\n');

    const tree = await mount(
      createElement(
        StrictMode,
        null,
        createElement(RSpreadsheet, {
          ref: handleRef,
          backend: rawBackend,
          data: csvData,
          plugins: [pluginA],
          onCellChange: (ev) => cellEvents.push(ev),
          onError: (err) => errors.push(err),
        }),
      ),
    );
    await flushMicrotasks();

    const el = handleRef.current.getElement();
    assert.equal(errors.length, 0);
    assert.equal(activateCount, 2);
    assert.equal(deactivateCount, 1);
    assert.equal(el.plugins.has('acme.double'), true);
    assert.equal(rawBackend.getCellSnapshot(0, 1, 0).displayText, 'Strict');

    // DOM event must fire ONCE (not twice from double-mount!).
    const beforeCount = cellEvents.length;
    el.dispatchEvent(
      new globalThis.CustomEvent('rs-cell-change', {
        detail: { kind: 'custom', sheetIndex: 0, row: 0, col: 0 },
      }),
    );
    assert.equal(cellEvents.length, beforeCount + 1);
    assert.equal(el.getListenerCount('rs-cell-change'), 1);

    // Final unmount must restore exact original `rawBackend`, remove all listeners, and deactivate plugin!
    await tree.unmount();
    assert.equal(deactivateCount, 2);
    assert.equal(el.plugins.has('acme.double'), false);
    assert.equal(el.backend, rawBackend);
    assert.equal(el.getListenerCount('rs-cell-change'), 0);
    assert.equal(el.getListenerCount('rs-selection-change'), 0);
    assert.equal(el.getListenerCount('rs-sheet-change'), 0);
  });

  test('exposes all 10 imperative RSpreadsheetHandle methods & fires all callbacks cleanly', async () => {
    const cellEvents = [];
    const selectionEvents = [];
    const sheetEvents = [];
    const readyHandles = [];
    const customBackend = new StandaloneLightBackend();

    let hookResult;
    function App() {
      hookResult = useRSpreadsheet();
      return createElement(RSpreadsheet, {
        ref: hookResult.ref,
        backend: customBackend,
        locale: 'vi-VN',
        onReady: (h) => readyHandles.push(h),
        onCellChange: (ev) => cellEvents.push(ev),
        onSelectionChange: (ev) => selectionEvents.push(ev),
        onSheetChange: (ev) => sheetEvents.push(ev),
      });
    }

    const tree = await mount(createElement(App));
    const { api } = hookResult;

    assert.equal(readyHandles.length, 1);
    assert.ok(api.getElement());
    assert.ok(api.getRegistry());

    // 1. setCellInput + Vietnamese diacritics + onCellChange
    api.setCellInput(0, 0, 0, 'Nguyễn Đức Quý — ệộữẳ');
    api.setCellInput(0, 0, 1, '125000');
    assert.equal(cellEvents.at(-2).kind, 'cell-input');
    assert.equal(cellEvents.at(-2).snapshot.displayText, 'Nguyễn Đức Quý — ệộữẳ');

    // 2. saveCsv & saveXlsx & loadBytes round-trip
    const csvBytes = await api.saveCsv(0, 0x2c, false);
    const csvText = new TextDecoder().decode(csvBytes);
    assert.match(csvText, /Nguyễn Đức Quý — ệộữẳ/);

    const xlsxBytes = await api.saveXlsx();
    assert.ok(xlsxBytes instanceof Uint8Array);
    assert.ok(xlsxBytes.byteLength > 0);

    // 3. undo & redo
    assert.equal(api.undo(), true);
    assert.equal(customBackend.getCellSnapshot(0, 0, 1).displayText, '');
    assert.equal(cellEvents.at(-1).kind, 'undo');

    assert.equal(api.redo(), true);
    assert.equal(customBackend.getCellSnapshot(0, 0, 1).displayText, '125000');
    assert.equal(cellEvents.at(-1).kind, 'redo');

    // 4. openPrintPreview & setTheme
    api.openPrintPreview();
    assert.equal(api.getElement().printPreviewCalls, 1);
    api.setTheme('dark');
    assert.equal(api.getElement().getAttribute('theme'), 'dark');

    // 5. loadBytes via handle (accepts ArrayBuffer too)
    await api.loadBytes(new TextEncoder().encode('Col1,Col2\nLoaded,99\n').buffer);
    assert.equal(customBackend.getCellSnapshot(0, 1, 0).displayText, 'Loaded');

    // 6. Selection & Sheet change forwarding
    api.getElement().backend.setSelectionState({
      activeCell: { row: 1, col: 0 },
      primaryRange: { startRow: 1, startCol: 0, endRow: 2, endCol: 1 },
      extraRanges: [],
      copyRange: null,
      isCut: false,
    });
    assert.equal(selectionEvents.length, 1);
    assert.equal(selectionEvents[0].addressLabel, 'A2:B3');

    api.getElement().backend.addSheet('Doanh thu');
    api.getElement().backend.setActiveSheetIndex(0);
    api.getElement().backend.setActiveSheetIndex(1);
    assert.ok(sheetEvents.some((e) => e.kind === 'add'));
    assert.ok(sheetEvents.some((e) => e.kind === 'switch' && e.activeSheetIndex === 0));
    assert.ok(sheetEvents.some((e) => e.kind === 'switch' && e.activeSheetIndex === 1));

    await tree.unmount();
  });

  test('reconciles plugins incrementally, isolates faulty plugins, and preserves manual plugins', async () => {
    const handleRef = { current: null };
    const errors = [];
    const log = [];

    const pluginA = makeFunctionPlugin('p.a', 'FN_A', () => log.push('+a'), () => log.push('-a'));
    const pluginB = makeFunctionPlugin('p.b', 'FN_B', () => log.push('+b'), () => log.push('-b'));
    const pluginC = makeFunctionPlugin('p.c', 'FN_C', () => log.push('+c'), () => log.push('-c'));
    const brokenPlugin = makeFunctionPlugin('p.broken', 'FN_BROKEN', () => {
      throw new Error('boom during activate');
    });
    const manualPlugin = makeFunctionPlugin('p.manual', 'FN_MANUAL');

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        plugins: [pluginA, pluginB],
        onError: (err) => errors.push(err),
      }),
    );

    const registry = handleRef.current.getRegistry();
    registry.register(manualPlugin);
    assert.deepEqual(log, ['+a', '+b']);
    assert.equal(registry.has('p.a'), true);
    assert.equal(registry.has('p.b'), true);
    assert.equal(registry.has('p.manual'), true);

    // Replace [A, B] -> [B, C, broken]: A unregisters, B stays untouched (NO +b/-b churn), C activates, broken reports ONCE!
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        plugins: [pluginB, pluginC, brokenPlugin],
        onError: (err) => errors.push(err),
      }),
    );

    assert.deepEqual(log, ['+a', '+b', '-a', '+c']);
    assert.equal(registry.has('p.a'), false);
    assert.equal(registry.has('p.b'), true);
    assert.equal(registry.has('p.c'), true);
    assert.equal(registry.has('p.broken'), false);
    assert.equal(registry.has('p.manual'), true);
    assert.equal(errors.length, 1);
    assert.equal(errors[0].source, 'plugin');
    assert.equal(errors[0].code, 'ACTIVATION_FAILED');

    // Unmount cleans managed plugins [B, C] while preserving imperative `p.manual`.
    await tree.unmount();
    assert.equal(registry.has('p.b'), false);
    assert.equal(registry.has('p.c'), false);
    assert.equal(registry.has('p.manual'), true);
    assert.deepEqual(log, ['+a', '+b', '-a', '+c', '-c', '-b']);
  });

  test('supports collab SyncAdapterPlugin and LanCollabOptions with reactive useSheetCollabStatus & useSheetSelection', async () => {
    const remotePeer = {
      peerId: 2,
      displayName: 'Minh — Kế toán',
      colorSlot: 3,
      activeSheetId: 0,
      cursor: { row: 4, col: 2 },
    };
    const { factory, sockets } = createMockRswsWebSocketFactory({
      peers: [remotePeer],
    });

    const states = [];
    const presenceUpdates = [];
    let latestSelection;
    let latestCollab;
    let latestApi;

    function ReactiveApp({ show = true, theme = 'light', collabProp }) {
      const { ref, api } = useRSpreadsheet();
      const selection = useSheetSelection(ref);
      const collabStatus = useSheetCollabStatus(ref);
      latestSelection = selection;
      latestCollab = collabStatus;
      latestApi = api;

      return createElement(
        'div',
        null,
        show
          ? createElement(RSpreadsheet, {
              ref,
              theme,
              collab: collabProp,
              onCollabStateChange: (s) => states.push(s),
              onPresenceChange: (p) => presenceUpdates.push(p),
            })
          : null,
      );
    }

    // 1. Start unmounted (`show = false`) -> hooks stay at clean defaults.
    const tree = await mount(createElement(ReactiveApp, { show: false }));
    assert.equal(latestCollab.state, 'disconnected');
    assert.equal(latestSelection.activeCell, null);

    // 2. Conditionally mount with `LanCollabOptions` -> dynamically loads `@rspreadsheet/collab`, connects & updates hooks!
    await tree.rerender(
      createElement(ReactiveApp, {
        show: true,
        theme: 'light',
        collabProp: {
          endpointUrl: 'ws://127.0.0.1:7878/ws',
          roomId: 'sheet-lan-01',
          displayName: 'Quý',
          auth: { kind: 'pin', token: '123456' },
          webSocketFactory: factory,
        },
      }),
    );
    await act(async () => {
      await flushMicrotasks(8);
    });

    assert.equal(sockets.length, 1);
    assert.equal(latestCollab.state, 'connected');
    assert.equal(latestCollab.isConnected, true);
    assert.equal(latestCollab.peers.length, 1);
    assert.equal(latestCollab.peers[0].displayName, 'Minh — Kế toán');
    assert.deepEqual(states, ['connecting', 'connected']);
    // Must be deduplicated (1 presence callback, NOT 2!).
    assert.equal(presenceUpdates.length, 1);

    // 3. Re-render with a NEW inline object literal carrying identical collab fields -> must NOT reconnect WebSocket!
    await tree.rerender(
      createElement(ReactiveApp, {
        show: true,
        theme: 'dark',
        collabProp: {
          endpointUrl: 'ws://127.0.0.1:7878/ws',
          roomId: 'sheet-lan-01',
          displayName: 'Quý',
          auth: { kind: 'pin', token: '123456' },
          webSocketFactory: factory,
        },
      }),
    );
    await flushMicrotasks(4);
    assert.equal(sockets.length, 1);
    assert.equal(sockets[0].closeCalls, 0);

    // 4. Selection updates reflect reactively in `useSheetSelection(ref)`.
    await act(async () => {
      latestApi.getElement().backend.setSelectionState({
        activeCell: { row: 2, col: 3 },
        primaryRange: { startRow: 2, startCol: 3, endRow: 5, endCol: 4 },
        extraRanges: [],
        copyRange: null,
        isCut: false,
      });
    });
    assert.equal(latestSelection.addressLabel, 'D3:E6');
    assert.deepEqual(latestSelection.activeCell, { row: 2, col: 3 });

    // 5. Switching `collab` to a `SyncAdapterPlugin` disconnects old session cleanly and registers plugin!
    const lanPlugin = createLanCollabPlugin();
    await tree.rerender(
      createElement(ReactiveApp, {
        show: true,
        theme: 'dark',
        collabProp: lanPlugin,
      }),
    );
    await act(async () => {
      await flushMicrotasks(4);
    });
    assert.equal(sockets[0].closeCalls, 1);
    assert.equal(latestApi.getRegistry().has(lanPlugin.id), true);
    assert.equal(latestCollab.state, 'disconnected');

    // 6. Conditional unmount cleans up plugin and resets hooks.
    await tree.rerender(createElement(ReactiveApp, { show: false }));
    assert.equal(latestSelection.activeCell, null);
    assert.equal(latestCollab.state, 'disconnected');

    await tree.unmount();
  });

  test('useSheetSelection and useSheetCollabStatus work with plain React.useRef including conditional mount', async () => {
    let observedSel;
    let observedCollab;
    let elementRef = null;

    function PlainRefApp({ show }) {
      const ref = useRef(null);
      observedSel = useSheetSelection(ref);
      observedCollab = useSheetCollabStatus(ref);
      return show
        ? createElement(RSpreadsheet, {
            ref,
            onReady: (h) => {
              elementRef = h.getElement();
            },
          })
        : null;
    }

    const tree = await mount(createElement(PlainRefApp, { show: false }));
    assert.equal(observedSel.activeCell, null);
    assert.equal(observedCollab.state, 'disconnected');

    await tree.rerender(createElement(PlainRefApp, { show: true }));
    await act(async () => {
      elementRef.backend.setSelectionState({
        activeCell: { row: 0, col: 0 },
        primaryRange: { startRow: 0, startCol: 0, endRow: 0, endCol: 2 },
        extraRanges: [],
        copyRange: null,
        isCut: false,
      });
      elementRef.dispatchEvent(
        new globalThis.CustomEvent('rs-collab-state-change', {
          detail: { state: 'reconnecting' },
        }),
      );
    });

    assert.equal(observedSel.addressLabel, 'A1:C1');
    assert.equal(observedCollab.state, 'reconnecting');
    assert.equal(observedCollab.isConnected, false);

    await tree.rerender(createElement(PlainRefApp, { show: false }));
    assert.equal(observedSel.activeCell, null);
    assert.equal(observedCollab.state, 'disconnected');

    await tree.unmount();
  });

  test('StrictMode double-mount with LanCollabOptions connects cleanly without duplicate sockets', async () => {
    const { factory, sockets } = createMockRswsWebSocketFactory({
      peers: [{ peerId: 9, displayName: 'Lan Peer', colorSlot: 1, activeSheetId: 0 }],
    });
    const states = [];

    const tree = await mount(
      createElement(
        StrictMode,
        null,
        createElement(RSpreadsheet, {
          collab: {
            endpointUrl: 'ws://127.0.0.1:7878/ws',
            roomId: 'strict-room',
            displayName: 'Strict User',
            webSocketFactory: factory,
          },
          onCollabStateChange: (s) => states.push(s),
        }),
      ),
    );
    await act(async () => {
      await flushMicrotasks(8);
    });

    assert.equal(sockets.length, 1);
    assert.equal(sockets[0].closeCalls, 0);
    assert.equal(states.at(-1), 'connected');

    await tree.unmount();
    await flushMicrotasks(4);
    assert.equal(sockets[0].closeCalls, 1);
  });

  test('updating inline callbacks routes to latest handler without re-firing onReady or churning listeners', async () => {
    const handleRef = { current: null };
    const callsA = [];
    const callsB = [];
    let readyCount = 0;

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        onReady: () => {
          readyCount += 1;
        },
        onCellChange: (ev) => callsA.push(ev),
      }),
    );

    handleRef.current.setCellInput(0, 0, 0, 'First');
    assert.equal(readyCount, 1);
    assert.equal(callsA.length, 1);
    assert.equal(callsB.length, 0);

    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        onReady: () => {
          readyCount += 100;
        },
        onCellChange: (ev) => callsB.push(ev),
      }),
    );

    handleRef.current.setCellInput(0, 0, 1, 'Second');
    assert.equal(readyCount, 1);
    assert.equal(callsA.length, 1);
    assert.equal(callsB.length, 1);
    assert.equal(callsB[0].input, 'Second');

    await tree.unmount();
  });

  test('Regression #1: onSheetChange never double-fires with custom backend and handles removeSheet() on all backends', async () => {
    // 1A. Custom backend with `subscribeSheetChanges` (where element dispatches `rs-sheet-change`)
    const customBackend = new StandaloneLightBackend();
    const customEvents = [];
    const customRef = { current: null };

    const treeCustom = await mount(
      createElement(RSpreadsheet, {
        ref: customRef,
        backend: customBackend,
        onSheetChange: (ev) => customEvents.push(ev),
      }),
    );

    const elCustom = customRef.current.getElement();

    elCustom.backend.addSheet('Doanh thu');
    elCustom.backend.renameSheet(1, 'Báo cáo Q1');
    elCustom.backend.addSheet('Chi phí');
    elCustom.backend.deleteSheet(2);
    elCustom.backend.addSheet('Tạm');
    elCustom.backend.removeSheet(2);
    elCustom.backend.setActiveSheetIndex(0);

    assert.equal(customEvents.filter((e) => e.kind === 'add').length, 3);
    assert.equal(customEvents.filter((e) => e.kind === 'rename').length, 1);
    assert.equal(customEvents.filter((e) => e.kind === 'delete').length, 2);
    assert.equal(customEvents.filter((e) => e.kind === 'switch').length, 1);
    await treeCustom.unmount();

    const defaultEvents = [];
    const defaultRef = { current: null };
    const treeDefault = await mount(
      createElement(RSpreadsheet, {
        ref: defaultRef,
        onSheetChange: (ev) => defaultEvents.push(ev),
      }),
    );

    const elDefault = defaultRef.current.getElement();

    elDefault.backend.addSheet('Trang 2');
    elDefault.backend.renameSheet(1, 'Trang đổi tên');
    elDefault.backend.removeSheet(1);
    elDefault.backend.addSheet('Trang 3');
    elDefault.backend.deleteSheet(1);

    assert.equal(defaultEvents.filter((e) => e.kind === 'add').length, 2);
    assert.equal(defaultEvents.filter((e) => e.kind === 'rename').length, 1);
    assert.equal(defaultEvents.filter((e) => e.kind === 'delete').length, 2);
    await treeDefault.unmount();

    // 1C. Custom backend WITHOUT `subscribeSheetChanges` (proxy-only fallback)
    const legacyBase = new StandaloneLightBackend();
    const legacyBackend = Object.create(legacyBase);
    legacyBackend.subscribeSheetChanges = undefined;
    legacyBackend.addSheet = (n) => legacyBase.addSheet(n);
    legacyBackend.renameSheet = (i, n) => legacyBase.renameSheet(i, n);
    legacyBackend.deleteSheet = (i) => legacyBase.deleteSheet(i);
    legacyBackend.removeSheet = (i) => legacyBackend.deleteSheet(i);

    const legacyEvents = [];
    const legacyRef = { current: null };
    const treeLegacy = await mount(
      createElement(RSpreadsheet, {
        ref: legacyRef,
        backend: legacyBackend,
        onSheetChange: (ev) => legacyEvents.push(ev),
      }),
    );

    const elLegacy = legacyRef.current.getElement();
    elLegacy.backend.addSheet('Legacy 2');
    elLegacy.backend.renameSheet(1, 'Legacy Renamed');
    elLegacy.backend.removeSheet(1);
    assert.equal(legacyEvents.filter((e) => e.kind === 'add').length, 1);
    assert.equal(legacyEvents.filter((e) => e.kind === 'rename').length, 1);
    assert.equal(legacyEvents.filter((e) => e.kind === 'delete').length, 1);
    await treeLegacy.unmount();
  });

  test('Regression #2: imperative setCellInput, undo, redo repaint Canvas and sync Formula Bar & Status Bar', async () => {
    const handleRef = { current: null };
    const selectionEvents = [];
    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        onSelectionChange: (sel) => selectionEvents.push(sel),
      }),
    );

    const el = handleRef.current.getElement();
    const invBefore = el.canvasInvalidations;
    const statusBefore = el.statusBarUpdates;
    const chromeBefore = el.domChromeSyncCalls;

    handleRef.current.setCellInput(0, 0, 0, '=10+25');
    assert.ok(el.canvasInvalidations > invBefore, 'setCellInput must invalidate canvas');
    assert.ok(el.statusBarUpdates > statusBefore, 'setCellInput must refresh status bar');
    assert.ok(el.domChromeSyncCalls > chromeBefore, 'setCellInput must sync DOM chrome');
    assert.equal(el.formulaInputEl.value, '=10+25');
    assert.equal(selectionEvents.length, 0, 'setCellInput must not emit spurious onSelectionChange');

    const invBeforeUndo = el.canvasInvalidations;
    const statusBeforeUndo = el.statusBarUpdates;
    assert.equal(handleRef.current.undo(), true);
    assert.ok(el.canvasInvalidations > invBeforeUndo, 'undo must invalidate canvas');
    assert.ok(el.statusBarUpdates > statusBeforeUndo, 'undo must refresh status bar');
    assert.equal(el.formulaInputEl.value, '');

    const invBeforeRedo = el.canvasInvalidations;
    const statusBeforeRedo = el.statusBarUpdates;
    assert.equal(handleRef.current.redo(), true);
    assert.ok(el.canvasInvalidations > invBeforeRedo, 'redo must invalidate canvas');
    assert.ok(el.statusBarUpdates > statusBeforeRedo, 'redo must refresh status bar');
    assert.equal(el.formulaInputEl.value, '=10+25');

    await tree.unmount();
  });

  test('Regression #3: slow-resolve loadBytes for stale dataA never overwrites newer dataB or dataC', async () => {
    const backend = new StandaloneLightBackend();
    const origLoad = backend.loadBytes.bind(backend);
    let resolveSlowA;
    const startedPayloads = [];

    backend.loadBytes = (bytes, recalc) => {
      const text = new TextDecoder().decode(bytes);
      startedPayloads.push(text.trim());
      if (text.includes('STALE_A')) {
        return new Promise((resolve) => {
          resolveSlowA = () => {
            void origLoad(bytes, recalc).then(resolve);
          };
        });
      }
      return origLoad(bytes, recalc);
    };

    const dataA = new TextEncoder().encode('STALE_A\n');
    const dataB = new TextEncoder().encode('SKIPPED_B\n');
    const dataC = new TextEncoder().encode('FRESH_C\n');
    const handleRef = { current: null };

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend,
        data: dataA,
      }),
    );

    // Queue dataB then supersede with dataC while dataA is still in-flight!
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend, data: dataB }));
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend, data: dataC }));

    // Slow dataA finally resolves and writes STALE_A -> queue must skip dataB and load dataC last!
    resolveSlowA();
    await flushMicrotasks(10);

    assert.equal(backend.getCellSnapshot(0, 0, 0).displayText, 'FRESH_C');
    assert.deepEqual(startedPayloads, ['STALE_A', 'FRESH_C']);

    // Two-step slow A -> fast B directly
    const backend2 = new StandaloneLightBackend();
    const origLoad2 = backend2.loadBytes.bind(backend2);
    let resolveSlow2;
    backend2.loadBytes = (bytes, recalc) => {
      const text = new TextDecoder().decode(bytes);
      if (text.includes('STALE_A')) {
        return new Promise((resolve) => {
          resolveSlow2 = () => {
            void origLoad2(bytes, recalc).then(resolve);
          };
        });
      }
      return origLoad2(bytes, recalc);
    };
    const freshB = new TextEncoder().encode('FRESH_B\n');
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend: backend2, data: dataA }));
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend: backend2, data: freshB }));
    resolveSlow2();
    await flushMicrotasks(10);

    assert.equal(backend2.getCellSnapshot(0, 0, 0).displayText, 'FRESH_B');
    await tree.unmount();
  });

  test('Regression #4: rs-error preserves detail.source & detail.cause and updates useSheetCollabStatus().error', async () => {
    const errors = [];
    let latestCollabFromRef;
    let latestCollabFromApi;
    let latestApi;

    function ErrorApp() {
      const { ref, api } = useRSpreadsheet();
      latestApi = api;
      latestCollabFromRef = useSheetCollabStatus(ref);
      latestCollabFromApi = useSheetCollabStatus(api);
      return createElement(RSpreadsheet, {
        ref,
        onError: (e) => errors.push(e),
      });
    }

    const tree = await mount(createElement(ErrorApp));
    const el = latestApi.getElement();

    const collabCause = Object.assign(new Error('LAN handshake timed out'), { code: 'LAN_TIMEOUT' });
    const dataCause = new Error('Corrupt sheet XML');
    const pluginCause = new Error('Plugin toolbar threw');

    await act(async () => {
      el.reportUiError('collab', collabCause, 'Không kết nối được LAN');
      el.reportUiError('data', dataCause, 'Lỗi nhập file');
      el.reportUiError('plugin', pluginCause, 'Lỗi plugin');
    });

    assert.equal(errors.length, 3);
    assert.equal(errors[0].source, 'collab');
    assert.equal(errors[0].code, 'LAN_TIMEOUT');
    assert.equal(errors[0].cause, collabCause);
    assert.equal(errors[1].source, 'data');
    assert.equal(errors[1].cause, dataCause);
    assert.equal(errors[2].source, 'plugin');
    assert.equal(errors[2].cause, pluginCause);

    assert.ok(latestCollabFromRef.error);
    assert.equal(latestCollabFromRef.error.source, 'collab');
    assert.equal(latestCollabFromRef.error.cause, collabCause);
    assert.equal(latestCollabFromApi.error?.source, 'collab');
    assert.equal(latestCollabFromApi.error?.cause, collabCause);

    await tree.unmount();
  });

  test('Regression #5: useSheetSelection(api) and useSheetCollabStatus(api) stay reactive across conditional mounts', async () => {
    let selByApi;
    let collabByApi;
    let capturedApi;

    function ApiHooksApp({ show }) {
      const { ref, api } = useRSpreadsheet();
      capturedApi = api;
      selByApi = useSheetSelection(api);
      collabByApi = useSheetCollabStatus(api);
      return show ? createElement(RSpreadsheet, { ref }) : null;
    }

    const tree = await mount(createElement(ApiHooksApp, { show: false }));
    assert.equal(selByApi.addressLabel, '');
    assert.equal(collabByApi.state, 'disconnected');

    await tree.rerender(createElement(ApiHooksApp, { show: true }));
    await act(async () => {
      const el = capturedApi.getElement();
      el.backend.setSelectionState({
        activeCell: { row: 3, col: 2 },
        primaryRange: { startRow: 3, startCol: 2, endRow: 3, endCol: 2 },
        extraRanges: [],
        copyRange: null,
        isCut: false,
      });
      el.dispatchEvent(
        new globalThis.CustomEvent('rs-collab-state-change', {
          detail: { state: 'connected' },
        }),
      );
      el.dispatchEvent(
        new globalThis.CustomEvent('rs-presence-change', {
          detail: {
            peers: [{ peerId: 5, displayName: 'Lan', colorSlot: 2, activeSheetId: 0 }],
          },
        }),
      );
    });

    assert.equal(selByApi.addressLabel, 'C4');
    assert.deepEqual(selByApi.activeCell, { row: 3, col: 2 });
    assert.equal(collabByApi.state, 'connected');
    assert.equal(collabByApi.isConnected, true);
    assert.equal(collabByApi.peers.length, 1);
    assert.equal(collabByApi.peers[0].displayName, 'Lan');

    await tree.rerender(createElement(ApiHooksApp, { show: false }));
    assert.equal(selByApi.addressLabel, '');
    assert.equal(collabByApi.state, 'disconnected');
    assert.equal(collabByApi.isConnected, false);

    await tree.unmount();
  });

  test('Regression #6: StrictMode with external collab.session async disconnect() waits then reconnects cleanly', async () => {
    const listeners = new Set();
    let connectCalls = 0;
    let disconnectCalls = 0;

    const asyncSession = {
      state: 'disconnected',
      subscribe(handlers) {
        listeners.add(handlers);
        return () => listeners.delete(handlers);
      },
      async connect(_sv) {
        connectCalls += 1;
        this.state = 'connecting';
        for (const h of [...listeners]) h.onStateChange?.('connecting');
        await new Promise((r) => setTimeout(r, 10));
        if (this.state === 'connecting') {
          this.state = 'connected';
          for (const h of [...listeners]) h.onStateChange?.('connected');
        }
      },
      async disconnect() {
        disconnectCalls += 1;
        // Async teardown: state stays 'connecting'/'connected' until timer finishes!
        await new Promise((r) => setTimeout(r, 15));
        this.state = 'disconnected';
        for (const h of [...listeners]) h.onStateChange?.('disconnected');
      },
      async sendDelta() {},
      sendPresence() {},
    };

    let latestStatus;
    function StrictSessionApp() {
      const { ref, api } = useRSpreadsheet();
      latestStatus = useSheetCollabStatus(api);
      return createElement(
        StrictMode,
        null,
        createElement(RSpreadsheet, {
          ref,
          collab: {
            endpointUrl: 'ws://127.0.0.1:7878/ws',
            roomId: 'strict-async-room',
            displayName: 'Quý',
            session: asyncSession,
          },
        }),
      );
    }

    const tree = await mount(createElement(StrictSessionApp));
    await act(async () => {
      await new Promise((r) => setTimeout(r, 60));
    });

    assert.equal(connectCalls, 2);
    assert.equal(disconnectCalls, 1);
    assert.equal(asyncSession.state, 'connected');
    assert.equal(latestStatus.state, 'connected');
    assert.equal(latestStatus.isConnected, true);

    await tree.unmount();
    await new Promise((r) => setTimeout(r, 30));
    assert.equal(disconnectCalls, 2);
    assert.equal(asyncSession.state, 'disconnected');
  });

  test('Regression #7: inline plugins={[good, broken]} reports broken plugin error once across unrelated re-renders', async () => {
    const errors = [];
    let goodActivates = 0;
    const goodPlugin = makeFunctionPlugin('p.good.inline', 'GOOD_FN', () => {
      goodActivates += 1;
    });
    const brokenPlugin = makeFunctionPlugin('p.broken.inline', 'BROKEN_FN', () => {
      throw new Error('broken plugin boom');
    });

    const tree = await mount(
      createElement(RSpreadsheet, {
        theme: 'light',
        plugins: [goodPlugin, brokenPlugin],
        onError: (e) => errors.push(e),
      }),
    );

    await tree.rerender(
      createElement(RSpreadsheet, {
        theme: 'dark',
        plugins: [goodPlugin, brokenPlugin],
        onError: (e) => errors.push(e),
      }),
    );
    await tree.rerender(
      createElement(RSpreadsheet, {
        theme: 'auto',
        plugins: [goodPlugin, brokenPlugin],
        onError: (e) => errors.push(e),
      }),
    );

    assert.equal(goodActivates, 1);
    assert.equal(errors.length, 1);
    assert.equal(errors[0].source, 'plugin');

    await tree.unmount();
  });

  test('Regression #8: collab config key is order-independent and resyncs when backend prop changes', async () => {
    const { factory, sockets } = createMockRswsWebSocketFactory({
      peers: [{ peerId: 3, displayName: 'Peer', colorSlot: 1, activeSheetId: 0 }],
    });
    const backend1 = new StandaloneLightBackend();
    const backend2 = new StandaloneLightBackend();

    const tree = await mount(
      createElement(RSpreadsheet, {
        backend: backend1,
        collab: {
          endpointUrl: 'ws://127.0.0.1:7878/ws',
          roomId: 'order-room',
          displayName: 'User',
          auth: { kind: 'bearer', token: 'tok', headers: { 'X-A': '1', 'X-B': '2' } },
          reconnect: { enabled: true, maxAttempts: 5, initialDelayMs: 100 },
          webSocketFactory: factory,
        },
      }),
    );
    await act(async () => {
      await flushMicrotasks(8);
    });
    assert.equal(sockets.length, 1);
    assert.equal(sockets[0].closeCalls, 0);

    // Re-render with identical nested keys in reversed order -> MUST NOT reconnect!
    await tree.rerender(
      createElement(RSpreadsheet, {
        backend: backend1,
        collab: {
          endpointUrl: 'ws://127.0.0.1:7878/ws',
          roomId: 'order-room',
          displayName: 'User',
          auth: { kind: 'bearer', token: 'tok', headers: { 'X-B': '2', 'X-A': '1' } },
          reconnect: { initialDelayMs: 100, maxAttempts: 5, enabled: true },
          webSocketFactory: factory,
        },
      }),
    );
    await act(async () => {
      await flushMicrotasks(6);
    });
    assert.equal(sockets.length, 1, 'key-order change must not trigger reconnect');
    assert.equal(sockets[0].closeCalls, 0);

    // Switching `backend` prop MUST cleanly reconnect collab session for the new backend!
    await tree.rerender(
      createElement(RSpreadsheet, {
        backend: backend2,
        collab: {
          endpointUrl: 'ws://127.0.0.1:7878/ws',
          roomId: 'order-room',
          displayName: 'User',
          auth: { kind: 'bearer', token: 'tok', headers: { 'X-B': '2', 'X-A': '1' } },
          reconnect: { initialDelayMs: 100, maxAttempts: 5, enabled: true },
          webSocketFactory: factory,
        },
      }),
    );
    await act(async () => {
      await flushMicrotasks(8);
    });
    assert.equal(sockets.length, 2, 'switching backend prop must re-sync collab session');
    assert.equal(sockets[0].closeCalls, 1, 'previous collab socket must close cleanly');
    assert.equal(sockets[1].closeCalls, 0, 'new collab socket must stay connected');

    await tree.unmount();
    await flushMicrotasks(4);
    assert.equal(sockets[1].closeCalls, 1);
  });

  test('Regression #9: flip-back async race (dataA done -> dataB slow resolve/reject -> dataA) restores dataA without redundant reloads', async () => {
    const dataA = new TextEncoder().encode('ORIG_A\n');
    const dataB = new TextEncoder().encode('SLOW_B\n');
    const dataBFail = new TextEncoder().encode('FAIL_B\n');
    const handleRef = { current: null };

    // (a) & (b): dataA (done) -> same dataA rerender (no redundant reload) -> dataB (slow resolve) -> flip back to dataA
    const backendA = new StandaloneLightBackend();
    const origLoadA = backendA.loadBytes.bind(backendA);
    const loadedPayloadsA = [];
    let resolveSlowB;

    backendA.loadBytes = (bytes, recalc) => {
      const text = new TextDecoder().decode(bytes).trim();
      loadedPayloadsA.push(text);
      if (text === 'SLOW_B') {
        return new Promise((resolve) => {
          resolveSlowB = () => {
            void origLoadA(bytes, recalc).then(resolve);
          };
        });
      }
      return origLoadA(bytes, recalc);
    };

    const errorsA = [];
    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendA,
        data: dataA,
        theme: 'light',
        onError: (e) => errorsA.push(e),
      }),
    );
    await flushMicrotasks(8);
    assert.equal(backendA.getCellSnapshot(0, 0, 0).displayText, 'ORIG_A');
    assert.deepEqual(loadedPayloadsA, ['ORIG_A']);

    // (b) Re-rendering with the SAME completed `dataA` (no in-flight load) MUST NOT call loadBytes again.
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendA,
        data: dataA,
        theme: 'dark',
        onError: (e) => errorsA.push(e),
      }),
    );
    await flushMicrotasks(8);
    assert.deepEqual(loadedPayloadsA, ['ORIG_A']);

    // (a) Switch to slow `dataB`, then flip back to `dataA` while `dataB` is still in-flight!
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendA,
        data: dataB,
        theme: 'dark',
        onError: (e) => errorsA.push(e),
      }),
    );
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendA,
        data: dataA,
        theme: 'dark',
        onError: (e) => errorsA.push(e),
      }),
    );

    // Slow `dataB` resolves and overwrites backend with SLOW_B -> queued `dataA` MUST run next and restore ORIG_A!
    resolveSlowB();
    await flushMicrotasks(12);

    assert.equal(errorsA.length, 0);
    assert.equal(backendA.getCellSnapshot(0, 0, 0).displayText, 'ORIG_A');
    assert.deepEqual(loadedPayloadsA, ['ORIG_A', 'SLOW_B', 'ORIG_A']);

    // After flip-back `dataA` settles, another unrelated re-render with `dataA` still skips redundant loadBytes.
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendA,
        data: dataA,
        theme: 'light',
        onError: (e) => errorsA.push(e),
      }),
    );
    await flushMicrotasks(8);
    assert.deepEqual(loadedPayloadsA, ['ORIG_A', 'SLOW_B', 'ORIG_A']);

    // Rapid ping-pong: dataB (slow) -> dataA -> dataB -> dataA skips cancelled intermediate loads.
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend: backendA, data: dataB }));
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend: backendA, data: dataA }));
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend: backendA, data: dataB }));
    await tree.rerender(createElement(RSpreadsheet, { ref: handleRef, backend: backendA, data: dataA }));
    resolveSlowB();
    await flushMicrotasks(12);
    assert.equal(backendA.getCellSnapshot(0, 0, 0).displayText, 'ORIG_A');
    assert.deepEqual(loadedPayloadsA, ['ORIG_A', 'SLOW_B', 'ORIG_A', 'SLOW_B', 'ORIG_A']);

    // (c1) dataA (done) -> dataB (slow reject in-flight, even mutating backend before failing) -> flip back to dataA
    const backendC = new StandaloneLightBackend();
    const origLoadC = backendC.loadBytes.bind(backendC);
    const loadedPayloadsC = [];
    let rejectSlowFailB;

    backendC.loadBytes = (bytes, recalc) => {
      const text = new TextDecoder().decode(bytes).trim();
      loadedPayloadsC.push(text);
      if (text === 'FAIL_B') {
        return new Promise((_resolve, reject) => {
          rejectSlowFailB = () => {
            backendC.setCellInput(0, 0, 0, 'PARTIAL_CORRUPT_B', Date.now());
            reject(new Error('slow B failed'));
          };
        });
      }
      return origLoadC(bytes, recalc);
    };

    const errorsC = [];
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendC,
        data: dataA,
        onError: (e) => errorsC.push(e),
      }),
    );
    await flushMicrotasks(8);
    assert.equal(backendC.getCellSnapshot(0, 0, 0).displayText, 'ORIG_A');

    // Start slow failing B, then flip back to dataA before B rejects.
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendC,
        data: dataBFail,
        onError: (e) => errorsC.push(e),
      }),
    );
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendC,
        data: dataA,
        onError: (e) => errorsC.push(e),
      }),
    );

    rejectSlowFailB();
    await flushMicrotasks(12);

    assert.equal(errorsC.length, 0, 'stale slow B rejection after flipping back to dataA must be ignored');
    assert.equal(backendC.getCellSnapshot(0, 0, 0).displayText, 'ORIG_A');
    assert.deepEqual(loadedPayloadsC, ['ORIG_A', 'FAIL_B', 'ORIG_A']);

    // (c2) dataA (done) -> dataB fails while active (emits error) -> flip back to dataA still reloads & restores dataA
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendC,
        data: dataBFail,
        onError: (e) => errorsC.push(e),
      }),
    );
    rejectSlowFailB();
    await flushMicrotasks(12);
    assert.equal(errorsC.length, 1);
    assert.equal(errorsC[0].source, 'data');
    assert.equal(backendC.getCellSnapshot(0, 0, 0).displayText, 'PARTIAL_CORRUPT_B');

    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: backendC,
        data: dataA,
        onError: (e) => errorsC.push(e),
      }),
    );
    await flushMicrotasks(12);
    assert.equal(backendC.getCellSnapshot(0, 0, 0).displayText, 'ORIG_A');
    assert.deepEqual(loadedPayloadsC, ['ORIG_A', 'FAIL_B', 'ORIG_A', 'FAIL_B', 'ORIG_A']);

    await tree.unmount();
  });

  test('P2: Backend observer Proxy caches bound methods & intercepted wrappers (zero per-access .bind() closures)', async () => {
    const rawBackend = new StandaloneLightBackend();
    const handleRef = { current: null };

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        backend: rawBackend,
      }),
    );

    const proxy = handleRef.current.getElement().backend;
    assert.notStrictEqual(proxy, rawBackend, 'element backend should be wrapped in observed Proxy');

    // Repeated property accesses on hot layout/read methods return strictly identical cached bound closures
    const getColW1 = proxy.getColWidthPx;
    const getColW2 = proxy.getColWidthPx;
    const getRowH1 = proxy.getRowHeightPx;
    const getRowH2 = proxy.getRowHeightPx;
    const setSel1 = proxy.setSelectionState;
    const setSel2 = proxy.setSelectionState;
    const getVer1 = proxy.getContentVersion;
    const getVer2 = proxy.getContentVersion;

    assert.strictEqual(getColW1, getColW2, 'getColWidthPx bound method must be cached per Proxy');
    assert.strictEqual(getRowH1, getRowH2, 'getRowHeightPx bound method must be cached per Proxy');
    assert.strictEqual(setSel1, setSel2, 'intercepted setSelectionState wrapper must be cached per Proxy');
    assert.strictEqual(getVer1, getVer2, 'getContentVersion bound method must be cached per Proxy');

    // Bound methods still execute with correct `this` binding on rawBackend
    assert.equal(getColW1(0, 0), rawBackend.getColWidthPx(0, 0));
    assert.equal(getRowH1(0, 0), rawBackend.getRowHeightPx(0, 0));

    await tree.unmount();
  });

  test('R2: forwards hideAppActions, flat, onPrintRequest (cancelable) and handle.setAnimationsPaused', async () => {
    const handleRef = { current: null };
    const printEvents = [];

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        hideAppActions: true,
        isShareLan: true,
        flat: true,
        onPrintRequest: (ev) => {
          printEvents.push(ev);
          ev.preventDefault();
        },
      }),
    );

    const el = handleRef.current.getElement();
    assert.equal(el.hasAttribute('hide-app-actions'), true, 'hideAppActions prop must set hide-app-actions attribute');
    assert.equal(el.hasAttribute('is-share-lan'), true, 'isShareLan prop must set is-share-lan attribute');
    assert.equal(el.hasAttribute('flat'), true, 'flat prop must set flat attribute');

    // Forward cancelable rs-print-request to onPrintRequest
    const printEv = new CustomEvent('rs-print-request', {
      detail: { sheetIndex: 0, sheetName: 'Sheet1' },
      cancelable: true,
    });
    el.dispatchEvent(printEv);
    assert.equal(printEvents.length, 1);
    assert.equal(printEvents[0].sheetName, 'Sheet1');
    assert.equal(printEv.defaultPrevented, true, 'onPrintRequest.preventDefault() must cancel rs-print-request');

    // Forward setAnimationsPaused on imperative handle
    let pausedArg = null;
    el.setAnimationsPaused = (p) => {
      pausedArg = p;
    };
    handleRef.current.setAnimationsPaused(true);
    assert.equal(pausedArg, true);
    handleRef.current.setAnimationsPaused(false);
    assert.equal(pausedArg, false);

    // Toggling props off removes attributes cleanly
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        hideAppActions: false,
        isShareLan: false,
        flat: false,
      }),
    );
    assert.equal(el.hasAttribute('hide-app-actions'), false);
    assert.equal(el.hasAttribute('is-share-lan'), false);
    assert.equal(el.hasAttribute('flat'), false);

    await tree.unmount();
  });

  test('Phase 4 Part D: synchronizes viewer boolean prop, mode="viewer", and locale="zh-CN"', async () => {
    const handleRef = { current: null };

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        viewer: true,
        locale: 'zh-CN',
      }),
    );

    const el = handleRef.current.getElement();
    assert.equal(el.hasAttribute('viewer'), true);
    assert.equal(el.isViewerMode, true);
    assert.equal(el.readOnly, true);
    assert.equal(el.getAttribute('locale'), 'zh-CN');
    assert.equal(el.controller.locale, 'zh-CN');

    // Toggle viewer off and switch to mode="viewer"
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        viewer: false,
        mode: 'viewer',
        locale: 'zh-CN',
      }),
    );
    assert.equal(el.hasAttribute('viewer'), false);
    assert.equal(el.getAttribute('mode'), 'viewer');
    assert.equal(el.isViewerMode, true);
    assert.equal(el.readOnly, true);

    // Switch back to sheet + default vi-VN
    await tree.rerender(
      createElement(RSpreadsheet, {
        ref: handleRef,
        viewer: false,
        mode: 'sheet',
        locale: 'vi-VN',
      }),
    );
    assert.equal(el.isViewerMode, false);
    assert.equal(el.readOnly, false);
    assert.equal(el.controller.locale, 'vi-VN');

    await tree.unmount();
  });

  test('Bug 6: exposes cancelable onSaveWarning callback and handle.getUnsupportedContent()', async () => {
    const warnings = [];
    let latestApi;

    function WarningApp() {
      const { ref, api } = useRSpreadsheet();
      latestApi = api;
      return createElement(RSpreadsheet, {
        ref,
        onSaveWarning: (ev) => {
          warnings.push(ev);
          ev.preventDefault();
        },
      });
    }

    const tree = await mount(createElement(WarningApp));
    const el = latestApi.getElement();

    assert.equal(latestApi.getUnsupportedContent().hasUnsupported, false);

    const mockReport = {
      hasUnsupported: true,
      protectedSheets: ['Sheet1'],
      externalFormulaCount: 7,
      externalFormulaSheets: ['Sheet1'],
      controlCount: 2,
      controlSheets: ['Sheet2'],
      oleObjectCount: 1,
      oleObjectSheets: ['Sheet2'],
    };
    el.backend.getUnsupportedContent = () => mockReport;

    const read = latestApi.getUnsupportedContent();
    assert.equal(read.hasUnsupported, true);
    assert.deepEqual(read.protectedSheets, ['Sheet1']);
    assert.equal(read.externalFormulaCount, 7);
    assert.equal(read.controlCount, 2);
    assert.equal(read.oleObjectCount, 1);

    let decision = null;
    await act(async () => {
      decision = await el.confirmOverwriteSave({ format: 'xlsx' });
    });

    assert.equal(decision, 'cancel');
    assert.equal(warnings.length, 1);
    assert.equal(warnings[0].format, 'xlsx');
    assert.equal(warnings[0].report.externalFormulaCount, 7);
    assert.deepEqual(warnings[0].report.protectedSheets, ['Sheet1']);

    await tree.unmount();
  });

  test('L4-6: forwards rs-export events via onExport prop for xlsx and csv exports', async () => {
    const exportsReceived = [];
    const handleRef = { current: null };

    const tree = await mount(
      createElement(RSpreadsheet, {
        ref: handleRef,
        onExport: (ev) => exportsReceived.push(ev),
      }),
    );

    const el = handleRef.current.getElement();
    const xlsxBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
    const csvBytes = new TextEncoder().encode('A,B\n1,2\n');

    el.dispatchEvent(
      new CustomEvent('rs-export', {
        detail: {
          format: 'xlsx',
          bytes: xlsxBytes,
          saveAs: true,
          unsupportedContent: {
            hasUnsupported: true,
            controlCount: 1,
            controlSheets: ['Form1'],
          },
        },
        bubbles: true,
      }),
    );

    el.dispatchEvent(
      new CustomEvent('rs-export', {
        detail: { format: 'csv', bytes: csvBytes },
        bubbles: true,
      }),
    );

    assert.equal(exportsReceived.length, 2);
    assert.equal(exportsReceived[0].format, 'xlsx');
    assert.deepEqual(exportsReceived[0].bytes, xlsxBytes);
    assert.equal(exportsReceived[0].saveAs, true);
    assert.equal(exportsReceived[0].suggestedFileName, 'workbook.xlsx');
    assert.equal(exportsReceived[0].unsupportedContent?.controlCount, 1);

    assert.equal(exportsReceived[1].format, 'csv');
    assert.deepEqual(exportsReceived[1].bytes, csvBytes);
    assert.equal(exportsReceived[1].suggestedFileName, 'workbook.csv');

    await tree.unmount();
  });

  test('BUG-1: saveXlsx and saveCsv commit valid active edits and throw when commitActiveEdit returns false', async () => {
    let hookApi = null;
    function SaveGuardApp() {
      const { ref, api } = useRSpreadsheet();
      hookApi = api;
      return createElement(RSpreadsheet, { ref });
    }

    const tree = await mount(createElement(SaveGuardApp));
    const el = hookApi.getElement();

    let editValid = false;
    let commitCalls = 0;
    el.commitActiveEdit = () => {
      commitCalls += 1;
      return editValid;
    };

    await assert.rejects(() => hookApi.saveXlsx(), /active cell edit/i);
    await assert.rejects(() => hookApi.saveCsv(), /active cell edit/i);
    assert.ok(commitCalls >= 2);

    editValid = true;
    const xlsxOut = await hookApi.saveXlsx();
    const csvOut = await hookApi.saveCsv();
    assert.ok(xlsxOut instanceof Uint8Array);
    assert.ok(csvOut instanceof Uint8Array);

    await tree.unmount();
  });
});
