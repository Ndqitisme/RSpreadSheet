/**
 * Unit & DOM Regression Suite for:
 * - PR #112 Web/Core Fixes (#1 async dispose() during init/loadBytes, #2 window.blur & lostpointercapture scrollbar cleanup)
 * - R5 4-Tier Grouped Ribbon Cards, 6 `<div role="tab">` categories, `host-actions` / `rs-host-action` / `setHostLanState`,
 *   live formatting/formula/view controls, and `compact-toolbar` collapse toggle.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { loadWasmModule } from '@rspreadsheet/wasm';
import { RSpreadsheetElement, WasmBackendAdapter } from '../dist/index.js';

function installMiniDom() {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevRO = globalThis.ResizeObserver;
  const prevCE = globalThis.CustomEvent;
  const winListeners = new Map();

  class MiniEvent {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail ?? null;
      this.bubbles = Boolean(init.bubbles);
      this.composed = Boolean(init.composed);
      this.cancelable = Boolean(init.cancelable);
      this.defaultPrevented = false;
    }
    preventDefault() {
      if (this.cancelable) this.defaultPrevented = true;
    }
    stopPropagation() {}
  }

  class MiniEl {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.className = '';
      this.dataset = {};
      this.style = { setProperty() {} };
      this.attrs = new Map();
      this.children = [];
      this.parentElement = null;
      this.listeners = new Map();
      this.hidden = false;
      this.disabled = false;
      this.value = '';
      this.textContent = '';
      this.title = '';
      this.tabIndex = -1;
      this._innerHtml = '';
      this.classList = {
        contains: (cls) => this.className.split(/\s+/).includes(cls),
        add: (...cs) => {
          const set = new Set(this.className.split(/\s+/).filter(Boolean));
          cs.forEach((c) => set.add(c));
          this.className = [...set].join(' ');
        },
        remove: (...cs) => {
          const set = new Set(this.className.split(/\s+/).filter(Boolean));
          cs.forEach((c) => set.delete(c));
          this.className = [...set].join(' ');
        },
      };
    }
    get options() {
      return this.children.filter((c) => c.tagName === 'OPTION');
    }
    get childElementCount() {
      return this.children.length;
    }
    get isConnected() {
      return true;
    }
    get ownerDocument() {
      return globalThis.document;
    }
    get innerHTML() {
      return this._innerHtml;
    }
    set innerHTML(v) {
      this._innerHtml = String(v);
      for (const c of this.children) c.parentElement = null;
      this.children = [];
      if (this._innerHtml.includes('rs-swatch-bar')) {
        const bar = new MiniEl('span');
        bar.className = 'rs-swatch-bar';
        this.appendChild(bar);
      }
    }
    setAttribute(k, v) {
      const old = this.attrs.has(k) ? this.attrs.get(k) : null;
      const next = String(v);
      this.attrs.set(k, next);
      this.attributeChangedCallback?.(k, old, next);
    }
    getAttribute(k) {
      return this.attrs.get(k) ?? null;
    }
    removeAttribute(k) {
      const old = this.attrs.has(k) ? this.attrs.get(k) : null;
      if (old !== null) {
        this.attrs.delete(k);
        this.attributeChangedCallback?.(k, old, null);
      }
    }
    hasAttribute(k) {
      return this.attrs.has(k);
    }
    appendChild(child) {
      if (child && typeof child === 'object') {
        if (child.parentElement) {
          const idx = child.parentElement.children.indexOf(child);
          if (idx >= 0) child.parentElement.children.splice(idx, 1);
        }
        child.parentElement = this;
        this.children.push(child);
      }
      return child;
    }
    append(...nodes) {
      for (const n of nodes) this.appendChild(n);
    }
    prepend(...nodes) {
      for (const n of [...nodes].reverse()) {
        if (n && typeof n === 'object') {
          if (n.parentElement) {
            const idx = n.parentElement.children.indexOf(n);
            if (idx >= 0) n.parentElement.children.splice(idx, 1);
          }
          n.parentElement = this;
          this.children.unshift(n);
        }
      }
    }
    insertBefore(node, ref) {
      if (!ref) return this.appendChild(node);
      if (node.parentElement) {
        const old = node.parentElement.children.indexOf(node);
        if (old >= 0) node.parentElement.children.splice(old, 1);
      }
      const idx = this.children.indexOf(ref);
      node.parentElement = this;
      if (idx < 0) this.children.push(node);
      else this.children.splice(idx, 0, node);
      return node;
    }
    remove() {
      if (!this.parentElement) return;
      const idx = this.parentElement.children.indexOf(this);
      if (idx >= 0) this.parentElement.children.splice(idx, 1);
      this.parentElement = null;
    }
    contains(target) {
      if (target === this) return true;
      return this.children.some((c) => typeof c.contains === 'function' && c.contains(target));
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      for (const fn of [...(this.listeners.get(ev.type) ?? [])]) fn(ev);
      return !ev.defaultPrevented;
    }
    click() {
      this.dispatchEvent(new MiniEvent('click', { bubbles: true, cancelable: true }));
    }
    focus() {}
    setSelectionRange() {}
    getBoundingClientRect() {
      return { left: 0, top: 0, width: 1280, height: 720, right: 1280, bottom: 720 };
    }
    getContext() {
      return {
        canvas: this,
        save() {},
        restore() {},
        scale() {},
        setTransform() {},
        clearRect() {},
        fillRect() {},
        strokeRect() {},
        beginPath() {},
        moveTo() {},
        lineTo() {},
        closePath() {},
        stroke() {},
        fill() {},
        clip() {},
        rect() {},
        roundRect() {},
        arc() {},
        fillText() {},
        setLineDash() {},
        drawImage() {},
        measureText: (t) => ({ width: String(t).length * 7 }),
      };
    }
    querySelector(sel) {
      return this.querySelectorAll(sel)[0] ?? null;
    }
    querySelectorAll(sel) {
      const cls = sel.startsWith('.') ? sel.slice(1) : null;
      const cmdMatch = /^\[data-cmd="([^"]+)"\]$/.exec(sel);
      const tabMatch = /^\[data-ribbon-tab="([^"]+)"\]$/.exec(sel);
      const tagOnly = /^[a-z]+$/i.test(sel) ? sel.toUpperCase() : null;
      const out = [];
      const walk = (node) => {
        for (const c of node.children) {
          if (cls && c.className.split(/\s+/).includes(cls)) out.push(c);
          else if (cmdMatch && c.dataset['cmd'] === cmdMatch[1]) out.push(c);
          else if (tabMatch && c.dataset['ribbonTab'] === tabMatch[1]) out.push(c);
          else if (tagOnly && c.tagName === tagOnly) out.push(c);
          walk(c);
        }
      };
      walk(this);
      return out;
    }
  }

  globalThis.CustomEvent = MiniEvent;
  globalThis.ResizeObserver = class {
    observe() {}
    disconnect() {}
  };
  globalThis.document = {
    hidden: false,
    defaultView: null,
    createElement: (tag) => new MiniEl(tag),
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.window = {
    devicePixelRatio: 1,
    matchMedia() {
      return { matches: false, addEventListener() {}, removeEventListener() {} };
    },
    addEventListener(type, fn) {
      if (!winListeners.has(type)) winListeners.set(type, new Set());
      winListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      winListeners.get(type)?.delete(fn);
    },
  };

  const makeEl = () => {
    const el = new RSpreadsheetElement();
    const hostProto = new MiniEl('r-spreadsheet');
    el.attrs = hostProto.attrs;
    el.listeners = hostProto.listeners;
    el.setAttribute = MiniEl.prototype.setAttribute;
    el.getAttribute = MiniEl.prototype.getAttribute;
    el.removeAttribute = MiniEl.prototype.removeAttribute;
    el.hasAttribute = MiniEl.prototype.hasAttribute;
    el.addEventListener = MiniEl.prototype.addEventListener;
    el.removeEventListener = MiniEl.prototype.removeEventListener;
    el.dispatchEvent = MiniEl.prototype.dispatchEvent;
    el.attachShadow = function () {
      this.shadowRoot = new MiniEl('shadow-root');
      return this.shadowRoot;
    };
    return el;
  };

  return {
    makeEl,
    winListeners,
    MiniEvent,
    restore() {
      globalThis.document = prevDoc;
      globalThis.window = prevWin;
      globalThis.ResizeObserver = prevRO;
      globalThis.CustomEvent = prevCE;
    },
  };
}

test('PR #112 HIGH #1: WasmBackendAdapter.dispose() mid-init and mid-loadBytes frees in-flight isolated modules & engines without leaking', async () => {
  const realWasm = await loadWasmModule();
  let isolatedDisposeCount = 0;
  let engineFreeCount = 0;
  let createdEngines = 0;

  const wrapEngine = (raw) => {
    createdEngines += 1;
    const origFree = raw.free.bind(raw);
    raw.free = () => {
      engineFreeCount += 1;
      origFree();
    };
    return raw;
  };

  class TrackedEngine {
    constructor(loc) {
      return wrapEngine(new realWasm.WorkbookEngine(loc));
    }
    static from_bytes(bytes, loc) {
      return wrapEngine(realWasm.WorkbookEngine.from_bytes(bytes, loc));
    }
  }

  let resolveIsolated;
  const isolatedPromise = new Promise((r) => {
    resolveIsolated = r;
  });

  // 1. Dispose while async `wasmModule` loader is suspended in `init()`
  const adapter1 = new WasmBackendAdapter({
    wasmModule: async () => {
      await isolatedPromise;
      return {
        getMemoryBuffer: realWasm.getMemoryBuffer,
        WorkbookEngine: TrackedEngine,
        dispose() {
          isolatedDisposeCount += 1;
        },
      };
    },
  });

  const initTask = adapter1.init();
  adapter1.dispose();
  resolveIsolated();
  await initTask;
  assert.equal(adapter1.wasmEngine, null, 'disposed adapter must never adopt an in-flight engine');
  assert.equal(isolatedDisposeCount, 1, 'in-flight isolated WasmModuleBinding must be disposed immediately');
  assert.equal(createdEngines, 0, 'WorkbookEngine constructor must not run after dispose()');

  // 2. Dispose while `xlsLoader` is suspended mid-`loadBytes()` on OLE2 magic bytes
  let resolveXls;
  const xlsPromise = new Promise((r) => {
    resolveXls = r;
  });
  const adapter2 = new WasmBackendAdapter({
    wasmModule: {
      getMemoryBuffer: realWasm.getMemoryBuffer,
      WorkbookEngine: TrackedEngine,
    },
    xlsLoader: async () => {
      await xlsPromise;
      return { activeSheet: 0, sheets: [{ name: 'Sheet1', rows: [['A']] }] };
    },
  });
  await adapter2.init();
  assert.equal(createdEngines, 1);

  const ole2Bytes = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 1, 2, 3]);
  const loadTask = adapter2.loadBytes(ole2Bytes);
  adapter2.dispose();
  assert.equal(engineFreeCount, 1, 'initial engine freed on dispose()');
  resolveXls();
  await loadTask;
  assert.equal(adapter2.wasmEngine, null, 'disposed adapter must remain torn down after cancelled loadBytes');
  assert.equal(engineFreeCount, createdEngines, 'every created WorkbookEngine must be freed when disposed mid-loadBytes');
});

test('LAN Share is shown only with is-share-lan, in the Ribbon and the compact toolbar, whatever hide-app-actions says', () => {
  const dom = installMiniDom();
  try {
    const el = dom.makeEl();
    el.connectedCallback();
    const toolbar = el.shadowRoot.querySelector('.rs-toolbar');
    const shareButtons = () => toolbar.querySelectorAll('[data-cmd="share-lan"]').length;
    for (const compact of [false, true]) {
      if (compact) el.setAttribute('compact-toolbar', '');
      for (const hideAppActions of [false, true]) {
        el.hideAppActions = hideAppActions;
        const label = `compact=${compact} hideAppActions=${hideAppActions}`;
        assert.equal(shareButtons(), 0, `off by default: ${label}`);
        el.isShareLan = true;
        assert.equal(shareButtons(), 1, `on: ${label}`);
        el.isShareLan = false;
        assert.equal(shareButtons(), 0, `off again: ${label}`);
      }
    }
    el.disconnectedCallback();
  } finally {
    dom.restore();
  }
});

test('PR #112 HIGH #2 & R5 Grouped Ribbon: window.blur + lostpointercapture cleanup, 6 role=tab categories, host-actions bridge & compact-toolbar toggle', () => {
  const dom = installMiniDom();
  try {
    const el = dom.makeEl();
    el.setAttribute('locale', 'vi-VN');
    el.setAttribute('hide-app-actions', '');
    el.setAttribute('flat', '');
    el.connectedCallback();

    // 1. Embedded widget (`hide-app-actions` WITHOUT `host-actions`): 0 app/host buttons, 6 `<div role="tab">` tabs
    const toolbar = el.shadowRoot.querySelector('.rs-toolbar');
    assert.equal(toolbar.querySelector('[data-cmd="toggle-theme"]'), null);
    assert.equal(toolbar.querySelector('[data-cmd="file-menu"]'), null);
    assert.equal(toolbar.querySelector('[data-cmd="share-lan"]'), null);

    const tabs = toolbar.querySelectorAll('.rs-ribbon-tab');
    assert.equal(tabs.length, 6, 'Ribbon must render 6 category tabs');
    for (const tab of tabs) {
      assert.equal(tab.tagName, 'DIV', 'Ribbon category tabs MUST be <div role="radio">, never <button> or worksheet role="tab"');
      assert.equal(tab.getAttribute('role'), 'radio');
    }
    assert.equal(el.shadowRoot.querySelectorAll('.rs-ribbon-card').length, 1, 'only 1 active Ribbon card panel in DOM');

    // 2. Enabling `host-actions` (Desktop mode) mounts QAT File/Save/Print while keeping Theme hidden
    el.hostActions = true;
    assert.ok(toolbar.querySelector('[data-cmd="file-menu"]'));
    assert.ok(toolbar.querySelector('[data-cmd="save-file"]'));
    assert.ok(toolbar.querySelector('[data-cmd="save-as"]'));
    assert.ok(toolbar.querySelector('[data-cmd="print"]'));
    assert.equal(toolbar.querySelector('[data-cmd="share-lan"]'), null, 'LAN Share stays off until is-share-lan is set');
    assert.equal(toolbar.querySelector('[data-cmd="toggle-theme"]'), null);

    // Cancelable `rs-host-action` dispatches cleanly for Save, Save As, Print, and LAN Share
    const receivedActions = [];
    el.addEventListener('rs-host-action', (ev) => {
      receivedActions.push(ev.detail.action);
      ev.preventDefault();
    });
    toolbar.querySelector('[data-cmd="save-file"]').click();
    toolbar.querySelector('[data-cmd="save-as"]').click();
    toolbar.querySelector('[data-cmd="print"]').click();
    const lanItem = (label) => {
      toolbar.querySelector('[data-cmd="file-menu"]').click();
      return el.shadowRoot.querySelectorAll('.rs-menu-item').find((b) => b.innerHTML.includes(label));
    };
    assert.equal(lanItem('Chia sẻ mạng LAN'), undefined, 'File menu has no LAN entry until is-share-lan is set');
    el.isShareLan = true;
    assert.ok(toolbar.querySelector('[data-cmd="share-lan"]'), 'LAN Share stands at the right end of the bar');
    lanItem('Chia sẻ mạng LAN').click();
    toolbar.querySelector('[data-cmd="share-lan"]').click();
    assert.deepEqual(receivedActions, ['save-file', 'save-as', 'print', 'share-lan', 'share-lan']);

    // `setHostLanState` shows in the File menu
    el.setHostLanState({ active: true, peers: 3 });
    assert.ok(lanItem('Đang chia sẻ mạng LAN (3)'));

    // 3. Live formatting, Freeze Panes icon on Home tab, Vietnamese glossary labels & tab switching across all 6 Ribbon tabs
    const homeFreezeBtn = toolbar.querySelector('[data-cmd="freeze"]');
    assert.ok(homeFreezeBtn, 'Home tab Group 5 must expose Freeze Panes button with freeze icon');
    assert.match(homeFreezeBtn.children[0].innerHTML, /M2 12h20/, 'Freeze Panes button must render Lucide freeze SVG path');
    toolbar.querySelector('[data-cmd="valign-top"]').click();
    assert.equal(el.backend.getCellSnapshot(0, 0, 0).style.vAlign, 'top');

    for (const tabId of ['insert', 'page-layout', 'formulas', 'data', 'view']) {
      toolbar.querySelector(`[data-ribbon-tab="${tabId}"]`).click();
      assert.equal(el.activeRibbonTab, tabId);
      assert.equal(toolbar.querySelector('.rs-ribbon-card').dataset['ribbonPanel'], tabId);
      if (tabId === 'formulas') {
        const captions = toolbar
          .querySelectorAll('.rs-rb-tile-label')
          .map((n) => n.children[0]?.textContent);
        assert.ok(captions.includes('Tìm mục tiêu'), 'vi-VN Formulas tab must localize Goal Seek to Tìm mục tiêu');
      }
      if (tabId === 'data') {
        const captions = toolbar
          .querySelectorAll('.rs-rb-tile-label')
          .map((n) => n.children[0]?.textContent);
        assert.ok(captions.includes('Điền nhanh'), 'vi-VN Data tab must localize Flash Fill to Điền nhanh');
        assert.ok(captions.includes('Xác thực dữ liệu'), 'vi-VN Data tab must localize Validation to Xác thực dữ liệu');
      }
    }

    // WPS/Excel Ribbon Collapse (`^` hides ONLY Tier 3 `.rs-ribbon-card`, preserving Tier 2 `.rs-ribbon-bar`, `≡ Tệp` & `⌄`)
    toolbar.querySelector('[data-cmd="toggle-ribbon-collapse"]').click();
    assert.equal(el.ribbonCollapsed, true);
    assert.equal(el.hasAttribute('compact-toolbar'), false, 'Ribbon collapse must NOT force embedded compact-toolbar attribute');
    assert.ok(toolbar.querySelector('.rs-ribbon-bar'), 'Tier 2 .rs-ribbon-bar MUST remain visible when Ribbon is collapsed');
    assert.ok(toolbar.querySelector('[data-cmd="file-menu"]'), '≡ Tệp menu stays accessible while collapsed');
    assert.equal(toolbar.querySelector('.rs-ribbon-card'), null, 'Tier 3 .rs-ribbon-card is unmounted while collapsed');
    assert.equal(
      toolbar.querySelector('[data-cmd="toggle-ribbon-collapse"]').getAttribute('aria-expanded'),
      'false',
    );

    // Clicking ANY category tab (even the already-selected `view` tab) immediately re-opens Tier 3 `.rs-ribbon-card`!
    toolbar.querySelector('[data-ribbon-tab="view"]').click();
    assert.equal(el.ribbonCollapsed, false);
    assert.ok(toolbar.querySelector('.rs-ribbon-card'));

    // Collapsing again and clicking `⌄` (`toggle-ribbon-collapse`) also re-expands Tier 3
    toolbar.querySelector('[data-cmd="toggle-ribbon-collapse"]').click();
    assert.equal(el.ribbonCollapsed, true);
    toolbar.querySelector('[data-cmd="toggle-ribbon-collapse"]').click();
    assert.equal(el.ribbonCollapsed, false);
    assert.ok(toolbar.querySelector('.rs-ribbon-card'));

    // Explicit `<r-spreadsheet compact-toolbar>` HTML attribute still renders the 1-row 40px embedded toolbar
    el.setAttribute('compact-toolbar', '');
    assert.equal(toolbar.querySelector('.rs-ribbon-bar'), null);
    assert.ok(toolbar.querySelector('.rs-tb-group'));
    el.removeAttribute('compact-toolbar');
    assert.ok(toolbar.querySelector('.rs-ribbon-bar'));
    assert.ok(toolbar.querySelector('.rs-ribbon-card'));

    // 4. PR #112 HIGH #2: `window.blur` & `canvas.lostpointercapture` call `inputController.handlePointerUp()`
    //    and `disconnectedCallback()` removes the `window.blur` listener cleanly!
    let pointerUpCalls = 0;
    const origUp = el.inputController.handlePointerUp.bind(el.inputController);
    el.inputController.handlePointerUp = (...args) => {
      pointerUpCalls += 1;
      return origUp(...args);
    };
    const blurSet = dom.winListeners.get('blur');
    assert.ok(blurSet && blurSet.size >= 1, 'window blur listener must be registered on mount');
    for (const fn of [...blurSet]) fn();
    assert.equal(pointerUpCalls, 1, 'window.blur must invoke inputController.handlePointerUp()');

    el.canvasElement.dispatchEvent(new dom.MiniEvent('lostpointercapture'));
    assert.equal(pointerUpCalls, 2, 'canvas lostpointercapture must invoke inputController.handlePointerUp()');

    el.disconnectedCallback();
    assert.equal(dom.winListeners.get('blur')?.size ?? 0, 0, 'disconnectedCallback must remove window.blur listener');
  } finally {
    dom.restore();
  }
});
