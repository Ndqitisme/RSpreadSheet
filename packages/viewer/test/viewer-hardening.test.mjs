/**
 * `@rspreadsheet/viewer` — Generation-guarded WASM trap recovery & Shadow DOM focus tests.
 * Run with: `node --test packages/viewer/test/viewer-hardening.test.mjs`
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import {
  initViewerWasm,
  resetViewerWasmRuntime,
  mount,
} from '../dist/index.js';

function createFakeShadowDom() {
  const prevWindow = globalThis.window;
  const prevDocument = globalThis.document;
  const prevShadowRoot = globalThis.ShadowRoot;
  const prevRaf = globalThis.requestAnimationFrame;
  const prevCaf = globalThis.cancelAnimationFrame;

  class FakeElement {
    constructor(tag, ownerDoc) {
      this.tagName = String(tag).toUpperCase();
      this.ownerDocument = ownerDoc;
      this.children = [];
      this.parentNode = null;
      this.className = '';
      this.dataset = {};
      this.style = {};
      this.textContent = '';
      this.value = '';
      this.tabIndex = -1;
      this.id = '';
      this.attrs = new Map();
      this.listeners = new Map();
      this.clientWidth = 800;
      this.clientHeight = 500;
      this._rootNode = ownerDoc;
    }
    setAttribute(k, v) {
      this.attrs.set(k, String(v));
    }
    getAttribute(k) {
      return this.attrs.get(k) ?? null;
    }
    append(...nodes) {
      for (const n of nodes) this.appendChild(n);
    }
    appendChild(child) {
      child.parentNode = this;
      child._rootNode = this._rootNode;
      propagateRoot(child, this._rootNode);
      this.children.push(child);
      return child;
    }
    replaceChildren(...nodes) {
      this.children = [];
      this.append(...nodes);
    }
    remove() {
      if (this.parentNode) {
        const idx = this.parentNode.children.indexOf(this);
        if (idx >= 0) this.parentNode.children.splice(idx, 1);
      }
    }
    contains(node) {
      let cur = node;
      while (cur) {
        if (cur === this) return true;
        cur = cur.parentNode;
      }
      return false;
    }
    getRootNode() {
      return this._rootNode;
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      ev.target ??= this;
      for (const fn of this.listeners.get(ev.type) ?? []) fn(ev);
    }
    focus() {
      if (this._rootNode && 'activeElement' in this._rootNode) {
        this._rootNode.activeElement = this;
      }
    }
    select() {}
    getContext() {
      return {
        save() {},
        restore() {},
        setTransform() {},
        fillRect() {},
        clearRect() {},
        strokeRect() {},
        beginPath() {},
        closePath() {},
        moveTo() {},
        lineTo() {},
        stroke() {},
        fill() {},
        clip() {},
        rect() {},
        fillText() {},
        measureText: (t) => ({ width: String(t).length * 7 }),
      };
    }
    getBoundingClientRect() {
      return { left: 0, top: 0, width: 800, height: 500, right: 800, bottom: 500 };
    }
  }

  function propagateRoot(node, rootNode) {
    node._rootNode = rootNode;
    for (const c of node.children ?? []) propagateRoot(c, rootNode);
  }

  class FakeShadowRoot {
    constructor(ownerDoc, host) {
      this.ownerDocument = ownerDoc;
      this.host = host;
      this.children = [];
      this.activeElement = null;
    }
    getElementById(id) {
      return findById(this, id);
    }
    appendChild(child) {
      child.parentNode = this;
      propagateRoot(child, this);
      this.children.push(child);
      return child;
    }
  }

  function findById(node, id) {
    if (node.id === id) return node;
    for (const c of node.children ?? []) {
      const hit = findById(c, id);
      if (hit) return hit;
    }
    return null;
  }

  function findByClass(node, cls) {
    if (typeof node.className === 'string' && node.className.split(/\s+/).includes(cls)) {
      return node;
    }
    for (const c of node.children ?? []) {
      const hit = findByClass(c, cls);
      if (hit) return hit;
    }
    return null;
  }

  const fakeDoc = {
    head: null,
    activeElement: null,
    listeners: new Map(),
    createElement(tag) {
      return new FakeElement(tag, fakeDoc);
    },
    getElementById(id) {
      return findById(this.head, id);
    },
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    },
  };
  fakeDoc.head = new FakeElement('head', fakeDoc);

  const shadowHost = new FakeElement('div', fakeDoc);
  const shadowRoot = new FakeShadowRoot(fakeDoc, shadowHost);
  const container = new FakeElement('div', fakeDoc);
  shadowRoot.appendChild(container);
  // In a real browser, document.activeElement points to the shadow host, NOT findInput!
  fakeDoc.activeElement = shadowHost;

  globalThis.ShadowRoot = FakeShadowRoot;
  globalThis.document = fakeDoc;
  globalThis.window = {
    devicePixelRatio: 1,
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.requestAnimationFrame = () => 1;
  globalThis.cancelAnimationFrame = () => {};

  return {
    doc: fakeDoc,
    shadowHost,
    shadowRoot,
    container,
    findByClass,
    cleanup() {
      globalThis.window = prevWindow;
      globalThis.document = prevDocument;
      globalThis.ShadowRoot = prevShadowRoot;
      globalThis.requestAnimationFrame = prevRaf;
      globalThis.cancelAnimationFrame = prevCaf;
    },
  };
}

test('stale gen1 ViewerEngine handle rejects reads and frees safely without calling into gen2 WASM heap', async () => {
  resetViewerWasmRuntime();
  let initCalls = 0;
  const freeLog = [];
  const destroyRawLog = [];
  let gen1ReadOnGen2 = false;

  const pkgLoader = async () => {
    const myGen = ++initCalls;
    class FakeViewerEngine {
      constructor() {
        this._gen = myGen;
      }
      sheet_count() {
        if (this._gen !== initCalls) {
          gen1ReadOnGen2 = true;
          throw new WebAssembly.RuntimeError('memory access out of bounds');
        }
        return 1;
      }
      free() {
        freeLog.push({ instanceGen: this._gen, activeGen: initCalls });
      }
      __destroy_into_raw() {
        destroyRawLog.push({ instanceGen: this._gen, activeGen: initCalls });
        return 1;
      }
    }
    return {
      default: async () => ({ memory: new WebAssembly.Memory({ initial: 1 }) }),
      ViewerEngine: FakeViewerEngine,
      __rspreadsheet_reset() {},
    };
  };

  const wasmBytes = new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00]);
  try {
    const gen1Binding = await initViewerWasm({ wasmUrl: wasmBytes, pkgLoader });
    const v1 = new gen1Binding.ViewerEngine();
    const v2 = new gen1Binding.ViewerEngine();
    assert.equal(v1.sheet_count(), 1);
    assert.equal(v2.sheet_count(), 1);

    // v1 traps and resets the viewer runtime; gen2 initializes cleanly.
    resetViewerWasmRuntime();
    const gen2Binding = await initViewerWasm({ wasmUrl: wasmBytes, pkgLoader });
    const v1Fresh = new gen2Binding.ViewerEngine();
    assert.equal(v1Fresh.sheet_count(), 1);

    // Stale gen1 handle v2 MUST NOT call into gen2 WASM memory!
    assert.throws(
      () => v2.sheet_count(),
      (err) => err && err.code === 'WASM_NOT_INITIALIZED',
      'stale gen1 ViewerEngine must fail with WASM_NOT_INITIALIZED instead of hitting gen2 WASM heap',
    );
    assert.equal(gen1ReadOnGen2, false, 'raw gen1 pointer must never execute against gen2 WASM');

    // Calling free() on stale v2 MUST unregister via __destroy_into_raw(), NOT call gen2 free()!
    v2.free();
    assert.equal(
      freeLog.some((entry) => entry.instanceGen === 1 && entry.activeGen === 2),
      false,
      'stale gen1 ViewerEngine.free() must never call wasm-bindgen dealloc on gen2 memory',
    );
    assert.ok(
      destroyRawLog.some((entry) => entry.instanceGen === 1),
      'stale gen1 ViewerEngine.free() must call __destroy_into_raw() to release FinalizationRegistry',
    );

    v1Fresh.free();
  } finally {
    resetViewerWasmRuntime();
  }
});

test('Shadow DOM find bar keeps ArrowLeft, Ctrl+A, and Copy without grid stealing input', () => {
  const dom = createFakeShadowDom();
  try {
    const viewer = mount(dom.container);
    const rootEl = dom.findByClass(dom.container, 'rsv-root');
    const findInput = dom.findByClass(dom.container, 'rsv-find-input');
    assert.ok(rootEl && findInput);

    // Open Find bar; focus moves to findInput inside ShadowRoot while document.activeElement stays shadowHost!
    viewer.openFind();
    assert.equal(dom.shadowRoot.activeElement, findInput);
    assert.equal(dom.doc.activeElement, dom.shadowHost);

    // ArrowLeft and Ctrl+A bubbling to rootEl while findInput is focused in Shadow DOM MUST NOT call preventDefault()
    for (const evProps of [
      { key: 'ArrowLeft', ctrlKey: false },
      { key: 'a', ctrlKey: true },
    ]) {
      let prevented = false;
      rootEl.dispatchEvent({
        type: 'keydown',
        ...evProps,
        target: findInput,
        preventDefault() {
          prevented = true;
        },
        stopPropagation() {},
      });
      assert.equal(
        prevented,
        false,
        `Shadow DOM grid must not steal ${evProps.ctrlKey ? 'Ctrl+' : ''}${evProps.key} from findInput`,
      );
    }

    // Copy event while findInput is focused in Shadow DOM MUST NOT be hijacked by grid
    let copyPrevented = false;
    rootEl.dispatchEvent({
      type: 'copy',
      target: findInput,
      clipboardData: { setData() {} },
      preventDefault() {
        copyPrevented = true;
      },
    });
    assert.equal(copyPrevented, false, 'Shadow DOM grid must not hijack copy inside findInput');

    viewer.destroy();
  } finally {
    dom.cleanup();
  }
});

test('viewer traps on post-recalculation reload reset WASM runtime cleanly', async () => {
  resetViewerWasmRuntime();
  const dom = createFakeShadowDom();
  let loadCalls = 0;
  let resets = 0;

  const pkgLoader = async () => {
    class FakeViewerEngine {
      load_xlsx() {
        loadCalls += 1;
        if (loadCalls === 2) {
          throw new WebAssembly.RuntimeError('unreachable');
        }
      }
      has_uncached_formulas() {
        return loadCalls === 1;
      }
      set_locale() {}
      set_theme() {}
      set_timezone_offset_minutes() {}
      list_sheets_json() {
        return JSON.stringify([{ index: 0, name: 'Sheet1', hidden: false }]);
      }
      active_sheet_index() {
        return 0;
      }
      sheet_metrics_json() {
        return JSON.stringify({
          rowCount: 10,
          colCount: 5,
          defaultRowHeightPx: 24,
          defaultColWidthPx: 100,
          rowHeaderWidthPx: 44,
          colHeaderHeightPx: 28,
          frozenRows: 0,
          frozenCols: 0,
          frozenWidthPx: 0,
          frozenHeightPx: 0,
          totalWidth: 500,
          totalHeight: 240,
          showGridlines: true,
          showFormulas: false,
        });
      }
      sheet_drawings_json() {
        return '[]';
      }
      set_selection() {}
      render_viewport() {
        return new Uint8Array(0);
      }
      free() {}
      __destroy_into_raw() {
        return 1;
      }
    }
    return {
      default: async () => ({ memory: new WebAssembly.Memory({ initial: 1 }) }),
      ViewerEngine: FakeViewerEngine,
      __rspreadsheet_reset() {
        resets += 1;
      },
    };
  };

  try {
    const wasmBytes = new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00]);
    const zipDummy = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]);
    const evaluatedDummy = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4]);
    const viewer = mount(dom.container, {
      wasmUrl: wasmBytes,
      pkgLoader,
      recalculateXlsx: async () => evaluatedDummy,
    });

    await assert.rejects(
      () => viewer.load(zipDummy),
      (err) => err && err.code === 'WASM_TRAPPED',
      'trap during second load_xlsx(evaluated) must surface WASM_TRAPPED and reset runtime',
    );
    assert.ok(resets >= 1, 'runtime reset must be invoked after trap on evaluated reload');

    // Next load must recover seamlessly on fresh gen2 instance!
    const ready = await viewer.load(zipDummy);
    assert.equal(ready.sheetCount, 1);

    viewer.destroy();
  } finally {
    resetViewerWasmRuntime();
    dom.cleanup();
  }
});
