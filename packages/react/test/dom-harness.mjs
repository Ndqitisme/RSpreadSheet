/**
 * Lightweight faithful DOM & Custom Elements test harness for exercising
 * real `react-dom/client` (`createRoot`, `StrictMode`, `act`) and real
 * `@rspreadsheet/core` (`RSpreadsheetController`, `StandaloneLightBackend`,
 * `PluginRegistry`) inside `node --test` without heavy external DOM packages.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { RSpreadsheetController } from '@rspreadsheet/core';

class MockStyleDeclaration {
  #props = new Map();

  setProperty(name, value) {
    if (value == null || value === '') {
      this.#props.delete(name);
    } else {
      this.#props.set(name, String(value));
    }
  }

  removeProperty(name) {
    const prev = this.#props.get(name) ?? '';
    this.#props.delete(name);
    return prev;
  }

  getPropertyValue(name) {
    return this.#props.get(name) ?? '';
  }

  toJSON() {
    return Object.fromEntries(this.#props);
  }
}

function createStyleProxy() {
  const target = new MockStyleDeclaration();
  return new Proxy(target, {
    get(obj, prop, receiver) {
      if (prop in obj) {
        const val = Reflect.get(obj, prop, obj);
        return typeof val === 'function' ? val.bind(obj) : val;
      }
      if (typeof prop === 'string') {
        return obj.getPropertyValue(prop);
      }
      return Reflect.get(obj, prop, receiver);
    },
    set(obj, prop, value) {
      if (typeof prop === 'string') {
        obj.setProperty(prop, value);
        return true;
      }
      return Reflect.set(obj, prop, value);
    },
  });
}

class MockNode {
  constructor(nodeType, nodeName, ownerDocument) {
    this.nodeType = nodeType;
    this.nodeName = nodeName;
    this.ownerDocument = ownerDocument;
    this.parentNode = null;
    this.childNodes = [];
    this._listeners = new Map();
  }

  get parentElement() {
    return this.parentNode && this.parentNode.nodeType === 1 ? this.parentNode : null;
  }

  get firstChild() {
    return this.childNodes[0] ?? null;
  }

  get lastChild() {
    return this.childNodes[this.childNodes.length - 1] ?? null;
  }

  get nextSibling() {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx >= 0 ? (this.parentNode.childNodes[idx + 1] ?? null) : null;
  }

  get previousSibling() {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx > 0 ? (this.parentNode.childNodes[idx - 1] ?? null) : null;
  }

  appendChild(child) {
    if (child.nodeType === 11) {
      const items = [...child.childNodes];
      for (const item of items) {
        this.appendChild(item);
      }
      return child;
    }
    if (child.parentNode) {
      child.parentNode.removeChild(child);
    }
    child.parentNode = this;
    this.childNodes.push(child);
    if (typeof child.connectedCallback === 'function' && this.isConnected) {
      child.connectedCallback();
    }
    return child;
  }

  insertBefore(newNode, refNode) {
    if (!refNode) {
      return this.appendChild(newNode);
    }
    if (newNode.nodeType === 11) {
      const items = [...newNode.childNodes];
      for (const item of items) {
        this.insertBefore(item, refNode);
      }
      return newNode;
    }
    if (newNode.parentNode) {
      newNode.parentNode.removeChild(newNode);
    }
    const idx = this.childNodes.indexOf(refNode);
    if (idx < 0) {
      return this.appendChild(newNode);
    }
    newNode.parentNode = this;
    this.childNodes.splice(idx, 0, newNode);
    if (typeof newNode.connectedCallback === 'function' && this.isConnected) {
      newNode.connectedCallback();
    }
    return newNode;
  }

  removeChild(child) {
    const idx = this.childNodes.indexOf(child);
    if (idx >= 0) {
      this.childNodes.splice(idx, 1);
      child.parentNode = null;
      if (typeof child.disconnectedCallback === 'function') {
        child.disconnectedCallback();
      }
    }
    return child;
  }

  get isConnected() {
    let cur = this;
    while (cur) {
      if (cur.nodeType === 9) return true;
      cur = cur.parentNode;
    }
    return false;
  }

  addEventListener(type, listener) {
    let set = this._listeners.get(type);
    if (!set) {
      set = new Set();
      this._listeners.set(type, set);
    }
    set.add(listener);
  }

  removeEventListener(type, listener) {
    const set = this._listeners.get(type);
    if (set) {
      set.delete(listener);
    }
  }

  dispatchEvent(event) {
    const set = this._listeners.get(event.type);
    if (set) {
      for (const listener of [...set]) {
        listener.call(this, event);
      }
    }
    return !event.defaultPrevented;
  }

  getListenerCount(type) {
    return this._listeners.get(type)?.size ?? 0;
  }
}

class MockTextNode extends MockNode {
  constructor(data, ownerDocument) {
    super(3, '#text', ownerDocument);
    this.nodeValue = String(data);
  }

  get data() {
    return this.nodeValue;
  }

  set data(v) {
    this.nodeValue = String(v);
  }

  get textContent() {
    return this.nodeValue;
  }

  set textContent(v) {
    this.nodeValue = String(v);
  }
}

class MockCommentNode extends MockNode {
  constructor(data, ownerDocument) {
    super(8, '#comment', ownerDocument);
    this.nodeValue = String(data);
  }
}

class MockDocumentFragment extends MockNode {
  constructor(ownerDocument) {
    super(11, '#document-fragment', ownerDocument);
  }
}

class MockHTMLElement extends MockNode {
  constructor(tagName, ownerDocument) {
    super(1, tagName.toUpperCase(), ownerDocument);
    this.tagName = tagName.toUpperCase();
    this.localName = tagName.toLowerCase();
    this.namespaceURI = 'http://www.w3.org/1999/xhtml';
    this.style = createStyleProxy();
    this._attrs = new Map();
    this.dataset = {};
  }

  get className() {
    return this._attrs.get('class') ?? '';
  }

  set className(val) {
    this.setAttribute('class', String(val));
  }

  get textContent() {
    return this.childNodes.map((c) => c.textContent ?? '').join('');
  }

  set textContent(val) {
    for (const child of [...this.childNodes]) {
      this.removeChild(child);
    }
    if (val !== '' && val != null) {
      this.appendChild(new MockTextNode(val, this.ownerDocument));
    }
  }

  get innerHTML() {
    return this.textContent;
  }

  set innerHTML(val) {
    this.textContent = val;
  }

  setAttribute(name, value) {
    const key = String(name).toLowerCase();
    const prev = this._attrs.has(key) ? this._attrs.get(key) : null;
    const next = String(value);
    this._attrs.set(key, next);
    if (typeof this.attributeChangedCallback === 'function' && prev !== next) {
      this.attributeChangedCallback(key, prev, next);
    }
  }

  getAttribute(name) {
    const key = String(name).toLowerCase();
    return this._attrs.has(key) ? this._attrs.get(key) : null;
  }

  hasAttribute(name) {
    return this._attrs.has(String(name).toLowerCase());
  }

  removeAttribute(name) {
    const key = String(name).toLowerCase();
    if (!this._attrs.has(key)) return;
    const prev = this._attrs.get(key);
    this._attrs.delete(key);
    if (typeof this.attributeChangedCallback === 'function') {
      this.attributeChangedCallback(key, prev, null);
    }
  }

  setAttributeNS(_ns, name, value) {
    this.setAttribute(name, value);
  }

  contains(other) {
    let cur = other;
    while (cur) {
      if (cur === this) return true;
      cur = cur.parentNode;
    }
    return false;
  }

  focus() {}
  blur() {}
}

/**
 * Faithful headless `<r-spreadsheet>` element backed by real `RSpreadsheetController`,
 * real `StandaloneLightBackend`, and real `PluginRegistry`.
 */
export class MockRSpreadsheetElement extends MockHTMLElement {
  constructor(ownerDocument) {
    super('r-spreadsheet', ownerDocument);
    this.printPreviewCalls = 0;
    this.loadBytesCalls = 0;
    this.connectedCalls = 0;
    this.disconnectedCalls = 0;
    this.attributeChanges = [];
    this.canvasInvalidations = 0;
    this.canvasRenderNowCalls = 0;
    this.domChromeSyncCalls = 0;
    this.statusBarUpdates = 0;
    this.formulaInputEl = { value: '' };
    this.nameBoxEl = { value: 'A1' };

    const self = this;
    this.renderer = {
      setBackend(_next) {
        self.canvasInvalidations += 1;
      },
      invalidate() {
        self.canvasInvalidations += 1;
      },
      renderNow() {
        self.canvasRenderNowCalls += 1;
      },
    };

    this.inputController = {
      currentActiveCell: { row: 0, col: 0 },
      isEditing: false,
      setBackend(_next) {},
      repositionTextareaMirror() {},
      notifyRemoteDeltaApplied() {
        const ac = this.currentActiveCell;
        if (ac) {
          self.backend.setSelectionState({
            activeCell: { ...ac },
            primaryRange: {
              startRow: ac.row,
              startCol: ac.col,
              endRow: ac.row,
              endCol: ac.col,
            },
            extraRanges: [],
            copyRange: null,
            isCut: false,
          });
          if (!this.isEditing) {
            const snap = self.backend.getCellSnapshot(
              self.backend.getActiveSheetIndex(),
              ac.row,
              ac.col,
            );
            self.formulaInputEl.value = snap.formula ?? snap.editText;
          }
        }
        self.statusBarUpdates += 1;
        self.renderer.invalidate();
      },
    };

    this.controller = new RSpreadsheetController({
      onUiInvalidate: () => this.syncDomChrome(),
      onEdit: (edit) => {
        const { kind, sheetIndex, row, col } = edit;
        const snapshot =
          kind === 'cell-input'
            ? { snapshot: this.backend.getCellSnapshot(sheetIndex, row, col) }
            : {};
        this.dispatchEvent(
          new globalThis.CustomEvent('rs-cell-change', { detail: { ...edit, ...snapshot } }),
        );
        this.renderer?.invalidate();
        this.syncDomChrome();
        const { row: r, col: c } = this.inputController.currentActiveCell;
        const active = this.backend.getCellSnapshot(this.backend.getActiveSheetIndex(), r, c);
        this.formulaInputEl.value = active.formula ?? active.editText;
      },
      onSheetChange: (ev) => {
        this.syncDomChrome();
        this.inputController?.repositionTextareaMirror();
        this.renderer?.invalidate();
        if (typeof globalThis.CustomEvent !== 'undefined') {
          this.dispatchEvent(
            new globalThis.CustomEvent('rs-sheet-change', {
              detail: ev,
              bubbles: true,
            }),
          );
        }
      },
    });
  }

  get backend() {
    return this.controller.backend;
  }

  set backend(next) {
    this.controller.backend = next;
    this.renderer?.setBackend(next);
    this.inputController?.setBackend(next);
    this.syncDomChrome();
  }

  get plugins() {
    return this.controller.plugins;
  }

  commitActiveEdit() {
    return true;
  }

  syncDomChrome() {
    this.domChromeSyncCalls += 1;
    this.statusBarUpdates += 1;
  }

  reportUiError(source, err, fallbackGuidance = 'Unexpected error') {
    const message =
      err instanceof Error && err.message.trim().length > 0
        ? err.message.trim()
        : fallbackGuidance;
    const code =
      err && typeof err === 'object' && 'code' in err ? err.code : undefined;
    if (typeof globalThis.CustomEvent !== 'undefined') {
      this.dispatchEvent(
        new globalThis.CustomEvent('rs-error', {
          detail: {
            source,
            ...(code !== undefined ? { code } : {}),
            message,
            cause: err,
          },
          bubbles: true,
        }),
      );
    }
    return message;
  }

  connectedCallback() {
    this.connectedCalls += 1;
  }

  disconnectedCallback() {
    this.disconnectedCalls += 1;
  }

  get isViewerMode() {
    return this.hasAttribute('viewer') || this.getAttribute('mode') === 'viewer';
  }

  get readOnly() {
    return this.hasAttribute('readonly') || this.isViewerMode;
  }

  attributeChangedCallback(name, oldValue, newValue) {
    this.attributeChanges.push({ name, oldValue, newValue });
    switch (name) {
      case 'theme': {
        const pref =
          newValue === 'dark' || newValue === 'auto' || newValue === 'light'
            ? newValue
            : 'light';
        this.controller.setThemePreference(pref);
        break;
      }
      case 'mode': {
        this.controller.setMode(newValue === 'table' ? 'table' : 'sheet');
        break;
      }
      case 'locale': {
        this.controller.setLocale(newValue && newValue.trim().length > 0 ? newValue.trim() : 'vi-VN');
        break;
      }
      default:
        break;
    }
  }

  async loadBytes(bytes, recalculate = false) {
    this.loadBytesCalls += 1;
    await this.backend.loadBytes(bytes, recalculate);
  }

  async saveXlsx() {
    return this.backend.saveXlsx();
  }

  getUnsupportedContent() {
    return (
      this.backend.getUnsupportedContent?.() ?? {
        hasUnsupported: false,
        protectedSheets: [],
        externalFormulaCount: 0,
        externalFormulaSheets: [],
        controlCount: 0,
        controlSheets: [],
        oleObjectCount: 0,
        oleObjectSheets: [],
      }
    );
  }

  clearUnsupportedContent() {
    this.backend.clearUnsupportedContent?.();
  }

  async confirmOverwriteSave(options) {
    const report = this.getUnsupportedContent();
    if (!report.hasUnsupported) return 'continue';
    const ev = new globalThis.CustomEvent('rs-save-warning', {
      detail: { report, format: options?.format ?? 'xlsx' },
      bubbles: true,
      composed: true,
      cancelable: true,
    });
    const notCanceled = this.dispatchEvent(ev);
    return !notCanceled || ev.defaultPrevented ? 'cancel' : 'continue';
  }

  async saveCsv(sheetIdx, delimiter = 0x2c, utf8Bom = true) {
    return this.backend.saveCsv(
      sheetIdx ?? this.backend.getActiveSheetIndex(),
      delimiter,
      utf8Bom,
    );
  }

  attachCollabSession(session, displayName = 'User') {
    return this.controller.attachCollabSession(session, { displayName });
  }

  generatePrintHtml(setupOverride) {
    return this.controller.generatePrintHtml(
      this.getAttribute('title') || 'RSpreadsheet',
      setupOverride,
    );
  }

  openPrintPreview() {
    this.printPreviewCalls += 1;
  }

  setTheme(pref) {
    this.setAttribute('theme', pref);
  }
}

class MockDocument extends MockNode {
  constructor() {
    super(9, '#document', null);
    this.ownerDocument = this;
    this.documentElement = new MockHTMLElement('html', this);
    this.body = new MockHTMLElement('body', this);
    this.head = new MockHTMLElement('head', this);
    this.documentElement.appendChild(this.head);
    this.documentElement.appendChild(this.body);
    this.appendChild(this.documentElement);
    this.activeElement = this.body;
    this.defaultView = null;
  }

  createElement(tagName) {
    const lower = String(tagName).toLowerCase();
    if (lower === 'r-spreadsheet') {
      return new MockRSpreadsheetElement(this);
    }
    return new MockHTMLElement(lower, this);
  }

  createElementNS(_ns, tagName) {
    return this.createElement(tagName);
  }

  createTextNode(text) {
    return new MockTextNode(text, this);
  }

  createComment(text) {
    return new MockCommentNode(text, this);
  }

  createDocumentFragment() {
    return new MockDocumentFragment(this);
  }
}

class MockCustomEvent {
  constructor(type, init = {}) {
    this.type = type;
    this.detail = init.detail;
    this.bubbles = Boolean(init.bubbles);
    this.cancelable = Boolean(init.cancelable);
    this.defaultPrevented = false;
  }

  preventDefault() {
    if (this.cancelable) {
      this.defaultPrevented = true;
    }
  }
}

/**
 * Installs a self-contained browser-like global DOM environment and returns a `cleanup()`
 * function that restores every global cleanly.
 */
export function installMockDom() {
  const prev = {
    window: globalThis.window,
    document: globalThis.document,
    Node: globalThis.Node,
    Element: globalThis.Element,
    HTMLElement: globalThis.HTMLElement,
    HTMLIFrameElement: globalThis.HTMLIFrameElement,
    HTMLInputElement: globalThis.HTMLInputElement,
    HTMLTextAreaElement: globalThis.HTMLTextAreaElement,
    Document: globalThis.Document,
    ShadowRoot: globalThis.ShadowRoot,
    CustomEvent: globalThis.CustomEvent,
    customElements: globalThis.customElements,
    IS_REACT_ACT_ENVIRONMENT: globalThis.IS_REACT_ACT_ENVIRONMENT,
  };

  class MockHTMLIFrameElement extends MockHTMLElement {}
  class MockHTMLInputElement extends MockHTMLElement {}
  class MockHTMLTextAreaElement extends MockHTMLElement {}
  class MockShadowRoot extends MockNode {}

  const doc = new MockDocument();
  const registry = new Map();

  const customElementsMock = {
    define(name, ctor) {
      if (!registry.has(name)) {
        registry.set(name, ctor);
      }
    },
    get(name) {
      return registry.get(name);
    },
    upgrade() {},
  };

  const win = {
    document: doc,
    Node: MockNode,
    Element: MockHTMLElement,
    HTMLElement: MockHTMLElement,
    HTMLIFrameElement: MockHTMLIFrameElement,
    HTMLInputElement: MockHTMLInputElement,
    HTMLTextAreaElement: MockHTMLTextAreaElement,
    Document: MockDocument,
    ShadowRoot: MockShadowRoot,
    CustomEvent: MockCustomEvent,
    customElements: customElementsMock,
    navigator: globalThis.navigator ?? { userAgent: 'node', platform: 'node' },
    addEventListener() {},
    removeEventListener() {},
  };
  doc.defaultView = win;

  // Node 20 has no global `navigator`, which React DOM reads when it loads.
  globalThis.navigator ??= win.navigator;
  globalThis.window = win;
  globalThis.document = doc;
  globalThis.Node = MockNode;
  globalThis.Element = MockHTMLElement;
  globalThis.HTMLElement = MockHTMLElement;
  globalThis.HTMLIFrameElement = MockHTMLIFrameElement;
  globalThis.HTMLInputElement = MockHTMLInputElement;
  globalThis.HTMLTextAreaElement = MockHTMLTextAreaElement;
  globalThis.Document = MockDocument;
  globalThis.ShadowRoot = MockShadowRoot;
  globalThis.CustomEvent = MockCustomEvent;
  globalThis.customElements = customElementsMock;
  globalThis.IS_REACT_ACT_ENVIRONMENT = true;

  return {
    document: doc,
    window: win,
    customElements: customElementsMock,
    createContainer() {
      const div = doc.createElement('div');
      doc.body.appendChild(div);
      return div;
    },
    cleanup() {
      for (const [k, v] of Object.entries(prev)) {
        if (v === undefined) {
          delete globalThis[k];
        } else {
          globalThis[k] = v;
        }
      }
    },
  };
}
