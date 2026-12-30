/**
 * Lightweight deterministic Shadow DOM & Canvas stub for Node unit tests of RSpreadsheetElement.
 */

import { RSpreadsheetElement } from '../dist/index.js';

export class MiniEvent {
  constructor(type, init = {}) {
    this.type = type;
    this.key = init.key ?? '';
    this.ctrlKey = Boolean(init.ctrlKey);
    this.shiftKey = Boolean(init.shiftKey);
    this.altKey = Boolean(init.altKey);
    this.metaKey = Boolean(init.metaKey);
    this.deltaY = init.deltaY ?? 0;
    this.deltaX = init.deltaX ?? 0;
    this.deltaMode = 0;
    this.detail = init.detail ?? 0;
    this.bubbles = Boolean(init.bubbles);
    this.composed = Boolean(init.composed);
    this.target = init.target ?? null;
    this.cancelable = init.cancelable ?? true;
    this.defaultPrevented = false;
  }
  preventDefault() {
    if (this.cancelable) this.defaultPrevented = true;
  }
  stopPropagation() {}
}

function createCanvas2dStub(canvas) {
  return {
    canvas,
    save() {},
    restore() {},
    scale() {},
    translate() {},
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
    createLinearGradient: () => ({ addColorStop() {} }),
    measureText: (t) => ({ width: String(t).length * 7 }),
  };
}

function createClassList(owner) {
  return {
    contains: (cls) => owner.className.split(/\s+/).includes(cls),
    add: (...cs) => {
      const set = new Set(owner.className.split(/\s+/).filter(Boolean));
      cs.forEach((c) => set.add(c));
      owner.className = [...set].join(' ');
    },
    remove: (...cs) => {
      const set = new Set(owner.className.split(/\s+/).filter(Boolean));
      cs.forEach((c) => set.delete(c));
      owner.className = [...set].join(' ');
    },
  };
}

export class MiniEl {
  constructor(tag, focusState) {
    this.tagName = tag.toUpperCase();
    this._focusState = focusState;
    this.className = '';
    this.dataset = {};
    this.style = { setProperty() {} };
    this.attrs = new Map();
    this.children = [];
    this.parentElement = null;
    this.listeners = new Map();
    this.hidden = false;
    this.disabled = false;
    this._value = '';
    this.selectedIndex = -1;
    this._text = '';
    this.title = '';
    this.rows = 2;
    this.tabIndex = -1;
    this.selectionStart = 0;
    this.selectionEnd = 0;
    this._innerHtml = '';
    this.classList = createClassList(this);
  }
  get value() {
    if (this.tagName === 'SELECT') {
      const opts = this.options;
      if (this.selectedIndex >= 0 && this.selectedIndex < opts.length) {
        return opts[this.selectedIndex].value;
      }
      return '';
    }
    return this._value;
  }
  set value(v) {
    const str = String(v);
    if (this.tagName === 'SELECT') {
      const idx = this.options.findIndex((o) => o.value === str);
      this.selectedIndex = idx;
      this._value = idx >= 0 ? str : '';
      return;
    }
    this._value = str;
  }
  get textContent() {
    return this.children.length > 0 ? this.children.map((c) => c.textContent).join('') : this._text;
  }
  set textContent(v) {
    for (const c of this.children) c.parentElement = null;
    this.children = [];
    this._text = String(v);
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
      const bar = new MiniEl('span', this._focusState);
      bar.className = 'rs-swatch-bar';
      this.appendChild(bar);
    }
  }
  matches(sel) {
    if (sel === ':focus-visible') return true;
    return sel.split(',').some((s) => {
      const t = s.trim();
      if (t === 'button') return this.tagName === 'BUTTON';
      if (t === 'select') return this.tagName === 'SELECT';
      if (t === '[role="radio"]') return this.getAttribute('role') === 'radio';
      if (t === '[role="button"]') return this.getAttribute('role') === 'button';
      return false;
    });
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
    if (typeof child === 'string') {
      const t = new MiniEl('#text', this._focusState);
      t._text = child;
      t.parentElement = this;
      this.children.push(t);
      return t;
    }
    if (child && typeof child === 'object') {
      if (child.parentElement) {
        const idx = child.parentElement.children.indexOf(child);
        if (idx >= 0) child.parentElement.children.splice(idx, 1);
      }
      child.parentElement = this;
      this.children.push(child);
      if (this.tagName === 'SELECT' && child.tagName === 'OPTION' && this.selectedIndex < 0) {
        this.selectedIndex = 0;
      }
    }
    return child;
  }
  append(...nodes) {
    nodes.forEach((n) => this.appendChild(n));
  }
  replaceChildren(...nodes) {
    for (const c of this.children) c.parentElement = null;
    this.children = [];
    this.append(...nodes);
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
    if (!ev.target) ev.target = this;
    for (const fn of [...(this.listeners.get(ev.type) ?? [])]) fn(ev);
    return !ev.defaultPrevented;
  }
  click() {
    this.dispatchEvent(new MiniEvent('click', { bubbles: true, cancelable: true, detail: 1 }));
  }
  focus() {
    if (this._focusState) this._focusState.active = this;
  }
  select() {
    this.selectionStart = 0;
    this.selectionEnd = this.value.length;
  }
  setSelectionRange(a, b) {
    this.selectionStart = a;
    this.selectionEnd = b;
  }
  getBoundingClientRect() {
    return { left: 0, top: 0, width: 1280, height: 720, right: 1280, bottom: 720 };
  }
  getRootNode() {
    return this.parentElement ? this.parentElement.getRootNode() : this;
  }
  getContext() {
    return createCanvas2dStub(this);
  }
  querySelector(sel) {
    return this.querySelectorAll(sel)[0] ?? null;
  }
  querySelectorAll(sel) {
    const cls = sel.startsWith('.') && !sel.includes('[') ? sel.slice(1) : null;
    const attrMatch = /^(?:[a-z0-9_.-]+)?\[([a-z-]+)="([^"]+)"\]$/i.exec(sel);
    const tagOnly = /^[a-z]+$/i.test(sel) ? sel.toUpperCase() : null;
    const out = [];
    const walk = (node) => {
      for (const c of node.children) {
        if (cls && c.className.split(/\s+/).includes(cls)) {
          out.push(c);
        } else if (attrMatch) {
          const attrName = attrMatch[1];
          const attrVal = attrMatch[2];
          const dsKey = attrName.startsWith('data-')
            ? attrName.slice(5).replace(/-([a-z])/g, (_, ch) => ch.toUpperCase())
            : null;
          if (c.getAttribute(attrName) === attrVal || (dsKey && c.dataset[dsKey] === attrVal)) {
            out.push(c);
          }
        } else if (tagOnly && c.tagName === tagOnly) {
          out.push(c);
        }
        walk(c);
      }
    };
    walk(this);
    return out;
  }
}

function createMiniWindow() {
  const winListeners = new Map();
  return {
    devicePixelRatio: 1,
    matchMedia: () => ({ matches: false, addEventListener() {}, removeEventListener() {} }),
    addEventListener(type, fn) {
      if (!winListeners.has(type)) winListeners.set(type, new Set());
      winListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      winListeners.get(type)?.delete(fn);
    },
    dispatchEvent(ev) {
      for (const fn of [...(winListeners.get(ev.type) ?? [])]) fn(ev);
    },
  };
}

export function installMiniDom() {
  const saved = {
    doc: globalThis.document,
    win: globalThis.window,
    ro: globalThis.ResizeObserver,
    ce: globalThis.CustomEvent,
  };
  const focusState = { active: null };

  globalThis.CustomEvent = MiniEvent;
  globalThis.ResizeObserver = class {
    observe() {}
    disconnect() {}
  };
  globalThis.document = {
    hidden: false,
    defaultView: null,
    createElement: (tag) => new MiniEl(tag, focusState),
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.window = createMiniWindow();

  return {
    focusState,
    makeEl(backend) {
      const el = new RSpreadsheetElement();
      const hostProto = new MiniEl('r-spreadsheet', focusState);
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
        const sr = new MiniEl('shadow-root', focusState);
        Object.defineProperty(sr, 'activeElement', { get: () => focusState.active });
        this.shadowRoot = sr;
        return sr;
      };
      if (backend) el.attachBackend(backend);
      return el;
    },
    restore() {
      globalThis.document = saved.doc;
      globalThis.window = saved.win;
      globalThis.ResizeObserver = saved.ro;
      globalThis.CustomEvent = saved.ce;
    },
  };
}
