/**
 * `@rspreadsheet/viewer` — Comprehensive Unit, WASM Integration, Vue 2.7/3 & Byte Budget Test Suite.
 * Run with: `node --test packages/viewer/test/viewer.test.mjs`
 * Licensed under MIT OR Apache-2.0.
 */

import test, { describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import zlib from 'node:zlib';

import {
  OLE2_MAGIC,
  isOle2Magic,
  isZipMagic,
  hasOle2EncryptedMarker,
  sniffSpreadsheetBytes,
  normalizeViewerSource,
  getViewerStrings,
  resolveViewerLocale,
  writeClipboardPayload,
  writeClipboardSyncFallback,
  initViewerWasm,
  resetViewerWasmRuntime,
  resolveAssetBaseUrl,
  isWasmTrapError,
  init,
  mount,
  preview,
  createVue2Component,
  createVue3Component,
} from '../dist/index.js';
import RSpreadsheetViewerVue2 from '../dist/vue2.js';

const TEST_DIR = path.dirname(fileURLToPath(import.meta.url));
const DIST_DIR = path.resolve(TEST_DIR, '../dist');

/* ============================================================================
 * Minimal Pure-JS Valid OpenXML (.xlsx) ZIP Builder for Synthetic Test Fixtures
 * (Zero external deps, zero customer data — synthetic Vietnamese/CJK/formula fixtures)
 * ============================================================================ */

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function buildStoredZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const [name, content] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const dataBytes = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const crc = crc32(dataBytes);

    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(0, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0x0021, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(dataBytes.length, 18);
    local.writeUInt32LE(dataBytes.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(0, 28);
    nameBytes.copy(local, 30);

    localParts.push(local, dataBytes);

    const central = Buffer.alloc(46 + nameBytes.length);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(0, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x0021, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(dataBytes.length, 20);
    central.writeUInt32LE(dataBytes.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    nameBytes.copy(central, 46);

    centralParts.push(central);
    offset += local.length + dataBytes.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return new Uint8Array(Buffer.concat([...localParts, centralBuf, eocd]));
}

function makeSyntheticXlsx({ uncachedFormula = false } = {}) {
  const formulaCell = uncachedFormula
    ? '<c r="C2"><f>B2*2</f></c>'
    : '<c r="C2"><f>B2*2</f><v>2469</v></c>';
  return buildStoredZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Đơn hàng" sheetId="1" r:id="rId1"/>
    <sheet name="SecretSheet" sheetId="2" state="hidden" r:id="rId2"/>
  </sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Mã đơn</t></is></c>
      <c r="B1" t="inlineStr"><is><t>中文标签</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Total</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>0012345</t></is></c>
      <c r="B2"><v>1234.5</v></c>
      ${formulaCell}
    </row>
  </sheetData>
</worksheet>`,
    ],
    [
      'xl/worksheets/sheet2.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>HiddenData</t></is></c></row></sheetData>
</worksheet>`,
    ],
  ]);
}

/* ============================================================================
 * Minimal Mock DOM for Headless `mount()` / `preview()` / Vue Tests
 * ============================================================================ */

function installMinimalMockDom() {
  const prevWindow = globalThis.window;
  const prevDocument = globalThis.document;
  const prevShadowRoot = globalThis.ShadowRoot;
  const prevRaf = globalThis.requestAnimationFrame;
  const prevCaf = globalThis.cancelAnimationFrame;

  let mockDocument;

  const canvasOps = [];
  const createRecordingCtx = () => {
    const ops = [];
    canvasOps.push(ops);
    const ctx = {
      fillStyle: '',
      strokeStyle: '',
      lineWidth: 1,
      lineCap: 'butt',
      lineJoin: 'miter',
      font: '',
      textAlign: 'left',
      textBaseline: 'alphabetic',
      save() {},
      restore() {},
      setTransform() {},
      fillRect() {},
      clearRect() {},
      strokeRect() {},
      beginPath() {
        ops.push({ op: 'beginPath' });
      },
      closePath() {
        ops.push({ op: 'closePath' });
      },
      moveTo(x, y) {
        ops.push({ op: 'moveTo', x, y });
      },
      lineTo(x, y) {
        ops.push({ op: 'lineTo', x, y });
      },
      quadraticCurveTo(cpx, cpy, x, y) {
        ops.push({ op: 'quadraticCurveTo', cpx, cpy, x, y });
      },
      arc() {},
      arcTo() {},
      rect(x, y, w, h) {
        ops.push({ op: 'rect', x, y, w, h });
      },
      ellipse() {},
      clip() {
        ops.push({ op: 'clip' });
      },
      fill() {
        ops.push({ op: 'fill', fillStyle: String(ctx.fillStyle).toLowerCase() });
      },
      stroke() {
        ops.push({ op: 'stroke', strokeStyle: String(ctx.strokeStyle).toLowerCase(), lineWidth: ctx.lineWidth });
      },
      setLineDash() {},
      fillText(text, x, y) {
        ops.push({ op: 'fillText', text: String(text), x, y, font: String(ctx.font) });
      },
      measureText(t) {
        return { width: String(t).length * 7 };
      },
      translate() {},
      rotate() {},
      scale() {},
      drawImage() {},
      createLinearGradient() {
        return { addColorStop() {} };
      },
    };
    return ctx;
  };

  class MockElement {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.children = [];
      this.parentNode = null;
      this.dataset = {};
      this.style = {};
      this.attrs = new Map();
      this.listeners = new Map();
      this.className = '';
      this.id = '';
      this.textContent = '';
      this.value = '';
      this.type = '';
      this.placeholder = '';
      this.title = '';
      this.tabIndex = -1;
      this.width = 800;
      this.height = 500;
      this.clientWidth = 800;
      this.clientHeight = 500;
      this.ownerDocument = mockDocument;
    }
    getRootNode() {
      return mockDocument;
    }
    appendChild(child) {
      child.parentNode = this;
      this.children.push(child);
      return child;
    }
    append(...nodes) {
      for (const n of nodes) this.appendChild(n);
    }
    replaceChildren(...nodes) {
      for (const c of this.children) c.parentNode = null;
      this.children = [];
      for (const n of nodes) this.appendChild(n);
    }
    remove() {
      if (this.parentNode) {
        this.parentNode.children = this.parentNode.children.filter((c) => c !== this);
        this.parentNode = null;
      }
    }
    setAttribute(k, v) {
      this.attrs.set(k, String(v));
    }
    addEventListener(type, fn) {
      if (!this.listeners.has(type)) this.listeners.set(type, new Set());
      this.listeners.get(type).add(fn);
    }
    removeEventListener(type, fn) {
      this.listeners.get(type)?.delete(fn);
    }
    dispatchEvent(ev) {
      const fns = this.listeners.get(ev.type);
      if (fns) {
        for (const fn of [...fns]) fn(ev);
      }
      return true;
    }
    contains(node) {
      if (node === this) return true;
      return this.children.some((c) => c.contains?.(node));
    }
    focus() {
      mockDocument.activeElement = this;
    }
    select() {}
    setSelectionRange() {}
    getBoundingClientRect() {
      return { left: 0, top: 0, width: 800, height: 500, right: 800, bottom: 500 };
    }
    getContext() {
      if (!this._ctx) {
        this._ctx = createRecordingCtx();
      }
      return this._ctx;
    }
  }

  const docListeners = new Map();
  mockDocument = {
    head: null,
    body: null,
    activeElement: null,
    scripts: [],
    currentScript: null,
    createElement: (tag) => new MockElement(tag),
    getElementById: (id) => mockDocument.head.children.find((c) => c.id === id) ?? null,
    querySelector: () => null,
    addEventListener(type, fn) {
      if (!docListeners.has(type)) docListeners.set(type, new Set());
      docListeners.get(type).add(fn);
    },
    removeEventListener(type, fn) {
      docListeners.get(type)?.delete(fn);
    },
    dispatchEvent(ev) {
      const fns = docListeners.get(ev.type);
      if (fns) {
        for (const fn of [...fns]) fn(ev);
      }
      return true;
    },
    execCommand: () => false,
  };
  mockDocument.head = new MockElement('head');
  mockDocument.body = new MockElement('body');

  class MockShadowRoot {}

  globalThis.ShadowRoot = MockShadowRoot;
  globalThis.document = mockDocument;
  globalThis.window = {
    isSecureContext: false,
    devicePixelRatio: 1,
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.requestAnimationFrame = (cb) => setTimeout(() => cb(Date.now()), 0);
  globalThis.cancelAnimationFrame = (id) => clearTimeout(id);

  return {
    document: mockDocument,
    canvasOps,
    createHost: () => new MockElement('div'),
    cleanup() {
      globalThis.window = prevWindow;
      globalThis.document = prevDocument;
      globalThis.ShadowRoot = prevShadowRoot;
      globalThis.requestAnimationFrame = prevRaf;
      globalThis.cancelAnimationFrame = prevCaf;
    },
  };
}

/* ============================================================================
 * 1. Format Sniffing, Source Normalization & i18n
 * ============================================================================ */

describe('Format sniffing, source normalization & localization', () => {
  test('sniffs empty, xlsx, xls (OLE2), encrypted OLE2, and unsupported files strictly by magic bytes', () => {
    assert.equal(sniffSpreadsheetBytes(new Uint8Array(0)), 'empty');
    assert.equal(sniffSpreadsheetBytes(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0])), 'xlsx');
    assert.equal(sniffSpreadsheetBytes(new Uint8Array([0x50, 0x4b, 0x05, 0x06, 0, 0])), 'xlsx');
    assert.equal(isZipMagic(new Uint8Array([0x50, 0x4b, 0x03, 0x04])), true);

    const ole2Xls = new Uint8Array(64);
    ole2Xls.set(OLE2_MAGIC, 0);
    assert.equal(isOle2Magic(ole2Xls), true);
    assert.equal(hasOle2EncryptedMarker(ole2Xls), false);
    assert.equal(sniffSpreadsheetBytes(ole2Xls), 'xls');

    const encMarker = Buffer.from('EncryptedPackage', 'utf16le');
    const ole2Enc = new Uint8Array(OLE2_MAGIC.length + encMarker.length + 16);
    ole2Enc.set(OLE2_MAGIC, 0);
    ole2Enc.set(encMarker, 16);
    assert.equal(hasOle2EncryptedMarker(ole2Enc), true);
    assert.equal(sniffSpreadsheetBytes(ole2Enc), 'encrypted_ole2');

    // Wrong file types: PDF, PNG, JPEG, HTML, plain text
    assert.equal(sniffSpreadsheetBytes(new TextEncoder().encode('%PDF-1.7\n')), 'unsupported');
    assert.equal(sniffSpreadsheetBytes(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a])), 'unsupported');
    assert.equal(sniffSpreadsheetBytes(new Uint8Array([0xff, 0xd8, 0xff, 0xe0])), 'unsupported');
    assert.equal(sniffSpreadsheetBytes(new TextEncoder().encode('<!DOCTYPE html><html></html>')), 'unsupported');
    assert.equal(sniffSpreadsheetBytes(new TextEncoder().encode('plain text not excel')), 'unsupported');
  });

  test('normalizes ArrayBuffer, Uint8Array, Blob, and URL string sources cleanly', async () => {
    const raw = new Uint8Array([1, 2, 3, 4]);
    assert.deepEqual(await normalizeViewerSource(raw), raw);
    assert.deepEqual(await normalizeViewerSource(raw.buffer), raw);
    assert.deepEqual(await normalizeViewerSource(new Blob([raw])), raw);

    const mockFetch = async (url) => {
      if (String(url).includes('404')) {
        return { ok: false, status: 404, arrayBuffer: async () => new ArrayBuffer(0) };
      }
      return { ok: true, status: 200, arrayBuffer: async () => raw.buffer };
    };
    assert.deepEqual(await normalizeViewerSource('http://example.test/a.xlsx', mockFetch), raw);
    await assert.rejects(
      () => normalizeViewerSource('http://example.test/404.xlsx', mockFetch),
      (err) => err.code === 'FETCH_FAILED',
    );
    await assert.rejects(
      () => normalizeViewerSource('   ', mockFetch),
      (err) => err.code === 'INVALID_SOURCE',
    );
  });

  test('provides complete 32-language UI strings with zero leaked copy and browser auto-detect fallback to en-US', () => {
    assert.equal(resolveViewerLocale(undefined), 'en-US');
    assert.equal(resolveViewerLocale('vi-VN'), 'vi-VN');
    assert.equal(resolveViewerLocale('en-GB'), 'en-US');
    assert.equal(resolveViewerLocale('zh-Hans-CN'), 'zh-CN');
    assert.equal(resolveViewerLocale('zh-Hant-TW'), 'zh-TW');
    assert.equal(resolveViewerLocale('ja-JP'), 'ja-JP');
    assert.equal(resolveViewerLocale('xx-UNKNOWN'), 'en-US');

    const vi = getViewerStrings('vi-VN');
    const en = getViewerStrings('en-US');
    const zh = getViewerStrings('zh-CN');
    const ja = getViewerStrings('ja-JP');
    const ar = getViewerStrings('ar-SA');

    assert.equal(zh.copy, '复制');
    assert.equal(zh.find, '查找');
    assert.equal(zh.chartLabel, '图表');
    assert.ok(ja.copy.length > 0 && ja.copy !== en.copy);
    assert.ok(ar.copy.length > 0 && ar.copy !== en.copy);
    for (const code of Object.keys(vi.errors)) {
      assert.ok(vi.errors[code].length > 0, `vi-VN missing error ${code}`);
      assert.ok(en.errors[code].length > 0, `en-US missing error ${code}`);
      assert.ok(zh.errors[code].length > 0, `zh-CN missing error ${code}`);
      // Ensure zh-CN errors contain Chinese characters (not untranslated English/Vietnamese)
      assert.match(zh.errors[code], /[\u4e00-\u9fff]/, `zh-CN error ${code} must be Chinese`);
    }
  });
});

/* ============================================================================
 * 2. Real Viewer WASM Integration (inflated from dist/rspreadsheet_viewer_bg.wasm.gz)
 * ============================================================================ */

describe('Real ViewerEngine WASM binary (from .wasm.gz)', () => {
  test('loads .wasm.gz, opens synthetic .xlsx, preserves hidden sheets, searches, copies & rejects bad files', async () => {
    resetViewerWasmRuntime();
    const gzBytes = fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz'));
    const binding = await initViewerWasm({ wasmUrl: new Uint8Array(gzBytes) });
    assert.ok(binding.memory instanceof WebAssembly.Memory);

    const engine = new binding.ViewerEngine('vi-VN');
    try {
      const xlsx = makeSyntheticXlsx({ uncachedFormula: false });
      engine.load_xlsx(xlsx);

      assert.equal(engine.sheet_count(), 2);
      assert.equal(engine.active_sheet_index(), 0);
      assert.equal(engine.has_uncached_formulas(), false);

      const sheets = JSON.parse(engine.list_sheets_json());
      assert.equal(sheets.length, 2);
      assert.equal(sheets[0].name, 'Đơn hàng');
      assert.equal(sheets[0].hidden, false);
      assert.equal(sheets[1].name, 'SecretSheet');
      assert.equal(sheets[1].hidden, true);

      assert.equal(engine.get_cell_display(0, 0, 0), 'Mã đơn');
      assert.equal(engine.get_cell_display(0, 0, 1), '中文标签');
      assert.equal(engine.get_cell_display(0, 1, 0), '0012345');
      assert.equal(engine.get_cell_display(0, 1, 1), '1234,5');

      engine.set_locale('zh-CN');
      assert.equal(engine.get_cell_display(0, 1, 1), '1234.5');

      // Zero-copy RSF1 viewport render
      const byteLen = engine.render_viewport(0, 0, 0, 800, 500, 1, 1);
      assert.ok(byteLen >= 32);
      const ptr = engine.render_buffer_ptr();
      const view = new DataView(binding.memory.buffer, ptr, byteLen);
      assert.equal(view.getUint32(0, true), 0x31465352); // "RSF1"

      const axes = engine.visible_axis_layout(0, 0, 0, 800, 500);
      assert.ok(axes.length >= 4);

      const metrics = JSON.parse(engine.sheet_metrics_json(0));
      assert.ok(metrics.totalWidth > 0);
      assert.ok(metrics.totalHeight > 0);

      const matches = JSON.parse(engine.find_matches_json(0, '中文', false));
      assert.equal(matches.length, 1);
      assert.equal(matches[0].row, 0);
      assert.equal(matches[0].col, 1);

      const copied = JSON.parse(engine.copy_range_tsv_html(0, 0, 0, 1, 2));
      assert.match(copied.tsv, /Mã đơn\t中文标签\tTotal/);
      assert.match(copied.tsv, /0012345\t1234\.5\t2469/);
      assert.match(copied.html, /<table/);
      assert.match(copied.html, /mso-number-format:'\\@'/);

      // Uncached formula detection
      const uncachedXlsx = makeSyntheticXlsx({ uncachedFormula: true });
      engine.load_xlsx(uncachedXlsx);
      assert.equal(engine.has_uncached_formulas(), true);

      // Corrupt/empty/wrong-type/encrypted rejection without poisoning engine
      assert.throws(() => engine.load_xlsx(new Uint8Array(0)), /\[EMPTY_FILE\]/);
      assert.throws(() => engine.load_xlsx(new TextEncoder().encode('%PDF-1.7')), /\[UNSUPPORTED_FORMAT\]/);
      assert.throws(() => engine.load_xlsx(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0xff])), /\[CORRUPT_ZIP\]/);

      // Subsequent valid load succeeds cleanly
      engine.load_xlsx(xlsx);
      assert.equal(engine.get_cell_display(0, 0, 0), 'Mã đơn');
    } finally {
      engine.free();
    }
  });
});

/* ============================================================================
 * 3. Mount/Preview API, Lazy `.xls`, Uncached Formulas, Trap Recovery & HTTP Clipboard
 * ============================================================================ */

describe('mount() / preview(), lazy loaders, trap recovery & HTTP clipboard', () => {
  test('preview() hides hidden sheets, lazy-converts .xls, lazy-recalculates uncached formulas & handles errors', async () => {
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const gzBytes = new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz')));
      const validXlsx = makeSyntheticXlsx({ uncachedFormula: false });
      const uncachedXlsx = makeSyntheticXlsx({ uncachedFormula: true });

      let xlsCalls = 0;
      let recalcCalls = 0;
      const readyEvents = [];
      const errorEvents = [];

      const host = dom.createHost();
      const viewer = await preview(host, validXlsx.buffer, {
        wasmUrl: gzBytes,
        locale: 'zh-CN',
        xlsConverter: async () => {
          xlsCalls += 1;
          return validXlsx;
        },
        recalculateXlsx: async () => {
          recalcCalls += 1;
          return validXlsx;
        },
        onReady: (p) => readyEvents.push(p),
        onError: (e) => errorEvents.push(e),
      });

      assert.equal(xlsCalls, 0, '.xls converter must NOT run for .xlsx');
      assert.equal(recalcCalls, 0, 'full recalculator must NOT run for cached formulas');
      assert.equal(readyEvents.length, 1);
      assert.equal(readyEvents[0].sheetCount, 2);
      assert.equal(readyEvents[0].visibleSheetCount, 1);
      assert.equal(readyEvents[0].convertedFromXls, false);
      assert.equal(readyEvents[0].recalculated, false);

      // Verify hidden sheet is NOT rendered in tab strip
      const rootEl = host.children[0];
      const footerEl = rootEl.children[1];
      const tabsEl = footerEl.children[0];
      assert.equal(tabsEl.children.length, 1);
      assert.equal(tabsEl.children[0].textContent, 'Đơn hàng');

      // Auto-detect OLE2 .xls by magic bytes -> lazy xlsConverter fires!
      const fakeOle2 = new Uint8Array(64);
      fakeOle2.set(OLE2_MAGIC, 0);
      const xlsReady = await viewer.load(new Blob([fakeOle2]));
      assert.equal(xlsCalls, 1);
      assert.equal(xlsReady.convertedFromXls, true);

      // Uncached formula file -> lazy recalculateXlsx fires!
      const recalcReady = await viewer.load(uncachedXlsx);
      assert.equal(recalcCalls, 1);
      assert.equal(recalcReady.recalculated, true);

      // Error handling (empty, encrypted, unsupported) never hangs and allows next load!
      await assert.rejects(() => viewer.load(new Uint8Array(0)), (e) => e.code === 'EMPTY_FILE');
      await assert.rejects(
        () => viewer.load(new TextEncoder().encode('%PDF-1.7')),
        (e) => e.code === 'UNSUPPORTED_FORMAT',
      );
      assert.equal(errorEvents.length, 2);

      // Next valid load succeeds cleanly after errors!
      const recovered = await viewer.load(validXlsx);
      assert.equal(recovered.visibleSheetCount, 1);

      viewer.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('showHiddenSheets lists hidden sheets, marks them, and still opens the visible one', async () => {
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const host = dom.createHost();
      const viewer = await preview(host, makeSyntheticXlsx({ uncachedFormula: false }), {
        wasmUrl: new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz'))),
        showHiddenSheets: true,
      });
      const tabs = () =>
        host.children[0].children[1].children[0].children.map((t) => [
          t.textContent,
          t.dataset['hidden'],
          t.dataset['active'],
        ]);
      assert.deepEqual(tabs(), [
        ['Đơn hàng', 'false', 'true'],
        ['SecretSheet', 'true', 'false'],
      ]);

      viewer.selectSheet(1);
      assert.equal(viewer.getActiveSheetIndex(), 1);
      assert.equal(tabs()[1][2], 'true');

      viewer.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('detects WebAssembly.RuntimeError trap and recovers on next load()', async () => {
    assert.equal(isWasmTrapError(new WebAssembly.RuntimeError('unreachable')), true);
    assert.equal(isWasmTrapError(new Error('normal error')), false);

    resetViewerWasmRuntime();
    const gzBytes = new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz')));
    const b1 = await initViewerWasm({ wasmUrl: gzBytes });
    resetViewerWasmRuntime();
    const b2 = await initViewerWasm({ wasmUrl: gzBytes });
    assert.notEqual(b1, b2, 'resetViewerWasmRuntime must instantiate a fresh binding');
    assert.notEqual(
      b1.memory,
      b2.memory,
      'resetViewerWasmRuntime must allocate a genuinely fresh WebAssembly.Memory',
    );
    // Verify freshly instantiated engine after reset works cleanly
    const eng = new b2.ViewerEngine('vi-VN');
    try {
      eng.load_xlsx(makeSyntheticXlsx());
      assert.equal(eng.get_cell_display(0, 0, 0), 'Mã đơn');
    } finally {
      eng.free();
    }
  });

  test('HTTP clipboard fallback writes BOTH text/html and text/plain with Vietnamese & CJK', async () => {
    const dom = installMinimalMockDom();
    try {
      const written = {};
      dom.document.execCommand = (cmd) => {
        if (cmd !== 'copy') return false;
        dom.document.dispatchEvent({
          type: 'copy',
          preventDefault() {},
          clipboardData: {
            setData(mime, val) {
              written[mime] = val;
            },
          },
        });
        return true;
      };

      const payload = {
        tsv: 'Đơn hàng\t中文标签\r\n00123\t1234,5',
        html: '<table><tr><td>Đơn hàng</td><td>中文标签</td></tr></table>',
      };
      const ok = writeClipboardSyncFallback(payload, dom.document);
      assert.equal(ok, true);
      assert.equal(written['text/plain'], payload.tsv);
      assert.equal(written['text/html'], payload.html);
      // Offscreen textarea must be cleaned up immediately
      assert.equal(dom.document.body.children.length, 0);

      const res = await writeClipboardPayload(payload, dom.document);
      assert.equal(res.ok, true);
      assert.equal(res.method, 'exec-command');

      // When execCommand fails, must return ok: false (never swallow silently!)
      dom.document.execCommand = () => false;
      const failRes = await writeClipboardPayload(payload, dom.document);
      assert.equal(failRes.ok, false);
    } finally {
      dom.cleanup();
    }
  });
});

/* ============================================================================
 * 4. Vue 2.7 & Vue 3 Component Contracts
 * ============================================================================ */

describe('Vue 2.7 & Vue 3 component wrappers', () => {
  test('Vue 2.7 component renders host div, mounts, watches props, emits rendered/ready & destroys', async () => {
    assert.equal(RSpreadsheetViewerVue2.name, 'RSpreadsheetViewer');
    assert.ok(RSpreadsheetViewerVue2.props.src);
    assert.ok(RSpreadsheetViewerVue2.props.locale);
    assert.ok(RSpreadsheetViewerVue2.props.theme);

    const calls = [];
    const emitted = [];
    let capturedOpts = null;
    const fakeInstance = {
      async load(src) {
        calls.push(['load', src]);
        const payload = {
          sheetCount: 1,
          visibleSheetCount: 1,
          activeSheetIndex: 0,
          sheets: [],
          recalculated: false,
          convertedFromXls: false,
        };
        capturedOpts.onReady(payload);
        return payload;
      },
      setLocale: (l) => calls.push(['locale', l]),
      setTheme: (t) => calls.push(['theme', t]),
      setZoom: (z) => calls.push(['zoom', z]),
      destroy: () => calls.push(['destroy']),
    };

    const comp = createVue2Component((_host, opts) => {
      capturedOpts = opts;
      calls.push(['mount', opts.locale, opts.theme]);
      return fakeInstance;
    });

    const vnode = comp.render((tag, data) => ({ tag, data }));
    assert.equal(vnode.tag, 'div');
    assert.equal(vnode.data.ref, 'host');

    const vm = {
      $refs: { host: {} },
      $emit: (ev, payload) => emitted.push([ev, payload]),
      src: 'http://example.test/sample.xlsx',
      locale: 'zh-CN',
      theme: 'light',
      zoom: 1,
      ...comp.methods,
    };
    comp.mounted.call(vm);
    await Promise.resolve();

    assert.deepEqual(calls[0], ['mount', 'zh-CN', 'light']);
    assert.deepEqual(calls[1], ['load', 'http://example.test/sample.xlsx']);
    assert.ok(emitted.some(([ev]) => ev === 'rendered'));
    assert.ok(emitted.some(([ev]) => ev === 'ready'));

    comp.watch.locale.call(vm, 'en-US');
    comp.watch.theme.call(vm, 'dark');
    comp.beforeDestroy.call(vm);
    assert.ok(calls.some((c) => c[0] === 'locale' && c[1] === 'en-US'));
    assert.ok(calls.some((c) => c[0] === 'theme' && c[1] === 'dark'));
    assert.ok(calls.some((c) => c[0] === 'destroy'));

    const registered = [];
    comp.install({ component: (name) => registered.push(name) });
    assert.deepEqual(registered, ['RSpreadsheetViewer', 'r-spreadsheet-viewer']);
  });

  test('Vue 3 component renders via h(), handles lifecycle/emits & registers plugin cleanly', async () => {
    const calls = [];
    const emitted = [];
    let capturedOpts = null;
    const fakeInstance = {
      async load(src) {
        calls.push(['load', src]);
        const payload = {
          sheetCount: 1,
          visibleSheetCount: 1,
          activeSheetIndex: 0,
          sheets: [],
          recalculated: false,
          convertedFromXls: false,
        };
        capturedOpts.onReady(payload);
        return payload;
      },
      setLocale: (l) => calls.push(['locale', l]),
      setTheme: (t) => calls.push(['theme', t]),
      setZoom: (z) => calls.push(['zoom', z]),
      destroy: () => calls.push(['destroy']),
    };

    const comp3 = createVue3Component(
      (tag, props) => ({ tag, props }),
      (_host, opts) => {
        capturedOpts = opts;
        calls.push(['mount', opts.locale, opts.theme]);
        return fakeInstance;
      },
    );

    assert.equal(comp3.name, 'RSpreadsheetViewer');
    assert.ok(comp3.emits.includes('rendered'));
    assert.ok(comp3.emits.includes('ready'));
    assert.ok(comp3.emits.includes('error'));

    const vnode = comp3.render();
    assert.equal(vnode.tag, 'div');
    assert.equal(vnode.props.ref, 'host');

    const vm = {
      $refs: { host: {} },
      $emit: (ev, payload) => emitted.push([ev, payload]),
      src: new ArrayBuffer(4),
      locale: 'vi-VN',
      theme: 'dark',
      zoom: 1,
      ...comp3.methods,
    };
    comp3.mounted.call(vm);
    await Promise.resolve();
    comp3.beforeUnmount.call(vm);

    assert.ok(emitted.some(([ev]) => ev === 'rendered'));
    assert.ok(emitted.some(([ev]) => ev === 'ready'));
    assert.ok(calls.some((c) => c[0] === 'destroy'));

    vm.options = { locale: 'zh-CN', theme: 'dark', zoom: 2 };
    vm.locale = vm.theme = vm.zoom = undefined;
    comp3.mounted.call(vm);
    assert.deepEqual([capturedOpts.locale, capturedOpts.theme, capturedOpts.zoom], ['zh-CN', 'dark', 2]);
    calls.length = 0;
    for (const name of ['locale', 'theme', 'zoom']) comp3.watch[name].call(vm);
    assert.deepEqual(calls, [['locale', 'zh-CN'], ['theme', 'dark'], ['zoom', 2]]);

    const registered = [];
    comp3.install({ component: (name) => registered.push(name) });
    assert.deepEqual(registered, ['RSpreadsheetViewer', 'r-spreadsheet-viewer']);

    assert.ok(fs.existsSync(path.join(DIST_DIR, 'vue3.js')));
    assert.ok(fs.existsSync(path.join(DIST_DIR, 'vue2.iife.js')));
    assert.ok(fs.existsSync(path.join(DIST_DIR, 'vue3.iife.js')));
  });
});

/* ============================================================================
 * 5. Strict Wire Byte Budget Assertions (Criterion #7: < 1,831 KB raw & < 478 KB gz)
 * ============================================================================ */

describe('Criterion #7 startup wire byte budget', () => {
  test('viewer IIFE + .wasm.gz strictly beats competitor (< 1,831 KB raw AND < 478 KB gzip)', () => {
    const iifeBuf = fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet-viewer.iife.js'));
    const wasmBuf = fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm'));
    const wasmGzBuf = fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz'));
    const iifeGzBuf = zlib.gzipSync(iifeBuf, { level: 9 });

    // Verify .wasm.gz inflates back to exact .wasm
    const inflated = zlib.gunzipSync(wasmGzBuf);
    assert.equal(inflated.length, wasmBuf.length);
    assert.equal(inflated[0], 0x00);
    assert.equal(inflated[1], 0x61);
    assert.equal(inflated[2], 0x73);
    assert.equal(inflated[3], 0x6d);

    // Zero heavy dependencies leaked into viewer WASM
    const wasmText = wasmBuf.toString('latin1').toLowerCase();
    for (const banned of [
      'rspreadsheet_calc',
      'rspreadsheet_collab',
      'calamine',
      'encoding_rs',
      'regex_lite',
    ]) {
      assert.equal(wasmText.includes(banned), false, `Viewer WASM must not contain ${banned}`);
    }

    const wireRawDecomp = iifeBuf.length + wasmGzBuf.length;
    const wireRawFallback = iifeBuf.length + wasmBuf.length;
    const wireGzip = iifeGzBuf.length + wasmGzBuf.length;

    const COMPETITOR_RAW = 1_831 * 1024;
    const COMPETITOR_GZ = 478 * 1024;

    assert.ok(
      wireRawDecomp < COMPETITOR_RAW,
      `Uncompressed HTTP (IIFE + .wasm.gz) ${wireRawDecomp} B must be < ${COMPETITOR_RAW} B`,
    );
    assert.ok(
      wireRawFallback < COMPETITOR_RAW,
      `Fallback raw HTTP (IIFE + .wasm) ${wireRawFallback} B must be < ${COMPETITOR_RAW} B`,
    );
    assert.ok(
      wireGzip < COMPETITOR_GZ,
      `Gzip-9 HTTP (gz(IIFE) + .wasm.gz) ${wireGzip} B must be < ${COMPETITOR_GZ} B`,
    );
  });

  test('IIFE single-<script> bundle auto-resolves sibling .wasm.gz relative to document.currentScript.src', async () => {
    const vm = await import('node:vm');
    const iifeCode = fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet-viewer.iife.js'), 'utf8');
    const wasmGzBuf = fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz'));
    const fetchedUrls = [];

    const sandbox = {
      console,
      URL,
      Blob,
      Response,
      TextDecoder,
      TextEncoder,
      Uint8Array,
      Uint32Array,
      Int32Array,
      Float64Array,
      ArrayBuffer,
      DataView,
      WebAssembly,
      DecompressionStream,
      setTimeout,
      clearTimeout,
      document: {
        currentScript: { src: 'http://example.test/assets/rspreadsheet-viewer.iife.js' },
        scripts: [],
      },
      fetch: async (url) => {
        fetchedUrls.push(String(url));
        return {
          ok: true,
          status: 200,
          arrayBuffer: async () =>
            wasmGzBuf.buffer.slice(wasmGzBuf.byteOffset, wasmGzBuf.byteOffset + wasmGzBuf.byteLength),
        };
      },
    };
    sandbox.globalThis = sandbox;
    sandbox.window = sandbox;

    vm.runInNewContext(iifeCode, sandbox);
    assert.equal(typeof sandbox.RSpreadsheetViewer?.mount, 'function');
    assert.equal(typeof sandbox.RSpreadsheetViewer?.preview, 'function');
    assert.equal(sandbox.RSpreadsheetViewerVue2?.name, 'RSpreadsheetViewer');

    const binding = await sandbox.RSpreadsheetViewer.initWasm();
    assert.ok(binding.memory instanceof WebAssembly.Memory);
    assert.deepEqual(fetchedUrls, ['http://example.test/assets/rspreadsheet_viewer_bg.wasm.gz']);

    const engine = new binding.ViewerEngine('vi-VN');
    try {
      engine.load_xlsx(makeSyntheticXlsx());
      assert.equal(engine.get_cell_display(0, 0, 0), 'Mã đơn');
    } finally {
      engine.free();
    }
  });
});

/* ============================================================================
 * 6. Criterion #4 Drawings Parity: Pure Horizontal/Vertical Connectors & Preset Shapes
 * ============================================================================ */

function makeSyntheticDrawingsXlsx() {
  const shapeSpecs = [
    { id: 10, prst: 'downArrow', fill: '112233', c1: 0, r1: 0, c2: 1, r2: 2 },
    { id: 11, prst: 'upArrow', fill: '223344', c1: 1, r1: 0, c2: 2, r2: 2 },
    { id: 12, prst: 'leftArrow', fill: '334455', c1: 2, r1: 0, c2: 3, r2: 2 },
    { id: 13, prst: 'diamond', fill: '445566', c1: 3, r1: 0, c2: 4, r2: 2 },
    { id: 14, prst: 'triangle', fill: '556677', c1: 4, r1: 0, c2: 5, r2: 2 },
    { id: 15, prst: 'rtTriangle', fill: '667788', c1: 0, r1: 3, c2: 1, r2: 5 },
    { id: 16, prst: 'parallelogram', fill: '778899', c1: 1, r1: 3, c2: 2, r2: 5 },
    { id: 17, prst: 'trapezoid', fill: '8899aa', c1: 2, r1: 3, c2: 3, r2: 5 },
    { id: 18, prst: 'chevron', fill: '99aabb', c1: 3, r1: 3, c2: 4, r2: 5 },
    { id: 19, prst: 'pentagon', fill: 'aabbcc', c1: 4, r1: 3, c2: 5, r2: 5 },
    { id: 20, prst: 'hexagon', fill: 'bbccdd', c1: 5, r1: 3, c2: 6, r2: 5 },
  ];

  const shapeAnchors = shapeSpecs
    .map(
      (s) => `  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>${s.c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${s.r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>${s.c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${s.r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr><xdr:cNvPr id="${s.id}" name="${s.prst}"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr>
        <a:prstGeom prst="${s.prst}"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="${s.fill}"/></a:solidFill>
      </xdr:spPr>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>`,
    )
    .join('\n');

  const drawingXml = `<?xml version="1.0" encoding="UTF-8"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <!-- Pure horizontal connector (hPx === 0, wPx > 0) -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr><xdr:cNvPr id="1" name="HorizConnector"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
      <xdr:spPr>
        <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
        <a:ln w="19050"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln>
      </xdr:spPr>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <!-- Pure vertical connector (wPx === 0, hPx > 0) -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr><xdr:cNvPr id="2" name="VertConnector"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
      <xdr:spPr>
        <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
        <a:ln w="19050"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln>
      </xdr:spPr>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <!-- Degenerate 0x0 connector (must stay culled) -->
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr><xdr:cNvPr id="3" name="ZeroConnector"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
      <xdr:spPr>
        <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
        <a:ln w="19050"><a:solidFill><a:srgbClr val="990099"/></a:solidFill></a:ln>
      </xdr:spPr>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
${shapeAnchors}
</xdr:wsDr>`;

  return buildStoredZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Shapes" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Drawings</t></is></c></row></sheetData>
  <drawing r:id="rId1"/>
</worksheet>`,
    ],
    [
      'xl/worksheets/_rels/sheet1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
    ],
    ['xl/drawings/drawing1.xml', drawingXml],
  ]);
}

function extractPathBeforeOp(ops, predicate) {
  const idx = ops.findIndex(predicate);
  if (idx < 0) return null;
  let start = idx;
  while (start > 0 && ops[start].op !== 'beginPath') start--;
  return ops.slice(start, idx + 1);
}

describe('Criterion #4 drawings parity: horizontal/vertical connectors & arrow/polygon presets', () => {
  test('renders pure-horizontal (hPx===0) and pure-vertical (wPx===0) connectors, culls 0x0 connectors, and draws downArrow/upArrow/leftArrow + polygon presets as polygons (not plain rects)', async () => {
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const gzBytes = new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz')));
      const xlsx = makeSyntheticDrawingsXlsx();

      // Verify WASM parsed exact zero-height and zero-width connectors first
      const binding = await initViewerWasm({ wasmUrl: gzBytes });
      const probe = new binding.ViewerEngine('vi-VN');
      let parsedDrawings;
      try {
        probe.load_xlsx(xlsx);
        parsedDrawings = JSON.parse(probe.get_sheet_drawings_json(0));
      } finally {
        probe.free();
      }
      const horizItem = parsedDrawings.find(
        (d) => d.kind === 'connector' && d.shape?.strokeCss?.toLowerCase() === '#1f4e79',
      );
      const vertItem = parsedDrawings.find(
        (d) => d.kind === 'connector' && d.shape?.strokeCss?.toLowerCase() === '#c00000',
      );
      assert.ok(horizItem && horizItem.wPx > 50 && horizItem.hPx === 0, 'fixture must include pure-horizontal connector (hPx === 0)');
      assert.ok(vertItem && vertItem.wPx === 0 && vertItem.hPx > 40, 'fixture must include pure-vertical connector (wPx === 0)');

      const host = dom.createHost();
      const viewer = await preview(host, xlsx, { wasmUrl: gzBytes, locale: 'en-US' });
      const ops = dom.canvasOps.at(-1) ?? [];

      // 1. Pure-horizontal connector (#1f4e79) MUST be stroked with y1 === y2 and x2 > x1
      const horizPath = extractPathBeforeOp(
        ops,
        (o) => o.op === 'stroke' && o.strokeStyle === '#1f4e79',
      );
      assert.ok(horizPath, 'pure-horizontal connector (hPx === 0) must NOT be culled');
      const hMove = horizPath.find((o) => o.op === 'moveTo');
      const hLine = horizPath.find((o) => o.op === 'lineTo');
      assert.ok(hMove && hLine);
      assert.equal(hMove.y, hLine.y, 'horizontal connector must keep identical Y endpoints');
      assert.ok(hLine.x - hMove.x > 50, 'horizontal connector must span full horizontal width');

      // 2. Pure-vertical connector (#c00000) MUST be stroked with x1 === x2 and y2 > y1
      const vertPath = extractPathBeforeOp(
        ops,
        (o) => o.op === 'stroke' && o.strokeStyle === '#c00000',
      );
      assert.ok(vertPath, 'pure-vertical connector (wPx === 0) must NOT be culled');
      const vMove = vertPath.find((o) => o.op === 'moveTo');
      const vLine = vertPath.find((o) => o.op === 'lineTo');
      assert.ok(vMove && vLine);
      assert.equal(vMove.x, vLine.x, 'vertical connector must keep identical X endpoints');
      assert.ok(vLine.y - vMove.y > 40, 'vertical connector must span full vertical height');

      // 3. Degenerate 0x0 connector (#990099) MUST stay culled
      const zeroPath = extractPathBeforeOp(
        ops,
        (o) => o.op === 'stroke' && o.strokeStyle === '#990099',
      );
      assert.equal(zeroPath, null, 'degenerate 0x0 connector must be culled');

      // 4. All preset arrows & polygon shapes MUST draw polygon paths (never plain ctx.rect!)
      const expectedShapes = [
        ['downArrow', '#112233', 6],
        ['upArrow', '#223344', 6],
        ['leftArrow', '#334455', 6],
        ['diamond', '#445566', 3],
        ['triangle', '#556677', 2],
        ['rtTriangle', '#667788', 2],
        ['parallelogram', '#778899', 3],
        ['trapezoid', '#8899aa', 3],
        ['chevron', '#99aabb', 5],
        ['pentagon', '#aabbcc', 4],
        ['hexagon', '#bbccdd', 5],
      ];

      for (const [name, fill, minLines] of expectedShapes) {
        const shapePath = extractPathBeforeOp(
          ops,
          (o) => o.op === 'fill' && o.fillStyle === fill,
        );
        assert.ok(shapePath, `${name} (${fill}) must be painted`);
        assert.equal(
          shapePath.some((o) => o.op === 'rect'),
          false,
          `${name} must NOT fall back to plain ctx.rect()`,
        );
        const lineTos = shapePath.filter((o) => o.op === 'lineTo');
        assert.equal(lineTos.length, minLines, `${name} must emit ${minLines} lineTo vertices`);
        assert.ok(shapePath.some((o) => o.op === 'closePath'), `${name} path must close cleanly`);
      }

      // 5. Verify directional arrow tip orientation (downArrow points down, upArrow up, leftArrow left)
      const downPts = extractPathBeforeOp(ops, (o) => o.op === 'fill' && o.fillStyle === '#112233')
        .filter((o) => o.op === 'moveTo' || o.op === 'lineTo');
      const downMaxY = Math.max(...downPts.map((p) => p.y));
      const downTips = downPts.filter((p) => p.y === downMaxY);
      assert.equal(downTips.length, 1, 'downArrow must have a single bottom tip vertex');

      const upPts = extractPathBeforeOp(ops, (o) => o.op === 'fill' && o.fillStyle === '#223344')
        .filter((o) => o.op === 'moveTo' || o.op === 'lineTo');
      const upMinY = Math.min(...upPts.map((p) => p.y));
      const upTips = upPts.filter((p) => p.y === upMinY);
      assert.equal(upTips.length, 1, 'upArrow must have a single top tip vertex');

      const leftPts = extractPathBeforeOp(ops, (o) => o.op === 'fill' && o.fillStyle === '#334455')
        .filter((o) => o.op === 'moveTo' || o.op === 'lineTo');
      const leftMinX = Math.min(...leftPts.map((p) => p.x));
      const leftTips = leftPts.filter((p) => p.x === leftMinX);
      assert.equal(leftTips.length, 1, 'leftArrow must have a single left tip vertex');

      viewer.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('init(container, options) exposes .preview(source) alias and ignores unknown legacy options', async () => {
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const gzBytes = new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz')));
      const validXlsx = makeSyntheticXlsx({ uncachedFormula: false });

      const host = dom.createHost();
      const previewer = init(host, {
        wasmUrl: gzBytes,
        locale: 'zh-CN',
        showContextmenu: false,
        minColLength: 10,
        widthOffset: 20,
      });

      assert.equal(typeof previewer.preview, 'function');
      assert.equal(typeof previewer.load, 'function');
      assert.equal(typeof previewer.destroy, 'function');

      const info = await previewer.preview(new Blob([validXlsx]));
      assert.equal(info.visibleSheetCount, 1);
      assert.equal(info.sheetCount, 2);

      // Static preview(container, source, options) remains unchanged
      const host2 = dom.createHost();
      const v2 = await preview(host2, validXlsx, { wasmUrl: gzBytes, locale: 'vi-VN' });
      assert.equal(v2.getSheets().length, 2);

      previewer.destroy();
      v2.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('L3-6 & L3-10: Escape calls stopPropagation when Find bar is open and bare relative baseUrl resolves to absolute URL', async () => {
    // 1. L3-10: bare relative baseUrl resolves against location.href
    const prevLoc = globalThis.location;
    try {
      globalThis.location = { href: 'http://192.168.101.83:8080/vds/show.html' };
      assert.equal(
        resolveAssetBaseUrl('lib/rspreadsheet'),
        'http://192.168.101.83:8080/vds/lib/rspreadsheet/',
      );
    } finally {
      if (prevLoc === undefined) delete globalThis.location;
      else globalThis.location = prevLoc;
    }

    // 2. L3-6: Escape inside Find bar stops propagation so Bootstrap 3.3.7 modal stays open
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const gzBytes = new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz')));
      const validXlsx = makeSyntheticXlsx({ uncachedFormula: false });
      const host = dom.createHost();
      const viewer = await preview(host, validXlsx, { wasmUrl: gzBytes, locale: 'zh-CN' });

      const findByClass = (node, cls) => {
        if (!node) return null;
        if (typeof node.className === 'string' && node.className.split(/\s+/).includes(cls)) return node;
        for (const c of node.children ?? []) {
          const hit = findByClass(c, cls);
          if (hit) return hit;
        }
        return null;
      };
      const rootEl = findByClass(host, 'rsv-root');
      const findInput = findByClass(host, 'rsv-find-input');
      const findBar = findByClass(host, 'rsv-find');
      assert.ok(rootEl && findInput && findBar);

      // Open Find via Ctrl+F on root
      rootEl.dispatchEvent({ type: 'keydown', key: 'f', ctrlKey: true, preventDefault() {}, stopPropagation() {} });
      assert.equal(findBar.dataset.open, 'true');

      // Escape on findInput MUST stopPropagation
      let stoppedOnFindInput = false;
      findInput.dispatchEvent({
        type: 'keydown',
        key: 'Escape',
        preventDefault() {},
        stopPropagation() { stoppedOnFindInput = true; },
      });
      assert.equal(stoppedOnFindInput, true, 'Escape closing Find bar must call stopPropagation()');
      assert.equal(findBar.dataset.open, 'false');

      // Re-open Find and press Escape on rootEl -> MUST stopPropagation
      rootEl.dispatchEvent({ type: 'keydown', key: 'f', ctrlKey: true, preventDefault() {}, stopPropagation() {} });
      let stoppedOnRoot = false;
      rootEl.dispatchEvent({
        type: 'keydown',
        key: 'Escape',
        preventDefault() {},
        stopPropagation() { stoppedOnRoot = true; },
      });
      assert.equal(stoppedOnRoot, true, 'Escape closing Find bar on root must call stopPropagation()');
      assert.equal(findBar.dataset.open, 'false');

      // Idle Escape on rootEl (nothing open) -> MUST NOT stopPropagation
      let stoppedIdle = false;
      rootEl.dispatchEvent({
        type: 'keydown',
        key: 'Escape',
        preventDefault() {},
        stopPropagation() { stoppedIdle = true; },
      });
      assert.equal(stoppedIdle, false, 'Idle Escape with no open Find/menu should bubble normally');

      viewer.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('Bug 3 & Bug 4 (T1b + T1c): 14px Google Sheets Docked Scrollbars, 1000x26 Default Grid, Off-Track Thumb Drag Without Selection Change, Track Page-Scroll, Elastic Shift+Wheel & SimSun Display Normalization', async () => {
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const gzBytes = new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz')));
      // Build synthetic .xlsx with explicit 10pt SimSun (`宋体`) Normal font + mixed Chinese & Vietnamese cell
      const simSunXlsx = buildStoredZip([
        [
          '[Content_Types].xml',
          `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
        ],
        [
          '_rels/.rels',
          `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
        ],
        [
          'xl/workbook.xml',
          `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="ERP" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
        ],
        [
          'xl/_rels/workbook.xml.rels',
          `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
        ],
        [
          'xl/styles.xml',
          `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="10"/><name val="宋体"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>`,
        ],
        [
          'xl/worksheets/sheet1.xml',
          `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="0" t="inlineStr"><is><t>订单 SO261130 — Thành phẩm ệộữẳ</t></is></c>
      <c r="B1" s="0" t="inlineStr"><is><t>B1Val</t></is></c>
    </row>
  </sheetData>
</worksheet>`,
        ],
      ]);

      const host = dom.createHost();
      const flushFrame = () => new Promise((resolve) => setTimeout(resolve, 5));
      const viewer = await preview(host, simSunXlsx, { wasmUrl: gzBytes, locale: 'vi-VN' });
      try {
        const findByClass = (node, cls) => {
          if (!node) return null;
          if (typeof node.className === 'string' && node.className.split(/\s+/).includes(cls)) return node;
          for (const c of node.children ?? []) {
            const hit = findByClass(c, cls);
            if (hit) return hit;
          }
          return null;
        };
        const rootEl = findByClass(host, 'rsv-root');
        const canvas = findByClass(host, 'rsv-canvas');
        assert.ok(rootEl && canvas);
        const ops = dom.canvasOps[0];

        // 1. Verify SimSun (`宋体`) was stripped on BOTH CJK and Vietnamese runs, upgraded to 13.5px,
        //    and BOTH horizontal & vertical idle pill thumbs (#bac2c8) rendered on the 1,000 x 26 sheet!
        const cjkText = ops.find((o) => o.op === 'fillText' && o.text === '订单');
        const viText = ops.find((o) => o.op === 'fillText' && o.text.includes('Thành phẩm ệộữẳ'));
        assert.ok(cjkText && viText, 'mixed Chinese + Vietnamese cell must render split runs');
        assert.equal(cjkText.font.includes('宋体'), false, 'SimSun must be stripped from CJK display font');
        assert.equal(viText.font.includes('宋体'), false, 'SimSun must be stripped from Vietnamese display font');
        assert.ok(viText.font.includes('13.5px'), `10pt must render at crisp 13.5px (got ${viText.font})`);

        const idleThumbFills = ops.filter((o) => o.op === 'fill' && o.fillStyle === '#bac2c8');
        assert.equal(idleThumbFills.length, 2, '1,000x26 sheet must paint BOTH vertical and horizontal #bac2c8 pill thumbs');

        // Helper to read active selection via native `copy` event TSV
        const readSelectedTsv = () => {
          let tsv = '';
          rootEl.dispatchEvent({
            type: 'copy',
            preventDefault() {},
            clipboardData: {
              setData(mime, val) {
                if (mime === 'text/plain') tsv = val;
              },
            },
          });
          return tsv;
        };
        assert.equal(readSelectedTsv(), '订单 SO261130 — Thành phẩm ệộữẳ', 'initial selection is A1');

        // 2. Hover over vertical scrollbar gutter (x = 793, y = 40) -> cursor becomes 'default' & hover fill '#929da6'
        ops.length = 0;
        canvas.dispatchEvent({ type: 'pointermove', clientX: 793, clientY: 40 });
        await flushFrame();
        assert.equal(canvas.style.cursor, 'default', 'cursor over 14px vertical gutter must be default');
        assert.ok(ops.some((o) => o.op === 'fill' && o.fillStyle === '#929da6'), 'hovered pill must tint #929da6');

        // 3. Grab vertical thumb at y=40, drag off-axis (clientX = 120) to bottom (clientY = 900) -> row '1000' visible,
        //    active thumb tints '#737f88', and selection A1 NEVER changes!
        ops.length = 0;
        canvas.dispatchEvent({ type: 'pointerdown', button: 0, pointerId: 1, clientX: 793, clientY: 40, preventDefault() {} });
        await flushFrame();
        assert.ok(ops.some((o) => o.op === 'fill' && o.fillStyle === '#737f88'), 'active-drag pill must tint #737f88');

        ops.length = 0;
        canvas.dispatchEvent({ type: 'pointermove', clientX: 120, clientY: 900 });
        await flushFrame();
        assert.ok(
          ops.some((o) => o.op === 'fillText' && o.text === '1000'),
          'dragging vertical thumb to bottom must scroll smoothly to row 1000 even when pointer drifts 670px off-track',
        );
        canvas.dispatchEvent({ type: 'pointerup', clientX: 793, clientY: 450 });
        await flushFrame();
        assert.equal(readSelectedTsv(), '订单 SO261130 — Thành phẩm ệộữẳ', 'thumb drag MUST NOT alter cell selection');

        // 4. Empty track click near top (clientY = 45 while thumb is at bottom) -> page-scrolls up without changing selection!
        ops.length = 0;
        canvas.dispatchEvent({ type: 'pointerdown', button: 0, pointerId: 2, clientX: 793, clientY: 45, preventDefault() {} });
        await flushFrame();
        canvas.dispatchEvent({ type: 'pointerup', clientX: 793, clientY: 45 });
        await flushFrame();
        assert.equal(
          ops.some((o) => o.op === 'fillText' && o.text === '1000'),
          false,
          'clicking empty track above thumb must page-scroll upward by 0.9 * visibleContentH',
        );
        assert.equal(readSelectedTsv(), '订单 SO261130 — Thành phẩm ệộữẳ', 'track page-scroll MUST NOT alter cell selection');

        // 5. Elastic wheel scroll past row 1000 + Shift+Wheel past col Z expands virtual grid smoothly!
        canvas.dispatchEvent({ type: 'wheel', deltaX: 0, deltaY: 50_000, shiftKey: false, preventDefault() {} });
        await flushFrame();
        ops.length = 0;
        canvas.dispatchEvent({ type: 'wheel', deltaX: 0, deltaY: 600, shiftKey: false, preventDefault() {} });
        await flushFrame();
        assert.ok(
          ops.some((o) => o.op === 'fillText' && Number(o.text) > 1000),
          'wheeling past bottom boundary must elastically expand virtual rows beyond 1000',
        );

        canvas.dispatchEvent({ type: 'wheel', deltaX: 0, deltaY: 2_400, shiftKey: true, preventDefault() {} });
        await flushFrame();
        assert.ok(
          ops.some((o) => o.op === 'fillText' && /^[A-Z]{2}$/.test(o.text)),
          'Shift+Wheel past right boundary must elastically expand virtual columns beyond Z (AA..)',
        );
      } finally {
        viewer.destroy();
      }
    } finally {
      dom.cleanup();
    }
  });
});

describe('Charts', () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PKG = 'http://schemas.openxmlformats.org/package/2006';
  const rels = (...items) =>
    `<Relationships xmlns="${PKG}/relationships">${items.map(([kind, to], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${kind}" Target="${to}"/>`).join('')}</Relationships>`;
  const cell = (at, v) => (typeof v === 'number' ? `<c r="${at}"><v>${v}</v></c>` : `<c r="${at}" t="inlineStr"><is><t>${v}</t></is></c>`);

  /** A column chart without a copy of its values, as openpyxl writes it. */
  const chartFile = (kind) =>
    buildStoredZip([
      ['[Content_Types].xml', `<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`],
      ['_rels/.rels', rels(['officeDocument', 'xl/workbook.xml'])],
      ['xl/workbook.xml', `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`],
      ['xl/_rels/workbook.xml.rels', rels(['worksheet', 'worksheets/sheet1.xml'])],
      ['xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheetData>${[['', 'Sales'], ['Jan', 12], ['Feb', 30], ['Mar', 21]].map(([a, b], i) => `<row r="${i + 1}">${cell(`A${i + 1}`, a)}${cell(`B${i + 1}`, b)}</row>`).join('')}</sheetData><drawing r:id="rId1"/></worksheet>`],
      ['xl/worksheets/_rels/sheet1.xml.rels', rels(['drawing', '../drawings/drawing1.xml'])],
      ['xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`],
      ['xl/drawings/_rels/drawing1.xml.rels', rels(['chart', '../charts/chart1.xml'])],
      ['xl/charts/chart1.xml', `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:${kind}><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:${kind}><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`],
    ]);

  const textsOf = async (kind) => {
    const dom = installMinimalMockDom();
    try {
      resetViewerWasmRuntime();
      const viewer = await preview(dom.createHost(), chartFile(kind), {
        wasmUrl: new Uint8Array(fs.readFileSync(path.join(DIST_DIR, 'rspreadsheet_viewer_bg.wasm.gz'))),
        chartsUrl: pathToFileURL(path.join(DIST_DIR, 'rspreadsheet-charts.js')).href,
        locale: 'en-US',
      });
      await new Promise((resolve) => setTimeout(resolve, 100));
      const texts = dom.canvasOps.flat().filter((o) => o.op === 'fillText').map((o) => o.text);
      viewer.destroy();
      return texts;
    } finally {
      dom.cleanup();
    }
  };

  test('a chart is drawn from the cells once its painter is loaded', async () => {
    const texts = await textsOf('barChart');
    // The categories stand in their cells and on the axis, the name in its cell and as the title.
    assert.ok(texts.filter((t) => t === 'Feb').length >= 2, texts.join('|'));
    assert.ok(texts.includes('35') && texts.filter((t) => t === 'Sales').length >= 2, texts.join('|'));
  });

  test('a kind that is not drawn keeps its labelled frame', async () => {
    assert.ok((await textsOf('radarChart')).some((t) => t.startsWith('Chart')));
  });
});
