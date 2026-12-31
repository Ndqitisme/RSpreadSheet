import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { describe, test } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import vm from 'node:vm';
import zlib from 'node:zlib';

import {
  SaveCancelledError,
  init,
  initEditorWasm,
  isSaveCancelled,
  isWasmTrapError,
  registerEditorPkgLoader,
  resetEditorWasmRuntime,
  resolveEditorAssetBaseUrl,
} from '../dist/index.js';
import { readGitVersionInfo } from '../../../scripts/build-embed.mjs';

import { loadLocalePack, SUPPORTED_LOCALES } from '../../core/dist/index.js';

const THIS_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(THIS_DIR, '..', '..', '..');
const WASM_PKG_DIR = path.join(REPO_ROOT, 'packages', 'wasm', 'dist', 'pkg');
const ARTIFACT_DIR = path.join(REPO_ROOT, 'artifacts', 'embed', 'rspreadsheet');

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return (c ^ 0xffffffff) >>> 0;
}

function buildStoredZip(entries) {
  const localChunks = [];
  const centralChunks = [];
  let offset = 0;
  for (const [name, content] of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const dataBuf = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const crc = crc32(dataBuf);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(dataBuf.length, 18);
    local.writeUInt32LE(dataBuf.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    localChunks.push(local, nameBuf, dataBuf);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(dataBuf.length, 20);
    central.writeUInt32LE(dataBuf.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centralChunks.push(central, nameBuf);

    offset += local.length + nameBuf.length + dataBuf.length;
  }
  const cdSize = centralChunks.reduce((a, b) => a + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cdSize, 12);
  eocd.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...localChunks, ...centralChunks, eocd]));
}

function extractZipEntryText(zipBytes, targetName) {
  const buf = Buffer.from(zipBytes);
  // Locate End of Central Directory (0x06054b50)
  let eocdOffset = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) return null;
  const cdSize = buf.readUInt32LE(eocdOffset + 12);
  const cdOffset = buf.readUInt32LE(eocdOffset + 16);
  let pos = cdOffset;
  const end = cdOffset + cdSize;
  while (pos + 46 <= end) {
    if (buf.readUInt32LE(pos) !== 0x02014b50) break;
    const method = buf.readUInt16LE(pos + 10);
    const compSize = buf.readUInt32LE(pos + 20);
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    const localHeaderOffset = buf.readUInt32LE(pos + 42);
    const name = buf.toString('utf8', pos + 46, pos + 46 + nameLen);
    if (name === targetName) {
      const localNameLen = buf.readUInt16LE(localHeaderOffset + 26);
      const localExtraLen = buf.readUInt16LE(localHeaderOffset + 28);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const compData = buf.subarray(dataStart, dataStart + compSize);
      const raw = method === 0 ? compData : zlib.inflateRawSync(compData);
      return raw.toString('utf8');
    }
    pos += 46 + nameLen + extraLen + commentLen;
  }
  return null;
}

function makeSampleXlsx(label = 'Hello', amount = 42, withProtection = false, extra = {}) {
  const prot = withProtection || extra.sheetProtection ? '<sheetProtection sheet="1"/>' : '';
  const extFormula = extra.externalFormula
    ? '<c r="D1"><f>[1]Sheet1!A1</f><v>99</v></c>'
    : '';
  const controls = extra.controls
    ? '<controls><control shapeId="1025" r:id="rId2" name="Button 1"/></controls>'
    : '';
  const oleObjects = extra.oleObjects
    ? '<oleObjects><oleObject progId="Package" shapeId="1026" r:id="rId3"/></oleObjects>'
    : '';
  return buildStoredZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>${label}</t></is></c>
      <c r="B1"><v>${amount}</v></c>
      <c r="C1"><f>B1*2</f><v>${amount * 2}</v></c>
      ${extFormula}
    </row>
  </sheetData>
  ${prot}
  ${controls}
  ${oleObjects}
</worksheet>`,
    ],
  ]);
}

function installMinimalEditorDom() {
  const prev = {
    document: globalThis.document,
    window: globalThis.window,
    HTMLElement: globalThis.HTMLElement,
    CustomEvent: globalThis.CustomEvent,
    customElements: globalThis.customElements,
  };

  class MiniNode {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.attrs = new Map();
      this.style = {};
      this.children = [];
      this.parentElement = null;
      this.listeners = new Map();
      this.ownerDocument = doc;
      this._backend = null;
      this.confirmCalls = [];
      this.nextConfirmChoice = 'cancel';
    }
    setAttribute(k, v) {
      this.attrs.set(k, String(v));
    }
    getAttribute(k) {
      return this.attrs.get(k) ?? null;
    }
    hasAttribute(k) {
      return this.attrs.has(k);
    }
    appendChild(child) {
      child.parentElement = this;
      this.children.push(child);
      return child;
    }
    remove() {
      if (!this.parentElement) return;
      const idx = this.parentElement.children.indexOf(this);
      if (idx >= 0) this.parentElement.children.splice(idx, 1);
      this.parentElement = null;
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
    getBoundingClientRect() {
      return { width: 800, height: 600, left: 0, top: 0, right: 800, bottom: 600 };
    }
    get backend() {
      return this._backend;
    }
    set backend(b) {
      this._backend = b;
    }
    hasUncommittedEditChanges() {
      return false;
    }
    commitActiveEdit() {
      return true;
    }
    async loadBytes(bytes, recalc = false) {
      await this._backend.loadBytes(bytes, recalc);
      this.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'load', sheetIndex: 0 } }));
    }
    async saveXlsx() {
      return this._backend.saveXlsx();
    }
    getUnsupportedContent() {
      return this._backend.getUnsupportedContent();
    }
    clearUnsupportedContent() {
      this._backend.clearUnsupportedContent();
    }
    async confirmOverwriteSave(opts) {
      this.confirmCalls.push(opts);
      return this.nextConfirmChoice;
    }
    clearErrorMessage() {}
    showErrorMessage() {}
  }

  const registry = new Map();
  const doc = {
    createElement(tag) {
      return new MiniNode(tag);
    },
    querySelector() {
      return null;
    },
    scripts: [],
    currentScript: null,
  };

  class MockCustomEvent {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail;
      this.cancelable = Boolean(init.cancelable);
      this.defaultPrevented = false;
    }
    preventDefault() {
      if (this.cancelable) this.defaultPrevented = true;
    }
  }

  globalThis.document = doc;
  globalThis.window = { devicePixelRatio: 1 };
  globalThis.HTMLElement = MiniNode;
  globalThis.CustomEvent = MockCustomEvent;
  globalThis.customElements = {
    define(name, ctor) {
      registry.set(name, ctor);
    },
    get(name) {
      return registry.get(name);
    },
  };

  return {
    createHost: () => new MiniNode('div'),
    cleanup() {
      for (const [k, v] of Object.entries(prev)) {
        if (v === undefined) delete globalThis[k];
        else globalThis[k] = v;
      }
    },
  };
}

let cachedGlue = null;
async function loadRawGlueWithReset() {
  if (!cachedGlue) {
    const gluePath = path.join(WASM_PKG_DIR, 'rspreadsheet_wasm.js');
    // Import raw glue directly; wrap with synthetic reset fallback if file predates rebuild
    const raw = await import(pathToFileURL(gluePath).href);
    cachedGlue = raw;
  }
  return cachedGlue;
}

describe('@rspreadsheet/embed — RSpreadsheetEditor API, multi-instance, lazy .xls & trap recovery', () => {
  test('init/load/edit/isDirty/markSaved/saveBlob/destroy + multiple independent instances + lazy .xls', async () => {
    const dom = installMinimalEditorDom();
    try {
      resetEditorWasmRuntime();
      registerEditorPkgLoader(loadRawGlueWithReset);
      const rawWasm = fs.readFileSync(path.join(WASM_PKG_DIR, 'rspreadsheet_wasm_bg.wasm'));
      const gzWasm = new Uint8Array(zlib.gzipSync(rawWasm, { level: 9 }));

      let xlsCalls = 0;
      const sample1 = makeSampleXlsx('Alpha', 10, false, { controls: true });
      const sample2 = makeSampleXlsx('Beta', 25, false);
      const sample3 = makeSampleXlsx('Gamma', 50, false);

      const h1 = dom.createHost();
      const h2 = dom.createHost();
      const h3 = dom.createHost();

      const changes1 = [];
      const ed1 = init(h1, {
        locale: 'zh-CN',
        theme: 'light',
        wasmUrl: gzWasm,
        showContextmenu: false, // legacy unknown option ignored cleanly
        xlsConverter: async () => {
          xlsCalls += 1;
          return sample1;
        },
        onChange: (ev) => changes1.push(ev),
        onSaveWarning: (ev) => ev.proceed(),
      });
      const ed2 = init(h2, { locale: 'vi-VN', wasmUrl: gzWasm, isShareLan: true });
      const ed3 = init(h3, { locale: 'en-US', wasmUrl: gzWasm });

      // Host-app actions hidden + flat styling applied
      assert.equal(ed1.getElement().hasAttribute('hide-app-actions'), true);
      assert.equal(ed1.getElement().hasAttribute('flat'), true);
      assert.equal(ed1.getElement().hasAttribute('is-share-lan'), false);
      assert.equal(ed2.getElement().hasAttribute('is-share-lan'), true);
      assert.equal(ed1.getElement().getAttribute('locale'), 'zh-CN');

      await ed1.load(new Blob([sample1]));
      await ed2.load(sample2.buffer);
      await ed3.load(sample3);

      assert.equal(xlsCalls, 0, '.xls converter must NOT run for .xlsx');
      assert.equal(ed1.isDirty(), false);
      assert.equal(ed2.isDirty(), false);
      assert.equal(ed1.getUnsupportedContent().hasUnsupported, true);
      assert.equal(ed1.getUnsupportedContent().controlCount, 1);

      // Edit ed1 & ed3 independently
      const el1 = ed1.getElement();
      el1.backend.setCellInput(0, 0, 1, '100', Date.now());
      el1.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'cell-input', sheetIndex: 0 } }));
      assert.equal(ed1.isDirty(), true);
      assert.equal(ed2.isDirty(), false);
      assert.equal(changes1.length, 1);

      // Destroy middle instance (ed2) — ed1 and ed3 MUST remain unaffected!
      ed2.destroy();
      assert.equal(ed2.getElement(), null);
      assert.equal(h2.children.length, 0);

      // Save ed1 as Blob -> reload into fresh instance -> verify formula C1 = B1*2 = 200 preserved!
      const blob1 = await ed1.saveBlob();
      assert.equal(
        blob1.type,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      );
      const savedBytes1 = new Uint8Array(await blob1.arrayBuffer());
      assert.ok(savedBytes1.byteLength > 200);

      ed1.markSaved();
      assert.equal(ed1.isDirty(), false);
      assert.equal(ed1.getUnsupportedContent().hasUnsupported, false);

      // Reload saved blob into ed3 and verify B1=100, C1=200 & formula =B1*2 preserved!
      await ed3.load(savedBytes1);
      const el3 = ed3.getElement();
      assert.equal(el3.backend.getCellSnapshot(0, 0, 1).displayText, '100');
      assert.equal(el3.backend.getCellSnapshot(0, 0, 2).displayText, '200');
      assert.equal(el3.backend.getCellSnapshot(0, 0, 2).formula, '=B1*2');

      // Lazy `.xls` triggers ONLY when OLE2 magic bytes are passed
      const fakeOle2 = new Uint8Array(64);
      fakeOle2.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
      await ed1.load(fakeOle2);
      assert.equal(xlsCalls, 1);

      ed1.destroy();
      ed3.destroy();
      ed1.destroy(); // idempotent
    } finally {
      dom.cleanup();
    }
  });

  test('A1 + B3: sheetProtection & external formulas preserve with 0 warnings; controls & oleObjects warn cleanly', async () => {
    const dom = installMinimalEditorDom();
    try {
      resetEditorWasmRuntime();
      registerEditorPkgLoader(loadRawGlueWithReset);
      const rawWasm = new Uint8Array(fs.readFileSync(path.join(WASM_PKG_DIR, 'rspreadsheet_wasm_bg.wasm')));

      // Case 1 (B3): sheetProtection + [1]Sheet1!A1 ONLY -> preserved on save with hasUnsupported === false & 0 warnings!
      const warnings1 = [];
      const errors1 = [];
      const h1 = dom.createHost();
      const ed1 = init(h1, {
        locale: 'zh-CN',
        wasmUrl: rawWasm,
        onSaveWarning: (ev) => {
          warnings1.push(ev);
          ev.cancel();
        },
        onError: (err) => errors1.push(err),
      });
      await ed1.load(makeSampleXlsx('ProtExt', 10, true, { externalFormula: true }));
      const rep1 = ed1.getUnsupportedContent();
      assert.equal(rep1.hasUnsupported, false, 'sheetProtection + external formula must NOT flag unsupported');
      assert.deepEqual(rep1.protectedSheets, []);
      assert.equal(rep1.externalFormulaCount, 0);

      const savedBytes1 = await ed1.saveBytes();
      const savedBlob1 = await ed1.saveBlob();
      assert.ok(savedBytes1.byteLength > 200);
      assert.ok(savedBlob1.size > 200);
      assert.equal(warnings1.length, 0, 'saveBytes/saveBlob must fire 0 warnings when only preserved features exist');
      assert.equal(ed1.getElement().confirmCalls.length, 0);
      assert.equal(errors1.length, 0);

      // Verify both <sheetProtection .../> AND [1]Sheet1!A1 formula are genuinely preserved in saved XML!
      const savedSheetXml = extractZipEntryText(savedBytes1, 'xl/worksheets/sheet1.xml');
      assert.ok(savedSheetXml && savedSheetXml.includes('<sheetProtection'), 'saved XML must preserve <sheetProtection>');
      assert.ok(savedSheetXml && savedSheetXml.includes('[1]Sheet1!A1'), 'saved XML must preserve [1]Sheet1!A1');
      ed1.destroy();

      // Case 2 (A1 + B3): <controls> + <oleObjects> MUST still flag hasUnsupported === true and run full warning/cancel flow!
      const warnings2 = [];
      const errors2 = [];
      const h2 = dom.createHost();
      const ed2 = init(h2, {
        locale: 'vi-VN',
        wasmUrl: rawWasm,
        onError: (err) => errors2.push(err),
      });
      await ed2.load(makeSampleXlsx('CtrlOle', 20, false, { controls: true, oleObjects: true }));
      const rep2 = ed2.getUnsupportedContent();
      assert.equal(rep2.hasUnsupported, true);
      assert.deepEqual(rep2.protectedSheets, []);
      assert.equal(rep2.externalFormulaCount, 0);
      assert.equal(rep2.controlCount, 1);
      assert.equal(rep2.oleObjectCount, 1);

      // 2a. Sync host cancel via ev.cancel() -> SaveCancelledError, 0 built-in dialogs, 0 onError!
      const syncWarnings = [];
      const unsubSync = ed2.on('saveWarning', (ev) => {
        syncWarnings.push(ev);
        ev.cancel();
      });
      await assert.rejects(
        () => ed2.saveBytes(),
        (err) =>
          err instanceof SaveCancelledError &&
          isSaveCancelled(err) === true &&
          err.code === 'SAVE_CANCELLED' &&
          err.cancelled === true &&
          err.reason === 'cancel' &&
          err.report.hasUnsupported === true,
      );
      assert.equal(syncWarnings.length, 1);
      assert.equal(syncWarnings[0].items.length, 2, 'only controls + oleObjects bullets should appear');
      assert.equal(ed2.getElement().confirmCalls.length, 0, 'host cancel must suppress built-in dialog');
      assert.equal(errors2.length, 0, 'Cancelling save warning must NOT emit onError');
      assert.equal(isSaveCancelled(new Error('network down')), false);
      unsubSync();

      // 2b. Built-in dialog (no onSaveWarning, no onSaveAs) -> showSaveAs MUST be false!
      ed2.getElement().nextConfirmChoice = 'cancel';
      await assert.rejects(
        () => ed2.saveBlob(),
        (err) => isSaveCancelled(err) && err.reason === 'cancel',
      );
      assert.equal(ed2.getElement().confirmCalls.length, 1);
      assert.equal(ed2.getElement().confirmCalls[0].showSaveAs, false);
      assert.equal(errors2.length, 0);

      // 2c. Built-in dialog Continue -> exports valid Blob!
      ed2.getElement().nextConfirmChoice = 'continue';
      const continuedBlob = await ed2.saveBlob();
      assert.ok(continuedBlob.size > 200);
      assert.equal(ed2.getElement().confirmCalls.length, 2);

      // 2d. Async host confirmation via ev.respondWith(Promise.resolve(false)) -> cancels without built-in dialog
      const unsubAsyncCancel = ed2.on('saveWarning', (ev) => {
        warnings2.push(ev);
        ev.respondWith(Promise.resolve(false));
      });
      await assert.rejects(() => ed2.saveBlob(), (err) => isSaveCancelled(err));
      assert.equal(warnings2.length, 1);
      assert.equal(ed2.getElement().confirmCalls.length, 2, 'respondWith must suppress built-in dialog');
      unsubAsyncCancel();

      // 2e. Async host confirmation via ev.respondWith(Promise.resolve(true)) -> saves cleanly!
      const unsubAsyncProceed = ed2.on('saveWarning', (ev) => {
        ev.respondWith(Promise.resolve(true));
      });
      const asyncBlob = await ed2.saveBlob();
      assert.ok(asyncBlob.size > 200);
      unsubAsyncProceed();

      // 2f. skipWarning: true bypasses prompt
      const skippedBytes = await ed2.saveBytes({ skipWarning: true });
      assert.ok(skippedBytes.byteLength > 200);
      assert.equal(ed2.getElement().confirmCalls.length, 2);
      ed2.destroy();

      // Case 3: Host provides onSaveAs -> built-in dialog receives showSaveAs: true, invokes onSaveAs(blob), and cancels overwrite!
      let saveAsReceived = null;
      const h3 = dom.createHost();
      const ed3 = init(h3, {
        locale: 'en-US',
        wasmUrl: rawWasm,
        onSaveAs: async (blob, report) => {
          saveAsReceived = { size: blob.size, controls: report.controlCount };
        },
      });
      await ed3.load(makeSampleXlsx('SaveAsCase', 30, false, { controls: true }));
      ed3.getElement().nextConfirmChoice = 'save-as';
      await assert.rejects(
        () => ed3.saveBlob(),
        (err) => isSaveCancelled(err) && err.reason === 'save-as',
      );
      assert.equal(ed3.getElement().confirmCalls[0].showSaveAs, true);
      assert.ok(saveAsReceived && saveAsReceived.size > 200 && saveAsReceived.controls === 1);
      ed3.destroy();

      // Case 4: Clean workbook (no unsupported content) -> zero warnings, saves immediately
      const h4 = dom.createHost();
      let cleanWarnCount = 0;
      const ed4 = init(h4, {
        locale: 'en-US',
        wasmUrl: rawWasm,
        onSaveWarning: () => {
          cleanWarnCount += 1;
        },
      });
      await ed4.load(makeSampleXlsx('Clean', 40, false));
      const cleanBlob = await ed4.saveBlob();
      assert.ok(cleanBlob.size > 200);
      assert.equal(cleanWarnCount, 0);
      assert.equal(ed4.getElement().confirmCalls.length, 0);
      ed4.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('A4: readGitVersionInfo distinguishes clean vs dirty git worktrees', () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'rs-embed-git-'));
    try {
      const git = (...args) => {
        const res = spawnSync('git', args, { cwd: tmpDir, encoding: 'utf8' });
        assert.equal(res.status, 0, `git ${args.join(' ')} failed: ${res.stderr}`);
      };
      git('init');
      git('config', 'user.email', 'test@example.com');
      git('config', 'user.name', 'Test User');
      fs.writeFileSync(path.join(tmpDir, 'file.txt'), 'initial\n', 'utf8');
      git('add', 'file.txt');
      git('commit', '-m', 'init');

      const cleanInfo = readGitVersionInfo(tmpDir);
      assert.equal(cleanInfo.gitDirty, false);
      assert.match(cleanInfo.gitCommit, /^[0-9a-f]{7,}$/);
      assert.ok(!cleanInfo.gitCommit.endsWith('-dirty'));

      // Make tree dirty via modification
      fs.writeFileSync(path.join(tmpDir, 'file.txt'), 'modified\n', 'utf8');
      const dirtyInfo = readGitVersionInfo(tmpDir);
      assert.equal(dirtyInfo.gitDirty, true);
      assert.equal(dirtyInfo.gitCommit, `${cleanInfo.gitCommit}-dirty`);
    } finally {
      fs.rmSync(tmpDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
    }
  });

  test('WASM crash recovery resets cleanly in IIFE mode via __rspreadsheet_reset and recovers editor', async () => {
    assert.equal(isWasmTrapError(new WebAssembly.RuntimeError('unreachable')), true);
    assert.equal(isWasmTrapError(new Error('normal')), false);

    resetEditorWasmRuntime();
    const rawWasm = new Uint8Array(fs.readFileSync(path.join(WASM_PKG_DIR, 'rspreadsheet_wasm_bg.wasm')));
    const glue = await loadRawGlueWithReset();

    // Must NOT be skipped: build-wasm.mjs emits __rspreadsheet_reset() directly into rspreadsheet_wasm.js
    assert.equal(
      typeof glue.__rspreadsheet_reset,
      'function',
      'rspreadsheet_wasm.js must export __rspreadsheet_reset()',
    );

    registerEditorPkgLoader(async () => glue);
    const b1 = await initEditorWasm({ wasmUrl: rawWasm });
    const e1 = new b1.WorkbookEngine('en-US');
    e1.set_cell_input(0, 0, 0, '42', Date.now());
    e1.free();

    resetEditorWasmRuntime();
    const b2 = await initEditorWasm({ wasmUrl: rawWasm });
    assert.notEqual(b1, b2, 'resetEditorWasmRuntime must produce fresh binding');
    assert.notEqual(b1.memory, b2.memory, 'resetEditorWasmRuntime must allocate fresh Memory');
    const e2 = new b2.WorkbookEngine('en-US');
    e2.set_cell_input(0, 0, 0, '99', Date.now());
    assert.equal(e2.get_cell_display(0, 0, 0), '99');
    e2.free();

    // End-to-end editor recovery: a WebAssembly.RuntimeError during load resets WASM and the very next load succeeds!
    const dom = installMinimalEditorDom();
    try {
      let injectTrapOnce = true;
      resetEditorWasmRuntime();
      registerEditorPkgLoader(async () => ({
        ...glue,
        WorkbookLoadSession: {
          start(bytes, recalc) {
            if (injectTrapOnce) {
              injectTrapOnce = false;
              throw new WebAssembly.RuntimeError('unreachable');
            }
            return glue.WorkbookLoadSession.start(bytes, recalc);
          },
        },
      }));

      const errors = [];
      const host = dom.createHost();
      const ed = init(host, {
        locale: 'zh-CN',
        wasmUrl: rawWasm,
        onError: (e) => errors.push(e),
      });

      const validXlsx = makeSampleXlsx('Recovered', 77, false);
      await assert.rejects(() => ed.load(validXlsx), (err) => err?.code === 'WASM_TRAPPED');
      assert.equal(errors.length, 1);
      assert.equal(errors[0].code, 'WASM_TRAPPED');
      assert.match(errors[0].message, /重置/);

      // Very next load MUST succeed on the first retry with fresh WASM Memory!
      await ed.load(validXlsx);
      assert.equal(ed.getElement().backend.getCellSnapshot(0, 0, 0).displayText, 'Recovered');
      assert.equal(ed.getElement().backend.getCellSnapshot(0, 0, 2).displayText, '154');
      const outBlob = await ed.saveBlob();
      assert.ok(outBlob.size > 200);
      ed.destroy();
    } finally {
      resetEditorWasmRuntime();
      registerEditorPkgLoader(loadRawGlueWithReset);
      dom.cleanup();
    }
  });

  test('error handling: empty, corrupt ZIP, encrypted OLE2, unsupported binary (PDF/PNG), CSV & runtime locale/theme', async () => {
    const dom = installMinimalEditorDom();
    try {
      resetEditorWasmRuntime();
      registerEditorPkgLoader(loadRawGlueWithReset);
      const rawWasm = new Uint8Array(fs.readFileSync(path.join(WASM_PKG_DIR, 'rspreadsheet_wasm_bg.wasm')));

      const host = dom.createHost();
      const errors = [];
      const ed = init(host, { locale: 'zh-CN', theme: 'light', wasmUrl: rawWasm });
      const unsub = ed.on('error', (e) => errors.push(e));

      await assert.rejects(() => ed.load(new Uint8Array(0)), (e) => e?.code === 'EMPTY_FILE');
      await assert.rejects(
        () => ed.load(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4, 5, 6])),
        (e) => e?.code === 'CORRUPT_ZIP',
      );
      const encryptedOle2 = new Uint8Array(128);
      encryptedOle2.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
      const encMarker = 'EncryptedPackage';
      for (let i = 0; i < encMarker.length; i++) encryptedOle2[32 + i * 2] = encMarker.charCodeAt(i);
      await assert.rejects(() => ed.load(encryptedOle2), (e) => e?.code === 'ENCRYPTED_FILE');
      await assert.rejects(
        () => ed.load(new TextEncoder().encode('%PDF-1.7\n1 0 obj\n<<>>\nendobj\n')),
        (e) => e?.code === 'UNSUPPORTED_FORMAT',
      );
      await assert.rejects(
        () => ed.load(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13])),
        (e) => e?.code === 'UNSUPPORTED_FORMAT',
      );
      assert.equal(errors.length, 5);
      for (const err of errors) {
        assert.ok(err.message.length > 0 && /[\u4e00-\u9fff]/.test(err.message), `Expected zh-CN message: ${err.message}`);
      }

      // Valid UTF-8 CSV still loads cleanly
      await ed.load(new TextEncoder().encode('Item,Qty\nA,12\n'));
      assert.equal(ed.getElement().backend.getCellSnapshot(0, 1, 1).displayText, '12');

      // Runtime locale & theme switching + unsubscribe
      ed.setLocale('vi-VN');
      ed.setTheme('dark');
      assert.equal(ed.getElement().getAttribute('locale'), 'vi-VN');
      assert.equal(ed.getElement().getAttribute('theme'), 'dark');
      unsub();
      ed.destroy();
    } finally {
      dom.cleanup();
    }
  });

  test('A3: packages/embed/dist is 100% self-contained and executes cleanly in isolated VM sandbox', () => {
    const embedPkgDir = path.join(REPO_ROOT, 'packages', 'embed');
    const distDir = path.join(embedPkgDir, 'dist');
    const distVersionFile = path.join(distDir, 'VERSION.json');
    assert.ok(fs.existsSync(distVersionFile), 'packages/embed/dist/VERSION.json must exist');
    assert.ok(fs.existsSync(path.join(embedPkgDir, 'LICENSE-MIT')), 'packages/embed/LICENSE-MIT must exist');
    assert.ok(fs.existsSync(path.join(embedPkgDir, 'LICENSE-APACHE')), 'packages/embed/LICENSE-APACHE must exist');
    const distManifest = JSON.parse(fs.readFileSync(distVersionFile, 'utf8'));
    assert.equal(typeof distManifest.gitDirty, 'boolean');
    assert.equal(distManifest.entries.viewer, 'rspreadsheet-viewer.iife.js');
    assert.equal(distManifest.entries.editor, 'rspreadsheet-editor.iife.js');
    for (const sidecar of Object.values(distManifest.sidecars)) {
      assert.ok(fs.existsSync(path.join(distDir, sidecar)), `Missing dist sidecar ${sidecar}`);
      assert.match(sidecar, /\.[0-9a-f]{8}\./);
    }
    const distMaps = fs
      .readdirSync(distDir, { recursive: true })
      .map((p) => String(p))
      .filter((p) => p.endsWith('.map'));
    assert.equal(distMaps.length, 0, 'Zero .map files allowed in packages/embed/dist');

    const distIife = path.join(distDir, 'rspreadsheet-editor.iife.js');
    assert.ok(fs.existsSync(distIife), 'packages/embed/dist/rspreadsheet-editor.iife.js must exist');
    const code = fs.readFileSync(distIife, 'utf8');
    assert.ok(!code.includes('import.meta.url'), 'Editor IIFE must not contain import.meta.url');
    assert.ok(code.includes(distManifest.sidecars.editorWasmGz), 'Dist Editor IIFE must reference hashed .wasm.gz');
    const sandbox = {
      document: {
        currentScript: { src: 'http://192.168.1.10/lib/rspreadsheet/rspreadsheet-editor.iife.js' },
        scripts: [],
      },
      location: { href: 'http://192.168.1.10/edit.html' },
      URL,
      console,
      TextEncoder,
      TextDecoder,
      Uint8Array,
      Int32Array,
      Float64Array,
      DataView,
      ArrayBuffer,
      WebAssembly,
      Map,
      Set,
      WeakMap,
      WeakSet,
      Promise,
      Symbol,
      Proxy,
      Reflect,
      Object,
      Array,
      Number,
      String,
      Boolean,
      Error,
      TypeError,
      RangeError,
      Math,
      Date,
      JSON,
      RegExp,
      setTimeout,
      clearTimeout,
    };
    sandbox.globalThis = sandbox;
    sandbox.window = sandbox;
    sandbox.self = sandbox;
    vm.runInNewContext(code, sandbox, { filename: 'rspreadsheet-editor.iife.js' });
    assert.equal(typeof sandbox.RSpreadsheetEditor?.init, 'function');
    assert.equal(typeof sandbox.RSpreadsheetEditor?.resetWasmRuntime, 'function');
    assert.equal(typeof sandbox.RSpreadsheetEditor?.isSaveCancelled, 'function');
    assert.equal(typeof sandbox.RSpreadsheetEditor?.SaveCancelledError, 'function');
    const cancelled = new sandbox.RSpreadsheetEditor.SaveCancelledError('cancelled');
    assert.equal(sandbox.RSpreadsheetEditor.isSaveCancelled(cancelled), true);
  });

  test('artifacts/embed/rspreadsheet/ bundle exposes RSpreadsheetViewer & RSpreadsheetEditor with 0 .map files', (t) => {
    const versionFile = path.join(ARTIFACT_DIR, 'VERSION.json');
    if (!fs.existsSync(versionFile) && process.env.RS_REQUIRE_EMBED_ARTIFACT !== '1') {
      t.skip('Run `pnpm build:embed` to generate artifacts/embed/rspreadsheet/');
      return;
    }
    assert.ok(fs.existsSync(versionFile), 'artifacts/embed/rspreadsheet/VERSION.json must exist');
    const manifest = JSON.parse(fs.readFileSync(versionFile, 'utf8'));
    assert.equal(manifest.entries.viewer, 'rspreadsheet-viewer.iife.js');
    assert.equal(manifest.entries.editor, 'rspreadsheet-editor.iife.js');
    assert.ok(fs.existsSync(path.join(ARTIFACT_DIR, 'LICENSE-MIT')));
    assert.ok(fs.existsSync(path.join(ARTIFACT_DIR, 'LICENSE-APACHE')));
    assert.ok(fs.existsSync(path.join(ARTIFACT_DIR, 'README.zh-CN.md')));
    for (const sidecar of Object.values(manifest.sidecars)) {
      assert.ok(fs.existsSync(path.join(ARTIFACT_DIR, sidecar)), `Missing sidecar ${sidecar}`);
      assert.match(sidecar, /\.[0-9a-f]{8}\./, `Sidecar must be content-hashed: ${sidecar}`);
    }
    const maps = fs
      .readdirSync(ARTIFACT_DIR, { recursive: true })
      .map((p) => String(p))
      .filter((p) => p.endsWith('.map'));
    assert.equal(maps.length, 0, 'Zero .map files allowed in deployment artifact');

    // Verify IIFEs wire exact content-hashed sidecar filenames from VERSION.json
    const viewerCode = fs.readFileSync(path.join(ARTIFACT_DIR, 'rspreadsheet-viewer.iife.js'), 'utf8');
    const editorCode = fs.readFileSync(path.join(ARTIFACT_DIR, 'rspreadsheet-editor.iife.js'), 'utf8');
    assert.ok(viewerCode.includes(manifest.sidecars.viewerWasmGz), 'Viewer IIFE must reference hashed viewer .wasm.gz');
    assert.ok(viewerCode.includes(manifest.sidecars.xlsLoader), 'Viewer IIFE must reference hashed lazy .xls loader');
    assert.ok(editorCode.includes(manifest.sidecars.editorWasmGz), 'Editor IIFE must reference hashed editor .wasm.gz');
    assert.ok(editorCode.includes(manifest.sidecars.xlsLoader), 'Editor IIFE must reference hashed lazy .xls loader');
    assert.ok(!editorCode.includes('import.meta.url'), 'Editor IIFE must not contain import.meta.url');
    assert.ok(!viewerCode.includes('import.meta.url'), 'Viewer IIFE must not contain import.meta.url');

    // Verify Editor startup wire size <= 2.2 MiB on uncompressed HTTP
    const editorStartupBytes =
      manifest.files['rspreadsheet-editor.iife.js'].bytes +
      manifest.files[manifest.sidecars.editorWasmGz].bytes;
    assert.ok(
      editorStartupBytes <= 2.2 * 1024 * 1024,
      `Editor startup wire bytes ${editorStartupBytes} must be <= 2.2 MiB`,
    );

    // Execute both IIFE bundles in clean VM sandboxes and verify globals exist!
    for (const [file, globalName] of [
      ['rspreadsheet-viewer.iife.js', 'RSpreadsheetViewer'],
      ['rspreadsheet-editor.iife.js', 'RSpreadsheetEditor'],
    ]) {
      const code = fs.readFileSync(path.join(ARTIFACT_DIR, file), 'utf8');
      const sandbox = {
        document: {
          currentScript: { src: `http://192.168.1.10/lib/rspreadsheet/${file}` },
          scripts: [],
        },
        location: { href: 'http://192.168.1.10/edit.html' },
        URL,
        console,
        TextEncoder,
        TextDecoder,
        Uint8Array,
        Int32Array,
        Float64Array,
        DataView,
        ArrayBuffer,
        WebAssembly,
        Map,
        Set,
        WeakMap,
        WeakSet,
        Promise,
        Symbol,
        Proxy,
        Reflect,
        Object,
        Array,
        Number,
        String,
        Boolean,
        Error,
        TypeError,
        RangeError,
        Math,
        Date,
        JSON,
        RegExp,
        setTimeout,
        clearTimeout,
      };
      sandbox.globalThis = sandbox;
      sandbox.window = sandbox;
      sandbox.self = sandbox;
      vm.runInNewContext(code, sandbox, { filename: file });
      assert.equal(typeof sandbox[globalName]?.init, 'function', `${globalName}.init must exist`);
    }
  });

  test('L3-1/L3-2/L3-5/L3-9/L3-10: prevent blank save on destroy/unloaded, suppress data rs-error, multi-instance trap recovery, accurate isDirty, and bare relative baseUrl', async () => {
    const dom = installMinimalEditorDom();
    try {
      resetEditorWasmRuntime();
      const rawWasm = new Uint8Array(
        fs.readFileSync(path.join(REPO_ROOT, 'packages/wasm/dist/pkg/rspreadsheet_wasm_bg.wasm')),
      );

      // 1. L3-10: bare relative baseUrl resolves to absolute URL when location.href is present
      const prevLoc = globalThis.location;
      try {
        globalThis.location = { href: 'http://192.168.101.83:8080/vds/edit.html' };
        assert.equal(
          resolveEditorAssetBaseUrl('lib/rspreadsheet'),
          'http://192.168.101.83:8080/vds/lib/rspreadsheet/',
        );
      } finally {
        if (prevLoc === undefined) delete globalThis.location;
        else globalThis.location = prevLoc;
      }

      // 2. L3-1c: saveBytes/saveBlob before load() or after failed load() MUST reject SAVE_FAILED (never blank 2,486 B .xlsx!)
      const host1 = dom.createHost();
      const ed1 = init(host1, { locale: 'zh-CN', theme: 'light', wasmUrl: rawWasm });
      await assert.rejects(() => ed1.saveBytes(), (err) => err?.code === 'SAVE_FAILED');
      await assert.rejects(() => ed1.load(new Uint8Array(0)), (err) => err?.code === 'EMPTY_FILE');
      await assert.rejects(() => ed1.saveBlob(), (err) => err?.code === 'SAVE_FAILED');

      // 3. L3-1a: async onSaveWarning respondWith + destroy() MUST reject SAVE_FAILED (never export blank .xlsx!)
      const lossyXlsx = makeSampleXlsx('报价', 50, false, { controls: true });
      let resolveWarning;
      ed1.on('saveWarning', (ev) => {
        ev.respondWith(new Promise((res) => { resolveWarning = res; }));
      });
      await ed1.load(lossyXlsx);
      const saveP = ed1.saveBlob();
      await Promise.resolve();
      ed1.destroy();
      resolveWarning?.(true);
      await assert.rejects(() => saveP, (err) => err?.code === 'SAVE_FAILED');

      // 4. L3-2: recoverable rs-error (source === 'data') MUST NOT trigger editor.on('error')
      const host2 = dom.createHost();
      const ed2 = init(host2, { locale: 'zh-CN', theme: 'light', wasmUrl: rawWasm });
      const ed2Errors = [];
      ed2.on('error', (err) => ed2Errors.push(err));
      await ed2.load(makeSampleXlsx('明细', 10, false));
      ed2.getElement().dispatchEvent(
        new globalThis.CustomEvent('rs-error', {
          detail: { source: 'data', message: '工作表名称已存在', cause: new Error('Sheet name already exists') },
        }),
      );
      assert.equal(ed2Errors.length, 0, 'Recoverable data validation rs-error must NOT fire editor.on("error")');
      // Fatal WASM trap on rs-error MUST still fire editor.on('error')
      ed2.getElement().dispatchEvent(
        new globalThis.CustomEvent('rs-error', {
          detail: { source: 'data', message: 'trap', cause: new WebAssembly.RuntimeError('unreachable') },
        }),
      );
      assert.equal(ed2Errors.length, 1);
      assert.equal(ed2Errors[0].code, 'WASM_TRAPPED');

      // 5. L3-9: isDirty() returns false after undoing back to clean baseline, and view-flag changes emit 'change'
      const host3 = dom.createHost();
      const ed3 = init(host3, { locale: 'zh-CN', theme: 'light', wasmUrl: rawWasm });
      const ed3Changes = [];
      ed3.on('change', (ev) => ed3Changes.push(ev));
      await ed3.load(makeSampleXlsx('脏状态', 20, false));
      const el3 = ed3.getElement();
      assert.equal(ed3.isDirty(), false);
      el3.backend.setCellInput(0, 0, 1, '99', Date.now());
      el3.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'cell-input', sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), true);
      el3.backend.undo(Date.now());
      el3.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'undo', sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), false, 'Undoing back to loaded baseline must restore isDirty() === false');

      el3.backend.setCellInput(0, 0, 1, '123', Date.now());
      el3.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'cell-input', sheetIndex: 0 } }));
      ed3.markSaved();
      assert.equal(ed3.isDirty(), false);
      el3.backend.undo(Date.now());
      el3.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'undo', sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), true, 'Undoing past markSaved() must mark dirty');
      el3.backend.redo(Date.now());
      el3.dispatchEvent(new globalThis.CustomEvent('rs-cell-change', { detail: { kind: 'redo', sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), false, 'Redoing back to markSaved() must restore clean');

      ed3Changes.length = 0;
      el3.backend.setSheetShowGridlines(0, false);
      el3.dispatchEvent(new globalThis.CustomEvent('rs-view-change', { detail: { sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), true, 'Persisted setSheetShowGridlines change must mark dirty');
      assert.equal(ed3Changes.length, 1, 'View-flag change must emit editor.on("change")');
      assert.equal(ed3Changes[0].kind, 'view');
      assert.equal(ed3Changes[0].dirty, true);

      // Repeated rs-view-change with no view-flag delta (e.g. filter view) MUST NOT fire duplicate change
      el3.dispatchEvent(new globalThis.CustomEvent('rs-view-change', { detail: { sheetIndex: 0 } }));
      assert.equal(ed3Changes.length, 1);

      el3.backend.setSheetShowGridlines(0, true);
      el3.dispatchEvent(new globalThis.CustomEvent('rs-view-change', { detail: { sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), false, 'Reverting showGridlines back to baseline must restore clean');
      assert.equal(ed3Changes.length, 2);
      assert.equal(ed3Changes[1].kind, 'view');
      assert.equal(ed3Changes[1].dirty, false);

      el3.backend.setSheetShowFormulas(0, true);
      el3.dispatchEvent(new globalThis.CustomEvent('rs-view-change', { detail: { sheetIndex: 0 } }));
      assert.equal(ed3.isDirty(), true, 'Persisted setSheetShowFormulas change must mark dirty');
      assert.equal(ed3Changes.length, 3);
      assert.equal(ed3Changes[2].dirty, true);
      ed3.markSaved();
      assert.equal(ed3.isDirty(), false);

      // 6. L3-3 (#172 #3): initEditorWasm() applies local timezone offset on ctor, load_bytes & WorkbookLoadSession.finish()
      {
        const binding = await initEditorWasm({ wasmUrl: rawWasm });
        const rawOff = -new Date().getTimezoneOffset();
        const expectedTz = rawOff === 0 ? 0 : rawOff;
        const freshEng = new binding.WorkbookEngine('zh-CN');
        assert.equal(freshEng.get_timezone_offset_minutes(), expectedTz, 'new WorkbookEngine must seed local TZ');
        freshEng.free();

        const loadedEng = binding.WorkbookEngine.load_bytes(makeSampleXlsx('时区', 7, false), true);
        assert.equal(loadedEng.get_timezone_offset_minutes(), expectedTz, 'load_bytes must seed local TZ before recalc');
        loadedEng.free();

        if (binding.WorkbookLoadSession) {
          const sess = binding.WorkbookLoadSession.start(makeSampleXlsx('会话时区', 8, false), true);
          while (!sess.step(4096)) {
            // step to completion
          }
          const sessEng = sess.finish();
          assert.equal(sessEng.get_timezone_offset_minutes(), expectedTz, 'WorkbookLoadSession.finish() must seed local TZ');
          sessEng.free();
        }
      }

      // 7. L3-5: Multi-instance WASM trap reset MUST allow sibling ed3.resize() without throwing and ed3.load() on first try
      resetEditorWasmRuntime();
      assert.doesNotThrow(() => ed3.resize());
      await ed3.load(makeSampleXlsx('恢复', 30, false));
      assert.equal(ed3.getElement().backend.getCellSnapshot(0, 0, 1).displayText, '30');

      // 8. L4-9: SAVE_FAILED, INVALID_SOURCE, XLS_CONVERSION_FAILED, and EDITOR_ERROR localize in vi-VN and zh-CN
      const leakedEnglish = /(No workbook has been loaded|Unsupported workbook source|Editor instance has been destroyed|Workbook load is still in progress)/i;
      for (const [loc, expectRe] of [
        ['vi-VN', /Chưa có bảng tính|không hợp lệ|đã đóng/i],
        ['zh-CN', /[\u4E00-\u9FFF]/],
        ['de-DE', /Arbeitsmappe|geschlossen/],
      ]) {
        await loadLocalePack(loc);
        const hostLoc = dom.createHost();
        const edLoc = init(hostLoc, { locale: loc, theme: 'light', wasmUrl: rawWasm });
        await assert.rejects(
          () => edLoc.saveBytes(),
          (err) => {
            assert.equal(err?.code, 'SAVE_FAILED');
            assert.equal(leakedEnglish.test(err.message), false, `${loc} SAVE_FAILED leaked English: ${err.message}`);
            assert.match(err.message, expectRe);
            return true;
          },
        );
        await assert.rejects(
          () => edLoc.load(12345),
          (err) => {
            assert.equal(err?.code, 'INVALID_SOURCE');
            assert.equal(leakedEnglish.test(err.message), false, `${loc} INVALID_SOURCE leaked English: ${err.message}`);
            assert.match(err.message, expectRe);
            return true;
          },
        );
        edLoc.destroy();
        await assert.rejects(
          () => edLoc.saveBytes(),
          (err) => {
            assert.equal(err?.code, 'SAVE_FAILED');
            assert.equal(leakedEnglish.test(err.message), false, `${loc} destroyed SAVE_FAILED leaked English: ${err.message}`);
            assert.match(err.message, expectRe);
            return true;
          },
        );
        await assert.rejects(
          () => edLoc.load(new Uint8Array([1, 2, 3])),
          (err) => {
            assert.equal(err?.code, 'EDITOR_ERROR');
            assert.equal(leakedEnglish.test(err.message), false, `${loc} destroyed EDITOR_ERROR leaked English: ${err.message}`);
            assert.match(err.message, expectRe);
            return true;
          },
        );
      }

      ed2.destroy();
      ed3.destroy();

      // 9. BUG-1: Active uncommitted cell edit reports isDirty() === true, valid edit auto-commits on saveBytes()/saveBlob(),
      //    and invalid formula / rejected validation throws CodedEditorError('SAVE_FAILED') without losing draft!
      {
        const hostBug1 = dom.createHost();
        const edBug1 = init(hostBug1, { locale: 'vi-VN', theme: 'light', wasmUrl: rawWasm });
        await edBug1.load(makeSampleXlsx('Chốt ô', 100, false));
        assert.equal(edBug1.isDirty(), false);

        const elBug1 = edBug1.getElement();
        let activeDraft = '=SUM(A1:';
        let draftIsInvalid = true;
        elBug1.hasUncommittedEditChanges = () => activeDraft !== null;
        elBug1.commitActiveEdit = () => {
          if (activeDraft === null) return true;
          if (draftIsInvalid) return false;
          elBug1.backend.setCellInput(0, 1, 0, activeDraft, Date.now());
          activeDraft = null;
          return true;
        };

        assert.equal(edBug1.isDirty(), true, 'isDirty() must be true while an uncommitted cell edit draft exists');
        await assert.rejects(
          () => edBug1.saveBytes(),
          (err) => {
            assert.equal(err?.code, 'SAVE_FAILED');
            assert.match(err.message, /công thức|kiểm tra dữ liệu/i);
            return true;
          },
        );
        await assert.rejects(
          () => edBug1.saveBlob(),
          (err) => err?.code === 'SAVE_FAILED',
        );
        assert.equal(activeDraft, '=SUM(A1:', 'rejected save MUST preserve the user active cell draft');

        // User fixes the formula draft -> saveBytes() commits it BEFORE exporting .xlsx!
        activeDraft = '98765';
        draftIsInvalid = false;
        const savedAfterCommit = await edBug1.saveBytes({ skipWarning: true });
        assert.equal(activeDraft, null, 'valid active edit must be committed during saveBytes()');
        assert.equal(elBug1.backend.getCellSnapshot(0, 1, 0).displayText, '98765');
        assert.ok(savedAfterCommit.byteLength > 100);
        edBug1.destroy();
      }
    } finally {
      dom.cleanup();
    }
  });

  test('browser ESM minify bundle across wasm, wasm-xls, sdk, embed, and viewer/wasm-utils emits zero static node: imports', async () => {
    const { loadEsbuild } = await import('../../../scripts/lib/build-common.mjs');
    const esbuild = await loadEsbuild();
    const cases = [
      { label: '@rspreadsheet/wasm', contents: 'export * from "./packages/wasm/dist/index.js";' },
      { label: '@rspreadsheet/wasm-xls', contents: 'export * from "./packages/wasm-xls/dist/index.js";' },
      {
        label: '@rspreadsheet/sdk (+ loadNodeFs)',
        contents:
          'export * from "./packages/sdk/dist/index.js"; export { loadNodeFs } from "./packages/sdk/dist/helpers.js";',
      },
      { label: '@rspreadsheet/embed', contents: 'export * from "./packages/embed/dist/index.js";' },
      {
        label: '@rspreadsheet/viewer/wasm-utils',
        contents: 'export * from "./packages/viewer/dist/wasm-utils.js";',
      },
    ];
    for (const c of cases) {
      const result = await esbuild.build({
        stdin: {
          contents: c.contents,
          resolveDir: REPO_ROOT,
          loader: 'js',
        },
        bundle: true,
        format: 'esm',
        platform: 'browser',
        treeShaking: true,
        minify: true,
        write: false,
      });
      const code = result.outputFiles[0]?.text ?? '';
      assert.ok(code.length > 0, `${c.label} produced non-empty bundle`);
      const staticNodeImport = /(?:import\s*\(\s*["']node:|from\s*["']node:)/;
      assert.equal(
        staticNodeImport.test(code),
        false,
        `${c.label} folded a static node:* import under browser ESM --minify`,
      );
    }
  });
});

test('every editor error message is translated in every locale', async () => {
  const source = fs.readFileSync(path.join(THIS_DIR, '..', 'src', 'error-messages.ts'), 'utf8');
  const english = [...source.matchAll(/^    en: '(.+)',\r?$/gm)].map((m) => m[1]);
  assert.equal(english.length, 19);
  const packs = SUPPORTED_LOCALES.map((l) => l.code).filter((code) => !['vi-VN', 'en-US', 'zh-CN'].includes(code));
  assert.equal(packs.length, 29);
  for (const code of packs) {
    const { features } = await loadLocalePack(code);
    for (const text of english) {
      assert.ok(features[text] && features[text] !== text, `${code}: ${text}`);
    }
  }
});
