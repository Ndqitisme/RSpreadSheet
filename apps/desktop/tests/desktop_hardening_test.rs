//! Hardening integration tests for Desktop host IPC, localization, and UI bridge reliability.

mod common;

use std::process::Command;

use common::PersistentTestDir;
use rspreadsheet_desktop::document_manager::execute_disk_save;
use rspreadsheet_desktop::ipc_router::{HostSideEffect, IpcResponse, IpcRouter};
use rspreadsheet_desktop::print_bridge::PrintBridgeError;
use rspreadsheet_desktop::webview_host::UiAssetRoots;
use rspreadsheet_desktop::win_webview2::dialog_strings_for_locale;
use serde_json::{Value, json};

fn call_json(router: &mut IpcRouter, id: &str, method: &str, params: Value) -> IpcResponse {
    let raw = json!({
        "requestId": id,
        "method": method,
        "params": params,
    })
    .to_string();
    router
        .handle_raw_json(&raw)
        .immediate_response
        .expect("expected immediate JSON-RPC response")
}

#[test]
fn desktop_lan_start_rejects_malformed_base64_and_print_error_uses_bang_tinh() {
    let workspace = PersistentTestDir::new("desktop-harden-ipc");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let mut router = IpcRouter::new(&app_data, None, false).expect("init IpcRouter");

    let created = call_json(&mut router, "1", "tab.new", json!({ "title": "Sheet.xlsx" }));
    assert!(created.ok);
    let tab_id = created.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();

    // Malformed base64 passed to `lan.start` MUST return `INVALID_BASE64`, never silently start with stale data.
    let bad_lan = call_json(
        &mut router,
        "2",
        "lan.start",
        json!({
            "tabId": tab_id,
            "loopbackOnly": true,
            "xlsxBase64": "!!!not-valid-base64!!!"
        }),
    );
    assert!(
        !bad_lan.ok,
        "lan.start must reject malformed xlsxBase64 instead of silently ignoring it"
    );
    assert_eq!(bad_lan.error.as_ref().unwrap().code, "INVALID_BASE64");
    assert!(
        !router.lan.is_running(),
        "failed lan.start must not start the LAN server"
    );

    // Unified Vietnamese terminology: "Bảng tính" (never "Sổ tính").
    let empty_err = PrintBridgeError::EmptyWorkbook.to_string();
    assert!(
        empty_err.contains("Bảng tính") && !empty_err.contains("Sổ tính"),
        "PrintBridgeError::EmptyWorkbook must use 'Bảng tính', got: {empty_err}"
    );
}

#[test]
fn desktop_async_mode_offloads_lan_save_print_and_localizes_com_dialogs() {
    let vi = dialog_strings_for_locale("vi-VN");
    let en = dialog_strings_for_locale("en-US");
    let zh = dialog_strings_for_locale("zh-CN");
    assert!(vi.open_title.contains("Mở bảng tính"));
    assert!(en.open_title.contains("Open Spreadsheet") && !en.open_title.contains("Mở"));
    assert!(zh.open_title.contains("打开工作簿") && !zh.open_title.contains("Mở"));
    assert!(en.filter_all.contains("All Files"));
    assert!(zh.filter_all.contains("所有文件"));
    assert!(en.export_pdf_title.contains("Export Vector PDF"));
    assert!(zh.export_pdf_title.contains("导出矢量 PDF"));

    let workspace = PersistentTestDir::new("desktop-async-ipc");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let docs_dir = workspace.path().join("Docs");
    std::fs::create_dir_all(&docs_dir).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).expect("init IpcRouter");
    router.async_file_open = true;

    let created = call_json(&mut router, "1", "tab.new", json!({ "title": "Async.xlsx" }));
    assert!(created.ok);
    let tab_id = created.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();

    // `app.setLocale` propagates to OpenFileDialog, SaveFileDialog, and ExportPdf side effects.
    let loc_resp = call_json(&mut router, "2", "app.setLocale", json!({ "locale": "zh-CN" }));
    assert!(loc_resp.ok);
    assert_eq!(loc_resp.result.as_ref().unwrap()["locale"], json!("zh-CN"));

    let open_dlg = router.handle_raw_json(
        &json!({ "requestId": "3", "method": "file.openDialog", "params": {} }).to_string(),
    );
    assert!(open_dlg.immediate_response.is_none());
    match open_dlg.side_effect {
        Some(HostSideEffect::OpenFileDialog { locale, .. }) => assert_eq!(locale, "zh-CN"),
        other => panic!("expected OpenFileDialog with locale, got {other:?}"),
    }

    let pdf_eff = router.handle_raw_json(
        &json!({ "requestId": "4", "method": "print.exportPdf", "params": { "tabId": tab_id } })
            .to_string(),
    );
    match pdf_eff.side_effect {
        Some(HostSideEffect::ExportPdf { locale, .. }) => assert_eq!(locale, "zh-CN"),
        other => panic!("expected ExportPdf with locale, got {other:?}"),
    }

    // `file.saveAs` with explicit path defers disk write to `FileSaveAsync` in async GUI mode.
    let dest_xlsx = docs_dir.join("AsyncSaved.xlsx");
    let save_out = router.handle_raw_json(
        &json!({
            "requestId": "5",
            "method": "file.saveAs",
            "params": { "tabId": tab_id, "path": dest_xlsx.to_string_lossy() }
        })
        .to_string(),
    );
    assert!(save_out.immediate_response.is_none());
    let plan = match save_out.side_effect {
        Some(HostSideEffect::FileSaveAsync { plan, .. }) => plan,
        other => panic!("expected FileSaveAsync, got {other:?}"),
    };
    let completed = execute_disk_save(plan).expect("execute_disk_save off-thread");
    let info = router
        .docs
        .commit_completed_disk_save(completed)
        .expect("commit_completed_disk_save");
    assert_eq!(info.title, "AsyncSaved.xlsx");
    assert!(dest_xlsx.is_file());

    // `file.save` on saved tab also defers to `FileSaveAsync`.
    let save_in_place = router.handle_raw_json(
        &json!({ "requestId": "6", "method": "file.save", "params": { "tabId": tab_id } })
            .to_string(),
    );
    assert!(save_in_place.immediate_response.is_none());
    assert!(matches!(
        save_in_place.side_effect,
        Some(HostSideEffect::FileSaveAsync { .. })
    ));

    // `lan.status`, `lan.start`, `lan.stop`, and `print.generateHtml` all defer asynchronously.
    let lan_st = router.handle_raw_json(
        &json!({ "requestId": "7", "method": "lan.status", "params": {} }).to_string(),
    );
    assert!(lan_st.immediate_response.is_none());
    assert!(matches!(
        lan_st.side_effect,
        Some(HostSideEffect::LanStatusAsync { .. })
    ));

    let lan_start = router.handle_raw_json(
        &json!({
            "requestId": "8",
            "method": "lan.start",
            "params": { "tabId": tab_id, "loopbackOnly": true }
        })
        .to_string(),
    );
    assert!(lan_start.immediate_response.is_none());
    assert!(matches!(
        lan_start.side_effect,
        Some(HostSideEffect::LanStartAsync { .. })
    ));

    let lan_stop = router.handle_raw_json(
        &json!({ "requestId": "9", "method": "lan.stop", "params": {} }).to_string(),
    );
    assert!(lan_stop.immediate_response.is_none());
    assert!(matches!(
        lan_stop.side_effect,
        Some(HostSideEffect::LanStopAsync { .. })
    ));

    let print_out = router.handle_raw_json(
        &json!({ "requestId": "10", "method": "print.generateHtml", "params": { "tabId": tab_id } })
            .to_string(),
    );
    assert!(print_out.immediate_response.is_none());
    assert!(matches!(
        print_out.side_effect,
        Some(HostSideEffect::PrintGenerateHtmlAsync { .. })
    ));

    // `app.getEnv` responds immediately without invoking `block_on` on LAN status.
    let env_resp = call_json(&mut router, "11", "app.getEnv", json!({}));
    assert!(env_resp.ok);
    assert_eq!(env_resp.result.as_ref().unwrap()["lanStatus"]["active"], json!(false));
}

#[test]
fn desktop_bridge_tab_race_flush_error_lan_rollback_uri_and_clipboard_hardening() {
    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let js_path = roots.ui_dir.join("desktop-bridge.js");

    let harness = r#"
import fs from 'node:fs';
import vm from 'node:vm';

const bridgePath = process.argv[1];
const rawSrc = fs.readFileSync(bridgePath, 'utf8');

// 1. Verify accurate save-warning copy (no false claims of removing sheetProtection or flattening externalFormulas)
for (const falsePhrase of [
  'khóa bảo vệ sẽ bị gỡ bỏ',
  'chuyển thành giá trị tĩnh',
  'protection locks will be removed',
  'converted to static values',
  '保护锁定将被移除',
  '将转为静态值',
]) {
  if (rawSrc.includes(falsePhrase)) {
    throw new Error(`desktop-bridge.js still contains inaccurate save warning copy: ${falsePhrase}`);
  }
}

function buildInstrumentedSource() {
  return rawSrc
    .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/core['"];?/,
      `const WasmBackendAdapter = class { async init() {} };
       const defineSpreadsheetElement = () => {};
       const formatCollabProtocolMismatchError = () => null;
       const getChromeMessages = () => ({});`)
    .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/collab['"];?/,
      `const LanCollabClient = globalThis.__MockLanCollabClient;`)
    .replace(/await\s+import\(['"]@rspreadsheet\/wasm['"]\)/, 'null');
}

function createDomHarness({ isDesktop, pathname = '/index.html', onRpc, onLoadBytes, onSaveXlsx, onConnectLan }) {
  const elements = new Map();
  const winListeners = new Map();
  const docListeners = new Map();
  const rpcLog = [];
  const toastLog = [];
  const loadedSeq = [];
  let contentVer = 1;

  function makeEl(id, tag = 'div') {
    const elListeners = new Map();
    const classSet = new Set();
    const attrs = new Map();
    const children = [];
    const node = {
      id,
      tagName: tag.toUpperCase(),
      _hidden: false,
      get hidden() { return this._hidden; },
      set hidden(v) {
        this._hidden = Boolean(v);
        if (id === 'rs-toast' && !this._hidden && this._text) {
          toastLog.push({ text: this._text, tone: this.dataset.tone || '' });
        }
      },
      disabled: false,
      open: false,
      value: '',
      checked: false,
      dataset: {},
      innerHTML: '',
      className: '',
      children,
      _text: '',
      get textContent() { return this._text; },
      set textContent(v) {
        this._text = String(v);
      },
      classList: {
        add: (...c) => c.forEach((x) => classSet.add(x)),
        remove: (...c) => c.forEach((x) => classSet.delete(x)),
        contains: (x) => classSet.has(x),
      },
      setAttribute: (k, v) => attrs.set(k, String(v)),
      getAttribute: (k) => attrs.get(k) ?? null,
      removeAttribute: (k) => attrs.delete(k),
      appendChild: (ch) => { children.push(ch); return ch; },
      append: (...chs) => { children.push(...chs); },
      remove: () => {},
      select: () => {},
      querySelector: () => null,
      querySelectorAll: () => [],
      focus: () => {},
      scrollIntoView: () => {},
      showModal: () => { node.open = true; },
      close: () => { node.open = false; },
      addEventListener: (ev, fn) => {
        if (!elListeners.has(ev)) elListeners.set(ev, []);
        elListeners.get(ev).push(fn);
      },
      removeEventListener: (ev, fn) => {
        const list = elListeners.get(ev);
        if (list) {
          const idx = list.indexOf(fn);
          if (idx >= 0) list.splice(idx, 1);
        }
      },
      dispatchEvent: (evObj) => {
        for (const fn of (elListeners.get(evObj.type) || [])) fn(evObj);
      },
      click: () => {
        for (const fn of (elListeners.get('click') || [])) fn({ preventDefault(){}, stopPropagation(){} });
      },
    };
    if (id) elements.set(id, node);
    return node;
  }

  for (const id of [
    'rs-host', 'rs-print-host', 'rs-doc-tabs', 'rs-toast',
    'rs-recovery-banner', 'rs-recovery-summary',
    'rs-lan-recovery-banner', 'rs-lan-recovery-summary',
    'rs-lan-dialog', 'lan-inactive-panel', 'lan-active-panel',
    'lan-qr-box', 'lan-url-input', 'lan-pin-display', 'lan-peer-summary',
    'btn-share-lan', 'lan-btn-label', 'lan-live-dot',
    'btn-copy-lan-url', 'btn-copy-lan-pin',
    'rs-print-dialog', 'rs-print-preview-frame',
    'btn-new-tab', 'btn-open-file', 'btn-save-file', 'btn-save-as',
    'btn-print-pdf', 'btn-toggle-theme', 'btn-lan-start', 'btn-lan-stop',
    'btn-export-pdf', 'btn-system-print', 'btn-recovery-restore', 'btn-recovery-discard',
    'btn-lan-recovery-restore', 'btn-lan-recovery-discard',
    'rs-join-lan-dialog', 'form-join-lan', 'join-lan-error',
    'rs-save-warning-dialog', 'save-warning-list',
    'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings',
  ]) makeEl(id);

  const rsHost = elements.get('rs-host');
  rsHost.setAttribute('locale', 'en-US');
  rsHost.setAnimationsPaused = () => {};
  rsHost.attachCollabSession = () => () => {};
  rsHost.loadBytes = async (bytes) => {
    const marker = bytes[4] ?? 0;
    if (onLoadBytes) {
      await onLoadBytes(marker, bytes);
    }
    loadedSeq.push(marker);
  };
  rsHost.saveXlsx = async () => {
    if (onSaveXlsx) return onSaveXlsx();
    return new Uint8Array([0x50, 0x4B, 0x03, 0x04, contentVer, 1, 2, 3]);
  };
  rsHost.backend = {
    getActiveSheetIndex: () => 0,
    collabStateVector: () => new Uint8Array(),
    getContentVersion: () => contentVer,
  };
  rsHost.controller = {
    generatePrintHtml: () => '<!doctype html><html><body></body></html>',
  };

  const docEl = makeEl('html-root', 'html');
  docEl.setAttribute('data-rs-theme', 'light');
  const bodyEl = makeEl('doc-body', 'body');

  const win = {
    location: { pathname, search: '', protocol: 'http:', host: 'rspreadsheet.localhost' },
    localStorage: { getItem: () => null, setItem: () => {} },
    ipc: isDesktop
      ? {
          postMessage: (raw) => {
            const req = JSON.parse(raw);
            rpcLog.push(req);
            queueMicrotask(() => {
              const res = onRpc ? onRpc(req) : {};
              win.__RS_DESKTOP_ON_HOST_MESSAGE__({
                type: 'response',
                requestId: req.requestId,
                ok: true,
                result: res ?? {},
              });
            });
          },
        }
      : undefined,
    addEventListener: (ev, fn) => {
      if (!winListeners.has(ev)) winListeners.set(ev, []);
      winListeners.get(ev).push(fn);
    },
    confirm: () => true,
    print: () => {},
    requestAnimationFrame: (cb) => { cb(); return 1; },
  };

  const doc = {
    hidden: false,
    documentElement: docEl,
    body: bodyEl,
    getElementById: (id) => elements.get(id) ?? null,
    createElement: (tag) => makeEl('', tag),
    querySelector: () => null,
    querySelectorAll: () => [],
    execCommand: () => false,
    addEventListener: (ev, fn) => {
      if (!docListeners.has(ev)) docListeners.set(ev, []);
      docListeners.get(ev).push(fn);
    },
  };

  let unhandledErrors = [];
  const ctx = {
    window: win,
    document: doc,
    navigator: {
      clipboard: {
        writeText: async () => { throw new Error('Clipboard permission denied'); },
      },
    },
    console: { log: () => {}, warn: () => {}, error: () => {} },
    btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
    atob: (s) => Buffer.from(s, 'base64').toString('binary'),
    fetch: async () => ({ ok: true, json: async () => ({ ok: true }) }),
    AbortController,
    URLSearchParams,
    Uint8Array,
    Promise,
    Map,
    Set,
    Error,
    Number,
    String,
    Boolean,
    Array,
    Math,
    JSON,
    Date,
    encodeURIComponent,
    decodeURIComponent,
    setTimeout: (fn, ms) => setTimeout(fn, Math.min(ms, 25)),
    clearTimeout,
    setInterval: () => 1,
    clearInterval: () => {},
    performance: { now: () => 0 },
    __MockLanCollabClient: class {
      async connect() {
        if (onConnectLan) await onConnectLan();
      }
      async disconnect() {}
    },
  };

  const script = new vm.Script(buildInstrumentedSource(), { filename: 'desktop-bridge.js' });
  script.runInNewContext(ctx);
  return {
    win,
    elements,
    rsHost,
    rpcLog,
    toastLog,
    loadedSeq,
    setContentVer: (v) => { contentVer = v; },
    unhandledErrors,
  };
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
let unhandledCount = 0;
process.on('unhandledRejection', () => { unhandledCount += 1; });

// Test A: Overlapping tab-byte loads must serialize and let the latest load win cleanly without corrupting dirty tracking
{
  let releaseSlowLoad = null;
  const h = createDomHarness({
    isDesktop: true,
    onRpc: (req) => {
      if (req.method === 'app.getEnv') {
        return {
          theme: 'light',
          ipcToken: 'tok123',
          tabs: [
            { tabId: 1, title: 'Tab1.xlsx', formatBadge: 'XLSX', dirty: false },
            { tabId: 2, title: 'Tab2.xlsx', formatBadge: 'XLSX', dirty: false },
          ],
          activeTabId: 1,
          recoverableSessions: [],
          recoverableLanSessions: [],
          lanStatus: { active: false },
        };
      }
      return {};
    },
    onLoadBytes: async (marker) => {
      if (marker === 11) {
        await new Promise((r) => { releaseSlowLoad = r; });
      }
    },
  });
  await sleep(30);

  // Fire Tab 1 (slow) then Tab 2 (newer) while Tab 1 is still awaiting `el.loadBytes`.
  const b64Tab1 = Buffer.from([0x50, 0x4B, 0x03, 0x04, 11]).toString('base64');
  const b64Tab2 = Buffer.from([0x50, 0x4B, 0x03, 0x04, 22]).toString('base64');
  h.win.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-tab-bytes',
    payload: { tabId: 1, xlsxBase64: b64Tab1 },
  });
  await sleep(5);
  h.win.__RS_DESKTOP_ON_HOST_MESSAGE__({
    type: 'event',
    event: 'desktop-tab-bytes',
    payload: { tabId: 2, xlsxBase64: b64Tab2 },
  });
  await sleep(5);
  if (releaseSlowLoad) releaseSlowLoad();
  await sleep(40);

  // Tab 2 MUST be the last bytes loaded (never clobbered by slow Tab 1 finishing after Tab 2!)
  if (h.loadedSeq[h.loadedSeq.length - 1] !== 22) {
    throw new Error(`Overlapping tab load race: expected final loaded marker 22, got ${JSON.stringify(h.loadedSeq)}`);
  }
  // And dirty marking MUST still work after serialized loads finish (suppressDirtyDepth == 0)
  h.rpcLog.length = 0;
  h.setContentVer(9);
  h.rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
  await sleep(20);
  if (!h.rpcLog.some((r) => r.method === 'tab.markDirty' && r.params.tabId === 2)) {
    throw new Error(`Dirty marking broken after overlapping load! rpcLog=${JSON.stringify(h.rpcLog)}`);
  }
}

// Test B: Failed recovery flush during tab switch MUST abort `tab.switch` and surface error (no silent data loss!)
{
  let failSave = true;
  const h = createDomHarness({
    isDesktop: true,
    onRpc: (req) => {
      if (req.method === 'app.getEnv') {
        return {
          theme: 'light',
          ipcToken: 'tok123',
          tabs: [
            { tabId: 1, title: 'DirtyTab.xlsx', formatBadge: 'XLSX', dirty: true },
            { tabId: 2, title: 'OtherTab.xlsx', formatBadge: 'XLSX', dirty: false },
          ],
          activeTabId: 1,
          recoverableSessions: [],
          recoverableLanSessions: [],
          lanStatus: { active: false },
        };
      }
      return {};
    },
    onSaveXlsx: async () => {
      if (failSave) throw new Error('Simulated WASM export failure');
      return new Uint8Array([0x50, 0x4B, 0x03, 0x04]);
    },
  });
  await sleep(30);
  h.setContentVer(5);
  h.rpcLog.length = 0;
  h.toastLog.length = 0;

  // Click Tab 2 button in tab bar
  const tabBtns = h.elements.get('rs-doc-tabs').children;
  const tab2Btn = tabBtns.find((b) => b.dataset.tabId === '2');
  if (!tab2Btn) throw new Error('Tab 2 button not rendered');
  tab2Btn.click();
  await sleep(40);

  if (h.rpcLog.some((r) => r.method === 'tab.switch')) {
    throw new Error(`tab.switch MUST abort when recovery flush fails! rpcLog=${JSON.stringify(h.rpcLog)}`);
  }
  if (!h.toastLog.some((t) => t.tone === 'error')) {
    throw new Error(`Expected error toast on recovery flush failure, got ${JSON.stringify(h.toastLog)}`);
  }
}

// Test C: LAN start rollback when WS connect fails AFTER `lan.start` succeeded
{
  const h = createDomHarness({
    isDesktop: true,
    onRpc: (req) => {
      if (req.method === 'app.getEnv') {
        return {
          theme: 'light',
          ipcToken: 'tok123',
          tabs: [{ tabId: 1, title: 'Shared.xlsx', formatBadge: 'XLSX', dirty: false }],
          activeTabId: 1,
          recoverableSessions: [],
          recoverableLanSessions: [],
          lanStatus: { active: false },
        };
      }
      if (req.method === 'lan.start') {
        return {
          active: true,
          tabId: 1,
          roomId: 'shared',
          pin: '123456',
          localWsUrl: 'ws://127.0.0.1:50000/ws/shared',
          primaryHttpUrl: 'http://192.168.1.5:50000/s/shared',
          activePeers: 0,
        };
      }
      if (req.method === 'lan.stop') {
        return { active: false };
      }
      return {};
    },
    onConnectLan: async () => {
      throw new Error('Local WS connect refused');
    },
  });
  await sleep(30);
  h.rpcLog.length = 0;
  h.elements.get('btn-lan-start').click();
  await sleep(50);

  if (!h.rpcLog.some((r) => r.method === 'lan.stop')) {
    throw new Error(`Failed WS connect after lan.start MUST rollback with lan.stop! rpcLog=${JSON.stringify(h.rpcLog)}`);
  }
  if (h.elements.get('btn-share-lan').dataset.lanActive !== 'false') {
    throw new Error(`LAN button must reset to inactive after rollback, got ${h.elements.get('btn-share-lan').dataset.lanActive}`);
  }
}

// Test D: Malformed `/s/%E0%A4%A` colleague URL must NOT throw URIError and must show error toast
{
  const h = createDomHarness({
    isDesktop: false,
    pathname: '/s/%E0%A4%A',
  });
  await sleep(40);
  if (!h.toastLog.some((t) => t.tone === 'error' && !t.text.includes('URI malformed'))) {
    throw new Error(`Malformed /s/ URL should display localized invalid-room error instead of crashing bootstrap, got ${JSON.stringify(h.toastLog)}`);
  }
}

// Test E: Clipboard write failure must be caught cleanly with error toast (0 unhandled rejections)
{
  const h = createDomHarness({
    isDesktop: true,
    onRpc: (req) => {
      if (req.method === 'app.getEnv') {
        return {
          theme: 'light',
          ipcToken: 'tok123',
          tabs: [{ tabId: 1, title: 'Shared.xlsx', formatBadge: 'XLSX', dirty: false }],
          activeTabId: 1,
          recoverableSessions: [],
          recoverableLanSessions: [],
          lanStatus: { active: true, primaryHttpUrl: 'http://127.0.0.1:5000/s/r', pin: '654321', activePeers: 1 },
        };
      }
      return {};
    },
  });
  await sleep(30);
  h.toastLog.length = 0;
  h.elements.get('btn-copy-lan-url').click();
  await sleep(30);
  if (unhandledCount > 0) {
    throw new Error(`Clipboard write failure caused ${unhandledCount} unhandled promise rejection(s)!`);
  }
  if (!h.toastLog.some((t) => t.tone === 'error')) {
    throw new Error(`Expected error toast when clipboard copy fails, got ${JSON.stringify(h.toastLog)}`);
  }
}

// Test F: Repeated background autosave failures must surface an error toast instead of swallowing silently
{
  const h = createDomHarness({
    isDesktop: true,
    onRpc: (req) => {
      if (req.method === 'app.getEnv') {
        return {
          theme: 'light',
          ipcToken: 'tok123',
          tabs: [{ tabId: 1, title: 'Work.xlsx', formatBadge: 'XLSX', dirty: false }],
          activeTabId: 1,
          recoverableSessions: [],
          recoverableLanSessions: [],
          lanStatus: { active: false },
        };
      }
      return {};
    },
    onSaveXlsx: async () => {
      throw new Error('Disk full');
    },
  });
  await sleep(30);
  h.toastLog.length = 0;
  h.setContentVer(2);
  h.rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
  await sleep(45);
  h.setContentVer(3);
  h.rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
  await sleep(45);
  if (!h.toastLog.some((t) => t.tone === 'error' && t.text.includes('autosave'))) {
    throw new Error(`Expected autosave failure error toast after 2 consecutive failures, got ${JSON.stringify(h.toastLog)}`);
  }
}

console.log('DESKTOP_BRIDGE_HARDENING_OK');
"#;

    let out = Command::new("node")
        .args(["--input-type=module", "-e", harness])
        .arg(&js_path)
        .output()
        .expect("spawn node for desktop bridge hardening test");
    assert!(
        out.status.success(),
        "desktop bridge hardening harness failed:\nstdout:\n{}\nstderr:\n{}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(String::from_utf8_lossy(&out.stdout).contains("DESKTOP_BRIDGE_HARDENING_OK"));
}
