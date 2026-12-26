import * as core from '@rspreadsheet/core';
import { PluginRegistry } from '@rspreadsheet/plugin-sdk';

/** What the tests drive. A grid is created exactly as the README tells integrators to. */
window.rs = {
  core,
  PluginRegistry,
  async add({ parent = document.body, style = 'display:block;width:1000px;height:560px', ...attrs } = {}) {
    core.defineSpreadsheetElement();
    const el = parent.ownerDocument.createElement('r-spreadsheet');
    for (const [name, value] of Object.entries(attrs)) el.setAttribute(name, value);
    el.style.cssText = style;
    const backend = new core.WasmBackendAdapter({ localeId: attrs.locale ?? 'vi-VN' });
    await backend.init();
    el.backend = backend;
    parent.append(el);
    window.el = el;
    window.book = backend;
    return el;
  },
};
window.ready = true;
