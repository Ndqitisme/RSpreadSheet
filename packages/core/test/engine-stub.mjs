import { encodeRsf1Frame } from '../dist/index.js';

/**
 * Minimal `WorkbookEngine` for tests about how `WasmBackendAdapter` loads and calls the engine.
 * Workbook behaviour is tested against the real module in `packages/wasm/test`.
 */
export class EngineStub {
  static memory = new WebAssembly.Memory({ initial: 2 });
  static created = 0;

  calls = [];
  freed = false;

  constructor(localeId) {
    EngineStub.created++;
    this.tag = `ctor:${localeId}`;
  }

  static load_bytes(bytes) {
    const engine = new EngineStub('vi-VN');
    engine.tag = `loaded:${bytes.byteLength}`;
    return engine;
  }

  active_sheet() {
    return 0;
  }
  set_active_sheet() {}
  paste_cells(...args) {
    this.calls.push(['paste_cells', ...args]);
    return new Uint32Array(4);
  }

  sheet_ids() {
    return new Uint16Array([0]);
  }
  sheet_names() {
    return ['Sheet1'];
  }
  sheet_tab_colors() {
    return new Uint32Array(1);
  }
  sheet_hidden_flags() {
    return new Uint8Array(1);
  }
  used_bounds() {
    return new Uint32Array(0);
  }
  save_xlsx() {
    return new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
  }
  render_buffer_ptr() {
    return 1024;
  }
  cell_snapshot(sheet, row, col) {
    this.calls.push(['cell_snapshot', sheet, row, col]);
    return JSON.stringify({
      row,
      col,
      displayText: `v:${sheet}:${row}:${col}:${this.calls.length}`,
      editText: '',
      valueKind: 'text',
      rawValue: 'ok',
      style: {},
    });
  }
  undo(nowMs) {
    this.calls.push(['undo', nowMs]);
    return true;
  }
  redo(nowMs) {
    this.calls.push(['redo', nowMs]);
    return true;
  }
  /** Grows the memory while drawing, as the real engine may. */
  render_viewport() {
    EngineStub.memory.grow(1);
    const frame = encodeRsf1Frame({
      cells: [
        { xPx: 44, yPx: 28, wPx: 120, hPx: 30, bgArgb: 0xffffffff, fgArgb: 0xff22252a, text: this.tag },
      ],
    });
    new Uint8Array(EngineStub.memory.buffer).set(frame, 1024);
    return frame.byteLength;
  }
  free() {
    this.freed = true;
  }
}

for (const name of [
  'set_locale', 'recalculate', 'set_theme_tokens', 'set_table_mode', 'set_cell_coord_tags',
  'set_selection', 'set_peers', 'set_find_matches', 'register_function',
  'ensure_grid', 'begin_edit_group', 'end_edit_group',
  'set_cell_input', 'apply_batch_tsv', 'apply_styles', 'merge', 'unmerge',
]) {
  EngineStub.prototype[name] = function (...args) {
    this.calls.push([name, ...args]);
  };
}
