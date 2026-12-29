import test from 'node:test';
import assert from 'node:assert/strict';

import initWasm, {
  MAX_WASM_INPUT_BYTES,
  SUPPORTED_EXCEL_FUNCTION_COUNT,
  WasmEngineError,
  WorkbookEngine,
  getWasmMemory,
  loadWasmModule,
  memory as liveExportedMemory,
} from '../dist/index.js';
import * as wasmModNamespace from '../dist/index.js';

import {
  OLE2_XLS_MAGIC,
  RSF1_MAGIC,
  Rsf1OverlayKind,
  WasmBackendAdapter,
  decodeRsf1Frame,
} from '../../core/dist/index.js';

test('1. Pre-init guard, error recovery on invalid WASM bytes, and concurrent singleton init', async () => {
  // Before initWasm(), constructing WorkbookEngine or reading memory throws actionable WasmEngineError
  assert.throws(
    () => new WorkbookEngine('vi-VN'),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_NOT_INITIALIZED',
  );
  assert.throws(
    () => getWasmMemory(),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_NOT_INITIALIZED',
  );

  // Failed initialization attempt resets singleton promise and allows subsequent retry
  await assert.rejects(
    () => initWasm(new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0xff])),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_LOAD_FAILED',
  );

  // Concurrent calls share a single initialization promise and populate live module `memory`
  const [b1, b2, b3] = await Promise.all([initWasm(), initWasm(), loadWasmModule()]);
  assert.equal(b1, b2);
  assert.equal(b2, b3);
  assert.ok(b1.memory instanceof WebAssembly.Memory);
  assert.equal(getWasmMemory(), b1.memory);
  assert.equal(liveExportedMemory, b1.memory);

  // WinForms `host-bridge.js` drop-in contract verification:
  // `const initOut = await wasmMod.default(); const memory = wasmMod?.memory ?? initOut?.memory;`
  const initOut = await wasmModNamespace.default();
  const hostMemory = wasmModNamespace.memory ?? initOut.memory;
  assert.ok(hostMemory instanceof WebAssembly.Memory);
  assert.equal(wasmModNamespace.WorkbookEngine, WorkbookEngine);

  assert.equal(WorkbookEngine.supported_function_count(), 506);
  assert.equal(SUPPORTED_EXCEL_FUNCTION_COUNT, 506);
  assert.equal(MAX_WASM_INPUT_BYTES, 128 * 1024 * 1024);
});

test('2. Vietnamese vi-VN NumberCulture, leading zeros, and 506 Excel 365 formulas in real WASM', async () => {
  await initWasm();
  const engine = new WorkbookEngine('vi-VN');
  try {
    assert.equal(engine.sheet_count(), 1);
    assert.equal(engine.sheet_name(0), 'Trang tính 1');
    assert.equal(engine.sheet_name(99), '');
    assert.equal(engine.sheet_name(-1), '');
    assert.equal(engine.sheet_name(65536), '');
    assert.equal(engine.sheet_name(Number.NaN), '');

    // Pinned vi-VN number "1.234,5" -> 1234.5, percentage, and leading-zero phone string
    engine.set_cell_input(0, 0, 0, '1.234,5', 1000);
    engine.set_cell_input(0, 1, 0, '12,5%', 1001);
    engine.set_cell_input(0, 2, 0, '0518431563', 1002);
    engine.set_cell_input(0, 3, 0, '=A1 * 2', 1003);

    assert.equal(engine.get_cell_display(0, 0, 0), '1234,5');
    assert.equal(engine.get_cell_display(0, 1, 0), '12,50%');
    assert.equal(engine.get_cell_display(0, 2, 0), '0518431563');
    assert.equal(engine.get_cell_display(0, 3, 0), '2469');

    // Populate table at C1:E6 for Excel 365 dynamic array & lambda formulas
    const tsv = [
      'Mã\tNhóm\tDoanh thu',
      'SP01\tĐiện tử\t100',
      'SP02\tGia dụng\t250',
      'SP03\tĐiện tử\t300',
      'SP04\tGia dụng\t150',
      'SP05\tĐiện tử\t200',
    ].join('\r\n');
    engine.apply_batch_tsv(0, 0, 2, tsv, 1010);

    // XLOOKUP (vi-VN ';' separator)
    engine.set_cell_input(0, 0, 6, '=XLOOKUP("SP02"; C2:C6; E2:E6)', 1011);
    assert.equal(engine.get_cell_display(0, 0, 6), '250');

    // FILTER -> G3:G5 (100, 300, 200)
    engine.set_cell_input(0, 2, 6, '=FILTER(E2:E6, D2:D6="Điện tử")', 1012);
    assert.equal(engine.get_cell_display(0, 2, 6), '100');
    assert.equal(engine.get_cell_display(0, 3, 6), '300');
    assert.equal(engine.get_cell_display(0, 4, 6), '200');

    // SORT referencing spill range G3# -> H3:H5 (100, 200, 300)
    engine.set_cell_input(0, 2, 7, '=SORT(G3#)', 1013);
    assert.equal(engine.get_cell_display(0, 2, 7), '100');
    assert.equal(engine.get_cell_display(0, 3, 7), '200');
    assert.equal(engine.get_cell_display(0, 4, 7), '300');

    // UNIQUE -> I3:I4
    engine.set_cell_input(0, 2, 8, '=UNIQUE(D2:D6)', 1014);
    assert.equal(engine.get_cell_display(0, 2, 8), 'Điện tử');
    assert.equal(engine.get_cell_display(0, 3, 8), 'Gia dụng');

    // LET + LAMBDA
    engine.set_cell_input(0, 0, 9, '=LET(thue, LAMBDA(v, v * 1.08), thue(SUM(E2:E6)))', 1015);
    assert.equal(engine.get_cell_display(0, 0, 9), '1080');

    // GROUPBY -> K2:L4 (Gia dụng = 400, Điện tử = 600, Total = 1000)
    engine.set_cell_input(0, 1, 10, '=GROUPBY(D2:D6, E2:E6, SUM)', 1016);
    assert.equal(engine.get_cell_display(0, 1, 10), 'Gia dụng');
    assert.equal(engine.get_cell_display(0, 1, 11), '400');
    assert.equal(engine.get_cell_display(0, 2, 10), 'Điện tử');
    assert.equal(engine.get_cell_display(0, 2, 11), '600');

    // REGEXREPLACE
    engine.set_cell_input(0, 7, 2, 'HD-2026-0099', 1017);
    engine.set_cell_input(0, 7, 3, '=REGEXREPLACE(C8, "^HD-(\\d{4})-", "VAT/$1/")', 1018);
    assert.equal(engine.get_cell_display(0, 7, 3), 'VAT/2026/0099');

    // #SPILL! obstruction when writing into ghost cell G4 (row 3, col 6) and recovery on undo
    engine.set_cell_input(0, 3, 6, 'Chặn vùng tràn', 1019);
    assert.equal(engine.get_cell_display(0, 2, 6), '#SPILL!');
    assert.equal(engine.undo(1020), true);
    assert.equal(engine.get_cell_display(0, 2, 6), '100');
    assert.equal(engine.get_cell_display(0, 3, 6), '300');
  } finally {
    engine.free();
    // Idempotent second free() must not trap
    engine.free();
    assert.throws(
      () => engine.sheet_count(),
      (err) => err instanceof WasmEngineError && err.code === 'WASM_ENGINE_FREED',
    );
  }
});

test('3. Zero-copy RSF1 render_viewport decoded by @rspreadsheet/core decodeRsf1Frame + Dark Mode WCAG', async () => {
  const { memory } = await initWasm();
  const engine = new WorkbookEngine('vi-VN');
  try {
    const vnLabel = 'Báo cáo Tài chính Quý 4 — ệộữẳ';
    engine.set_cell_input(0, 0, 0, vnLabel, 1000);
    engine.set_cell_input(0, 0, 1, '=SEQUENCE(3, 1, 100, 50)', 1001);

    // Light Mode zero-copy RSF1 frame
    const lenLight = engine.render_viewport(0, 0, 0, 960, 540, 1);
    const ptrLight = engine.render_buffer_ptr() >>> 0;
    assert.ok(lenLight > 32);
    assert.ok(ptrLight > 0);

    const viewLight = decodeRsf1Frame(new Uint8Array(memory.buffer, ptrLight, lenLight), {
      strictFlags: true,
      eagerValidate: true,
    });
    assert.equal(viewLight.header.magic, RSF1_MAGIC);
    assert.equal(viewLight.header.darkMode, false);
    assert.ok(viewLight.header.cellCount >= 10);

    let foundLightCell = null;
    let foundSpillGhost = false;
    for (let i = 0; i < viewLight.header.cellCount; i++) {
      const c = viewLight.getCell(i);
      if (c.text === vnLabel) {
        foundLightCell = { ...c };
      }
      if (c.text === '150' && c.spillGhost) {
        foundSpillGhost = true;
      }
    }
    assert.ok(foundLightCell, 'Vietnamese cell found in zero-copy RSF1 frame');
    assert.ok(foundSpillGhost, 'Spill ghost flag decoded in zero-copy RSF1 frame');

    let hasSpillOverlay = false;
    for (let i = 0; i < viewLight.header.overlayCount; i++) {
      const ov = viewLight.getOverlay(i);
      if (ov.kind === Rsf1OverlayKind.SpillBorder) {
        hasSpillOverlay = true;
      }
    }
    assert.ok(hasSpillOverlay, 'SpillBorder overlay emitted in RSF1 frame');

    // Switch to Warm Stone Dark Mode (#2B2724 surface, #EDE9E4 text, #3B362F gridline)
    engine.set_theme_tokens(true, 0xff2b2724, 0xffede9e4, 0xff3b362f);
    const lenDark = engine.render_viewport(0, 0, 0, 960, 540, 1);
    const ptrDark = engine.render_buffer_ptr() >>> 0;
    const viewDark = decodeRsf1Frame(new Uint8Array(memory.buffer, ptrDark, lenDark), {
      strictFlags: true,
      eagerValidate: true,
    });
    assert.equal(viewDark.header.darkMode, true);

    let foundDarkCell = null;
    for (let i = 0; i < viewDark.header.cellCount; i++) {
      const c = viewDark.getCell(i);
      if (c.text === vnLabel) {
        foundDarkCell = { ...c };
        break;
      }
    }
    assert.ok(foundDarkCell);
    assert.equal(foundDarkCell.fgArgb >>> 0, 0xffede9e4);
    assert.notEqual(foundDarkCell.fgArgb >>> 0, foundLightCell.fgArgb >>> 0);
  } finally {
    engine.free();
  }
});

test('4. XLSX & CSV UTF-8 BOM round-trip, Undo/Redo, insert/delete rows, and 2-engine CRDT convergence', async () => {
  await initWasm();
  const peerA = new WorkbookEngine('vi-VN');
  const peerB = new WorkbookEngine('vi-VN');

  try {
    // 1. CRDT convergence across two independent WASM WorkbookEngine replicas
    peerA.set_cell_input(0, 0, 0, '1.500,5', 2000);
    peerA.set_cell_input(0, 2, 0, '=A1 + A2', 2001);
    peerB.set_cell_input(0, 1, 0, '499,5', 2002);

    const svA = peerA.collab_state_vector();
    const svB = peerB.collab_state_vector();
    const deltaA = peerA.collab_export_delta(svB);
    const deltaB = peerB.collab_export_delta(svA);

    assert.ok(peerB.collab_import_delta(deltaA, 2003) > 0);
    assert.ok(peerA.collab_import_delta(deltaB, 2003) > 0);
    // Idempotent duplicate delta import returns 0
    assert.equal(peerB.collab_import_delta(deltaA, 2004), 0);

    assert.equal(peerA.get_cell_display(0, 2, 0), '2000');
    assert.equal(peerB.get_cell_display(0, 2, 0), '2000');
    assert.equal(peerB.get_cell_formula(0, 2, 0), '=A1+A2');

    // 2. Insert/Delete rows + Undo/Redo on peerA
    peerA.insert_rows(0, 1, 2, 2010);
    // Formula shifted from row 2 (A3) to row 4 (A5)
    assert.equal(peerA.get_cell_display(0, 4, 0), '2000');
    peerA.delete_rows(0, 1, 1, 2011);
    assert.equal(peerA.get_cell_display(0, 3, 0), '2000');

    peerA.set_cell_input(0, 3, 0, '9999', 2012);
    assert.equal(peerA.get_cell_display(0, 3, 0), '9999');
    assert.equal(peerA.undo(2013), true);
    assert.equal(peerA.get_cell_display(0, 3, 0), '2000');
    assert.equal(peerA.redo(2014), true);
    assert.equal(peerA.get_cell_display(0, 3, 0), '9999');
    assert.equal(peerA.undo(2015), true);

    // 3. save_xlsx() -> WorkbookEngine.load_bytes(..., true) round-trip + leading zeros + dynamic array
    peerA.set_cell_input(0, 0, 1, '0518431563', 2016);
    peerA.set_cell_input(0, 0, 2, '=SEQUENCE(2, 1, 7, 7)', 2017);
    const xlsxBytes = peerA.save_xlsx();
    assert.equal(xlsxBytes[0], 0x50); // 'P'
    assert.equal(xlsxBytes[1], 0x4b); // 'K'

    const reloaded = WorkbookEngine.load_bytes(xlsxBytes, true);
    try {
      assert.equal(reloaded.get_cell_display(0, 3, 0), '2000');
      assert.equal(reloaded.get_cell_display(0, 0, 1), '0518431563');
      assert.equal(reloaded.get_cell_display(0, 0, 2), '7');
      assert.equal(reloaded.get_cell_display(0, 1, 2), '14');

      // 4. save_csv() with UTF-8 BOM
      const csvBytes = reloaded.save_csv(0, 0x2c, true);
      assert.equal(csvBytes[0], 0xef);
      assert.equal(csvBytes[1], 0xbb);
      assert.equal(csvBytes[2], 0xbf);

      const fromCsv = WorkbookEngine.load_bytes(csvBytes, false);
      try {
        assert.equal(fromCsv.get_cell_display(0, 0, 1), '0518431563');
        assert.equal(fromCsv.get_cell_display(0, 3, 0), '2000');
      } finally {
        fromCsv.free();
      }
    } finally {
      reloaded.free();
    }

    // 5. Reject legacy OLE2 .xls magic with WASM_LEGACY_XLS
    const fakeOle2 = new Uint8Array(64);
    fakeOle2.set(OLE2_XLS_MAGIC, 0);
    assert.throws(
      () => WorkbookEngine.load_bytes(fakeOle2, false),
      (err) => err instanceof WasmEngineError && err.code === 'WASM_LEGACY_XLS',
    );
  } finally {
    peerA.free();
    peerB.free();
  }
});

test('5. End-to-end WasmBackendAdapter (@rspreadsheet/core) integration with @rspreadsheet/wasm', async () => {
  let xlsIntercepted = false;
  const adapter = new WasmBackendAdapter({
    localeId: 'vi-VN',
    wasmModule: loadWasmModule,
    xlsLazyLoader: async () => {
      xlsIntercepted = true;
      return {
        kind: 'sheets-tsv',
        sheets: [{ name: 'Nhập từ XLS', tsv: 'Mã\tGiá\r\n0908123456\t2500\r\n' }],
      };
    },
  });

  try {
    await adapter.init();
    assert.ok(adapter.wasmEngine instanceof WorkbookEngine);

    adapter.setCellInput(0, 0, 0, '1.200,5', 3000);
    adapter.setCellInput(0, 1, 0, '799,5', 3001);
    adapter.setCellInput(0, 2, 0, '=SUM(A1:A2)', 3002);

    // Render frame through WasmBackendAdapter -> zero-copy WASM linear memory -> decodeRsf1Frame
    const frameBytes = adapter.renderViewportFrame(0, 0, 0, 800, 400, 1);
    const frame = decodeRsf1Frame(frameBytes, { strictFlags: true, eagerValidate: true });
    assert.equal(frame.header.magic, RSF1_MAGIC);

    const cellTexts = [];
    for (let i = 0; i < frame.header.cellCount; i++) {
      const text = frame.getCell(i).text;
      if (text) cellTexts.push(text);
    }
    assert.ok(cellTexts.includes('2000'), `Expected calculated 2000 in RSF1 cells: ${cellTexts.join(', ')}`);

    // Save .xlsx through WasmBackendAdapter and reload into a second WasmBackendAdapter
    const savedXlsx = await adapter.saveXlsx();
    const adapter2 = new WasmBackendAdapter({
      localeId: 'vi-VN',
      wasmModule: loadWasmModule,
    });
    try {
      await adapter2.loadBytes(savedXlsx, true);
      const frame2 = decodeRsf1Frame(adapter2.renderViewportFrame(0, 0, 0, 800, 400, 1), {
        strictFlags: true,
        eagerValidate: true,
      });
      let saw2000 = false;
      for (let i = 0; i < frame2.header.cellCount; i++) {
        if (frame2.getCell(i).text === '2000') {
          saw2000 = true;
          break;
        }
      }
      assert.ok(saw2000, 'Reloaded WasmBackendAdapter rendered saved WASM .xlsx formula result');
    } finally {
      adapter2.dispose();
    }

    // Verify OLE2 .xls buffer transparently routes through xlsLazyLoader without bloating core WASM
    const ole2Payload = new Uint8Array(64);
    ole2Payload.set(OLE2_XLS_MAGIC, 0);
    await adapter.loadBytes(ole2Payload, false);
    assert.equal(xlsIntercepted, true);
    assert.equal(adapter.listSheets()[0]?.name, 'Nhập từ XLS');
  } finally {
    adapter.dispose();
  }
});

test('6. Adversarial WASM inputs: empty buffer, non-Uint8Array, cycles, cross-sheet delete, and NaN viewport', async () => {
  const { memory } = await initWasm();

  assert.throws(
    () => WorkbookEngine.load_bytes(new Uint8Array(0), false),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_EMPTY_INPUT',
  );
  assert.throws(
    // @ts-expect-error deliberate runtime type check
    () => WorkbookEngine.load_bytes('not-bytes', false),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_INVALID_INPUT',
  );

  const engine = new WorkbookEngine('vi-VN');
  try {
    // Circular reference -> #CALC! -> break cycle recovers
    engine.set_cell_input(0, 0, 0, '=B1 + 1', 100);
    engine.set_cell_input(0, 0, 1, '=A1 + 1', 101);
    assert.equal(engine.get_cell_display(0, 0, 0), '#CALC!');
    engine.set_cell_input(0, 0, 1, '99', 102);
    assert.equal(engine.get_cell_display(0, 0, 0), '100');

    // NaN / negative / out-of-range sheet render_viewport produces valid RSF1 header without trapping
    const len = engine.render_viewport(99, Number.NaN, -100, 0, -50, Number.NaN);
    assert.ok(len >= 32);
    const frame = decodeRsf1Frame(new Uint8Array(memory.buffer, engine.render_buffer_ptr() >>> 0, len));
    assert.equal(frame.header.magic, RSF1_MAGIC);
  } finally {
    engine.free();
  }
});

test('7. Regression L1..L5: CRDT formula + row insert/delete convergence, delete_rows/cols + undo, spill undo, and 128 MiB pre-FFI memory guard', async () => {
  await initWasm();

  // --- L1 (1): Concurrent Peer1 formula + Peer2 insert_rows(0, 2, 2) converges 100% to =SUM(A2:A7) => 197 ---
  const peer1 = new WorkbookEngine('vi-VN');
  const peer2 = new WorkbookEngine('vi-VN');
  try {
    peer1.apply_batch_tsv(0, 1, 0, '10\r\n20\r\n30\r\n40\r\n', 1000);
    peer2.collab_import_delta(peer1.collab_export_delta(peer2.collab_state_vector()), 1001);

    peer1.set_cell_input(0, 0, 1, '=SUM(A2:A5)', 2000);
    peer1.set_cell_input(0, 1, 0, '100', 2001);

    peer2.insert_rows(0, 2, 2, 2002);
    peer2.set_cell_input(0, 2, 0, '7', 2003);

    const sv1 = peer1.collab_state_vector();
    const sv2 = peer2.collab_state_vector();
    const d12 = peer1.collab_export_delta(sv2);
    const d21 = peer2.collab_export_delta(sv1);

    peer2.collab_import_delta(d12, 2010);
    peer1.collab_import_delta(d21, 2010);

    assert.equal(peer1.get_cell_formula(0, 0, 1), '=SUM(A2:A7)');
    assert.equal(peer2.get_cell_formula(0, 0, 1), '=SUM(A2:A7)');
    assert.equal(peer1.get_cell_display(0, 0, 1), '197');
    assert.equal(peer2.get_cell_display(0, 0, 1), '197');
  } finally {
    peer1.free();
    peer2.free();
  }

  // --- L1 (2): Sequential PeerA formula -> insert_rows(0, 2, 1) -> A3=5 -> 1 delta packet to PeerB => 105 ---
  const peerA = new WorkbookEngine('vi-VN');
  const peerB = new WorkbookEngine('vi-VN');
  try {
    peerA.apply_batch_tsv(0, 1, 0, '10\r\n20\r\n30\r\n40\r\n', 3000);
    peerB.collab_import_delta(peerA.collab_export_delta(peerB.collab_state_vector()), 3001);

    const svBefore = peerB.collab_state_vector();
    peerA.set_cell_input(0, 0, 1, '=SUM(A2:A5)', 3010);
    peerA.insert_rows(0, 2, 1, 3011);
    peerA.set_cell_input(0, 2, 0, '5', 3012);

    peerB.collab_import_delta(peerA.collab_export_delta(svBefore), 3020);
    assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A2:A6)');
    assert.equal(peerB.get_cell_formula(0, 0, 1), '=SUM(A2:A6)');
    assert.equal(peerA.get_cell_display(0, 0, 1), '105');
    assert.equal(peerB.get_cell_display(0, 0, 1), '105');
  } finally {
    peerA.free();
    peerB.free();
  }

  // --- L2 & L3: delete_rows / delete_cols + undo() restores shrunk & #REF! ranges; spill undo stays clean ---
  const eng = new WorkbookEngine('vi-VN');
  try {
    eng.apply_batch_tsv(0, 1, 0, '10\r\n20\r\n30\r\n40\r\n', 4000);
    eng.set_cell_input(0, 0, 1, '=SUM(A2:A5)', 4001);
    assert.equal(eng.get_cell_display(0, 0, 1), '100');

    // Boundary row delete + undo
    eng.delete_rows(0, 4, 1, 4002);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A2:A4)');
    assert.equal(eng.get_cell_display(0, 0, 1), '60');
    assert.equal(eng.undo(4003), true);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A2:A5)');
    assert.equal(eng.get_cell_display(0, 0, 1), '100');

    // Full range delete (#REF!) + undo
    eng.delete_rows(0, 1, 4, 4004);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
    assert.equal(eng.get_cell_display(0, 0, 1), '#REF!');
    assert.equal(eng.undo(4005), true);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A2:A5)');
    assert.equal(eng.get_cell_display(0, 0, 1), '100');

    // Column boundary delete + undo
    eng.apply_batch_tsv(0, 6, 1, '10\t20\t30\t40\r\n', 4010);
    eng.set_cell_input(0, 7, 0, '=SUM(B7:E7)', 4011);
    assert.equal(eng.get_cell_display(0, 7, 0), '100');
    eng.delete_cols(0, 4, 1, 4012);
    assert.equal(eng.get_cell_formula(0, 7, 0), '=SUM(B7:D7)');
    assert.equal(eng.get_cell_display(0, 7, 0), '60');
    assert.equal(eng.undo(4013), true);
    assert.equal(eng.get_cell_formula(0, 7, 0), '=SUM(B7:E7)');
    assert.equal(eng.get_cell_display(0, 7, 0), '100');

    // Dynamic array spill + unrelated edit + undo/redo (L3)
    eng.set_cell_input(0, 10, 1, '=SEQUENCE(3, 1, 10, 10)', 4020);
    eng.set_cell_input(0, 10, 0, '99', 4021);
    assert.equal(eng.undo(4022), true);
    assert.equal(eng.get_cell_display(0, 10, 0), '');
    assert.equal(eng.get_cell_display(0, 10, 1), '10');
    assert.equal(eng.get_cell_display(0, 11, 1), '20');
    assert.equal(eng.get_cell_display(0, 12, 1), '30');

    // --- L4: > 128 MiB payload rejected in JS BEFORE WASM FFI allocation (0 byte memory.grow!) ---
    const memBefore = getWasmMemory().buffer.byteLength;
    const oversized = new Uint8Array(MAX_WASM_INPUT_BYTES + 1);
    assert.throws(
      () => WorkbookEngine.load_bytes(oversized, false),
      (err) => err instanceof WasmEngineError && err.code === 'WASM_INPUT_TOO_LARGE',
    );
    assert.throws(
      () => eng.collab_import_delta(oversized, 5000),
      (err) => err instanceof WasmEngineError && err.code === 'WASM_INPUT_TOO_LARGE',
    );
    assert.throws(
      () => eng.collab_export_delta(oversized),
      (err) => err instanceof WasmEngineError && err.code === 'WASM_INPUT_TOO_LARGE',
    );
    assert.equal(
      getWasmMemory().buffer.byteLength,
      memBefore,
      'WASM linear memory must not grow when oversized >128 MiB buffers are rejected pre-FFI',
    );

    // --- L5: sheet_name always returns string ('' when out of bounds) ---
    assert.equal(typeof eng.sheet_name(0), 'string');
    assert.equal(eng.sheet_name(999), '');
  } finally {
    eng.free();
  }
});

function encodeVarU32(val) {
  const out = [];
  let v = val >>> 0;
  while (v >= 0x80) {
    out.push((v & 0x7f) | 0x80);
    v >>>= 7;
  }
  out.push(v);
  return new Uint8Array(out);
}

function buildMaliciousFormulaRsopDelta(maliciousFormulaStr, nowMs) {
  const donor = new WorkbookEngine('vi-VN');
  try {
    const sv0 = donor.collab_state_vector();
    donor.set_cell_input(0, 0, 0, '=1', nowMs);
    const template = donor.collab_export_delta(sv0);

    // Locate `\x1fRSF1:` inside the 1-op SetCellContent RSOP v1 packet
    const marker = new TextEncoder().encode('\x1fRSF1:');
    let markerIdx = -1;
    for (let i = 0; i <= template.length - marker.length; i++) {
      let ok = true;
      for (let j = 0; j < marker.length; j++) {
        if (template[i + j] !== marker[j]) {
          ok = false;
          break;
        }
      }
      if (ok) {
        markerIdx = i;
        break;
      }
    }
    assert.ok(markerIdx > 1, 'Located CRDT formula payload inside RSOP v1 template');
    const origFormulaLen = template.length - markerIdx;
    assert.equal(template[markerIdx - 1], origFormulaLen);

    const prefix = template.subarray(0, markerIdx - 1);
    const payloadBytes = new TextEncoder().encode(maliciousFormulaStr);
    const lenVarint = encodeVarU32(payloadBytes.length);

    const crafted = new Uint8Array(prefix.length + lenVarint.length + payloadBytes.length);
    crafted.set(prefix, 0);
    crafted.set(lenVarint, prefix.length);
    crafted.set(payloadBytes, prefix.length + lenVarint.length);
    return crafted;
  } finally {
    donor.free();
  }
}

test('8. Regression R2-L1 & R2-L2: adversarial CRDT formula DoS/trap payloads and PendingTail row>=100 / col>=26 upgrade + delete/undo + 2-peer CRDT', async () => {
  await initWasm();

  // --- R2-L1: Adversarial CRDT `\x1fRSF1:` payloads via real WASM `collab_import_delta` ---
  const victim = new WorkbookEngine('vi-VN');
  try {
    victim.set_cell_input(0, 0, 1, '=25 + 75', 100);
    assert.equal(victim.get_cell_display(0, 0, 1), '100');

    const memBefore = getWasmMemory().buffer.byteLength;

    const payloads = [
      // (1) 58 B RSOP v1 `isize::MAX` overflow trap vector on wasm32
      '\x1fRSF1:A400000000,0;',
      // (2) 58 B RSOP v1 3.85 GiB OOM amplification vector
      '\x1fRSF1:A150000000,0;',
      // (2b) Zero-row array literal variant
      '\x1fRSF1:A0,400000000;',
      // (3) ~60 KB RSOP v1 quadratic O(K * arity) Named call stack amplification vector
      '\x1fRSF1:' + 'F1:X20000;'.repeat(4000) + 'E'.repeat(20000),
      // (4) ~60 KB RSOP v1 quadratic O(K * arity) Callee call stack amplification vector
      '\x1fRSF1:' + 'L20000;'.repeat(4000) + 'E'.repeat(20001),
    ];

    for (let i = 0; i < payloads.length; i++) {
      const ts = 5000 + i * 10;
      const delta = buildMaliciousFormulaRsopDelta(payloads[i], ts);
      if (i < 2) {
        assert.ok(delta.byteLength <= 64, `Expected compact ~58 B RSOP delta, got ${delta.byteLength} B`);
      }
      const applied = victim.collab_import_delta(delta, ts + 1);
      assert.equal(applied, 1, `RSOP op #${i + 1} must be applied and safely decoded without trap`);
      assert.equal(victim.get_cell_formula(0, 0, 0), undefined);
    }

    const memAfter = getWasmMemory().buffer.byteLength;
    const growthBytes = memAfter - memBefore;
    assert.ok(
      growthBytes <= 4 * 1024 * 1024,
      `WASM memory growth must remain tiny (<= 4 MiB), got ${growthBytes} B`,
    );

    // Engine borrow state and calc DAG remain 100% healthy after all adversarial deltas
    assert.equal(victim.get_cell_display(0, 0, 1), '100');
    victim.set_cell_input(0, 0, 0, '=B1 * 4', 6000);
    assert.equal(victim.get_cell_display(0, 0, 0), '400');
  } finally {
    victim.free();
  }

  // --- R2-L2 (1): Exact #195 scenario: B1 = "=SUM(A120:A125)" FIRST -> A120..A125=10..60, A126=999 ---
  const eng = new WorkbookEngine('vi-VN');
  try {
    eng.set_cell_input(0, 0, 1, '=SUM(A120:A125)', 1000);
    eng.apply_batch_tsv(0, 119, 0, '10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n', 1001);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A120:A125)');
    assert.equal(eng.get_cell_display(0, 0, 1), '210');

    // delete_rows(0, 124, 1) -> =SUM(A120:A124) => 150 (never swallows A126 = 999) + undo() => 210
    eng.delete_rows(0, 124, 1, 1002);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A120:A124)');
    assert.equal(eng.get_cell_display(0, 0, 1), '150');
    assert.equal(eng.undo(1003), true);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A120:A125)');
    assert.equal(eng.get_cell_display(0, 0, 1), '210');

    // delete_rows(0, 119, 6) -> =SUM(#REF!) => #REF! + undo() => 210
    eng.delete_rows(0, 119, 6, 1004);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
    assert.equal(eng.get_cell_display(0, 0, 1), '#REF!');
    assert.equal(eng.undo(1005), true);
    assert.equal(eng.get_cell_formula(0, 0, 1), '=SUM(A120:A125)');
    assert.equal(eng.get_cell_display(0, 0, 1), '210');
  } finally {
    eng.free();
  }

  // --- R2-L2 (2): Column >= 26 (=SUM(AD1:AG1)) + delete_cols + undo() ---
  const engCols = new WorkbookEngine('vi-VN');
  try {
    engCols.set_cell_input(0, 1, 0, '=SUM(AD1:AG1)', 2000);
    engCols.apply_batch_tsv(0, 0, 29, '10\t20\t30\t40\t999\r\n', 2001);
    assert.equal(engCols.get_cell_formula(0, 1, 0), '=SUM(AD1:AG1)');
    assert.equal(engCols.get_cell_display(0, 1, 0), '100');

    engCols.delete_cols(0, 32, 1, 2002);
    assert.equal(engCols.get_cell_formula(0, 1, 0), '=SUM(AD1:AF1)');
    assert.equal(engCols.get_cell_display(0, 1, 0), '60');
    assert.equal(engCols.undo(2003), true);
    assert.equal(engCols.get_cell_formula(0, 1, 0), '=SUM(AD1:AG1)');
    assert.equal(engCols.get_cell_display(0, 1, 0), '100');

    engCols.delete_cols(0, 29, 4, 2004);
    assert.equal(engCols.get_cell_formula(0, 1, 0), '=SUM(#REF!)');
    assert.equal(engCols.get_cell_display(0, 1, 0), '#REF!');
    assert.equal(engCols.undo(2005), true);
    assert.equal(engCols.get_cell_formula(0, 1, 0), '=SUM(AD1:AG1)');
    assert.equal(engCols.get_cell_display(0, 1, 0), '100');
  } finally {
    engCols.free();
  }

  // --- R2-L2 (3): 2-peer CRDT concurrent tail rows >= 100 & cols >= 26 + mid-insert + delete + undo ---
  const p1 = new WorkbookEngine('vi-VN');
  const p2 = new WorkbookEngine('vi-VN');
  try {
    p1.set_cell_input(0, 0, 1, '=SUM(A120:A125)', 3000);
    p1.set_cell_input(0, 0, 2, '=SUM(AD1:AG1)', 3001);

    p2.apply_batch_tsv(0, 119, 0, '10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n', 3002);
    p2.apply_batch_tsv(0, 0, 29, '10\t20\t30\t40\t999\r\n', 3003);
    p2.insert_rows(0, 2, 2, 3004);

    const sv1 = p1.collab_state_vector();
    const sv2 = p2.collab_state_vector();
    const d12 = p1.collab_export_delta(sv2);
    const d21 = p2.collab_export_delta(sv1);
    p2.collab_import_delta(d12, 3010);
    p1.collab_import_delta(d21, 3010);

    assert.equal(p1.get_cell_formula(0, 0, 1), '=SUM(A122:A127)');
    assert.equal(p2.get_cell_formula(0, 0, 1), '=SUM(A122:A127)');
    assert.equal(p1.get_cell_display(0, 0, 1), '210');
    assert.equal(p2.get_cell_display(0, 0, 1), '210');
    assert.equal(p1.get_cell_display(0, 0, 2), '100');
    assert.equal(p2.get_cell_display(0, 0, 2), '100');

    const sv1BeforeDel = p1.collab_state_vector();
    p2.delete_rows(0, 126, 1, 3020);
    p2.delete_cols(0, 32, 1, 3021);
    p1.collab_import_delta(p2.collab_export_delta(sv1BeforeDel), 3022);

    assert.equal(p1.get_cell_formula(0, 0, 1), '=SUM(A122:A126)');
    assert.equal(p2.get_cell_formula(0, 0, 1), '=SUM(A122:A126)');
    assert.equal(p1.get_cell_display(0, 0, 1), '150');
    assert.equal(p2.get_cell_display(0, 0, 1), '150');
    assert.equal(p1.get_cell_formula(0, 0, 2), '=SUM(AD1:AF1)');
    assert.equal(p1.get_cell_display(0, 0, 2), '60');

    const sv1BeforeUndo = p1.collab_state_vector();
    assert.equal(p2.undo(3030), true);
    assert.equal(p2.undo(3031), true);
    p1.collab_import_delta(p2.collab_export_delta(sv1BeforeUndo), 3032);

    assert.equal(p1.get_cell_formula(0, 0, 1), '=SUM(A122:A127)');
    assert.equal(p1.get_cell_display(0, 0, 1), '210');
    assert.equal(p1.get_cell_formula(0, 0, 2), '=SUM(AD1:AG1)');
    assert.equal(p1.get_cell_display(0, 0, 2), '100');
  } finally {
    p1.free();
    p2.free();
  }

  // --- R2-L2 (4): Forward sheet ref `=SUM(Kho!A120:A125)` before `add_sheet('Kho')`, single CellRef `=A120`/`=AD1`, and `load_bytes(..., false)` ---
  const fwd = new WorkbookEngine('vi-VN');
  try {
    fwd.set_cell_input(0, 0, 1, '=SUM(Kho!A120:A125)', 4000);
    assert.equal(fwd.get_cell_display(0, 0, 1), '#REF!');
    assert.equal(fwd.add_sheet('Kho'), 1);
    fwd.apply_batch_tsv(1, 119, 0, '10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n', 4001);
    assert.equal(fwd.get_cell_formula(0, 0, 1), '=SUM(Kho!A120:A125)');
    assert.equal(fwd.get_cell_display(0, 0, 1), '210');
    fwd.delete_rows(1, 124, 1, 4002);
    assert.equal(fwd.get_cell_formula(0, 0, 1), '=SUM(Kho!A120:A124)');
    assert.equal(fwd.get_cell_display(0, 0, 1), '150');
    assert.equal(fwd.undo(4003), true);
    assert.equal(fwd.get_cell_formula(0, 0, 1), '=SUM(Kho!A120:A125)');
    assert.equal(fwd.get_cell_display(0, 0, 1), '210');

    // Single CellRef tail delete -> #REF! -> undo()
    fwd.set_cell_input(0, 1, 1, '=A120', 4010);
    fwd.set_cell_input(0, 1, 2, '=AD1', 4011);
    fwd.set_cell_input(0, 119, 0, '55', 4012);
    fwd.set_cell_input(0, 120, 0, '999', 4013);
    fwd.set_cell_input(0, 0, 29, '77', 4014);
    fwd.set_cell_input(0, 0, 30, '888', 4015);
    assert.equal(fwd.get_cell_display(0, 1, 1), '55');
    assert.equal(fwd.get_cell_display(0, 1, 2), '77');
    fwd.delete_rows(0, 119, 1, 4016);
    fwd.delete_cols(0, 29, 1, 4017);
    assert.equal(fwd.get_cell_display(0, 1, 1), '#REF!');
    assert.equal(fwd.get_cell_display(0, 1, 2), '#REF!');
    assert.equal(fwd.undo(4018), true);
    assert.equal(fwd.undo(4019), true);
    assert.equal(fwd.get_cell_formula(0, 1, 1), '=A120');
    assert.equal(fwd.get_cell_display(0, 1, 1), '55');
    assert.equal(fwd.get_cell_formula(0, 1, 2), '=AD1');
    assert.equal(fwd.get_cell_display(0, 1, 2), '77');
  } finally {
    fwd.free();
  }
});

function assertFourReplicaConvergence(
  peerA,
  peerB,
  deltasA,
  deltasB,
  sheet,
  row,
  col,
  expectedFormula,
  expectedDisplay,
) {
  const remAB = peerA.collab_export_delta(peerB.collab_state_vector());
  const remBA = peerB.collab_export_delta(peerA.collab_state_vector());
  assert.equal(remAB.byteLength, 6, 'Expected 0 remaining CRDT ops A -> B');
  assert.equal(remBA.byteLength, 6, 'Expected 0 remaining CRDT ops B -> A');

  const obsAB = new WorkbookEngine('vi-VN');
  const obsBA = new WorkbookEngine('vi-VN');
  try {
    for (const d of deltasA) obsAB.collab_import_delta(d, 90000);
    for (const d of deltasB) obsAB.collab_import_delta(d, 90001);

    for (const d of deltasB) obsBA.collab_import_delta(d, 90000);
    for (const d of deltasA) obsBA.collab_import_delta(d, 90001);

    assert.equal(peerA.collab_export_delta(obsAB.collab_state_vector()).byteLength, 6);
    assert.equal(peerA.collab_export_delta(obsBA.collab_state_vector()).byteLength, 6);

    const replicas = [
      ['peerA', peerA],
      ['peerB', peerB],
      ['obsAB', obsAB],
      ['obsBA', obsBA],
    ];
    const formulas = replicas.map(([, r]) => r.get_cell_formula(sheet, row, col));
    const displays = replicas.map(([, r]) => r.get_cell_display(sheet, row, col));
    const allEqual =
      formulas.every((f) => f === expectedFormula) &&
      displays.every((v) => v === expectedDisplay);
    assert.equal(
      allEqual,
      true,
      `4-replica divergence at (${sheet},${row},${col}): formulas=${JSON.stringify(formulas)} (expected ${JSON.stringify(expectedFormula)}), displays=${JSON.stringify(displays)} (expected ${JSON.stringify(expectedDisplay)})`,
    );
  } finally {
    obsAB.free();
    obsBA.free();
  }
}

test('9. Regression R3-L1: Pure CRDT Projection 4-replica convergence across all 6 far-tail & forward BoundSheet::Named cases + undo/redo', async () => {
  await initWasm();

  // --- Case 1 (#200): 2-peer 1 delta packet, far-tail rows > 2,048 + undo/redo + overwrite/2-step undo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(A3000:A3002)', 1000);
      peerA.apply_batch_tsv(0, 2999, 0, '100\r\n200\r\n300\r\n999\r\n', 1001);
      peerA.delete_rows(0, 3001, 1, 1002);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 1003);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(A3000:A3001)', '300');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(1004), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 1005);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(A3000:A3002)', '600');

      const svR = peerB.collab_state_vector();
      assert.equal(peerA.redo(1006), true);
      const dR = peerA.collab_export_delta(svR);
      peerB.collab_import_delta(dR, 1007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR], [], 0, 0, 1, '=SUM(A3000:A3001)', '300');

      const svOw = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '777', 1008);
      assert.equal(peerA.undo(1009), true);
      const dOwU = peerA.collab_export_delta(svOw);
      peerB.collab_import_delta(dOwU, 1010);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR, dOwU], [], 0, 0, 1, '=SUM(A3000:A3001)', '300');

      const svU2 = peerB.collab_state_vector();
      assert.equal(peerA.undo(1011), true);
      const dU2 = peerA.collab_export_delta(svU2);
      peerB.collab_import_delta(dU2, 1012);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR, dOwU, dU2], [], 0, 0, 1, '=SUM(A3000:A3002)', '600');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 2 (#200): 2-peer asynchronous bidirectional A <-> B, far-tail > 2,048 ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerA.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(A3000:A3002)', 2000);
      const dA1 = peerA.collab_export_delta(sv0);

      peerB.apply_batch_tsv(0, 2999, 0, '100\r\n200\r\n300\r\n999\r\n', 2001);
      const svBAfterFill = peerB.collab_state_vector();
      const dB1 = peerB.collab_export_delta(sv0);

      // peerA pulls fill first; peerB deletes row 3001 BEFORE pulling peerA's formula
      peerA.collab_import_delta(dB1, 2002);
      assert.equal(peerA.get_cell_display(0, 0, 1), '600');

      peerB.delete_rows(0, 3001, 1, 2003);
      const dB2 = peerB.collab_export_delta(svBAfterFill);

      peerB.collab_import_delta(dA1, 2004);
      peerA.collab_import_delta(dB2, 2004);
      assertFourReplicaConvergence(peerA, peerB, [dA1], [dB1, dB2], 0, 0, 1, '=SUM(A3000:A3001)', '300');

      const svAPreU = peerA.collab_state_vector();
      assert.equal(peerB.undo(2005), true);
      const dB3 = peerB.collab_export_delta(svAPreU);
      peerA.collab_import_delta(dB3, 2006);
      assertFourReplicaConvergence(peerA, peerB, [dA1], [dB1, dB2, dB3], 0, 0, 1, '=SUM(A3000:A3002)', '600');

      const svAPreR = peerA.collab_state_vector();
      assert.equal(peerB.redo(2007), true);
      const dB4 = peerB.collab_export_delta(svAPreR);
      peerA.collab_import_delta(dB4, 2008);
      assertFourReplicaConvergence(peerA, peerB, [dA1], [dB1, dB2, dB3, dB4], 0, 0, 1, '=SUM(A3000:A3001)', '300');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 3 (#200): 2-peer 1 delta packet, far-tail cols > 512 (=SUM(UA1:UC1)) + undo/redo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 1, 0, '=SUM(UA1:UC1)', 3000);
      peerA.apply_batch_tsv(0, 0, 546, '10\t20\t30\t999\r\n', 3001);
      peerA.delete_cols(0, 548, 1, 3002);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 3003);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 1, 0, '=SUM(UA1:UB1)', '30');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(3004), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 3005);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 1, 0, '=SUM(UA1:UC1)', '60');

      const svR = peerB.collab_state_vector();
      assert.equal(peerA.redo(3006), true);
      const dR = peerA.collab_export_delta(svR);
      peerB.collab_import_delta(dR, 3007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR], [], 0, 1, 0, '=SUM(UA1:UB1)', '30');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 4 (#200): Forward BoundSheet::Named `=SUM(Kho!A120:A125)` before `add_sheet('Kho')` + delete_rows + undo/redo + mid-insert ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(Kho!A120:A125)', 4000);
      peerA.set_cell_input(0, 0, 2, '=SUM(Kho!A2:B3)', 4001);
      assert.equal(peerA.add_sheet('Kho'), 1);
      peerA.apply_batch_tsv(1, 1, 0, '1\t2\r\n3\t4\r\n500\t600\r\n', 4002);
      peerA.apply_batch_tsv(1, 119, 0, '10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n', 4003);
      peerA.delete_rows(1, 124, 1, 4004);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 4005);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(Kho!A120:A124)', '150');
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 2, '=SUM(Kho!A2:B3)', '10');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(4006), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 4007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(Kho!A120:A125)', '210');

      const svR = peerB.collab_state_vector();
      assert.equal(peerA.redo(4008), true);
      const dR = peerA.collab_export_delta(svR);
      peerB.collab_import_delta(dR, 4009);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR], [], 0, 0, 1, '=SUM(Kho!A120:A124)', '150');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 5 (#200): Single CellRef far-tail `=A3000` -> delete_rows(0, 2999, 1) -> #REF! + undo/redo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=A3000', 5000);
      peerA.apply_batch_tsv(0, 2999, 0, '100\r\n999\r\n', 5001);
      peerA.delete_rows(0, 2999, 1, 5002);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 5003);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=#REF!', '#REF!');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(5004), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 5005);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=A3000', '100');

      const svR = peerB.collab_state_vector();
      assert.equal(peerA.redo(5006), true);
      const dR = peerA.collab_export_delta(svR);
      peerB.collab_import_delta(dR, 5007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR], [], 0, 0, 1, '=#REF!', '#REF!');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 6 (#200): Full far-tail range deletion `=SUM(A3000:A3002)` -> delete_rows(0, 2999, 3) -> #REF! + undo/redo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(A3000:A3002)', 6000);
      peerA.apply_batch_tsv(0, 2999, 0, '100\r\n200\r\n300\r\n999\r\n', 6001);
      peerA.delete_rows(0, 2999, 3, 6002);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 6003);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(#REF!)', '#REF!');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(6004), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 6005);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(A3000:A3002)', '600');

      const svR = peerB.collab_state_vector();
      assert.equal(peerA.redo(6006), true);
      const dR = peerA.collab_export_delta(svR);
      peerB.collab_import_delta(dR, 6007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR], [], 0, 0, 1, '=SUM(#REF!)', '#REF!');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Adversarial Case 7: Concurrent mid-insert BEFORE PendingTail materialization + trailing tombstone watermark guard ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerA.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(A3000:A3002)', 7000);
      peerA.set_cell_input(0, 0, 2, '=SUM(UA1:UC1)', 7001);
      const dA1 = peerA.collab_export_delta(sv0);

      peerB.insert_rows(0, 2, 2, 7002);
      peerB.insert_cols(0, 3, 2, 7003);
      const dB1 = peerB.collab_export_delta(sv0);

      peerA.collab_import_delta(dB1, 7004);
      peerB.collab_import_delta(dA1, 7004);
      assertFourReplicaConvergence(peerA, peerB, [dA1], [dB1], 0, 0, 1, '=SUM(A3002:A3004)', '0');
      assertFourReplicaConvergence(peerA, peerB, [dA1], [dB1], 0, 0, 2, '=SUM(UC1:UE1)', '0');

      const svBPre = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 3001, 0, '100\r\n200\r\n300\r\n', 7005);
      peerA.delete_rows(0, 3003, 1, 7006);
      peerA.set_cell_input(0, 3003, 0, '999', 7007);
      const dA2 = peerA.collab_export_delta(svBPre);
      peerB.collab_import_delta(dA2, 7008);

      assertFourReplicaConvergence(peerA, peerB, [dA1, dA2], [dB1], 0, 0, 1, '=SUM(A3002:A3003)', '300');
      assertFourReplicaConvergence(peerA, peerB, [dA1, dA2], [dB1], 0, 3003, 0, undefined, '999');
    } finally {
      peerA.free();
      peerB.free();
    }
  }
});

function buildSetRowMetricRsopDelta(peerId, opSeq, nowMs, sheetId, rowRawU64, sizePx) {
  const peerVar = encodeVarU32(peerId);
  const seqVar = encodeVarU32(opSeq);
  const packedTime = (BigInt(nowMs) << 16n);
  const buf = new Uint8Array(5 + 1 + peerVar.length + seqVar.length + 8 + peerVar.length + 1 + 2 + 8 + 4);
  const dv = new DataView(buf.buffer);
  let off = 0;
  // Magic: RSOP\x01 + op_count = 1
  buf.set([0x52, 0x53, 0x4f, 0x50, 0x01, 0x01], off);
  off += 6;
  buf.set(peerVar, off);
  off += peerVar.length;
  buf.set(seqVar, off);
  off += seqVar.length;
  dv.setBigUint64(off, packedTime, true);
  off += 8;
  buf.set(peerVar, off);
  off += peerVar.length;
  // Tag 0x13 = OpPayload::SetRowMetric
  buf[off++] = 0x13;
  dv.setUint16(off, sheetId, true);
  off += 2;
  dv.setBigUint64(off, BigInt(rowRawU64), true);
  off += 8;
  dv.setUint16(off, sizePx, true);
  off += 2;
  buf[off++] = 0x01; // explicitly_sized = true
  buf[off++] = 0x00; // outline_level = 0
  return buf;
}

// hygiene-ignore: HYG-COPY-EXCLAMATION -- chuỗi mô tả kiểm thử chứa mã lỗi chuẩn Excel #REF!
test('10. Regression R4-L1 & R4-L2: causal tombstone range-shrinking, #REF! non-revival, witness-free 4-replica CRDT convergence, and post-delete SetRowMetric + FracKey rebalance', async () => {
  await initWasm();

  // --- Case 1 (R4-L1 #1): 100-row tail delete B1 = "=SUM(A98:A100)" -> =SUM(#REF!) => #REF! + write A99=888 + undo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 97, 0, '10\r\n20\r\n30\r\n', 1000);
      peerA.set_cell_input(0, 0, 1, '=SUM(A98:A100)', 1001);
      assert.equal(peerA.get_cell_display(0, 0, 1), '60');

      peerA.delete_rows(0, 97, 3, 1002);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '#REF!');

      // Direct undo/redo check
      assert.equal(peerA.undo(1003), true);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A98:A100)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '60');
      assert.equal(peerA.redo(1004), true);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '#REF!');

      // Write A99=888 into padded row -> still =SUM(#REF!) => #REF!
      peerA.set_cell_input(0, 98, 0, '888', 1005);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '#REF!');

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 1006);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(#REF!)', '#REF!');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(1007), true);
      assert.equal(peerA.undo(1008), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 1009);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(A98:A100)', '60');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 2 (R4-L1 #2): 26-col tail delete A2 = "=SUM(X1:Z1)" -> =SUM(#REF!) => #REF! + write X1=100,Y1=200 + undo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 0, 23, '10\t20\t30\r\n', 2000);
      peerA.set_cell_input(0, 1, 0, '=SUM(X1:Z1)', 2001);
      assert.equal(peerA.get_cell_display(0, 1, 0), '60');

      peerA.delete_cols(0, 23, 3, 2002);
      assert.equal(peerA.get_cell_formula(0, 1, 0), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 1, 0), '#REF!');

      peerA.apply_batch_tsv(0, 0, 23, '100\t200\r\n', 2003);
      assert.equal(peerA.get_cell_formula(0, 1, 0), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 1, 0), '#REF!');

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 2004);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 1, 0, '=SUM(#REF!)', '#REF!');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(2005), true);
      assert.equal(peerA.undo(2006), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 2007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 1, 0, '=SUM(X1:Z1)', '60');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 3 (R4-L1 #3): Far-tail =SUM(A3000:A3002) & Data!A150:A152 deleted -> new writes stay #REF! -> undo restores ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(A3000:A3002)', 3000);
      peerA.apply_batch_tsv(0, 2999, 0, '100\r\n200\r\n300\r\n', 3001);
      peerA.delete_rows(0, 2999, 3, 3002);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '#REF!');

      peerA.apply_batch_tsv(0, 2999, 0, '777\r\n888\r\n999\r\n', 3003);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '#REF!');

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 3004);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(#REF!)', '#REF!');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(3005), true);
      assert.equal(peerA.undo(3006), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 3007);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(A3000:A3002)', '600');
      assert.equal(peerA.get_cell_display(0, 2999, 0), '100');
      assert.equal(peerA.get_cell_display(0, 3000, 0), '200');
      assert.equal(peerA.get_cell_display(0, 3001, 0), '300');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 4 (R4-L1 #4): Mid-grid =SUM(A10:A12) -> delete_rows(0, 9, 3) -> insert_rows(0, 9, 3) + 777..999 stays #REF! ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 9, 0, '10\r\n20\r\n30\r\n', 4000);
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A12)', 4001);
      peerA.delete_rows(0, 9, 3, 4002);
      peerA.insert_rows(0, 9, 3, 4003);
      peerA.apply_batch_tsv(0, 9, 0, '777\r\n888\r\n999\r\n', 4004);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 4005);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(#REF!)', '#REF!');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(4006), true);
      assert.equal(peerA.undo(4007), true);
      assert.equal(peerA.undo(4008), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 4009);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(A10:A12)', '60');

      const svR = peerB.collab_state_vector();
      assert.equal(peerA.redo(4010), true);
      assert.equal(peerA.redo(4011), true);
      assert.equal(peerA.redo(4012), true);
      const dR = peerA.collab_export_delta(svR);
      peerB.collab_import_delta(dR, 4013);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU, dR], [], 0, 0, 1, '=SUM(#REF!)', '#REF!');

      peerA.set_collab_peer_id(4242);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(#REF!)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '#REF!');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 5 (R4-L1 #5): =SUM(A10:A12) -> delete_rows(0, 9, 2) -> insert_rows(0, 9, 3) + 1000..3000 => =SUM(A13:A13) = 30 ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 9, 0, '10\r\n20\r\n30\r\n', 5000);
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A12)', 5001);
      peerA.delete_rows(0, 9, 2, 5002);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A10:A10)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '30');

      peerA.insert_rows(0, 9, 3, 5003);
      peerA.apply_batch_tsv(0, 9, 0, '1000\r\n2000\r\n3000\r\n', 5004);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 5005);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(A13:A13)', '30');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 6 (R4-L2): peerA sets B1 = "=SUM(A10:A3002)", A12 = 30, delete_rows(0, 9, 2), insert_rows(0, 9, 3) -> 4/4 =SUM(A13:A3005) => 30 ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A3002)', 6000);
      peerA.set_cell_input(0, 11, 0, '30', 6001);
      peerA.delete_rows(0, 9, 2, 6002);
      peerA.insert_rows(0, 9, 3, 6003);
      peerA.apply_batch_tsv(0, 9, 0, '1000\r\n2000\r\n3000\r\n', 6004);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 6005);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(A13:A3005)', '30');

      const svU = peerB.collab_state_vector();
      assert.equal(peerA.undo(6006), true);
      assert.equal(peerA.undo(6007), true);
      assert.equal(peerA.undo(6008), true);
      const dU = peerA.collab_export_delta(svU);
      peerB.collab_import_delta(dU, 6009);
      assertFourReplicaConvergence(peerA, peerB, [d1, dU], [], 0, 0, 1, '=SUM(A10:A3002)', '30');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- Case 7 (Requirement 3.7): Boundary delete + post-delete SetRowMetric (set_row_height) + 30-row FracKey rebalance + multi-step undo ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 9, 0, '10\r\n20\r\n30\r\n40\r\n', 7000);
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A13)', 7001);
      peerA.delete_rows(0, 9, 1, 7002);  // deletes RowId(0, 10)
      peerA.delete_rows(0, 11, 1, 7003); // deletes RowId(0, 13), leaving RowId(0, 11) & RowId(0, 12) => 50

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 7004);

      // Apply SetRowMetric (48px) on surviving interior RowId(0, 11) & RowId(0, 12) AFTER boundary deletion
      const dMetric1 = buildSetRowMetricRsopDelta(9002, 1, 7100, 0, 11, 48);
      const dMetric2 = buildSetRowMetricRsopDelta(9002, 2, 7101, 0, 12, 52);
      peerA.collab_import_delta(dMetric1, 7102);
      peerA.collab_import_delta(dMetric2, 7103);
      peerB.collab_import_delta(dMetric1, 7102);
      peerB.collab_import_delta(dMetric2, 7103);

      // Trigger FracKey rebalance with 30 consecutive 1-row insertions before the surviving span
      const svBBeforeReb = peerB.collab_state_vector();
      for (let step = 0; step < 30; step++) {
        peerA.insert_rows(0, 9, 1, 7200 + step);
      }
      const dReb = peerA.collab_export_delta(svBBeforeReb);
      peerB.collab_import_delta(dReb, 7300);

      assertFourReplicaConvergence(
        peerA,
        peerB,
        [d1, dReb],
        [dMetric1, dMetric2],
        0,
        0,
        1,
        '=SUM(A40:A41)',
        '50',
      );
    } finally {
      peerA.free();
      peerB.free();
    }
  }
});

test('11. Regression R5-L1 & R5-L2: CompactedState compaction invariance (S1a/S1b/S1c) and formula preservation after failed edits or OOB inserts (S2/S2b/S2c)', async () => {
  await initWasm();

  // --- R5-L1 S1a: 2-peer peer0 rows A10:A13 -> peerA deletes A11 -> peerB deletes A10 -> peerA undo -> compact peerA ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 9, 0, '10\r\n20\r\n30\r\n40\r\n', 1000);
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A13)', 1001);
      const dA0 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(dA0, 1002);

      const svB1 = peerB.collab_state_vector();
      peerA.delete_rows(0, 10, 1, 2000);
      const dA1 = peerA.collab_export_delta(svB1);
      peerB.collab_import_delta(dA1, 2001);

      const svA2 = peerA.collab_state_vector();
      peerB.delete_rows(0, 9, 1, 3000);
      const dB1 = peerB.collab_export_delta(svA2);
      peerA.collab_import_delta(dB1, 3001);

      const svB3 = peerB.collab_state_vector();
      assert.equal(peerA.undo(4000), true);
      const dA2 = peerA.collab_export_delta(svB3);
      peerB.collab_import_delta(dA2, 4001);

      assertFourReplicaConvergence(peerA, peerB, [dA0, dA1, dA2], [dB1], 0, 0, 1, '=SUM(A10:A12)', '90');

      peerA.set_collab_peer_id(7777);
      assert.equal(peerA.get_cell_formula(0, 0, 1), peerB.get_cell_formula(0, 0, 1));
      assert.equal(peerA.get_cell_display(0, 0, 1), peerB.get_cell_display(0, 0, 1));
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A10:A12)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '90');

      const svAPost = peerA.collab_state_vector();
      assert.equal(peerB.undo(5000), true);
      peerA.collab_import_delta(peerB.collab_export_delta(svAPost), 5001);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A10:A13)');
      assert.equal(peerB.get_cell_formula(0, 0, 1), '=SUM(A10:A13)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '100');
      assert.equal(peerB.get_cell_display(0, 0, 1), '100');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- R5-L1 S1b: peer0 boundary A10 + interior inserted row Y -> delete A10 -> delete Y -> undo(Y) -> compact ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.apply_batch_tsv(0, 9, 0, '10\r\n30\r\n', 1000);
      peerA.insert_rows(0, 10, 1, 1500);
      peerA.set_cell_input(0, 10, 0, '20', 1501);
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A12)', 1600);
      peerA.delete_rows(0, 9, 1, 2000);
      peerA.delete_rows(0, 9, 1, 2500);
      assert.equal(peerA.undo(3000), true);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 3001);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(A11:A11)', '30');

      peerB.set_collab_peer_id(8888);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A11:A11)');
      assert.equal(peerB.get_cell_formula(0, 0, 1), '=SUM(A11:A11)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '30');
      assert.equal(peerB.get_cell_display(0, 0, 1), '30');

      // Second undo restores boundary A10 -> full original range =SUM(A10:A12) => 60
      const svBPost = peerB.collab_state_vector();
      assert.equal(peerA.undo(3500), true);
      peerB.collab_import_delta(peerA.collab_export_delta(svBPost), 3501);
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A10:A12)');
      assert.equal(peerB.get_cell_formula(0, 0, 1), '=SUM(A10:A12)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '60');
      assert.equal(peerB.get_cell_display(0, 0, 1), '60');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- R5-L1 S1c: both boundary lo (X) and interior Y are inserted rows -> compact invariance ---
  {
    const peerA = new WorkbookEngine('vi-VN');
    const peerB = new WorkbookEngine('vi-VN');
    try {
      const sv0 = peerB.collab_state_vector();
      peerA.set_cell_input(0, 9, 0, '30', 1000);
      peerA.insert_rows(0, 9, 2, 1500);
      peerA.apply_batch_tsv(0, 9, 0, '10\r\n20\r\n', 1501);
      peerA.set_cell_input(0, 0, 1, '=SUM(A10:A12)', 1600);
      peerA.delete_rows(0, 9, 1, 2000);
      peerA.delete_rows(0, 9, 1, 2500);
      assert.equal(peerA.undo(3000), true);

      const d1 = peerA.collab_export_delta(sv0);
      peerB.collab_import_delta(d1, 3001);
      assertFourReplicaConvergence(peerA, peerB, [d1], [], 0, 0, 1, '=SUM(A11:A11)', '30');

      peerA.set_collab_peer_id(9999);
      assert.equal(peerA.get_cell_formula(0, 0, 1), peerB.get_cell_formula(0, 0, 1));
      assert.equal(peerA.get_cell_display(0, 0, 1), peerB.get_cell_display(0, 0, 1));
      assert.equal(peerA.get_cell_formula(0, 0, 1), '=SUM(A11:A11)');
      assert.equal(peerA.get_cell_display(0, 0, 1), '30');
    } finally {
      peerA.free();
      peerB.free();
    }
  }

  // --- R5-L2 S2 / S2c: syntax error `=SUM(` after far-tail delete_rows(0, 2999, 1) preserves formulas & save_xlsx() ---
  {
    const eng = new WorkbookEngine('vi-VN');
    try {
      eng.set_cell_input(0, 0, 0, '42', 1000);
      eng.set_cell_input(0, 0, 1, '=A1*2', 1001);
      assert.equal(eng.get_cell_formula(0, 0, 1), '=A1*2');
      assert.equal(eng.get_cell_display(0, 0, 1), '84');

      eng.set_cell_input(0, 2999, 0, '100', 1002);
      eng.delete_rows(0, 2999, 1, 1003);

      assert.throws(
        () => eng.set_cell_input(0, 2999, 0, '=SUM(', 1004),
        (err) => err instanceof WasmEngineError && err.code === 'WASM_FORMULA_ERROR',
      );
      assert.equal(eng.get_cell_formula(0, 0, 1), '=A1*2');
      assert.equal(eng.get_cell_display(0, 0, 1), '84');

      const xlsx = eng.save_xlsx();
      const reloaded = WorkbookEngine.load_bytes(xlsx, true);
      try {
        assert.equal(reloaded.get_cell_formula(0, 0, 1), '=A1*2');
        assert.equal(reloaded.get_cell_display(0, 0, 1), '84');
      } finally {
        reloaded.free();
      }

      // Live DAG stays wired after failed edit
      eng.set_cell_input(0, 0, 0, '50', 1005);
      assert.equal(eng.get_cell_display(0, 0, 1), '100');
    } finally {
      eng.free();
    }
  }

  // --- R5-L2 S2b: OOB insert_rows & insert_cols after tail delete preserve formulas & save_xlsx() ---
  {
    const eng = new WorkbookEngine('vi-VN');
    try {
      eng.set_cell_input(0, 0, 0, '42', 2000);
      eng.set_cell_input(0, 0, 1, '=A1*2', 2001);
      eng.set_cell_input(0, 2999, 0, '100', 2002);
      eng.delete_rows(0, 2999, 1, 2003);
      eng.insert_rows(0, 3000, 1048570, 2004);
      eng.insert_rows(0, 1048577, 1, 2005);

      assert.equal(eng.get_cell_formula(0, 0, 1), '=A1*2');
      assert.equal(eng.get_cell_display(0, 0, 1), '84');

      eng.set_cell_input(0, 0, 549, '100', 2006);
      eng.delete_cols(0, 549, 1, 2007);
      eng.insert_cols(0, 550, 16380, 2008);
      eng.insert_cols(0, 16385, 1, 2009);

      assert.equal(eng.get_cell_formula(0, 0, 1), '=A1*2');
      assert.equal(eng.get_cell_display(0, 0, 1), '84');

      const xlsx = eng.save_xlsx();
      const reloaded = WorkbookEngine.load_bytes(xlsx, true);
      try {
        assert.equal(reloaded.get_cell_formula(0, 0, 1), '=A1*2');
        assert.equal(reloaded.get_cell_display(0, 0, 1), '84');
      } finally {
        reloaded.free();
      }
    } finally {
      eng.free();
    }
  }
});

test('Bug #2 + #4 (REAL compiled WASM): local TZ (HCM/Shanghai/NY EST->EDT DST), collab UTC, invalid [n], and paste_cells_with_values', async () => {
  const binding = await initWasm();

  // 1. REAL WASM CalcGraph evaluation across Asia/Ho_Chi_Minh, Asia/Shanghai, America/New_York (EST -> EDT DST), and Collab UTC
  let tzOffset = 420; // Asia/Ho_Chi_Minh UTC+7
  let nowMs = Date.UTC(2026, 11, 27, 22, 0, 0); // 2026-12-28 05:00 local in UTC+7 (prev day in UTC!)

  const adapter = new WasmBackendAdapter({
    localeId: 'en-US',
    wasmModule: binding,
    timezoneOffsetMinutes: () => tzOffset,
    clockUnixMs: () => nowMs,
  });
  try {
    adapter.setCellInput(0, 0, 0, '=DAY(TODAY())', nowMs);
    adapter.setCellInput(0, 0, 1, '=MONTH(TODAY())', nowMs);
    adapter.setCellInput(0, 0, 2, '=HOUR(NOW())', nowMs);

    // Asia/Ho_Chi_Minh (+420) at 05:00 local -> 2026-12-28 05:00 (NOT 2026-12-27 22:00 UTC!)
    assert.equal(adapter.getTimezoneOffsetMinutes(), 420);
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '28');
    assert.equal(adapter.getCellSnapshot(0, 0, 1).displayText, '12');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '5');

    // Asia/Shanghai (+480) at 05:00 local (21:00 UTC prev day) -> 2026-12-28 05:00
    tzOffset = 480;
    nowMs = Date.UTC(2026, 11, 27, 21, 0, 0);
    adapter.syncTimezoneOffset(nowMs);
    adapter.recalculate();
    assert.equal(adapter.getTimezoneOffsetMinutes(), 480);
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '28');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '5');

    // America/New_York winter EST (-300) at 05:00 local (10:00 UTC) -> 2026-01-15 05:00
    tzOffset = -300;
    nowMs = Date.UTC(2026, 0, 15, 10, 0, 0);
    adapter.syncTimezoneOffset(nowMs);
    adapter.recalculate();
    assert.equal(adapter.getTimezoneOffsetMinutes(), -300);
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '15');
    assert.equal(adapter.getCellSnapshot(0, 0, 1).displayText, '1');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '5');

    // America/New_York summer EDT (-240) at 05:00 local (09:00 UTC) -> 2026-07-15 05:00
    tzOffset = -240;
    nowMs = Date.UTC(2026, 6, 15, 9, 0, 0);
    adapter.syncTimezoneOffset(nowMs);
    adapter.recalculate();
    assert.equal(adapter.getTimezoneOffsetMinutes(), -240);
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '15');
    assert.equal(adapter.getCellSnapshot(0, 0, 1).displayText, '7');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '5');

    // Dynamic DST transition at same UTC instant (2026-03-08 07:00 UTC: EST 02:00 -> EDT 03:00)
    tzOffset = -300;
    nowMs = Date.UTC(2026, 2, 8, 7, 0, 0);
    adapter.syncTimezoneOffset(nowMs);
    adapter.recalculate();
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '2');
    tzOffset = -240;
    adapter.syncTimezoneOffset(); // MUST detect DST change & recalculate volatile NOW() automatically!
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '3');

    // Collab room forces canonical UTC (0); leaving collab restores local TZ (+420)!
    tzOffset = 420;
    nowMs = Date.UTC(2026, 11, 27, 22, 0, 0);
    adapter.syncTimezoneOffset(nowMs);
    adapter.recalculate();
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '28');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '5');

    adapter.collabJoin(7, null, nowMs);
    assert.equal(adapter.getTimezoneOffsetMinutes(), 0);
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '27');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '22');

    adapter.collabLeave();
    assert.equal(adapter.getTimezoneOffsetMinutes(), 420);
    assert.equal(adapter.getCellSnapshot(0, 0, 0).displayText, '28');
    assert.equal(adapter.getCellSnapshot(0, 0, 2).displayText, '5');

    // 2. Bug #4: Invalid [n] external link rejected with WASM_INVALID_EXTERNAL_LINK
    assert.equal(adapter.getExternalLinkCount(), 0);
    assert.throws(
      () => adapter.setCellInput(0, 1, 0, '=[9]Sheet1!Q7', nowMs),
      (err) => err?.code === 'WASM_INVALID_EXTERNAL_LINK',
    );
  } finally {
    adapter.dispose();
  }

  // 3. Bug #4: paste_cells_with_values downgrades foreign [n] formula to cached value and emits notice
  const eng = new WorkbookEngine('en-US');
  try {
    eng.paste_cells_with_values(
      0,
      new Uint32Array([0, 0, 0, 0]),
      new Uint32Array([0, 0]),
      '=[1]Sheet1!A1',
      '42',
      '',
      new Uint32Array([]),
      'all',
      'none',
      false,
      false,
      Date.now(),
    );
    assert.equal(eng.get_cell_display(0, 0, 0), '42');
    assert.equal(eng.get_cell_formula(0, 0, 0), undefined);
    const notice = JSON.parse(eng.take_last_paste_notice_json());
    assert.equal(notice.code, 'EXTERNAL_FORMULA_PASTED_AS_VALUES');
    assert.equal(notice.count, 1);
    assert.equal(eng.take_last_paste_notice_json(), '');
  } finally {
    eng.free();
  }

  // 4. L3-3: WorkbookLoadSession.start(bytes, true).finish() MUST apply local timezone offset (not 0)
  const expectedLocalTz = -new Date().getTimezoneOffset() || 0;
  const seed = new WorkbookEngine('en-US');
  seed.set_cell_input(0, 0, 0, '=TODAY()', Date.now());
  const seedBytes = seed.save_xlsx();
  seed.free();
  const sess = binding.WorkbookLoadSession.start(seedBytes, true);
  try {
    while (!sess.step(4000)) { /* drain */ }
    const loaded = sess.finish();
    try {
      assert.equal(
        loaded.get_timezone_offset_minutes(),
        expectedLocalTz,
        'WorkbookLoadSession.finish() must apply local timezone offset',
      );
    } finally {
      loaded.free();
    }
  } catch (err) {
    sess.free();
    throw err;
  }
});


