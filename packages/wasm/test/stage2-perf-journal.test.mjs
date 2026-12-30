/**
 * Stage 2 tests for `WasmBackendAdapter`:
 * - Zero-V8-copy `loadSharedBufferChunks` & flat `RSWB\x01` (`exportRswb`) round-trip
 * - `< 1 ms` incremental crash-recovery journal capture (`drainRecoveryJournal`) & replay (`replayRecoveryJournal`)
 *
 * Licensed under MIT OR Apache-2.0.
 */

import assert from 'node:assert/strict';
import test from 'node:test';
import { WasmBackendAdapter } from '../../core/dist/index.js';
import { loadWasmModule } from '../dist/index.js';

async function open(options = {}) {
  const book = new WasmBackendAdapter({ wasmModule: loadWasmModule, ...options });
  await book.init();
  return book;
}

test('loadSharedBufferChunks releases SharedBuffer early and round-trips exportRswb losslessly', async () => {
  const src = await open({ localeId: 'vi-VN' });
  src.setCellInput(0, 0, 0, '150');
  src.setCellInput(0, 1, 0, '250');
  src.setCellInput(0, 2, 0, '=SUM(A1:A2)');
  src.addSheet('Chi tiết');
  src.setCellInput(1, 0, 0, 'Bảng 2');
  src.setActiveSheetIndex(1);

  const rswb = await src.exportRswb();
  assert.equal(
    String.fromCharCode(rswb[0], rswb[1], rswb[2], rswb[3]),
    'RSWB',
    'exportRswb must emit RSWB\\x01 magic header',
  );
  assert.equal(rswb[4], 1);

  // Copy into a padded ArrayBuffer simulating an OS SharedBuffer with trailing capacity
  const sharedBuf = new ArrayBuffer(rswb.byteLength + 64);
  new Uint8Array(sharedBuf, 0, rswb.byteLength).set(rswb);

  let releaseCalls = 0;
  let progressSawReleased = false;
  const dst = await open({ localeId: 'vi-VN' });
  await dst.loadSharedBufferChunks(
    sharedBuf,
    rswb.byteLength,
    () => {
      releaseCalls += 1;
    },
    false,
    {
      onProgress: () => {
        if (releaseCalls === 1) {
          progressSawReleased = true;
        }
      },
    },
  );

  assert.equal(releaseCalls, 1, 'releaseBuffer must be invoked exactly once');
  assert.equal(progressSawReleased, true, 'SharedBuffer must be released before session stepping');
  assert.equal(dst.getActiveSheetIndex(), 1);
  assert.equal(dst.getCellSnapshot(0, 2, 0).displayText, '400');
  assert.equal(dst.getCellSnapshot(0, 2, 0).formula, '=SUM(A1:A2)');
  assert.equal(dst.getCellSnapshot(1, 0, 0).displayText, 'Bảng 2');
});

test('incremental recovery journal captures edits, suppresses temporary view overrides, and replays deterministically', async () => {
  const base = await open({ localeId: 'vi-VN' });
  base.setCellInput(0, 0, 0, 'Mốc gốc');
  const baseRswb = await base.exportRswb();

  const live = await open({ localeId: 'vi-VN' });
  await live.loadBytes(baseRswb);
  assert.deepEqual(live.drainRecoveryJournal(), { complete: true, ops: [] });

  // Perform a rich sequence of edits: cell values, formulas, style, comment (undefined author), sort (Uint32Array), sheet add & switch
  live.batch(() => {
    live.setCellInput(0, 1, 0, '30');
    live.setCellInput(0, 2, 0, '10');
    live.setCellInput(0, 3, 0, '20');
  });
  live.sortRange(0, { startRow: 1, startCol: 0, endRow: 3, endCol: 0 }, [
    { col: 0, by: 'value', descending: false },
  ]);
  live.setCellInput(0, 4, 0, '=SUM(A2:A4)');
  live.setRangeStyle(0, { startRow: 4, startCol: 0, endRow: 4, endCol: 0 }, { bold: true });
  live.setCellComment(0, 4, 0, 'Tổng sau sắp xếp');
  live.addSheet('Phụ lục');
  live.setCellInput(1, 0, 0, '999');
  live.setActiveSheetIndex(0);
  live.setActiveSheetIndex(1);

  // Temporary localOnly formula toggle + viewport render must NOT pollute the recovery journal!
  const drained1 = live.drainRecoveryJournal();
  assert.equal(drained1.complete, true);
  assert.ok(drained1.ops.length > 0);

  live.setSheetShowFormulas(0, true, true);
  live.renderViewportFrame(0, 0, 0, 800, 400, 1);
  assert.deepEqual(
    live.drainRecoveryJournal(),
    { complete: true, ops: [] },
    'localOnly view override rendering must record 0 journal ops',
  );

  // Replay onto a fresh engine loaded from `baseRswb`
  const recovered = await open({ localeId: 'vi-VN' });
  await recovered.loadBytes(baseRswb);
  recovered.replayRecoveryJournal(drained1.ops);

  assert.equal(recovered.getActiveSheetIndex(), 1);
  assert.equal(recovered.getCellSnapshot(0, 0, 0).displayText, 'Mốc gốc');
  assert.deepEqual(
    [
      recovered.getCellSnapshot(0, 1, 0).displayText,
      recovered.getCellSnapshot(0, 2, 0).displayText,
      recovered.getCellSnapshot(0, 3, 0).displayText,
    ],
    ['10', '20', '30'],
  );
  const sumSnap = recovered.getCellSnapshot(0, 4, 0);
  assert.equal(sumSnap.displayText, '60');
  assert.equal(sumSnap.style.bold, true);
  assert.equal(sumSnap.comment, 'Tổng sau sắp xếp');
  assert.equal(recovered.getCellSnapshot(1, 0, 0).displayText, '999');
  assert.deepEqual(
    recovered.drainRecoveryJournal(),
    { complete: true, ops: [] },
    'replayRecoveryJournal must leave the post-replay journal clean for subsequent incremental appends',
  );

  // B-L5 (`JS3.2`): A failing op (e.g. out-of-range sheet=999) inside `replayRecoveryJournal`
  // must NOT abort subsequent valid ops or skip `readTabs`/`fitGrid`/`emitSheetChange('load')`!
  const resilient = await open({ localeId: 'vi-VN' });
  await resilient.loadBytes(baseRswb);
  let loadEvents = 0;
  resilient.subscribeSheetChanges((ev) => {
    if (ev.kind === 'load') loadEvents += 1;
  });
  resilient.replayRecoveryJournal([
    { m: 'set_cell_input', a: [999, 0, 0, 'lỗi sheet không tồn tại', 1700000100] },
    { m: 'add_sheet', a: ['Sheet Hợp Lệ'] },
    { m: 'set_cell_input', a: [1, 0, 0, 'Vẫn chạy tốt', 1700000101] },
  ]);
  assert.equal(loadEvents, 1, 'emitSheetChange("load") must still fire in finally');
  assert.equal(resilient.listSheets().length, 2);
  assert.equal(resilient.getCellSnapshot(1, 0, 0).displayText, 'Vẫn chạy tốt');
});

test('D3 & D6b: createIsolatedWasmModule isolates per-tab WebAssembly.Memory & recycles on dispose, and splitText tolerates omitted formats', async () => {
  const wasmPkg = await import('../dist/index.js');
  const { WasmBackendAdapter } = await import('../../core/dist/index.js');

  const iso1 = await wasmPkg.createIsolatedWasmModule();
  const iso2 = await wasmPkg.createIsolatedWasmModule();
  assert.notEqual(iso1.memory, iso2.memory, 'each isolated tab binding must own a distinct WebAssembly.Memory');

  const tab1 = new WasmBackendAdapter({ localeId: 'en-US', wasmModule: iso1 });
  const tab2 = new WasmBackendAdapter({ localeId: 'en-US', wasmModule: iso2 });
  await Promise.all([tab1.init(), tab2.init()]);

  // Grow Tab 1's WASM linear memory with a multi-thousand-row batch and verify Tab 2's memory stays untouched:
  const mem2Before = iso2.memory.buffer.byteLength;
  const bigLines = Array.from({ length: 12000 }, (_, i) => `KHO-${i}|HCM|${i * 10}`).join('\n');
  tab1.applyBatchTsv(0, 0, 0, bigLines);
  assert.equal(
    iso2.memory.buffer.byteLength,
    mem2Before,
    'growing Tab 1 linear memory must not inflate Tab 2 WebAssembly.Memory',
  );

  // D6b: Text-to-Columns with omitted `formats` / `mergeDelimiters` / `quote` must NOT throw `split.formats is not iterable`!
  tab2.setCellInput(0, 0, 0, 'KHO-A|HCM|120');
  const preview = tab2.previewTextSplit(
    0,
    { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    { delimiters: '|' },
    { row: 0, col: 0 },
    5,
  );
  assert.equal(preview.columns, 3);
  tab2.splitText(
    0,
    { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
    { delimiters: '|' },
    { row: 0, col: 0 },
  );
  assert.deepEqual(
    [
      tab2.getCellSnapshot(0, 0, 0).displayText,
      tab2.getCellSnapshot(0, 0, 1).displayText,
      tab2.getCellSnapshot(0, 0, 2).displayText,
    ],
    ['KHO-A', 'HCM', '120'],
  );

  // Closing Tab 1 disposes its isolated WASM binding (`isStale() === true`) while Tab 2 stays 100% live!
  tab1.dispose();
  assert.equal(iso1.isStale(), true);
  assert.throws(() => iso1.memory, /WASM_ENGINE_FREED/);
  assert.equal(tab2.getCellSnapshot(0, 0, 2).displayText, '120');

  // Opening Tab 3 reuses the recycled glue slot cleanly with its own fresh WebAssembly.Memory!
  const iso3 = await wasmPkg.createIsolatedWasmModule();
  assert.notEqual(iso3.memory, iso2.memory);
  const tab3 = new WasmBackendAdapter({ localeId: 'vi-VN', wasmModule: iso3 });
  await tab3.init();
  tab3.setCellInput(0, 0, 0, '=21*2');
  assert.equal(tab3.getCellSnapshot(0, 0, 0).displayText, '42');

  tab2.dispose();
  tab3.dispose();
});

const PASTE_ALL = { what: 'all', operation: 'none', skipBlanks: false, transpose: false };
const area = (startRow, startCol, endRow, endCol) => ({ startRow, startCol, endRow, endCol });

/** Saves `book`, as Ctrl+S does, and gives back what a crash after `edit` would be recovered to. */
async function recoverAfterSave(book, edit) {
  let base = await book.saveXlsx();
  book.resetRecoveryJournal('file');
  edit(book);
  let { complete, ops } = book.drainRecoveryJournal();
  if (!complete) {
    base = await book.exportRswb();
    ops = [];
  }
  const recovered = await open({ localeId: 'vi-VN' });
  await recovered.loadBytes(base);
  recovered.replayRecoveryJournal(JSON.parse(JSON.stringify(ops)));
  return recovered;
}
const column = (book, col, rows, sheet = 0) =>
  Array.from({ length: rows }, (_, row) => book.getCellSnapshot(sheet, row, col).rawValue);

test('a block copied before saving is still there when it was pasted after', async () => {
  const book = await open({ localeId: 'vi-VN' });
  book.setCellInput(0, 0, 0, '7');
  book.copyRange(0, area(0, 0, 0, 0), false);
  const recovered = await recoverAfterSave(book, (b) => b.paste(0, area(3, 0, 3, 0), null, PASTE_ALL));
  assert.deepEqual(column(recovered, 0, 4), [7, null, null, 7]);
});

test('sorting is recovered in the same order when texts were typed in another order', async () => {
  const book = await open({ localeId: 'vi-VN' });
  ['Zung', 'An', 'Dung', 'Hoa'].forEach((text, row) => book.setCellInput(0, row, 0, text));
  book.setCellInput(0, 0, 0, 'Zoe');
  book.setCellInput(0, 1, 0, 'Bình');
  const recovered = await recoverAfterSave(book, (b) =>
    b.sortRange(0, area(0, 0, 3, 0), [{ col: 0, by: 'value', descending: false }]),
  );
  assert.deepEqual(column(recovered, 0, 4), ['Bình', 'Dung', 'Hoa', 'Zoe']);
});

test('typed numbers are recovered in the language they were typed in', async () => {
  const book = await open({ localeId: 'vi-VN' });
  const recovered = await recoverAfterSave(book, (b) => {
    b.setCellInput(0, 0, 0, '1.500');
    b.setLocale('en-US');
    b.setCellInput(0, 1, 0, '1.500');
  });
  assert.deepEqual(column(recovered, 0, 2), [1500, 1.5]);
  assert.equal(recovered.getLocale(), 'vi-VN');
  recovered.setCellInput(0, 2, 0, '1,5');
  assert.equal(recovered.getCellSnapshot(0, 2, 0).rawValue, 1.5);
});

test('a conditional format removed after saving is the one missing after recovery', async () => {
  const book = await open({ localeId: 'vi-VN' });
  const at = { row: 0, col: 0 };
  const formulas = (b) => b.listConditionalFormats(0, at).map((rule) => rule.formula1);
  for (const n of [1, 2, 3]) {
    const rule = { kind: 'formula', formula1: `=$A1>${n}`, stopIfTrue: false, style: { bold: true } };
    book.setConditionalFormat(0, null, [area(0, 0, 5, 0)], rule, at);
  }
  book.removeConditionalFormat(0, book.listConditionalFormats(0, at)[1].id);
  const recovered = await recoverAfterSave(book, (b) =>
    b.removeConditionalFormat(0, b.listConditionalFormats(0, at).at(-1).id),
  );
  assert.deepEqual(formulas(recovered), formulas(book));
  assert.equal(formulas(recovered).length, 1);
});

test('recovery opens the sheet that was shown after copying one', async () => {
  const book = await open({ localeId: 'vi-VN' });
  book.addSheet('Hai');
  book.setActiveSheetIndex(0);
  const recovered = await recoverAfterSave(book, (b) => b.duplicateSheet(0));
  assert.equal(recovered.getActiveSheetIndex(), book.getActiveSheetIndex());
});
