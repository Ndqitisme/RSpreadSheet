/**
 * Two people on the real server: the native `rspreadsheet-server` binary, the published client,
 * and one WebAssembly engine each.
 *
 * Needs `cargo build --release -p rspreadsheet-server`. Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { Worker } from 'node:worker_threads';
import { WasmBackendAdapter } from '../../packages/core/dist/index.js';
import { startRSpreadsheetServer } from '../../packages/server/dist/index.js';
import { loadWasmModule } from '../../packages/wasm/dist/index.js';

const PIN = '482913';

async function user(t, name) {
  const worker = new Worker(new URL('./user.mjs', import.meta.url), { workerData: name });
  t.after(() => worker.terminate());
  const waiting = new Map();
  let nextId = 0;
  await new Promise((ready, fail) => {
    worker.once('error', fail);
    worker.on('message', (m) => {
      if (m.ready) return ready();
      const { resolve, reject } = waiting.get(m.id);
      waiting.delete(m.id);
      if (m.error) reject(new Error(m.error));
      else resolve(m.value);
    });
  });
  const send = (action, args) =>
    new Promise((resolve, reject) => {
      waiting.set(++nextId, { resolve, reject });
      worker.postMessage({ id: nextId, action, args });
    });
  const call = (method, ...args) => send('call', { method, args });
  return {
    name,
    send,
    call,
    type: (...cells) => send('type', { cells }),
    async waitFor(row, col, text) {
      let shown;
      for (const end = Date.now() + 20_000; Date.now() < end; await new Promise((r) => setTimeout(r, 100))) {
        shown = (await call('getCellSnapshot', 0, row, col)).displayText;
        if (shown === text) return;
      }
      assert.equal(shown, text);
    },
  };
}

async function room(t, { xlsx } = {}) {
  const dataDir = await mkdtemp(join(tmpdir(), 'rs-collab-'));
  let server = null;
  // Register cleanup immediately so startup failures never leak `rs-collab-*` temp dirs.
  t.after(async () => {
    if (server) {
      await server.stop();
    }
    await rm(dataDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 150 });
  });
  const options = { bind: '127.0.0.1', port: 0, room: 'so-cai', pin: PIN, dataDir };
  if (xlsx) {
    options.xlsx = join(dataDir, 'so.xlsx');
    await writeFile(options.xlsx, xlsx);
  }
  server = await startRSpreadsheetServer(options);
  const join_ = (u, extra = {}) =>
    u.send('join', { url: server.wsUrls.at(-1), room: 'so-cai', pin: PIN, name: u.name, ...extra });
  return { join: join_, url: server.wsUrls.at(-1) };
}

/** Waits until both screens are identical and `check` accepts them. */
async function converge(a, b, check, size) {
  let left;
  let right;
  let failure;
  for (const end = Date.now() + 8000; Date.now() < end; await new Promise((r) => setTimeout(r, 50))) {
    [left, right] = await Promise.all([a.send('view', size), b.send('view', size)]);
    try {
      assert.deepEqual(left, right);
      check(left);
      return;
    } catch (err) {
      failure = err;
    }
  }
  throw failure;
}

test('two people type at the same time and both see everything', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await Promise.all([a.type([0, 0, 'của An'], [1, 0, '5']), b.type([0, 1, 'của Bình'], [1, 1, '=A2*2'])]);
  await converge(a, b, ([s]) => {
    assert.deepEqual(s.cells[0].slice(0, 2), ['của An', 'của Bình']);
    assert.deepEqual(s.cells[1].slice(0, 2), ['5', '10']);
  });
});

test('a joiner gets the workbook of the room, whatever they had open', async (t) => {
  const book = new WasmBackendAdapter({ wasmModule: loadWasmModule });
  await book.init();
  book.renameSheet(0, 'Tồn kho');
  book.setCellInput(0, 0, 0, 'Mã');
  book.setCellInput(0, 1, 0, 'K01');
  book.setCellInput(0, 1, 1, '7');
  book.setCellInput(0, 1, 2, '=B2*10');
  book.addSheet('Phụ lục');
  const r = await room(t, { xlsx: await book.saveXlsx() });
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await b.type([0, 0, 'việc riêng'], [3, 3, 'nháp']);
  await r.join(a);
  await r.join(b);
  await b.type([2, 0, 'K02']);
  await converge(a, b, (sheets) => {
    assert.deepEqual(sheets.map((s) => s.name), ['Tồn kho', 'Phụ lục']);
    assert.deepEqual(sheets[0].cells.slice(0, 4).map((row) => row.slice(0, 4)), [
      ['Mã', '', '', ''],
      ['K01', '7', '70', ''],
      ['K02', '', '', ''],
      ['', '', '', ''],
    ]);
  });
});

test('edits made while offline reach the others after reconnecting', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.type([0, 0, 'trước']);
  await converge(a, b, ([s]) => assert.equal(s.cells[0][0], 'trước'));
  await a.send('offline');
  await a.type([1, 0, 'An mất mạng']);
  await b.type([2, 0, 'Bình vẫn gõ']);
  await a.type([3, 0, 'An gõ tiếp']);
  await a.send('online');
  await converge(a, b, ([s]) =>
    assert.deepEqual(s.cells.slice(0, 4).map((row) => row[0]), ['trước', 'An mất mạng', 'Bình vẫn gõ', 'An gõ tiếp']),
  );
});

test('an edit is not lost when a colleague’s change arrives before it is sent', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.call('mergeRange', 0, { startRow: 4, startCol: 0, endRow: 4, endCol: 1 });
  await b.type([0, 0, 'xen ngang']);
  await new Promise((done) => setTimeout(done, 300));
  await a.type([1, 0, 'sau']);
  await converge(a, b, ([s]) => {
    assert.equal(s.merges.length, 1);
    assert.deepEqual([s.cells[0][0], s.cells[1][0]], ['xen ngang', 'sau']);
  });
});

test('rules added or changed at the same moment: both rules stay, one edit of the same rule wins', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.type([0, 0, '5'], [3, 0, '7']);
  await converge(a, b, ([s]) => assert.equal(s.cells[3][0], '7'));

  const at = { row: 0, col: 0 };
  const range = (startRow, startCol, endRow, endCol) => ({ startRow, startCol, endRow, endCol });
  const above = (limit) => ({
    kind: 'cellValue',
    operator: 'greaterThan',
    formula1: limit,
    stopIfTrue: false,
    style: { bgColor: '#FFC7CE' },
  });
  const limits = (s) => s.formats.map((rule) => rule.formula1).sort();
  const sendBoth = () => Promise.all([a.send('sendAll'), b.send('sendAll')]);

  await Promise.all([a.send('offline'), b.send('offline')]);
  const id = await a.call('setConditionalFormat', 0, null, [range(0, 0, 3, 0)], above('1'), at);
  await b.call('setConditionalFormat', 0, null, [range(0, 0, 3, 0)], above('2'), at);
  await b.call('insertRows', 0, 1, 1);
  const list = {
    ...{ kind: 'list', formula1: 'A; B', dropdown: true, allowBlank: true },
    ...{ showInput: true, inputTitle: '', inputMessage: '' },
    ...{ showError: true, errorStyle: 'stop', errorTitle: '', errorMessage: '' },
  };
  await a.call('setDataValidation', 0, [range(0, 1, 3, 1)], list, at);
  await sendBoth();
  await Promise.all([a.send('online'), b.send('online')]);
  await converge(a, b, ([s]) => {
    assert.deepEqual(limits(s), ['1', '2']);
    for (const rule of [...s.formats, ...s.validations]) assert.equal(rule.ranges[0].endRow, 4);
    assert.equal(s.validations.length, 1);
  });

  await Promise.all([a.send('offline'), b.send('offline')]);
  await a.call('setConditionalFormat', 0, id, [range(0, 0, 4, 0)], above('10'), at);
  await b.call('setConditionalFormat', 0, id, [range(0, 0, 4, 0)], above('20'), at);
  await sendBoth();
  await Promise.all([a.send('online'), b.send('online')]);
  await converge(a, b, ([s]) => {
    assert.equal(s.formats.length, 2);
    assert.ok(['10', '20'].includes(limits(s).find((limit) => limit !== '2')));
  });
});

test('edits far down the sheet, undo and leaving behave as each user expects', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await Promise.all([a.type([499, 30, 'xa A']), b.type([499, 31, 'xa B'], [700, 0, '1'])]);
  await a.type([0, 0, 'giữ'], [1, 0, 'bỏ']);
  await converge(a, b, ([s]) => assert.equal(s.cells[1][0], 'bỏ'));
  for (const u of [a, b]) {
    assert.equal((await u.call('getCellSnapshot', 0, 499, 30)).displayText, 'xa A');
    assert.equal((await u.call('getCellSnapshot', 0, 499, 31)).displayText, 'xa B');
  }
  await b.type([2, 0, 'của Bình']);
  await converge(a, b, ([s]) => assert.equal(s.cells[2][0], 'của Bình'));
  assert.equal(await a.call('undo'), true);
  await converge(a, b, ([s]) =>
    assert.deepEqual(s.cells.slice(0, 3).map((row) => row[0]), ['giữ', '', 'của Bình']),
  );
});

/**
 * Asserts full-grid equality without extending the test's wait window.
 * On mismatch, polls up to 10 s to distinguish slow convergence from permanent divergence,
 * logs the outcome, and always rethrows the original assertion error.
 */
async function assertFullEqualWithDiag(leftFn, rightFn, label, { extraWaitMs = 10_000, pollMs = 100 } = {}) {
  try {
    assert.deepEqual(await leftFn(), await rightFn());
  } catch (err) {
    if (err?.code !== 'ERR_ASSERTION') throw err;
    const started = Date.now();
    const deadline = started + extraWaitMs;
    let matchedAfterMs = null;
    while (Date.now() < deadline) {
      const waitMs = Math.min(pollMs, Math.max(0, deadline - Date.now()));
      if (waitMs > 0) await new Promise((done) => setTimeout(done, waitMs));
      try {
        assert.deepEqual(await leftFn(), await rightFn());
        matchedAfterMs = Date.now() - started;
        break;
      } catch (pollErr) {
        if (pollErr?.code !== 'ERR_ASSERTION') break;
      }
    }
    const msg =
      matchedAfterMs !== null
        ? `[collab-diag] ${label}: khớp lại sau ${matchedAfterMs} ms`
        : `[collab-diag] ${label}: vẫn khác sau ${extraWaitMs} ms`;
    console.error(msg);
    throw err;
  }
}

const SEEDS = (process.env.COLLAB_SEEDS ?? '1,2,3,4').split(',').map(Number);
for (const seed of SEEDS) {
  test(`random concurrent editing converges (seed ${seed})`, async (t) => {
    let state = seed * 7919;
    const random = (n) => {
      state = (state * 1103515245 + 12345) % 2147483648;
      return Math.floor((state / 2147483648) * n);
    };
    const at = () => {
      const [startRow, startCol] = [random(8), random(4)];
      return { startRow, startCol, endRow: startRow + random(2), endCol: startCol + random(2) };
    };
    const edits = [
      () => ['setCellInput', 0, random(9), random(5), String(random(100))],
      () => ['setCellInput', 0, random(9), random(5), `=SUM(A1:B${1 + random(9)})+${random(9)}`],
      () => ['setCellInput', 0, random(9), random(5), `chữ ${random(100)}`],
      () => ['insertRows', 0, random(8), 1 + random(2)],
      () => ['deleteRows', 0, random(8), 1],
      () => ['insertCols', 0, random(4), 1],
      () => ['deleteCols', 0, random(4), 1],
      () => ['setRangeStyle', 0, at(), { bold: random(2) === 1, bgColor: '#FFEE00' }],
      () => ['clearRangeContents', 0, at()],
      () => ['fillRange', 0, { startRow: 0, startCol: 0, endRow: 0, endCol: 1 }, { startRow: 0, startCol: 0, endRow: 3, endCol: 1 }],
      () => ['undo'],
      () => ['redo'],
    ];
    const r = await room(t);
    const users = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
    await Promise.all(users.map(r.join));
    const [a, b] = users;
    for (let step = 0; step < 120; step++) {
      if (step === 40) await a.send('offline');
      if (step === 70) await a.send('online');
      await Promise.all(users.map((u) => u.call(...edits[random(edits.length)]())));
    }
    const full = (u) => u.send('view', { rows: 24, cols: 14 });
    await converge(a, b, () => {});
    await new Promise((done) => setTimeout(done, 500));
    await assertFullEqualWithDiag(() => full(a), () => full(b), `seed=${seed} a-vs-b`);
    // A third person who joins now must see the same workbook.
    const c = await user(t, 'Chi');
    await r.join(c);
    await converge(a, c, () => {});
    await assertFullEqualWithDiag(() => full(c), () => full(a), `seed=${seed} c-vs-a`);
  });
}

test('a long time offline: more edits than the server takes at once', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.send('offline');
  for (let row = 0; row < 600; row += 1) await a.type([row, 0, `dòng ${row}`]);
  await a.send('online');
  await converge(a, b, ([s]) => assert.equal(s.cells[5][0], 'dòng 5'));
  await b.waitFor(599, 0, 'dòng 599');
  for (let row = 0; row < 600; row += 1) {
    assert.equal((await b.call('getCellSnapshot', 0, row, 0)).displayText, `dòng ${row}`);
  }
});

test('a change larger than one network frame does not hold up the next ones', async (t) => {
  const r = await room(t);
  const [a, b, c] = await Promise.all([user(t, 'An'), user(t, 'Bình'), user(t, 'Chi')]);
  await r.join(a);
  await r.join(b);
  const long = (row) => `${row} `.padEnd(30_000, 'x');
  await a.type(...Array.from({ length: 600 }, (_, row) => [row, 0, long(row)]));
  await a.type([0, 1, 'sau đó']);
  await b.waitFor(0, 1, 'sau đó');
  await b.waitFor(599, 0, long(599));
  await r.join(c);
  await c.waitFor(0, 1, 'sau đó');
  await c.waitFor(599, 0, long(599));
});

const rg = (startRow, startCol, endRow, endCol) => ({ startRow, startCol, endRow, endCol });
const SPLIT = { delimiters: ',', mergeDelimiters: false, quote: '"', breaks: null, formats: ['general', 'general'] };
const SUBTOTAL = { groupCol: 13, function: 9, cols: [14], replace: true, groupLabel: '{} Cộng', grandLabel: 'Tổng cộng' };
const WIDE = { rows: 9, cols: 16 };
/** One edit of the page, announced to the room. */
const act = async (u, method, ...args) => {
  const out = await u.call(method, ...args);
  await u.send('sendAll');
  return out;
};
const lines = (s) => s.cells.map((row) => row.join('|'));
/** A 16-column row from `{ column: text }`. */
const row = (cells = {}) => Array.from({ length: 16 }, (_, c) => cells[c] ?? '').join('|');
const grid = (...rows) => [...rows, ...Array(9 - rows.length).fill(row())];
/** Both screens identical and showing exactly `expected` (nine rows of sixteen columns). */
const settle = (a, b, expected) => converge(a, b, ([s]) => assert.deepEqual(lines(s), expected), WIDE);
const undo = async (u) => {
  assert.equal(await u.call('undo'), true, `${u.name} has something to undo`);
  await u.send('sendAll');
};

test("split, remove duplicates, sort and subtotals by two people at once; undo only takes back one's own", async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.type([0, 0, 'a,1'], [1, 0, 'b,2'], [2, 0, 'c,3'], [0, 3, 'x'], [1, 3, 'y'], [2, 3, 'x'], [3, 3, 'z']);
  await b.type([0, 6, 'c'], [1, 6, 'a'], [2, 6, 'b']);
  await b.type([0, 13, 'g1'], [1, 13, 'g1'], [2, 13, 'g2'], [0, 14, '1'], [1, 14, '2'], [2, 14, '5']);
  const start = grid(
    row({ 0: 'a,1', 3: 'x', 6: 'c', 13: 'g1', 14: '1' }),
    row({ 0: 'b,2', 3: 'y', 6: 'a', 13: 'g1', 14: '2' }),
    row({ 0: 'c,3', 3: 'x', 6: 'b', 13: 'g2', 14: '5' }),
    row({ 3: 'z' }),
  );
  await settle(a, b, start);

  // 1. Same moment: An splits text to columns, Bình sorts.
  await Promise.all([
    act(a, 'splitText', 0, rg(0, 0, 2, 0), SPLIT, { row: 0, col: 0 }),
    act(b, 'sortRange', 0, rg(0, 6, 2, 6), [{ col: 6, by: 'value', descending: false }]),
  ]);
  const split = grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 0: 'c', 1: '3', 3: 'x', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 3: 'z' }),
  );
  await settle(a, b, split);

  // 2. Same moment: An removes duplicates, Bình adds subtotals (which inserts rows).
  const [removed] = await Promise.all([
    act(a, 'removeDuplicates', 0, rg(0, 3, 3, 3), [3]),
    act(b, 'addSubtotals', 0, rg(0, 13, 2, 14), SUBTOTAL),
  ]);
  assert.equal(removed, 1);
  const both = grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 13: 'g1 Cộng', 14: '3' }),
    row({ 0: 'c', 1: '3', 3: 'z', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 13: 'g2 Cộng', 14: '5' }),
    row({ 13: 'Tổng cộng', 14: '8' }),
  );
  await settle(a, b, both);

  // An undoes: first the duplicates come back (Bình's subtotals stay), then the split goes
  // (Bình's sort and subtotals stay).
  await undo(a);
  await settle(a, b, grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 13: 'g1 Cộng', 14: '3' }),
    row({ 0: 'c', 1: '3', 3: 'x', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 13: 'g2 Cộng', 14: '5' }),
    row({ 13: 'Tổng cộng', 14: '8' }),
    row({ 3: 'z' }),
  ));
  await undo(a);
  await settle(a, b, grid(
    row({ 0: 'a,1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b,2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 13: 'g1 Cộng', 14: '3' }),
    row({ 0: 'c,3', 3: 'x', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 13: 'g2 Cộng', 14: '5' }),
    row({ 13: 'Tổng cộng', 14: '8' }),
    row({ 3: 'z' }),
  ));
  // Bình undoes: the subtotals go (An's work was already taken back), then the sort.
  await undo(b);
  await settle(a, b, grid(
    row({ 0: 'a,1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b,2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 0: 'c,3', 3: 'x', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 3: 'z' }),
  ));
  await undo(b);
  await settle(a, b, start);
});

test('split, remove duplicates, sort and subtotals by two people at once; the one who undoes second still only takes back their own', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.type([0, 0, 'a,1'], [1, 0, 'b,2'], [2, 0, 'c,3'], [0, 3, 'x'], [1, 3, 'y'], [2, 3, 'x'], [3, 3, 'z']);
  await b.type([0, 6, 'c'], [1, 6, 'a'], [2, 6, 'b']);
  await b.type([0, 13, 'g1'], [1, 13, 'g1'], [2, 13, 'g2'], [0, 14, '1'], [1, 14, '2'], [2, 14, '5']);
  const start = grid(
    row({ 0: 'a,1', 3: 'x', 6: 'c', 13: 'g1', 14: '1' }),
    row({ 0: 'b,2', 3: 'y', 6: 'a', 13: 'g1', 14: '2' }),
    row({ 0: 'c,3', 3: 'x', 6: 'b', 13: 'g2', 14: '5' }),
    row({ 3: 'z' }),
  );
  await settle(a, b, start);

  // 1. Same moment: An splits text to columns, Bình sorts.
  await Promise.all([
    act(a, 'splitText', 0, rg(0, 0, 2, 0), SPLIT, { row: 0, col: 0 }),
    act(b, 'sortRange', 0, rg(0, 6, 2, 6), [{ col: 6, by: 'value', descending: false }]),
  ]);
  const split = grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 0: 'c', 1: '3', 3: 'x', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 3: 'z' }),
  );
  await settle(a, b, split);

  // 2. Same moment: An removes duplicates, Bình adds subtotals (which inserts rows).
  const [removed] = await Promise.all([
    act(a, 'removeDuplicates', 0, rg(0, 3, 3, 3), [3]),
    act(b, 'addSubtotals', 0, rg(0, 13, 2, 14), SUBTOTAL),
  ]);
  assert.equal(removed, 1);
  const both = grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 13: 'g1 Cộng', 14: '3' }),
    row({ 0: 'c', 1: '3', 3: 'z', 6: 'c', 13: 'g2', 14: '5' }),
    row({ 13: 'g2 Cộng', 14: '5' }),
    row({ 13: 'Tổng cộng', 14: '8' }),
  );
  await settle(a, b, both);

  // Bình undoes first: the subtotals go and the sort goes, An's split and duplicates stay.
  await undo(b);
  await settle(a, b, grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'a', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'b', 13: 'g1', 14: '2' }),
    row({ 0: 'c', 1: '3', 3: 'z', 6: 'c', 13: 'g2', 14: '5' }),
  ));
  await undo(b);
  await settle(a, b, grid(
    row({ 0: 'a', 1: '1', 3: 'x', 6: 'c', 13: 'g1', 14: '1' }),
    row({ 0: 'b', 1: '2', 3: 'y', 6: 'a', 13: 'g1', 14: '2' }),
    row({ 0: 'c', 1: '3', 3: 'z', 6: 'b', 13: 'g2', 14: '5' }),
  ));
  // Then An: duplicates come back, the split goes.
  await undo(a);
  await undo(a);
  await settle(a, b, start);
});

test('Regression #30 #4: oversized edit rejected with FRAME_TOO_LARGE does not wedge subsequent edits on real server', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a, { maxFrameBytes: 4096 });
  await r.join(b);

  await a.type([0, 0, 'before']);
  await b.waitFor(0, 0, 'before');

  // 6,000-char string exceeds client A's 4096-byte frame limit and must be dropped from outbox
  await a.type([1, 0, 'X'.repeat(6000)]);

  // Subsequent small edit MUST reach B cleanly
  await a.type([2, 0, 'after']);
  await b.waitFor(2, 0, 'after');
  assert.equal(await a.send('state'), 'connected');
});

test('Regression #30 #16: LanCollabClient aborts handshake immediately when SERVER_WELCOME exceeds maxFrameBytes', async (t) => {
  const book = new WasmBackendAdapter({ wasmModule: loadWasmModule });
  await book.init();
  book.setCellInput(0, 0, 0, 'A'.repeat(2000));
  const r = await room(t, { xlsx: await book.saveXlsx() });
  const a = await user(t, 'An');
  const start = Date.now();
  await assert.rejects(
    () => r.join(a, { maxFrameBytes: 256, handshakeTimeoutMs: 5000 }),
    /FRAME_TOO_LARGE|exceeds|limit/i,
  );
  assert.ok(Date.now() - start < 3000, 'handshake must abort immediately without waiting for timeout or reconnect loop');
});

test('Regression #43: Filter by Color syncs across collaborators and undoes cleanly', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.type([0, 0, 'Mục'], [1, 0, 'Vàng'], [2, 0, 'Thường']);
  await a.call('setRangeStyle', 0, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }, { bgColor: '#FEF3C7' });
  await a.call('setAutoFilterRange', 0, { startRow: 0, startCol: 0, endRow: 2, endCol: 0 });
  await a.call('setFilterColor', 0, 0, true, '#FEF3C7');
  await a.send('sendAll');

  for (const end = Date.now() + 8000; Date.now() < end; await new Promise((done) => setTimeout(done, 50))) {
    const hidden2 = await b.call('isRowHidden', 0, 2);
    const active = (await b.call('getColumnColors', 0, 0)).active;
    if (hidden2 && active?.cellColor === true && active.color?.toUpperCase() === '#FEF3C7') break;
  }
  assert.equal(await b.call('isRowHidden', 0, 1), false);
  assert.equal(await b.call('isRowHidden', 0, 2), true);
  assert.deepEqual((await b.call('getColumnColors', 0, 0)).active, { cellColor: true, color: '#FEF3C7' });

  assert.equal(await a.call('undo'), true);
  await a.send('sendAll');
  for (const end = Date.now() + 8000; Date.now() < end; await new Promise((done) => setTimeout(done, 50))) {
    if (!(await b.call('isRowHidden', 0, 2))) break;
  }
  assert.equal(await b.call('isRowHidden', 0, 2), false);
});


test('a chart reaches the others and a late joiner, follows a row inserted at the same time, and its maker can undo it', async (t) => {
  const r = await room(t);
  const [a, b] = await Promise.all([user(t, 'An'), user(t, 'Bình')]);
  await r.join(a);
  await r.join(b);
  await a.type([0, 0, 'Tháng'], [0, 1, 'Thu'], [1, 0, 'T1'], [1, 1, '5'], [2, 0, 'T2'], [2, 1, '7']);
  await b.waitFor(2, 1, '7');

  const [{ name }] = await a.call('listSheets');
  const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>'${name}'!$B$2:$B$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  await Promise.all([a.call('setChart', 0, null, xml, { x: 200, y: 20, w: 300, h: 200 }), b.call('insertRows', 0, 1, 1)]);
  await Promise.all([a.send('sendAll'), b.send('sendAll')]);

  const chartsOf = async (u) => {
    const drawings = (await u.call('getSheetDrawings', 0)).filter((d) => d.chart);
    return Promise.all(drawings.map(async (d) => JSON.parse(await u.call('getChart', 0, d.id)).refs[0]));
  };
  const settled = async (u, check) => {
    for (const end = Date.now() + 8000; ; await new Promise((wait) => setTimeout(wait, 100))) {
      try {
        check(await chartsOf(u));
        return;
      } catch (err) {
        if (Date.now() > end) throw err;
      }
    }
  };
  const moved = (charts) => {
    assert.deepEqual(charts.map(({ f, v }) => [f.replace(/^.*!/, ''), v]), [['$B$3:$B$4', [5, 7]]]);
  };
  await settled(a, moved);
  await settled(b, moved);
  const c = await user(t, 'Chi');
  await r.join(c);
  await settled(c, moved);

  await a.call('undo');
  await a.send('sendAll');
  for (const u of [a, b, c]) await settled(u, (charts) => assert.deepEqual(charts, []));
  assert.equal((await b.call('getCellSnapshot', 0, 3, 1)).displayText, '7');
});
