/**
 * Repeatable timing of what a user waits for, on the shipped WebAssembly engine and the grid renderer.
 *
 *   node scripts/bench/engine-bench.mjs                          # every scenario, table on stdout
 *   node scripts/bench/engine-bench.mjs --only lookup,insert     # scenarios whose name contains a word
 *   node scripts/bench/engine-bench.mjs --json after.json        # keep the numbers
 *   node scripts/bench/engine-bench.mjs --compare before.json    # show them next to an earlier run
 *   node scripts/bench/engine-bench.mjs --root ../other-checkout # measure another built checkout
 *   node scripts/bench/engine-bench.mjs --scale 0.2              # smaller sheets, for a quick look
 *
 * Needs built packages: `pnpm --filter @rspreadsheet/wasm run build:wasm && pnpm -r run build`.
 * Every scenario also returns a checksum of calculated values, so two builds can be shown to agree.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const args = process.argv.slice(2);
const option = (name) => {
  const at = args.indexOf(`--${name}`);
  return at >= 0 ? args[at + 1] : undefined;
};
const root = path.resolve(option('root') ?? path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'));
const only = (option('only') ?? '').split(',').filter(Boolean);
const scale = Number(option('scale') ?? 1);
const load = (file) => import(pathToFileURL(path.join(root, file)).href);

const { loadWasmModule, getWasmMemory } = await load('packages/wasm/dist/index.js');
const { CanvasViewportRenderer, WasmBackendAdapter } = await load('packages/core/dist/index.js');

const NOW = Date.UTC(2026, 5, 1);
const loadStart = performance.now();
const wasm = await loadWasmModule();
const wasmStartMs = performance.now() - loadStart;

const rows = (n) => Math.max(50, Math.round(n * scale));
const results = [];

function record(name, ms, detail = '') {
  results.push({ name, ms: Math.round(ms * 1000) / 1000, detail });
  console.log(`${name.padEnd(58)} ${ms.toFixed(2).padStart(11)} ms  ${detail}`);
}

/** The best of `runs` timings: the least disturbed by the machine. */
function best(runs, fn) {
  let min = Infinity;
  for (let i = 0; i < runs; i += 1) {
    const start = performance.now();
    fn(i);
    min = Math.min(min, performance.now() - start);
  }
  return min;
}

function timed(fn) {
  const start = performance.now();
  const value = fn();
  return [performance.now() - start, value];
}

function checksum(engine, sheet = 0) {
  const bounds = engine.used_bounds(sheet);
  if (!bounds.length) return 'empty';
  const hash = createHash('sha1');
  const [r1, c1, r2, c2] = bounds;
  const last = Math.max(r1, r2 ?? r1);
  const right = Math.max(c1, c2 ?? c1);
  const step = Math.max(1, Math.floor(last / 400));
  for (let r = 0; r <= last; r += step) {
    for (let c = 0; c <= right; c += 1) hash.update(`${engine.get_cell_display(sheet, r, c)}\u0001`);
  }
  return hash.digest('hex').slice(0, 10);
}

function engineWith(tsv, at = [0, 0]) {
  const engine = new wasm.WorkbookEngine('en-US');
  engine.apply_batch_tsv(0, at[0], at[1], tsv, NOW);
  return engine;
}

function tsv(count, line) {
  const out = new Array(count);
  for (let r = 0; r < count; r += 1) out[r] = line(r, r + 1);
  return out.join('\n');
}

const customers = ['Nguyễn Văn An', 'Trần Thị Bình', 'Công ty Minh Phát', 'Lê Hoàng Cường', 'Acme Ltd', 'Phạm Thu Dung'];

/** An order ledger: text, dates, numbers and four row formulas per row. */
function ledger(n) {
  return tsv(
    n,
    (r, k) =>
      `DH-${String(r).padStart(6, '0')}\t2026-0${(r % 9) + 1}-1${r % 9}\t${customers[r % 6]} ${r % 700}\tSP-${r % 300}\t${(r % 40) + 1}\t${(r % 90) * 1500 + 12000}\t=E${k}*F${k}\t=ROUND(G${k}*0.08,0)\t=G${k}+H${k}\t=IF(I${k}>1000000,"Lớn","Nhỏ")\tGhi chú ${r % 50}`,
  );
}

const scenarios = {
  'open and save'() {
    const n = rows(30_000);
    const engine = engineWith(ledger(n));
    const label = `${n} rows x 11 columns, ${n * 4} formulas`;
    const [saveMs, bytes] = timed(() => engine.save_xlsx());
    record('save xlsx', saveMs, `${label}, ${(bytes.length / 1e6).toFixed(1)} MB`);
    engine.free();
    const [openMs, opened] = timed(() => wasm.WorkbookEngine.load_bytes(bytes, false));
    record('open xlsx', openMs, label);
    const sum = checksum(opened);
    record('first edit after opening', timed(() => opened.set_cell_input(0, 5, 4, '77', NOW))[0], label);
    record('later edits after opening', best(5, (i) => opened.set_cell_input(0, 6, 4, String(80 + i), NOW)), label);
    const [resaveMs] = timed(() => opened.save_xlsx());
    record('save xlsx after opening it', resaveMs, `checksum ${sum}`);
    opened.free();
  },
  'paste and edit'() {
    const n = rows(30_000);
    const text = ledger(n);
    const engine = new wasm.WorkbookEngine('en-US');
    record('paste 30k-row ledger as text', timed(() => engine.apply_batch_tsv(0, 0, 0, text, NOW))[0], `checksum ${checksum(engine)}`);
    record('type one input cell', best(10, (i) => engine.set_cell_input(0, 9, 4, String(i + 2), NOW)));
    record('type plain text', best(10, (i) => engine.set_cell_input(0, 9, 12, `x${i}`, NOW)));
    record('undo typing', best(5, () => engine.undo(NOW)));
    record('undo the whole paste', timed(() => { for (let i = 0; i < 20 && engine.undo(NOW); i += 1); })[0]);
    engine.free();
  },
  'copy and fill'() {
    const n = rows(20_000);
    const engine = engineWith(ledger(n));
    engine.copy_range(0, new Uint32Array([0, 0, n - 1, 10]), false);
    record('copy and paste 20k rows with formulas', timed(() => engine.paste(0, new Uint32Array([n + 5, 0, n + 5, 0]), 'all', 'none', false, false, NOW))[0], `checksum ${checksum(engine)}`);
    record('undo that paste', timed(() => engine.undo(NOW))[0]);
    record('clear 20k rows', timed(() => engine.clear_range(0, new Uint32Array([0, 0, n - 1, 3]), NOW))[0]);
    record('undo clear', timed(() => engine.undo(NOW))[0], `checksum ${checksum(engine)}`);
    record('bold 20k x 11 cells', timed(() => engine.apply_styles(0, `0 0 ${n - 1} 10\tb=1`, NOW))[0]);
    engine.free();
  },
  structure() {
    const n = rows(30_000);
    const engine = engineWith(ledger(n));
    engine.set_cell_input(0, 0, 13, `=SUM(I1:I${n})`, NOW);
    engine.set_cell_input(0, 1, 13, '=SUM(I:I)', NOW);
    record('insert one row near the top', timed(() => engine.insert_rows(0, 10, 1, NOW))[0], `${n * 4} formulas`);
    record('undo insert row', timed(() => engine.undo(NOW))[0]);
    record('delete one row near the top', timed(() => engine.delete_rows(0, 10, 1, NOW))[0]);
    record('undo delete row', timed(() => engine.undo(NOW))[0]);
    record('insert one column', timed(() => engine.insert_cols(0, 3, 1, NOW))[0]);
    record('undo insert column', timed(() => engine.undo(NOW))[0], `checksum ${checksum(engine)}`);
    engine.free();
  },
  'structure with ranges'() {
    const n = rows(10_000);
    const engine = engineWith(tsv(n, (r, k) => `${r}\t${r % 7}\t=SUM(A${k}:B${k})\t=SUM($A$1:A${k})`));
    record('insert row, 10k row sums and running totals', timed(() => engine.insert_rows(0, 10, 1, NOW))[0], `checksum ${checksum(engine)}`);
    record('undo insert row, running totals', timed(() => engine.undo(NOW))[0]);
    engine.free();
  },
  'sort and filter'() {
    const n = rows(30_000);
    const engine = engineWith(`Mã\tNgày\tKhách\tSP\tSL\tGiá\tTiền\n${tsv(n, (r, k) => `DH-${(r * 7919) % n}\t2026-01-0${(r % 9) + 1}\t${customers[r % 6]} ${(r * 31) % 700}\tSP-${r % 300}\t${(r * 13) % 97}\t${(r % 90) * 1500}\t=E${k + 1}*F${k + 1}`)}`);
    record('sort 30k rows by a text column', timed(() => {
      const range = new Uint32Array([1, 0, n, 6]);
      const texts = engine.sort_texts(0, range, new Uint32Array([2]));
      const ranks = new Uint32Array(texts.length);
      texts.map((_, i) => i).sort((a, b) => (texts[a] < texts[b] ? -1 : 1)).forEach((id, i) => { ranks[id] = i; });
      engine.sort_range(0, range, new Uint32Array([2, 0, 0, 0]), ranks, NOW);
    })[0]);
    record('undo sort', timed(() => engine.undo(NOW))[0], `checksum ${checksum(engine)}`);
    engine.set_auto_filter(0, new Uint32Array([0, 0, n, 6]), NOW);
    record('open the filter list of a column', best(3, () => engine.column_values(0, 2)));
    record('filter 30k rows', timed(() => engine.filter_column(0, 3, ['SP-1', 'SP-2', 'SP-7'], NOW))[0]);
    record('find text in 30k rows', best(3, () => engine.find(0, 'minh phát 12', false)));
    record('status bar sums of a 30k selection', best(3, () => engine.aggregates(0, new Uint32Array([1, 4, n, 6]))));
    engine.free();
  },
  lookups() {
    const n = rows(10_000);
    const table = tsv(n, (r) => `SKU-${String(r).padStart(6, '0')}\t${r * 3}\t\tSKU-${String((r * 7) % n).padStart(6, '0')}`);
    const cases = {
      'VLOOKUP exact': (k) => `=VLOOKUP(D${k},$A$1:$B$${n},2,FALSE)`,
      'IFERROR(VLOOKUP)': (k) => `=IFERROR(VLOOKUP(D${k},$A$1:$B$${n},2,FALSE),"")`,
      'INDEX/MATCH': (k) => `=INDEX($B$1:$B$${n},MATCH(D${k},$A$1:$A$${n},0))`,
      'XLOOKUP whole column': (k) => `=XLOOKUP(D${k},A:A,B:B)`,
      'VLOOKUP approximate': (k) => `=VLOOKUP(D${k},$A$1:$B$${n},2,TRUE)`,
    };
    for (const [name, formula] of Object.entries(cases)) {
      const engine = engineWith(table);
      record(`${name}, enter 10k formulas`, timed(() => engine.apply_batch_tsv(0, 0, 4, tsv(n, (r, k) => formula(k)), NOW))[0], `checksum ${checksum(engine)}`);
      record(`${name}, change one table value`, timed(() => engine.set_cell_input(0, 5, 1, '99', NOW))[0]);
      engine.free();
    }
  },
  'conditional sums'() {
    const n = rows(10_000);
    const data = tsv(n, (r) => `N${(r * 31) % 3000}\t${r % 12}\t${r}`);
    const cases = {
      'running total SUM($C$1:C_n)': (k) => `=SUM($C$1:C${k})`,
      'share of total C/SUM(C)': (k) => `=C${k}/SUM($C$1:$C$${n})`,
      'COUNTIF, duplicate check over the column': (k) => `=COUNTIF($A$1:$A$${n},A${k})`,
      'COUNTIF, running duplicate number': (k) => `=COUNTIF($A$1:A${k},A${k})`,
      'SUMIFS over two columns': (k) => `=SUMIFS($C$1:$C$${n},$A$1:$A$${n},A${k},$B$1:$B$${n},B${k})`,
      'RANK in the column': (k) => `=RANK(C${k},$C$1:$C$${n})`,
      'IF(COUNTIF>1)': (k) => `=IF(COUNTIF($A$1:$A$${n},A${k})>1,"Trùng","")`,
    };
    for (const [name, formula] of Object.entries(cases)) {
      const engine = engineWith(data);
      record(`${name}, enter 10k formulas`, timed(() => engine.apply_batch_tsv(0, 0, 4, tsv(n, (r, k) => formula(k)), NOW))[0], `checksum ${checksum(engine)}`);
      record(`${name}, change one value`, timed(() => engine.set_cell_input(0, 5, 2, '99', NOW))[0]);
      engine.free();
    }
  },
  'many dependents'() {
    const n = rows(30_000);
    const engine = engineWith(tsv(n, (r, k) => `${r}\t=A${k}*$J$1\t${r ? `=C${k - 1}+A${k}` : '=A1'}`));
    engine.set_cell_input(0, 0, 9, '1.1', NOW);
    record('change a rate used by 30k formulas', best(3, (i) => engine.set_cell_input(0, 0, 9, String(1.2 + i / 10), NOW)));
    record('change the top of a 30k running balance', best(3, (i) => engine.set_cell_input(0, 0, 0, String(5 + i), NOW)), `checksum ${checksum(engine)}`);
    engine.free();
  },
  'scroll and paint'() {
    const n = rows(30_000);
    const engine = engineWith(ledger(n));
    const h = 24;
    const metrics = engine.sheet_metrics(0);
    void metrics;
    let frame = 0;
    const encode = (step) => {
      const start = performance.now();
      const frames = 200;
      for (let i = 0; i < frames; i += 1) {
        frame += step;
        engine.render_viewport(0, 0, (frame * h) % (n * h * 0.9), 1900, 1000, 1);
      }
      return (performance.now() - start) / frames;
    };
    encode(1);
    record('encode one scrolled frame, 1900x1000', encode(3), 'average of 200 frames');
    engine.free();
  },
  async 'grid renderer'() {
    const n = rows(20_000);
    const backend = new WasmBackendAdapter({ wasmModule: loadWasmModule, localeId: 'en-US' });
    await backend.init();
    backend.wasmEngine.apply_batch_tsv(0, 0, 0, ledger(n), NOW);
    let drawCalls = 0;
    const canvasOf = (width, height) => {
      const target = { width, height, style: {} };
      const state = { font: '', fillStyle: '', canvas: target };
      const ctx = new Proxy(state, {
        get(obj, key) {
          if (key === 'measureText') return (text) => ({ width: text.length * 7 });
          if (key === 'createLinearGradient') return () => ({ addColorStop() {} });
          if (key in obj) return obj[key];
          return () => { drawCalls += 1; };
        },
        set(obj, key, value) { obj[key] = value; return true; },
      });
      target.getContext = () => ctx;
      return target;
    };
    const canvas = canvasOf(1900, 1000);
    const renderer = new CanvasViewportRenderer({
      canvas, backend, reducedMotion: true, createOffscreenCanvas: canvasOf, doc: null, win: null,
      requestFrame: () => 1, cancelFrame: () => {},
    });
    renderer.setViewport({ scrollX: 0, scrollY: 0, viewportWidth: 1900, viewportHeight: 1000, dpr: 1 });
    renderer.renderNow();
    const frames = 300;
    const run = (step) => {
      const start = performance.now();
      drawCalls = 0;
      for (let i = 1; i <= frames; i += 1) {
        renderer.setViewport({ scrollY: 2000 + i * step });
        renderer.renderNow();
      }
      return (performance.now() - start) / frames;
    };
    run(20);
    record('scroll by a few pixels, script time per frame', run(20), `${Math.round(drawCalls / frames)} canvas calls per frame`);
    record('scroll by a page, script time per frame', run(900), `${Math.round(drawCalls / frames)} canvas calls per frame`);
    renderer.dispose();
    backend.dispose();
  },
};

record('start the WebAssembly engine', wasmStartMs, `${(readFileSync(path.join(root, 'packages/wasm/dist/pkg/rspreadsheet_wasm_bg.wasm')).length / 1e6).toFixed(2)} MB`);
for (const [name, run] of Object.entries(scenarios)) {
  if (only.length && !only.some((word) => name.includes(word))) continue;
  console.log(`\n# ${name}`);
  try {
    await run();
  } catch (error) {
    console.log(`  FAILED: ${error?.stack ?? error}`);
    process.exitCode = 1;
  }
}
record('WebAssembly memory at the end', getWasmMemory().buffer.byteLength / 1e6, 'MB, not ms');

if (option('json')) writeFileSync(option('json'), `${JSON.stringify(results, null, 1)}\n`);
if (option('compare')) {
  const before = new Map(JSON.parse(readFileSync(option('compare'), 'utf8')).map((r) => [r.name, r]));
  console.log('\n| Scenario | Before | After | Change |\n|---|---:|---:|---:|');
  for (const now of results) {
    const was = before.get(now.name);
    if (!was) continue;
    const ratio = was.ms / now.ms;
    const same = /checksum (\w+)/.exec(was.detail)?.[1] === /checksum (\w+)/.exec(now.detail)?.[1];
    console.log(`| ${now.name} | ${was.ms.toFixed(1)} | ${now.ms.toFixed(1)} | ${ratio >= 1 ? `${ratio.toFixed(1)}x faster` : `${(1 / ratio).toFixed(1)}x slower`}${same ? '' : ' (VALUES DIFFER)'} |`);
  }
}
