/**
 * Verifies WebAssembly runtime trap recovery (`PROMPT.md` §4A):
 * a `WebAssembly.RuntimeError` (`unreachable` / out-of-bounds memory trap) must never poison
 * subsequent `initWasm()` / `loadWasmModule()` / `WorkbookEngine.load_bytes()` calls.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import initWasm, {
  WasmEngineError,
  WorkbookEngine,
  getWasmMemory,
  isWasmTrapError,
  loadWasmModule,
  resetWasmRuntime,
  memory as liveExportedMemory,
} from '../dist/index.js';

/**
 * Minimal valid WebAssembly module exporting a single `trap()` function that executes `unreachable`:
 *   (module (func (export "trap") unreachable))
 */
const UNREACHABLE_WASM_MODULE = new Uint8Array([
  0x00, 0x61, 0x73, 0x6d, // magic `\0asm`
  0x01, 0x00, 0x00, 0x00, // version 1
  0x01, 0x04, 0x01, 0x60, 0x00, 0x00, // type section: () -> ()
  0x03, 0x02, 0x01, 0x00, // function section: func 0 uses type 0
  0x07, 0x08, 0x01, 0x04, 0x74, 0x72, 0x61, 0x70, 0x00, 0x00, // export "trap" -> func 0
  0x0a, 0x05, 0x01, 0x03, 0x00, 0x00, 0x0b, // code section: 0 locals, `unreachable` (0x00), `end` (0x0b)
]);

const { instance: trapHelperInstance } = await WebAssembly.instantiate(UNREACHABLE_WASM_MODULE);
const triggerRealWasmUnreachable = trapHelperInstance.exports.trap;

// Self-check: prove our trap helper genuinely throws a native WebAssembly.RuntimeError
assert.throws(
  () => triggerRealWasmUnreachable(),
  (err) => err instanceof WebAssembly.RuntimeError && /unreachable/i.test(err.message),
);

function createValidSampleXlsx() {
  const src = new WorkbookEngine('vi-VN');
  try {
    src.set_cell_input(0, 0, 0, 'Đơn hàng nhãn mác — 中文测试 𠀀', 1000);
    src.set_cell_input(0, 1, 0, '125', 1001);
    src.set_cell_input(0, 2, 0, '=A2 * 4', 1002);
    return src.save_xlsx();
  } finally {
    src.free();
  }
}

test('1. Explicit resetWasmRuntime() re-instantiates a brand-new WebAssembly.Instance and linear memory', async () => {
  const b1 = await initWasm();
  const mem1 = b1.memory;
  assert.ok(mem1 instanceof WebAssembly.Memory);
  assert.equal(getWasmMemory(), mem1);
  assert.equal(liveExportedMemory, mem1);

  const validXlsx = createValidSampleXlsx();
  const staleEngine = new WorkbookEngine('vi-VN');
  staleEngine.set_cell_input(0, 0, 0, 'trước khi reset', 100);

  resetWasmRuntime();

  assert.equal(liveExportedMemory, undefined);
  assert.throws(
    () => getWasmMemory(),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_NOT_INITIALIZED',
  );
  assert.throws(
    () => new WorkbookEngine('vi-VN'),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_NOT_INITIALIZED',
  );
  assert.throws(
    () => staleEngine.sheet_count(),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_ENGINE_FREED',
  );
  // Stale handle cleanup must stay completely safe and idempotent after runtime reset
  staleEngine.free();
  staleEngine.free();

  // Next initWasm() cleanly loads a brand-new WASM instance with distinct WebAssembly.Memory
  const b2 = await loadWasmModule();
  const mem2 = b2.memory;
  assert.ok(mem2 instanceof WebAssembly.Memory);
  assert.notEqual(mem2, mem1, 'Recovery must create a fresh WebAssembly.Memory, not reuse the old singleton');
  assert.equal(getWasmMemory(), mem2);
  assert.equal(liveExportedMemory, mem2);
  // Live getter on prior binding reference also observes the fresh memory
  assert.equal(b1.memory, mem2);

  const reloaded = WorkbookEngine.load_bytes(validXlsx, true);
  try {
    assert.equal(reloaded.get_cell_display(0, 0, 0), 'Đơn hàng nhãn mác — 中文测试 𠀀');
    assert.equal(reloaded.get_cell_display(0, 2, 0), '500');
  } finally {
    reloaded.free();
  }
});

test('2. Automatic recovery when a real WebAssembly.RuntimeError fires during WorkbookEngine.load_bytes()', async () => {
  const bBefore = await initWasm();
  const memBefore = bBefore.memory;
  const validXlsx = createValidSampleXlsx();
  const existingEngine = new WorkbookEngine('vi-VN');

  // Craft a Uint8Array whose `.length` getter executes a genuine WASM `unreachable` inside FFI marshaling
  const trappingPayload = new Uint8Array(16);
  Object.defineProperty(trappingPayload, 'length', {
    get() {
      triggerRealWasmUnreachable();
    },
  });

  let caught = null;
  try {
    WorkbookEngine.load_bytes(trappingPayload, false);
  } catch (err) {
    caught = err;
  }

  assert.ok(caught instanceof WasmEngineError, 'Trap must be wrapped in WasmEngineError');
  assert.equal(caught.code, 'WASM_RUNTIME_TRAP');
  assert.equal(isWasmTrapError(caught), true);
  assert.ok(caught.cause instanceof WebAssembly.RuntimeError);
  assert.equal(isWasmTrapError(caught.cause), true);

  // Runtime was automatically reset so callers know to re-initialize cleanly
  assert.equal(liveExportedMemory, undefined);
  assert.throws(
    () => getWasmMemory(),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_NOT_INITIALIZED',
  );
  // Old engine handle from the poisoned instance must not trap during cleanup
  existingEngine.free();

  // Subsequent loadWasmModule() + WorkbookEngine.load_bytes() succeeds on a fresh WASM instance
  const bAfter = await loadWasmModule();
  assert.notEqual(bAfter.memory, memBefore);
  const next = WorkbookEngine.load_bytes(validXlsx, true);
  try {
    assert.equal(next.get_cell_display(0, 0, 0), 'Đơn hàng nhãn mác — 中文测试 𠀀');
    assert.equal(next.get_cell_display(0, 2, 0), '500');
    const len = next.render_viewport(0, 0, 0, 640, 360, 1);
    assert.ok(len >= 32, 'Fresh WASM instance renders valid RSF1 viewport frame');
  } finally {
    next.free();
  }
});

test('3. Automatic recovery when WebAssembly.RuntimeError fires in instance and forwarded methods across repeated traps', async () => {
  await initWasm();
  const validXlsx = createValidSampleXlsx();

  // (a) Explicit instance method (`set_cell_input`) trapping via genuine WASM unreachable
  const memA = getWasmMemory();
  const engA = new WorkbookEngine('vi-VN');
  const trappingStr = {
    toString() {
      triggerRealWasmUnreachable();
    },
  };
  assert.throws(
    // @ts-expect-error deliberate adversarial object whose coercion executes WASM unreachable
    () => engA.set_cell_input(0, 0, 0, trappingStr, 1000),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_RUNTIME_TRAP',
  );
  engA.free();

  const bB = await initWasm();
  const memB = bB.memory;
  assert.notEqual(memB, memA);

  // (b) Dynamically forwarded method (`apply_styles`) trapping via genuine WASM unreachable
  const engB = WorkbookEngine.load_bytes(validXlsx, true);
  assert.throws(
    // @ts-expect-error deliberate adversarial object whose coercion executes WASM unreachable
    () => engB.apply_styles(0, trappingStr, 1000),
    (err) => err instanceof WasmEngineError && err.code === 'WASM_RUNTIME_TRAP',
  );
  engB.free();

  // (c) Second consecutive recovery yields yet another clean WASM instance & memory
  const bC = await loadWasmModule();
  assert.notEqual(bC.memory, memB);
  assert.equal(bB.memory, bC.memory, 'Prior binding live memory getter updates to the fresh memory');
  const engC = WorkbookEngine.load_bytes(validXlsx, true);
  try {
    assert.equal(engC.get_cell_display(0, 2, 0), '500');
  } finally {
    engC.free();
  }
});
