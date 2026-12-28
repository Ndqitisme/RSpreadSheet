/**
 * One collaborator in its own worker thread, so it has its own WebAssembly instance as a browser
 * tab does. Licensed under MIT OR Apache-2.0.
 */
import { parentPort, workerData } from 'node:worker_threads';
import { LanCollabClient } from '../../packages/collab/dist/index.js';
import { RSpreadsheetController, WasmBackendAdapter } from '../../packages/core/dist/index.js';
import { loadWasmModule } from '../../packages/wasm/dist/index.js';

const backend = new WasmBackendAdapter({ wasmModule: loadWasmModule });
await backend.init();
const controller = new RSpreadsheetController({ backend });
let sockets = [];
let blocked = false;

class Socket extends WebSocket {
  constructor(url) {
    super(blocked ? 'ws://127.0.0.1:9/ws/none' : url);
    sockets.push(this);
  }
}

const actions = {
  async join({ url, room, pin, name, maxFrameBytes, handshakeTimeoutMs }) {
    const client = new LanCollabClient(
      { endpointUrl: url, roomId: room, displayName: name, auth: { kind: 'pin', token: pin } },
      {
        WebSocket: Socket,
        ...(maxFrameBytes !== undefined ? { maxFrameBytes } : {}),
        ...(handshakeTimeoutMs !== undefined ? { handshakeTimeoutMs } : {}),
      },
    );
    controller.attachCollabSession(client, { displayName: name });
    await client.connect(backend.collabStateVector());
  },
  type({ cells, sheet = 0 }) {
    for (const [row, col, text] of cells) backend.setCellInput(sheet, row, col, text);
    return controller.broadcastLocalChanges();
  },
  /** An edit that the page did not announce. */
  call({ method, args }) {
    return backend[method](...args);
  },
  async sendAll() {
    await controller.broadcastLocalChanges();
  },
  async load({ bytes }) {
    await backend.loadBytes(bytes);
  },
  save: () => backend.saveXlsx(),
  /** Cuts the network; the client keeps retrying until `online`. */
  async offline() {
    blocked = true;
    for (const s of sockets) s.close();
    sockets = [];
    for (const end = Date.now() + 2000; controller.syncState === 'connected' && Date.now() < end; ) {
      await new Promise((r) => setTimeout(r, 10));
    }
  },
  online() {
    blocked = false;
  },
  state: () => controller.syncState,
  view({ rows = 6, cols = 5 } = {}) {
    return backend.listSheets().map(({ name, index }) => ({
      name,
      merges: backend.listMergedRegions(index),
      formats: backend.listConditionalFormats(index, { row: 0, col: 0 }),
      validations: backend.listDataValidations(index, { row: 0, col: 0 }),
      cells: Array.from({ length: rows }, (_, r) =>
        Array.from({ length: cols }, (_, c) => backend.getCellSnapshot(index, r, c).displayText),
      ),
    }));
  },
};

parentPort.on('message', async ({ id, action, args }) => {
  try {
    parentPort.postMessage({ id, value: await actions[action](args) });
  } catch (err) {
    parentPort.postMessage({ id, error: `${workerData}: ${err?.stack ?? err}` });
  }
});
parentPort.postMessage({ ready: true });
