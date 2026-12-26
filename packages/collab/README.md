# `@rspreadsheet/collab`

Local-first LAN WebSocket collaboration client, `RSWS v1` binary frame codec, and IndexedDB/Memory offline operation store for **RSpreadsheet**.

Implements the `@rspreadsheet/plugin-sdk` `SyncAdapterSession` and `SyncAdapterPlugin` interfaces for connecting to `rspreadsheet-server`.

> **Note:** `@rspreadsheet/collab` is at version `0.1.0` and is not published to npm yet. Build from the [RSpreadsheet monorepo](https://github.com/Ndqitisme/RSpreadSheet) and pack locally with `pnpm pack`.

## Usage

```ts
import {
  LanCollabClient,
  createOfflineOpStore,
  createLanCollabPlugin,
} from '@rspreadsheet/collab';

const store = await createOfflineOpStore({ dbName: 'rspreadsheet-demo-lan' });
const client = new LanCollabClient(
  {
    endpointUrl: 'ws://127.0.0.1:8787/ws/demo-lan',
    roomId: 'demo-lan',
    displayName: 'Alice',
    auth: { kind: 'pin', token: '482910' },
  },
  { store },
);

client.subscribe({
  onStateChange: (state) => console.log('Sync state:', state),
  onDelta: (envelope) => {
    // Apply envelope.delta to your WasmBackendAdapter / WorkbookEngine
  },
  onPresence: (peers) => console.log('Active peers:', peers.length),
});

const initialStateVector = new Uint8Array(0);
await client.connect(initialStateVector);
```

Or register as a `SyncAdapterPlugin` with `<r-spreadsheet>` / `<RSpreadsheet plugins={[createLanCollabPlugin()]} />`.

## Subpath Exports

| Subpath | Contents |
| --- | --- |
| `@rspreadsheet/collab` | Full client, offline store, RSWS v1 protocol codec, and types |
| `@rspreadsheet/collab/client` | `LanCollabClient`, `createLanCollabPlugin`, `LAN_COLLAB_PROTOCOL_ID`, `LAN_COLLAB_PLUGIN_ID`, `MIN_PRESENCE_INTERVAL_MS`, `computeBackoffWithJitter` |
| `@rspreadsheet/collab/storage` | `createOfflineOpStore`, `IndexedDbOpStore`, `MemoryOpStore`, `OfflineStoreError` |
| `@rspreadsheet/collab/protocol` | `encodeRswsFrame`, `decodeRswsFrame`, `RSWS_PROTOCOL_VERSION`, `MAX_RSWS_FRAME_BYTES`, `RswsFrameType`, `RswsErrorCode`, `RswsProtocolError`, `isRetryableRswsErrorCode` |
| `@rspreadsheet/collab/types` | Shared sync session, presence, and WebSocket DI types |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
