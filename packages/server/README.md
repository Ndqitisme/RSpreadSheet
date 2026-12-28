# `@rspreadsheet/server`

On-Premise & LAN CLI wrapper, zero-dependency Node.js lifecycle API, and Docker deployment bundle for the native Rust `rspreadsheet-server` (`RSWS v2` real-time collaboration server).

## Quick Start (CLI)

> **Package availability:** `@rspreadsheet/server` is not published to npm yet. Build it from the monorepo root (or install a local tarball created with `pnpm pack`), and always invoke it with the scoped name `@rspreadsheet/server` — never unscoped `rspreadsheet-server`.

Build the native server binary once from the monorepo root (or set `RSPREADSHEET_SERVER_BIN`):

```bash
cargo build --release -p rspreadsheet-server
```

Start a LAN collaboration server sharing a workbook directory or a single `.xlsx` file:

```bash
# Multi-room LAN server with a 6-digit PIN passed via environment variable
RSPREADSHEET_PIN=482910 npx @rspreadsheet/server --bind 0.0.0.0 --port 8787 --data-dir ./data

# Share a single .xlsx workbook with periodic atomic saves (every 30s + on Ctrl+C)
RSPREADSHEET_PIN=482910 npx @rspreadsheet/server --xlsx ./budget.xlsx --save-interval-secs 30
```

> **Security:** Pass `RSPREADSHEET_PIN`, `RSPREADSHEET_TOKEN`, `RSPREADSHEET_READ_ONLY_TOKEN`, and `RSPREADSHEET_HMAC_SECRET` via environment variables rather than CLI flags so credentials never appear in shell history or OS process listings. Configured PINs are never printed to stdout or logs, and auto-generated PINs are only printed when stdout is an interactive terminal — for headless, piped, or Docker deployments, always configure an explicit PIN, Bearer token, or HMAC secret.

## Programmatic Node.js API

```ts
import { startRSpreadsheetServer } from '@rspreadsheet/server';

const server = await startRSpreadsheetServer({
  bind: '127.0.0.1',
  port: 0, // OS-assigned free port
  room: 'q4-plan',
  dataDir: './data',
  pin: '482910', // Delivered via RSPREADSHEET_PIN env, never exposed in argv
  saveIntervalSecs: 30,
});

console.log('Health:', server.healthUrl, server.health);
console.log('LAN URLs:', server.lanUrls);
console.log('WebSocket URLs:', server.wsUrls);

// Graceful shutdown: flushes WAL, saves .xlsx atomically, and cleans up the child process.
await server.stop();
```

### Binary Auto-Resolution Order (`resolveServerBinaryPath`)

The `@rspreadsheet/server` npm package tarball does **not** ship prebuilt native `rspreadsheet-server` binaries (`bin/<platform>-<arch>/` is not included in `package.json` `files`). To run the CLI or `startRSpreadsheetServer()`, provide the native binary in one of the locations probed in strict priority order:

1. Explicit `explicitPath` / `options.binaryPath` (fails immediately if missing or not executable)
2. `RSPREADSHEET_SERVER_BIN` environment variable (fails immediately if set to a missing/non-executable path)
3. Bundled platform binary directory if populated locally: `packages/server/bin/<platform>-<arch>/rspreadsheet-server[.exe]`
4. Local monorepo release build outputs (walking up to 4 ancestor directories from the package root and `cwd`): `target/release/` then `target/w2b-server/release/` (built via `cargo build --release -p rspreadsheet-server`; debug `target/debug/` outputs are not used)
5. System `PATH`

If none of these exist, `ServerBinaryNotFoundError` is thrown with the searched locations and build/Docker instructions.

## Docker / On-Premise Deployment

Create a `.env` file alongside `packages/server/docker-compose.yml` (do **not** commit `.env`):

```dotenv
RSPREADSHEET_PORT=8787
RSPREADSHEET_PIN=482910
# Optional token/HMAC auth instead of PIN:
# RSPREADSHEET_TOKEN=replace-with-strong-random-token
# RSPREADSHEET_READ_ONLY_TOKEN=replace-with-viewer-token
# RSPREADSHEET_HMAC_SECRET=replace-with-32-byte-secret
```

Launch with Docker Compose (persists WAL & workbooks in the named volume `rspreadsheet-data:/data` inheriting non-root UID `10001` ownership, runs with `read_only: true`, enables `/health` check, and uses `SIGINT` for graceful WAL/XLSX flush on stop):

```bash
cd packages/server
docker compose up -d --build
curl http://127.0.0.1:8787/health
```

> **Host Bind Mount Note:** If you switch `rspreadsheet-data:/data` in `docker-compose.yml` to a host bind mount (`./data:/data`), make sure the host directory is writable by UID/GID `10001` before starting on Linux:
>
> ```bash
> mkdir -p ./data && sudo chown -R 10001:10001 ./data
> ```

## CLI Flags & Environment Variables

| CLI Flag | Environment Variable | Default | Description |
| --- | --- | --- | --- |
| `--bind <IP>` | `RSPREADSHEET_BIND` | `0.0.0.0` | Bind IPv4/IPv6 address |
| `--port <PORT>` | `RSPREADSHEET_PORT` | `8787` | TCP port (`0` = auto) |
| `--room <ROOM_ID>` | `RSPREADSHEET_ROOM` | — | Fixed room ID (`[a-zA-Z0-9_-]{1,64}`) |
| `--data-dir <DIR>` | `RSPREADSHEET_DATA_DIR` | `./rspreadsheet-data` | Durable `.rswal` WAL & workbook directory |
| `--xlsx <FILE>` | `RSPREADSHEET_XLSX` | — | Single `.xlsx` file with atomic `.xlsx.bak` saves |
| `--pin <6-DIGITS>` | `RSPREADSHEET_PIN` | CSPRNG PIN | 6-digit read-write room PIN |
| `--token <TOKEN>` | `RSPREADSHEET_TOKEN` | — | Read-write Bearer access token |
| `--read-only-token <TOKEN>` | `RSPREADSHEET_READ_ONLY_TOKEN` | — | Read-only viewer Bearer token |
| `--hmac-secret <SECRET>` | `RSPREADSHEET_HMAC_SECRET` | — | HMAC-SHA256 secret for signed `rsws1.*` tokens |
| `--static-dir <DIR>` | `RSPREADSHEET_STATIC_DIR` | — | Serve static web spreadsheet UI directory |
| `--allowed-origin <ORIGIN>` | `RSPREADSHEET_ALLOWED_ORIGINS` | Same-origin | Allowed WebSocket/CORS origins (repeatable CLI flag or comma-separated env var; wildcard `*` rejected) |
| `--timezone <OFFSET>` | `RSPREADSHEET_TIMEZONE` | `UTC` (`+00:00`) | Canonical room time zone for `TODAY()` / `NOW()` synced via `SERVER_WELCOME` (e.g. `UTC`, `+07:00`, `-05:00`, or offset minutes) |
| `--save-interval-secs <SECS>` | `RSPREADSHEET_SAVE_INTERVAL_SECS` | `30` | Periodic atomic `.xlsx` save interval (`0` = on exit) |

## License

Dual-licensed under [MIT](./LICENSE-MIT) OR [Apache-2.0](./LICENSE-APACHE).
