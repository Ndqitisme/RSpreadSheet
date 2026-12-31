import test from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { chmodSync, mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { request as httpRequest } from 'node:http';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  SERVER_ENV_VARS,
  ServerBinaryNotFoundError,
  buildServerArgs,
  buildServerEnv,
  resolveServerBinaryPath,
  startRSpreadsheetServer,
} from '../dist/index.js';

const PACKAGE_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const BIN_NAME = process.platform === 'win32' ? 'rspreadsheet-server.exe' : 'rspreadsheet-server';

function createFakeBinary(filePath) {
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, process.platform === 'win32' ? 'MZ-fake' : '#!/bin/sh\nexit 0\n');
  if (process.platform !== 'win32') {
    chmodSync(filePath, 0o755);
  }
  return filePath;
}

function httpGet(url, headers = {}) {
  return new Promise((resolvePromise, rejectPromise) => {
    const req = httpRequest(
      url,
      { method: 'GET', headers: { connection: 'close', ...headers }, timeout: 3000 },
      (res) => {
      res.setEncoding('utf8');
      let body = '';
      res.on('data', (chunk) => {
        body += chunk;
      });
      res.on('end', () => {
        resolvePromise({ statusCode: res.statusCode ?? 0, body });
      });
    });
    req.on('timeout', () => req.destroy(new Error('HTTP request timed out')));
    req.on('error', rejectPromise);
    req.end();
  });
}

function runNodeCli(args, envOverrides = undefined) {
  const cliPath = join(PACKAGE_ROOT, 'dist', 'cli.js');
  const env = envOverrides ? { ...process.env, ...envOverrides } : process.env;
  return new Promise((resolvePromise) => {
    execFile(process.execPath, [cliPath, ...args], { shell: false, env }, (err, stdout, stderr) => {
      const exitCode =
        err && typeof err.code === 'number'
          ? err.code
          : err
            ? 1
            : 0;
      resolvePromise({ exitCode, stdout, stderr });
    });
  });
}

function isPidAlive(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err && err.code === 'EPERM';
  }
}

test('buildServerArgs maps non-secret options to exact Rust CLI flags and keeps secrets out of argv', () => {
  const options = {
    bind: '127.0.0.1',
    port: 8787,
    room: 'budget_2026-Q4',
    dataDir: '/var/lib/rspreadsheet',
    xlsx: '/var/lib/rspreadsheet/budget.xlsx',
    staticDir: '/srv/rspreadsheet-ui',
    saveIntervalSecs: 45,
    allowedOrigins: ['http://maychu:3000', 'http://192.168.1.10:3000'],
    pin: '482910',
    token: 'super-secret-rw-token',
    readOnlyToken: 'super-secret-ro-token',
    hmacSecret: 'ultra-secret-hmac-key-0123456789',
  };

  const args = buildServerArgs(options);
  assert.deepEqual(args, [
    '--bind',
    '127.0.0.1',
    '--port',
    '8787',
    '--room',
    'budget_2026-Q4',
    '--data-dir',
    '/var/lib/rspreadsheet',
    '--xlsx',
    '/var/lib/rspreadsheet/budget.xlsx',
    '--static-dir',
    '/srv/rspreadsheet-ui',
    '--save-interval-secs',
    '45',
    '--allowed-origin',
    'http://maychu:3000',
    '--allowed-origin',
    'http://192.168.1.10:3000',
  ]);

  // Verify zero secret flags or secret values leak into argv.
  const joinedArgs = args.join(' ');
  for (const forbidden of [
    '--pin',
    '--token',
    '--read-only-token',
    '--hmac-secret',
    options.pin,
    options.token,
    options.readOnlyToken,
    options.hmacSecret,
  ]) {
    assert.equal(
      joinedArgs.includes(forbidden),
      false,
      `Secret or secret flag "${forbidden}" MUST NOT appear in argv`,
    );
  }

  // Verify secrets are delivered through RSPREADSHEET_* env vars.
  const env = buildServerEnv(options, { EXISTING: 'ok' });
  assert.equal(env.EXISTING, 'ok');
  assert.equal(env[SERVER_ENV_VARS.PIN], '482910');
  assert.equal(env[SERVER_ENV_VARS.TOKEN], 'super-secret-rw-token');
  assert.equal(env[SERVER_ENV_VARS.READ_ONLY_TOKEN], 'super-secret-ro-token');
  assert.equal(env[SERVER_ENV_VARS.HMAC_SECRET], 'ultra-secret-hmac-key-0123456789');
});

test('buildServerArgs and buildServerEnv enforce strict boundary validation', () => {
  // Port bounds
  assert.doesNotThrow(() => buildServerArgs({ port: 0 }));
  assert.doesNotThrow(() => buildServerArgs({ port: 65535 }));
  assert.throws(() => buildServerArgs({ port: -1 }), RangeError);
  assert.throws(() => buildServerArgs({ port: 65536 }), RangeError);
  assert.throws(() => buildServerArgs({ port: 80.5 }), RangeError);
  assert.throws(() => buildServerArgs({ port: Number.NaN }), RangeError);

  // saveIntervalSecs bounds
  assert.doesNotThrow(() => buildServerArgs({ saveIntervalSecs: 0 }));
  assert.throws(() => buildServerArgs({ saveIntervalSecs: -1 }), RangeError);
  assert.throws(() => buildServerArgs({ saveIntervalSecs: 1.25 }), RangeError);

  // allowedOrigins validation (exact scheme://host[:port], no wildcard *)
  assert.doesNotThrow(() =>
    buildServerArgs({
      allowedOrigins: ['http://maychu:3000', 'https://app.corp.local', 'http://[::1]:3000'],
    }),
  );
  for (const badOrigin of [
    '',
    '   ',
    '*',
    'http://*',
    'https://*.corp.local',
    'maychu:3000',
    'ws://maychu:3000',
    'http://maychu:3000/path',
    'http://maychu:3000?a=1',
    'http://user@maychu:3000',
    'http://maychu:0',
    'http://maychu:70000',
  ]) {
    assert.throws(
      () => buildServerArgs({ allowedOrigins: [badOrigin] }),
      RangeError,
      `Expected allowedOrigins=[${JSON.stringify(badOrigin)}] to throw RangeError`,
    );
  }

  // Bind IP validation (IPv4 & IPv6)
  assert.doesNotThrow(() => buildServerArgs({ bind: '0.0.0.0' }));
  assert.doesNotThrow(() => buildServerArgs({ bind: '::1' }));
  assert.throws(() => buildServerArgs({ bind: 'localhost' }), RangeError);
  assert.throws(() => buildServerArgs({ bind: '999.0.0.1' }), RangeError);

  // Room ID validation (path traversal & Windows reserved device names blocked)
  assert.throws(() => buildServerArgs({ room: '../escape' }), RangeError);
  assert.throws(() => buildServerArgs({ room: 'CON' }), RangeError);
  assert.throws(() => buildServerArgs({ room: 'a'.repeat(65) }), RangeError);

  // Secret validation
  assert.throws(() => buildServerEnv({ pin: '12345' }, {}), RangeError);
  assert.throws(() => buildServerEnv({ pin: '12ab56' }, {}), RangeError);
  assert.throws(() => buildServerEnv({ token: '   ' }, {}), RangeError);
  assert.throws(
    () => buildServerEnv({ token: 'same-secret', readOnlyToken: 'same-secret' }, {}),
    RangeError,
  );
  assert.throws(() => buildServerEnv({ hmacSecret: '' }, {}), RangeError);
  assert.throws(() => buildServerEnv({ hmacSecret: '   ' }, {}), RangeError);
  assert.throws(() => buildServerEnv({ hmacSecret: '\t  ' }, {}), RangeError);
  assert.throws(() => buildServerEnv({ hmacSecret: 'bad\nsecret' }, {}), RangeError);
  assert.equal(
    buildServerEnv({ hmacSecret: '  my passphrase with spaces  ' }, {})[SERVER_ENV_VARS.HMAC_SECRET],
    'my passphrase with spaces',
  );
});

test('resolveServerBinaryPath follows exact priority order and gives actionable errors when missing', () => {
  const sandbox = mkdtempSync(join(tmpdir(), 'rspreadsheet-bin-resolve-'));
  try {
    const pkgRoot = join(sandbox, 'repo', 'packages', 'server');
    const repoRoot = join(sandbox, 'repo');
    const pathDir = join(sandbox, 'path-bin');
    mkdirSync(pkgRoot, { recursive: true });
    mkdirSync(pathDir, { recursive: true });

    const baseOpts = {
      env: { PATH: pathDir },
      platform: process.platform,
      arch: process.arch,
      cwd: pkgRoot,
      packageRoot: pkgRoot,
    };

    // 0. Missing everywhere -> clear ServerBinaryNotFoundError with build/install instructions
    assert.throws(
      () => resolveServerBinaryPath(undefined, baseOpts),
      (err) => {
        assert.ok(err instanceof ServerBinaryNotFoundError);
        assert.match(err.message, /cargo build --release/i);
        assert.match(err.message, /RSPREADSHEET_SERVER_BIN/);
        assert.ok(err.searchedPaths.length >= 3);
        return true;
      },
    );

    // 5. Found on PATH
    const pathBin = createFakeBinary(join(pathDir, BIN_NAME));
    assert.equal(resolveServerBinaryPath(undefined, baseOpts), pathBin);

    // 4b. Monorepo target/w2b-server/release/ beats PATH
    const w2bBin = createFakeBinary(join(repoRoot, 'target', 'w2b-server', 'release', BIN_NAME));
    assert.equal(resolveServerBinaryPath(undefined, baseOpts), w2bBin);

    // 4a. Monorepo target/release/ beats target/w2b-server/release/
    const releaseBin = createFakeBinary(join(repoRoot, 'target', 'release', BIN_NAME));
    assert.equal(resolveServerBinaryPath(undefined, baseOpts), releaseBin);

    // 3. Bundled packages/server/bin/<platform>-<arch>/ beats monorepo target/release/
    const bundledBin = createFakeBinary(
      join(pkgRoot, 'bin', `${process.platform}-${process.arch}`, BIN_NAME),
    );
    assert.equal(resolveServerBinaryPath(undefined, baseOpts), bundledBin);

    // 2. RSPREADSHEET_SERVER_BIN beats bundled binary
    const envBin = createFakeBinary(join(sandbox, 'custom-env', BIN_NAME));
    assert.equal(
      resolveServerBinaryPath(undefined, {
        ...baseOpts,
        env: { ...baseOpts.env, [SERVER_ENV_VARS.BINARY]: envBin },
      }),
      envBin,
    );

    // 2 (error). Missing RSPREADSHEET_SERVER_BIN fails fast instead of silently falling back
    assert.throws(
      () =>
        resolveServerBinaryPath(undefined, {
          ...baseOpts,
          env: { ...baseOpts.env, [SERVER_ENV_VARS.BINARY]: join(sandbox, 'does-not-exist') },
        }),
      ServerBinaryNotFoundError,
    );

    // 1. Explicit path beats RSPREADSHEET_SERVER_BIN
    const explicitBin = createFakeBinary(join(sandbox, 'explicit', BIN_NAME));
    assert.equal(
      resolveServerBinaryPath(explicitBin, {
        ...baseOpts,
        env: { ...baseOpts.env, [SERVER_ENV_VARS.BINARY]: envBin },
      }),
      explicitBin,
    );

    // 1 (error). Missing explicit path fails fast instead of falling back
    assert.throws(
      () => resolveServerBinaryPath(join(sandbox, 'missing-explicit'), baseOpts),
      ServerBinaryNotFoundError,
    );
  } finally {
    rmSync(sandbox, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

test('CLI handles --help and --version cleanly', async () => {
  const versionRes = await runNodeCli(['--version']);
  assert.equal(versionRes.exitCode, 0);
  const { version } = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
  assert.equal(versionRes.stdout.trim(), `rspreadsheet-server ${version}`);

  const helpRes = await runNodeCli(['--help']);
  assert.equal(helpRes.exitCode, 0);
  assert.match(helpRes.stdout, /--bind <IP>/);
  assert.match(helpRes.stdout, /--save-interval-secs <SECS>/);
  assert.match(helpRes.stdout, /--allowed-origin <ORIGIN>/);
  assert.match(helpRes.stdout, /RSPREADSHEET_ALLOWED_ORIGINS/);
  assert.match(helpRes.stdout, /RSPREADSHEET_PIN/);
  assert.match(helpRes.stdout, /RSPREADSHEET_HMAC_SECRET/);
});

test('integration: startRSpreadsheetServer boots real Rust binary, answers /health, enforces env PIN, and stops with 0 zombies', async (t) => {
  let binaryPath;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch {
    t.skip('Native rspreadsheet-server binary not present in workspace target/');
    return;
  }

  const dataDir = mkdtempSync(join(tmpdir(), 'rspreadsheet-server-live-'));
  const stdoutLines = [];
  let handle = null;

  try {
    handle = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'live-smoke',
      dataDir,
      pin: '482910',
      saveIntervalSecs: 0,
      startupTimeoutMs: 10_000,
      onStdout: (line) => stdoutLines.push(line),
    });

    assert.ok(handle.pid > 0, 'Expected valid OS PID');
    assert.ok(handle.port > 0 && handle.port <= 65535, 'Expected ephemeral bound port');
    assert.equal(handle.host, '127.0.0.1');
    assert.equal(handle.pin, '482910');
    assert.equal(
      stdoutLines.join('\n').includes('482910'),
      false,
      'Configured PIN MUST NOT appear in server stdout/logs',
    );
    assert.equal(handle.isRunning(), true);
    assert.ok(handle.lanUrls.some((u) => u.includes(`:${handle.port}/s/live-smoke`)));
    assert.ok(handle.wsUrls.some((u) => u.includes(`:${handle.port}/ws/live-smoke`)));

    // Initial health parsed on startup + live HTTP GET /health check
    assert.equal(handle.health.status, 'ok');
    assert.equal(handle.health.protocol, 'rsws-v2');
    assert.equal(handle.health.protocol_version, 2);

    const liveHealth = await httpGet(handle.healthUrl);
    assert.equal(liveHealth.statusCode, 200);
    const parsedHealth = JSON.parse(liveHealth.body);
    assert.equal(parsedHealth.status, 'ok');
    assert.equal(parsedHealth.protocol, 'rsws-v2');

    // Verify PIN injected via RSPREADSHEET_PIN env (never argv) is active on the real server
    const unauthRoom = await httpGet(`${handle.url}/api/rooms/live-smoke/info`);
    assert.equal(unauthRoom.statusCode, 401);

    const authRoom = await httpGet(`${handle.url}/api/rooms/live-smoke/info`, {
      'x-room-pin': '482910',
    });
    assert.equal(authRoom.statusCode, 200);
    const roomInfo = JSON.parse(authRoom.body);
    assert.equal(roomInfo.room_id, 'live-smoke');
    assert.equal(roomInfo.role, 'read_write');

    // Graceful shutdown + zero zombie verification
    const stopRes = await handle.stop(5_000);
    assert.equal(stopRes.forced, false, 'Expected clean termination without forced kill');
    assert.equal(handle.isRunning(), false);
    assert.equal(isPidAlive(handle.pid), false, `Child PID ${handle.pid} must not remain alive`);

    // Idempotent second stop()
    const secondStop = await handle.stop();
    assert.deepEqual(secondStop, stopRes);

    // Port is no longer serving
    await assert.rejects(() => httpGet(handle.healthUrl));
    handle = null;
  } finally {
    if (handle !== null) {
      await handle.stop(3_000);
    }
    rmSync(dataDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

test('integration: auto-generated CSPRNG PIN, Bearer/RO tokens via env (hidden from OS argv), and clean error on invalid staticDir', async (t) => {
  let binaryPath;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch {
    t.skip('Native rspreadsheet-server binary not present in workspace target/');
    return;
  }

  // 1. Auto-generated CSPRNG PIN when no auth option is provided (injected via env, never printed to piped stdout)
  const dataDirPin = mkdtempSync(join(tmpdir(), 'rspreadsheet-server-autopin-'));
  const pinStdoutLines = [];
  let pinHandle = null;
  try {
    pinHandle = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'auto-pin-room',
      dataDir: dataDirPin,
      saveIntervalSecs: 0,
      startupTimeoutMs: 10_000,
      onStdout: (line) => pinStdoutLines.push(line),
    });

    assert.match(pinHandle.pin ?? '', /^[0-9]{6}$/, 'Expected generated 6-digit CSPRNG PIN');
    assert.equal(
      pinStdoutLines.join('\n').includes(pinHandle.pin),
      false,
      'Auto-generated PIN MUST NOT be leaked to piped stdout/logs',
    );
    const roomRes = await httpGet(`${pinHandle.url}/api/rooms/auto-pin-room/info`, {
      'x-room-pin': pinHandle.pin,
    });
    assert.equal(roomRes.statusCode, 200);

    await pinHandle.stop(5_000);
    assert.equal(isPidAlive(pinHandle.pid), false);
    pinHandle = null;
  } finally {
    if (pinHandle !== null) await pinHandle.stop(3_000);
    rmSync(dataDirPin, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }

  // 2. Bearer RW & RO tokens via env: verify RBAC + verify secrets never appear in OS CommandLine
  const dataDirTok = mkdtempSync(join(tmpdir(), 'rspreadsheet-server-tok-'));
  const rwToken = 'rw-secret-token-9f8e7d6c';
  const roToken = 'ro-secret-token-1a2b3c4d';
  let tokHandle = null;
  try {
    tokHandle = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'token-room',
      dataDir: dataDirTok,
      token: rwToken,
      readOnlyToken: roToken,
      saveIntervalSecs: 0,
      startupTimeoutMs: 10_000,
    });

    assert.equal(tokHandle.pin, null);

    // Inspect actual OS process command line to confirm zero secret exposure
    if (process.platform === 'win32') {
      const cmdline = await new Promise((resolveCmd, rejectCmd) => {
        execFile(
          'powershell.exe',
          [
            '-NoProfile',
            '-Command',
            `(Get-CimInstance Win32_Process -Filter "ProcessId = ${tokHandle.pid}").CommandLine`,
          ],
          { shell: false },
          (err, stdout) => (err ? rejectCmd(err) : resolveCmd(stdout)),
        );
      });
      assert.equal(cmdline.includes(rwToken), false, 'RW token MUST NOT appear in Win32_Process CommandLine');
      assert.equal(cmdline.includes(roToken), false, 'RO token MUST NOT appear in Win32_Process CommandLine');
    }

    const rwRes = await httpGet(`${tokHandle.url}/api/rooms/token-room/info`, {
      authorization: `Bearer ${rwToken}`,
    });
    assert.equal(rwRes.statusCode, 200);
    assert.equal(JSON.parse(rwRes.body).role, 'read_write');

    const roRes = await httpGet(`${tokHandle.url}/api/rooms/token-room/info`, {
      authorization: `Bearer ${roToken}`,
    });
    assert.equal(roRes.statusCode, 200);
    assert.equal(JSON.parse(roRes.body).role, 'read_only');

    await tokHandle.stop(5_000);
    assert.equal(isPidAlive(tokHandle.pid), false);
    tokHandle = null;
  } finally {
    if (tokHandle !== null) await tokHandle.stop(3_000);
    rmSync(dataDirTok, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }

  // 3. Premature startup error (missing staticDir) rejects cleanly with stderr context
  const dataDirBad = mkdtempSync(join(tmpdir(), 'rspreadsheet-server-bad-'));
  try {
    await assert.rejects(
      () =>
        startRSpreadsheetServer({
          binaryPath,
          bind: '127.0.0.1',
          port: 0,
          dataDir: dataDirBad,
          staticDir: join(dataDirBad, 'non-existent-static-dir'),
          startupTimeoutMs: 5_000,
        }),
      /exited prematurely during startup/i,
    );
  } finally {
    rmSync(dataDirBad, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

test('regression #4: CLI rejects empty secret= values with exit 2 and does not misread flag values as -h/-V', async () => {
  for (const flag of ['--pin', '--token', '--read-only-token', '--hmac-secret']) {
    const emptyEq = await runNodeCli([`${flag}=`]);
    assert.equal(emptyEq.exitCode, 2, `Expected exit 2 for ${flag}=`);
    assert.match(emptyEq.stderr, new RegExp(`Missing value after ${flag}`, 'i'));

    const spaceEq = await runNodeCli([`${flag}=   `]);
    assert.equal(spaceEq.exitCode, 2, `Expected exit 2 for whitespace ${flag}=`);
    assert.match(spaceEq.stderr, new RegExp(`Missing value after ${flag}`, 'i'));
  }

  // Passing `-h` or `-V` as the value of a preceding flag MUST NOT trigger --help / --version.
  const missingBin = join(tmpdir(), 'rspreadsheet-nonexistent-bin-check');
  const tokenDashH = await runNodeCli(['--token', '-h'], {
    [SERVER_ENV_VARS.BINARY]: missingBin,
  });
  assert.equal(tokenDashH.exitCode, 1);
  assert.equal(tokenDashH.stdout, '');

  const dataDirDashV = await runNodeCli(['--data-dir', '-V'], {
    [SERVER_ENV_VARS.BINARY]: missingBin,
  });
  assert.equal(dataDirDashV.exitCode, 1);
  assert.equal(dataDirDashV.stdout, '');
});

test('regression #3: startRSpreadsheetServer rejects cleanly with 0 uncaughtException when cwd does not exist', async () => {
  const sandbox = mkdtempSync(join(tmpdir(), 'rspreadsheet-missing-cwd-'));
  const fakeBin = createFakeBinary(join(sandbox, BIN_NAME));
  const missingCwd = join(sandbox, 'does-not-exist-cwd');
  const uncaught = [];
  const onUncaught = (err) => {
    uncaught.push(err);
  };
  process.on('uncaughtException', onUncaught);

  try {
    await assert.rejects(
      () =>
        startRSpreadsheetServer({
          binaryPath: fakeBin,
          cwd: missingCwd,
          port: 0,
          startupTimeoutMs: 3_000,
        }),
      /Failed to (launch|spawn) rspreadsheet-server/i,
    );

    // Wait past next ticks to confirm no delayed unhandled 'error' event fires.
    await new Promise((r) => setTimeout(r, 150));
    assert.equal(uncaught.length, 0, `Unexpected uncaughtException(s): ${uncaught.map(String).join('; ')}`);
  } finally {
    process.off('uncaughtException', onUncaught);
    rmSync(sandbox, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

test('regression #2: occupied port rejects with AddrInUse instead of returning a dead handle pointing at the existing server', async (t) => {
  let binaryPath;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch {
    t.skip('Native rspreadsheet-server binary not present in workspace target/');
    return;
  }

  const dataDir1 = mkdtempSync(join(tmpdir(), 'rspreadsheet-port-occ-1-'));
  const dataDir2 = mkdtempSync(join(tmpdir(), 'rspreadsheet-port-occ-2-'));
  let server1 = null;
  let server2 = null;

  try {
    server1 = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'owner-room',
      dataDir: dataDir1,
      pin: '112233',
      saveIntervalSecs: 0,
      startupTimeoutMs: 10_000,
    });

    assert.equal(server1.isRunning(), true);
    const occupiedPort = server1.port;

    // Second server binding the exact occupied port MUST reject cleanly (never probe server1's /health).
    await assert.rejects(
      async () => {
        server2 = await startRSpreadsheetServer({
          binaryPath,
          bind: '127.0.0.1',
          port: occupiedPort,
          room: 'conflict-room',
          dataDir: dataDir2,
          pin: '445566',
          saveIntervalSecs: 0,
          startupTimeoutMs: 5_000,
        });
      },
      (err) => {
        assert.match(err.message, /exited prematurely during startup/i);
        assert.match(
          err.message,
          /(address already in use|only one usage of each socket address|10048|failed to start|bind)/i,
        );
        return true;
      },
    );
    assert.equal(server2, null, 'Must not return a handle when the child failed to bind');

    // Original server must remain healthy and unaffected.
    assert.equal(server1.isRunning(), true);
    const h = await server1.checkHealth();
    assert.equal(h.status, 'ok');

    await server1.stop(5_000);
    assert.equal(isPidAlive(server1.pid), false);
    server1 = null;
  } finally {
    if (server2 !== null) await server2.stop(3_000);
    if (server1 !== null) await server1.stop(3_000);
    rmSync(dataDir1, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
    rmSync(dataDir2, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

test('regression #48 #4: whitespace hmacSecret option is rejected and whitespace RSPREADSHEET_HMAC_SECRET env falls back cleanly to auto PIN', async (t) => {
  await assert.rejects(
    () => startRSpreadsheetServer({ hmacSecret: '   ', port: 0 }),
    RangeError,
  );

  let binaryPath;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch {
    t.skip('Native rspreadsheet-server binary not present in workspace target/');
    return;
  }

  const dataDir = mkdtempSync(join(tmpdir(), 'rspreadsheet-hmac-ws-'));
  let handle = null;
  try {
    handle = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'hmac-ws-room',
      dataDir,
      saveIntervalSecs: 0,
      startupTimeoutMs: 10_000,
      env: { [SERVER_ENV_VARS.HMAC_SECRET]: '   ' },
    });

    assert.match(
      handle.pin ?? '',
      /^[0-9]{6}$/,
      'Whitespace RSPREADSHEET_HMAC_SECRET must fall back to auto-generated 6-digit PIN',
    );
    const res = await httpGet(`${handle.url}/api/rooms/hmac-ws-room/info`, {
      'x-room-pin': handle.pin,
    });
    assert.equal(res.statusCode, 200);
    await handle.stop(5_000);
    assert.equal(isPidAlive(handle.pid), false);
    handle = null;
  } finally {
    if (handle !== null) await handle.stop(3_000);
    rmSync(dataDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

function rawWsUpgrade(port, path, host, origin) {
  return new Promise((resolvePromise, rejectPromise) => {
    const headers = {
      Host: host,
      Connection: 'Upgrade',
      Upgrade: 'websocket',
      'Sec-WebSocket-Version': '13',
      'Sec-WebSocket-Key': 'dGhlIHNhbXBsZSBub25jZQ==',
    };
    if (origin !== undefined) {
      headers.Origin = origin;
    }
    const req = httpRequest(
      {
        host: '127.0.0.1',
        port,
        path,
        method: 'GET',
        headers,
        timeout: 3_000,
      },
      (res) => {
        res.resume();
        resolvePromise(res.statusCode ?? 0);
      },
    );
    req.on('upgrade', (res, socket) => {
      socket.destroy();
      resolvePromise(res.statusCode ?? 101);
    });
    req.on('timeout', () => req.destroy(new Error('WS upgrade timed out')));
    req.on('error', rejectPromise);
    req.end();
  });
}

test('integration: Bug 2 allowedOrigins, built-in https://rspreadsheet.local, env var, wildcard rejection, and stderr log', async (t) => {
  let binaryPath;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch {
    t.skip('Native rspreadsheet-server binary not present in workspace target/');
    return;
  }

  // 1. CLI --allowed-origin via startRSpreadsheetServer({ allowedOrigins })
  const dataDir1 = mkdtempSync(join(tmpdir(), 'rspreadsheet-origin-cli-'));
  const stderrLines1 = [];
  let handle1 = null;
  try {
    handle1 = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'origin-room',
      dataDir: dataDir1,
      pin: '246810',
      saveIntervalSecs: 0,
      allowedOrigins: ['http://maychu:3000', 'http://192.168.1.10:3000'],
      startupTimeoutMs: 10_000,
      onStderr: (line) => stderrLines1.push(line),
    });

    assert.equal(
      await rawWsUpgrade(handle1.port, '/ws/origin-room', `127.0.0.1:${handle1.port}`, 'https://rspreadsheet.local'),
      101,
    );
    assert.equal(
      await rawWsUpgrade(handle1.port, '/ws/origin-room', 'maychu:8787', 'http://maychu:3000'),
      101,
    );
    assert.equal(
      await rawWsUpgrade(handle1.port, '/ws/origin-room', '192.168.1.20:8787', 'http://192.168.1.10:3000'),
      101,
    );
    assert.equal(
      await rawWsUpgrade(handle1.port, '/ws/origin-room', `127.0.0.1:${handle1.port}`, undefined),
      101,
    );
    assert.equal(
      await rawWsUpgrade(handle1.port, '/ws/origin-room', `127.0.0.1:${handle1.port}`, 'null'),
      403,
    );
    assert.equal(
      await rawWsUpgrade(handle1.port, '/ws/origin-room', `127.0.0.1:${handle1.port}`, 'https://evil.example'),
      403,
    );

    // Wait briefly for stderr pipe flush, then confirm server logged blocked Origin & allow hint.
    await new Promise((r) => setTimeout(r, 100));
    const joinedStderr = stderrLines1.join('\n');
    assert.match(joinedStderr, /https:\/\/evil\.example/);
    assert.match(joinedStderr, /--allowed-origin/);

    await handle1.stop(5_000);
    handle1 = null;
  } finally {
    if (handle1 !== null) await handle1.stop(3_000);
    rmSync(dataDir1, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }

  // 2. RSPREADSHEET_ALLOWED_ORIGINS environment variable
  const dataDir2 = mkdtempSync(join(tmpdir(), 'rspreadsheet-origin-env-'));
  let handle2 = null;
  try {
    handle2 = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'origin-env',
      dataDir: dataDir2,
      pin: '246810',
      saveIntervalSecs: 0,
      env: {
        [SERVER_ENV_VARS.ALLOWED_ORIGINS]: 'http://maychu:3000, http://192.168.1.10:3000',
      },
      startupTimeoutMs: 10_000,
    });

    assert.equal(
      await rawWsUpgrade(handle2.port, '/ws/origin-env', 'maychu:8787', 'http://maychu:3000'),
      101,
    );
    assert.equal(
      await rawWsUpgrade(handle2.port, '/ws/origin-env', '192.168.1.20:8787', 'http://192.168.1.10:3000'),
      101,
    );
    assert.equal(
      await rawWsUpgrade(handle2.port, '/ws/origin-env', 'maychu:8787', 'https://evil.example'),
      403,
    );

    await handle2.stop(5_000);
    handle2 = null;
  } finally {
    if (handle2 !== null) await handle2.stop(3_000);
    rmSync(dataDir2, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }

  // 3. Wildcard '*' in RSPREADSHEET_ALLOWED_ORIGINS MUST fail startup cleanly
  const dataDir3 = mkdtempSync(join(tmpdir(), 'rspreadsheet-origin-wild-'));
  try {
    await assert.rejects(
      () =>
        startRSpreadsheetServer({
          binaryPath,
          bind: '127.0.0.1',
          port: 0,
          room: 'origin-wild',
          dataDir: dataDir3,
          pin: '246810',
          saveIntervalSecs: 0,
          env: { [SERVER_ENV_VARS.ALLOWED_ORIGINS]: '*' },
          startupTimeoutMs: 5_000,
        }),
      /exited prematurely during startup/i,
    );
  } finally {
    rmSync(dataDir3, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

function httpGetBuffer(url, headers = {}) {
  return new Promise((resolvePromise, rejectPromise) => {
    const req = httpRequest(
      url,
      { method: 'GET', headers: { connection: 'close', ...headers }, timeout: 5_000 },
      (res) => {
        const chunks = [];
        res.on('data', (chunk) => chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk)));
        res.on('end', () => {
          resolvePromise({ statusCode: res.statusCode ?? 0, body: Buffer.concat(chunks) });
        });
      },
    );
    req.on('timeout', () => req.destroy(new Error('HTTP binary request timed out')));
    req.on('error', rejectPromise);
    req.end();
  });
}

test('integration (L2-6): stop() gracefully flushes edited .xlsx to disk with saveIntervalSecs=0', async (t) => {
  let binaryPath;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch {
    t.skip('Native rspreadsheet-server binary not present in workspace target/');
    return;
  }

  let WasmBackendAdapter;
  let RSpreadsheetController;
  let LanCollabClient;
  let loadWasmModule;
  try {
    ({ WasmBackendAdapter, RSpreadsheetController } = await import('../../core/dist/index.js'));
    ({ LanCollabClient } = await import('../../collab/dist/index.js'));
    ({ loadWasmModule } = await import('../../wasm/dist/index.js'));
  } catch {
    t.skip('Workspace core/collab/wasm dist bundles not built');
    return;
  }

  const readA1 = async (bytes) => {
    const reader = new WasmBackendAdapter({ wasmModule: loadWasmModule });
    await reader.init();
    await reader.loadBytes(new Uint8Array(bytes));
    return reader.getCellSnapshot(0, 0, 0).displayText;
  };

  const dataDir = mkdtempSync(join(tmpdir(), 'rspreadsheet-l2-6-stop-'));
  const xlsxPath = join(dataDir, 'graceful-stop.xlsx');
  let handle = null;
  let client = null;

  try {
    const seed = new WasmBackendAdapter({ wasmModule: loadWasmModule });
    await seed.init();
    seed.setCellInput(0, 0, 0, '10');
    writeFileSync(xlsxPath, await seed.saveXlsx());
    assert.equal(await readA1(readFileSync(xlsxPath)), '10');

    handle = await startRSpreadsheetServer({
      binaryPath,
      bind: '127.0.0.1',
      port: 0,
      room: 'l2-6-stop',
      dataDir,
      xlsx: xlsxPath,
      pin: '482910',
      saveIntervalSecs: 0,
      startupTimeoutMs: 10_000,
    });

    const backend = new WasmBackendAdapter({ wasmModule: loadWasmModule });
    await backend.init();
    const controller = new RSpreadsheetController({ backend });
    client = new LanCollabClient({
      endpointUrl: handle.wsUrls[handle.wsUrls.length - 1],
      roomId: 'l2-6-stop',
      displayName: 'L2-6 Tester',
      auth: { kind: 'pin', token: '482910' },
    });
    controller.attachCollabSession(client, { displayName: 'L2-6 Tester' });
    await client.connect(backend.collabStateVector());

    assert.equal(backend.getCellSnapshot(0, 0, 0).displayText, '10');
    backend.setCellInput(0, 0, 0, '999');
    await controller.broadcastLocalChanges();

    // Confirm the edit reached server memory via live HTTP export before stopping.
    let liveA1 = '';
    for (let deadline = Date.now() + 5_000; Date.now() < deadline; ) {
      const exported = await httpGetBuffer(`${handle.url}/api/rooms/l2-6-stop/export.xlsx`, {
        'x-room-pin': '482910',
      });
      if (exported.statusCode === 200 && exported.body.length > 0) {
        liveA1 = await readA1(exported.body);
        if (liveA1 === '999') break;
      }
      await new Promise((r) => setTimeout(r, 50));
    }
    assert.equal(liveA1, '999', 'Server room must hold A1=999 in memory before stop()');

    // With saveIntervalSecs=0, the on-disk .xlsx must still have the original value before stop().
    assert.equal(
      await readA1(readFileSync(xlsxPath)),
      '10',
      'With saveIntervalSecs=0, .xlsx on disk should not be overwritten before graceful shutdown',
    );

    await client.disconnect();
    client = null;

    const stopRes = await handle.stop(5_000);
    assert.equal(stopRes.forced, false, 'Expected graceful shutdown without forced kill');
    assert.equal(stopRes.exitCode, 0, `Expected exitCode 0 on graceful shutdown, got ${String(stopRes.exitCode)}`);
    assert.equal(stopRes.signal, null, `Expected null signal on graceful shutdown, got ${String(stopRes.signal)}`);
    assert.equal(handle.isRunning(), false);
    assert.equal(isPidAlive(handle.pid), false);
    handle = null;

    // On-disk .xlsx MUST now reflect the flushed edit after graceful stop().
    assert.equal(
      await readA1(readFileSync(xlsxPath)),
      '999',
      'On-disk .xlsx must persist A1=999 flushed during graceful stop()',
    );
  } finally {
    if (client !== null) {
      await client.disconnect().catch(() => {});
    }
    if (handle !== null) {
      await handle.stop(3_000);
    }
    rmSync(dataDir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  }
});

test('timezone option validates UTC/±HH:MM/minutes and maps to --timezone CLI arg', () => {
  assert.deepEqual(buildServerArgs({ timezone: '+07:00' }), ['--timezone', '+07:00']);
  assert.deepEqual(buildServerArgs({ timezone: 'UTC' }), ['--timezone', 'UTC']);
  assert.deepEqual(buildServerArgs({ timezone: 420 }), ['--timezone', '+07:00']);
  assert.deepEqual(buildServerArgs({ timezone: -300 }), ['--timezone', '-05:00']);
  assert.equal(SERVER_ENV_VARS.TIMEZONE, 'RSPREADSHEET_TIMEZONE');

  for (const invalid of ['', 'Asia/Saigon', '+15:00', '-13:00', '+07:60', 841, -721]) {
    assert.throws(() => buildServerArgs({ timezone: invalid }), RangeError);
  }
});
