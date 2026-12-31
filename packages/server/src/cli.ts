#!/usr/bin/env node
/**
 * `@rspreadsheet/server` CLI entrypoint (`rspreadsheet-server`).
 *
 * Locates the native Rust `rspreadsheet-server` executable, moves any secret flags
 * (`--pin`, `--token`, `--read-only-token`, `--hmac-secret`) into `RSPREADSHEET_*`
 * environment variables so the child process `argv` stays secret-free, and forwards
 * termination signals cleanly.
 */

import { spawn } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { resolveServerBinaryPath, ServerBinaryNotFoundError } from './binary.js';
import { SERVER_ENV_VARS } from './options.js';

const SECRET_FLAG_TO_ENV: Readonly<Record<string, string>> = {
  '--pin': SERVER_ENV_VARS.PIN,
  '--token': SERVER_ENV_VARS.TOKEN,
  '--read-only-token': SERVER_ENV_VARS.READ_ONLY_TOKEN,
  '--hmac-secret': SERVER_ENV_VARS.HMAC_SECRET,
};

const NON_SECRET_VALUE_FLAGS: ReadonlySet<string> = new Set([
  '--bind',
  '--port',
  '--room',
  '--data-dir',
  '--xlsx',
  '--static-dir',
  '--save-interval-secs',
  '--timezone',
  '--allowed-origin',
]);

const WINDOWS_SIGINT_GRACE_MS = 5_000;

function readPackageVersion(): string {
  try {
    const pkgPath = resolve(dirname(fileURLToPath(import.meta.url)), '..', 'package.json');
    const parsed = JSON.parse(readFileSync(pkgPath, 'utf8')) as { version?: unknown };
    if (typeof parsed.version === 'string' && parsed.version.length > 0) {
      return parsed.version;
    }
    return 'unknown';
  } catch {
    return 'unknown';
  }
}

function formatHelp(version: string): string {
  return [
    `rspreadsheet-server ${version} (@rspreadsheet/server)`,
    'LAN / On-Premise Real-Time Spreadsheet Collaboration Server (RSWS v1)',
    '',
    'USAGE:',
    '  rspreadsheet-server [OPTIONS]',
    '',
    'OPTIONS (and matching ENVIRONMENT VARIABLES):',
    '  --bind <IP>                   Bind IP address [env: RSPREADSHEET_BIND] (default: 0.0.0.0)',
    '  --port <PORT>                 TCP port (0 = auto) [env: RSPREADSHEET_PORT] (default: 8787)',
    '  --room <ROOM_ID>              Room ID ([a-zA-Z0-9_-]{1,64}) [env: RSPREADSHEET_ROOM]',
    '  --data-dir <DIR>              Durable WAL & workbook directory [env: RSPREADSHEET_DATA_DIR]',
    '  --xlsx <FILE.xlsx>            Share a specific .xlsx file with atomic backup saves [env: RSPREADSHEET_XLSX]',
    '  --pin <6-DIGITS>              6-digit room PIN (auto-generated via CSPRNG if omitted) [env: RSPREADSHEET_PIN]',
    '  --token <TOKEN>               Read-write Bearer access token [env: RSPREADSHEET_TOKEN]',
    '  --read-only-token <TOKEN>     Read-only viewer Bearer token [env: RSPREADSHEET_READ_ONLY_TOKEN]',
    '  --hmac-secret <SECRET>        HMAC-SHA256 secret for signed rsws1.* tokens [env: RSPREADSHEET_HMAC_SECRET]',
    '  --static-dir <DIR>            Serve static web spreadsheet UI directory [env: RSPREADSHEET_STATIC_DIR]',
    '  --save-interval-secs <SECS>   Periodic atomic .xlsx save interval (0 = on exit) [env: RSPREADSHEET_SAVE_INTERVAL_SECS] (default: 30)',
    '  --timezone <OFFSET>           Room timezone for TODAY()/NOW() (UTC, ±HH:MM, or minutes -720..=840) [env: RSPREADSHEET_TIMEZONE] (default: UTC)',
    '  --allowed-origin <ORIGIN>     Allow extra WebSocket browser origin (repeatable, exact scheme://host[:port], no *) [env: RSPREADSHEET_ALLOWED_ORIGINS]',
    '  -h, --help                    Print help instructions',
    '  -V, --version                 Print version',
    '',
    'BINARY RESOLUTION:',
    `  Override executable path via ${SERVER_ENV_VARS.BINARY}=/path/to/rspreadsheet-server`,
    '',
    'SECURITY NOTE:',
    '  Prefer RSPREADSHEET_PIN / RSPREADSHEET_TOKEN / RSPREADSHEET_HMAC_SECRET environment variables',
    '  over CLI flags so secrets are never exposed in shell history or process listings.',
    '',
  ].join('\n');
}

type ParsedCliForward =
  | { readonly action: 'help' }
  | { readonly action: 'version' }
  | {
      readonly action: 'run';
      readonly args: string[];
      readonly env: Record<string, string>;
    };

function sanitizeCliForChild(
  rawArgs: readonly string[],
  baseEnv: Readonly<Record<string, string | undefined>>,
): ParsedCliForward {
  const env: Record<string, string> = {};
  for (const [key, value] of Object.entries(baseEnv)) {
    if (value !== undefined) {
      env[key] = value;
    }
  }

  const forwardedArgs: string[] = [];
  for (let i = 0; i < rawArgs.length; i += 1) {
    const arg = rawArgs[i];
    if (arg === undefined) continue;

    // Recognize help/version only in flag position (not when passed as a value to a preceding flag).
    if (arg === '-h' || arg === '--help') {
      return { action: 'help' };
    }
    if (arg === '-V' || arg === '--version') {
      return { action: 'version' };
    }

    // Handle `--pin=123456` style secret flags -> move to env; reject empty/whitespace values.
    const eqIndex = arg.indexOf('=');
    if (eqIndex > 0) {
      const flag = arg.slice(0, eqIndex);
      const envKey = SECRET_FLAG_TO_ENV[flag];
      if (envKey !== undefined) {
        const value = arg.slice(eqIndex + 1);
        if (value.trim().length === 0) {
          throw new Error(`Missing value after ${flag}`);
        }
        env[envKey] = value;
        continue;
      }
    }

    // Handle `--pin 123456` style secret flags -> move to env; reject missing/empty values.
    const envKey = SECRET_FLAG_TO_ENV[arg];
    if (envKey !== undefined) {
      const nextValue = rawArgs[i + 1];
      if (nextValue === undefined || nextValue.trim().length === 0) {
        throw new Error(`Missing value after ${arg}`);
      }
      env[envKey] = nextValue;
      i += 1;
      continue;
    }

    // Forward known non-secret value flags together with their argument so values like `-h` or `-V`
    // are not misinterpreted as CLI flags on the next iteration.
    if (NON_SECRET_VALUE_FLAGS.has(arg)) {
      forwardedArgs.push(arg);
      if (i + 1 < rawArgs.length) {
        const nextVal = rawArgs[i + 1];
        if (nextVal !== undefined) {
          forwardedArgs.push(nextVal);
        }
        i += 1;
      }
      continue;
    }

    forwardedArgs.push(arg);
  }

  return { action: 'run', args: forwardedArgs, env };
}

function main(): void {
  const rawArgs = process.argv.slice(2);
  const version = readPackageVersion();

  let parsed: ParsedCliForward;
  try {
    parsed = sanitizeCliForChild(rawArgs, process.env);
  } catch (err) {
    process.stderr.write(`Error: ${err instanceof Error ? err.message : String(err)}\n`);
    process.exitCode = 2;
    return;
  }

  if (parsed.action === 'help') {
    process.stdout.write(formatHelp(version));
    process.exitCode = 0;
    return;
  }

  if (parsed.action === 'version') {
    process.stdout.write(`rspreadsheet-server ${version}\n`);
    process.exitCode = 0;
    return;
  }

  let binaryPath: string;
  try {
    binaryPath = resolveServerBinaryPath();
  } catch (err) {
    const msg =
      err instanceof ServerBinaryNotFoundError || err instanceof Error
        ? err.message
        : String(err);
    process.stderr.write(`Error: ${msg}\n`);
    process.exitCode = 1;
    return;
  }

  const child = spawn(binaryPath, parsed.args, {
    env: parsed.env,
    shell: false,
    stdio: 'inherit',
  });

  let childExited = false;
  let winSigIntFallbackTimer: ReturnType<typeof setTimeout> | null = null;

  const forwardSignal = (signal: NodeJS.Signals): void => {
    if (childExited || child.exitCode !== null) return;
    try {
      child.kill(signal);
    } catch { // hygiene-ignore: HYG-EMPTY-CATCH -- tiến trình con có thể vừa thoát ngay trước lệnh gửi tín hiệu OS
      // Child already exited between exitCode check and kill().
    }
  };

  const onSigInt = (): void => {
    if (process.platform === 'win32') {
      // With stdio: 'inherit' on Windows, Ctrl+C sends CTRL_C_EVENT directly to the Rust child
      // so it can flush WAL and save .xlsx atomically. Calling child.kill('SIGINT') immediately
      // invokes TerminateProcess and aborts the flush, so only terminate after a grace timeout.
      if (!childExited && winSigIntFallbackTimer === null) {
        winSigIntFallbackTimer = setTimeout(() => {
          winSigIntFallbackTimer = null;
          if (!childExited) {
            forwardSignal('SIGTERM');
          }
        }, WINDOWS_SIGINT_GRACE_MS);
        const timerObj: unknown = winSigIntFallbackTimer;
        if (
          typeof timerObj === 'object' &&
          timerObj !== null &&
          'unref' in timerObj &&
          typeof timerObj.unref === 'function'
        ) {
          timerObj.unref();
        }
      }
      return;
    }
    forwardSignal('SIGINT');
  };

  const onSigTerm = (): void =>
    forwardSignal(process.platform === 'win32' ? 'SIGTERM' : 'SIGINT');

  process.on('SIGINT', onSigInt);
  process.on('SIGTERM', onSigTerm);

  const cleanupListeners = (): void => {
    childExited = true;
    if (winSigIntFallbackTimer !== null) {
      clearTimeout(winSigIntFallbackTimer);
      winSigIntFallbackTimer = null;
    }
    process.off('SIGINT', onSigInt);
    process.off('SIGTERM', onSigTerm);
  };

  child.once('error', (err) => {
    cleanupListeners();
    process.stderr.write(`Failed to run rspreadsheet-server (${binaryPath}): ${err.message}\n`);
    process.exitCode = 1;
  });

  child.once('exit', (code, signal) => {
    cleanupListeners();
    if (typeof code === 'number') {
      process.exitCode = code;
    } else if (signal !== null) {
      process.exitCode = signal === 'SIGINT' ? 130 : 143;
    } else {
      process.exitCode = 1;
    }
  });
}

main();
